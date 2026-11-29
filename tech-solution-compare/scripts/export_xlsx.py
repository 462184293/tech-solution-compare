#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
技术方案比对 Skill —— xlsx 导出工具（兜底实现）。
优先复用环境既有 xlsx / tencent-local-office-edit / sheetagent skill；
本脚本在需要程序化、带三块表格与门控汇总的导出时使用。

用法：
  python export_xlsx.py --out <path.xlsx>
数据在下方 RESULTS 结构中，按实际比对结果替换即可。
"""
import argparse
import os
import re
from collections import Counter

TABLE_LEVELS = ["高", "较高", "适中", "一般", "较低", "低"]

try:
    import openpyxl  # noqa: F401
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    raise SystemExit("需要 openpyxl：pip install openpyxl")

import sys as _sys
_sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import xlsx_layout as L  # noqa: E402  —— 成品版式唯一来源


# ---------- 样式 ----------
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
WARN_FILL = PatternFill("solid", fgColor="FFE699")
RED_FILL = PatternFill("solid", fgColor="F8CBAD")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = BORDER


def write_block(ws, start_row, title, headers, rows, warn_cols=None, red_cols=None):
    warn_cols = warn_cols or []
    red_cols = red_cols or []
    ws.cell(row=start_row, column=1, value=title).font = Font(bold=True, size=12)
    ws.cell(row=start_row, column=1).fill = SUB_FILL
    hdr_row = start_row + 1
    for i, h in enumerate(headers, 1):
        ws.cell(row=hdr_row, column=i, value=h)
    style_header(ws, hdr_row, len(headers))
    r = hdr_row + 1
    for row in rows:
        for i, val in enumerate(row, 1):
            cell = ws.cell(row=r, column=i, value=val)
            cell.alignment = LEFT if i in (10, 11) else CENTER
            cell.border = BORDER
            if i in warn_cols and val not in (None, "", "—", "空"):
                cell.fill = WARN_FILL
            if i in red_cols and val not in (None, "", "—"):
                cell.fill = RED_FILL
        r += 1
    return r + 1


def autosize(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def clip50(s):
    s = (s or "").strip().replace("\n", " ")
    return s if len(s) <= 50 else s[:49] + "…"


def scheme_name(cat):
    """分类名 → 技术方案短语：去括号补充、截断 10 字。"""
    s = re.sub(r"[（(].*?[)）]", "", str(cat)).strip()
    return s if len(s) <= 10 else s[:9] + "…"


def flat_topic(t, n=12):
    """主题词清洗：去权项编号、「一种」开头与首句标点，截断 n 字。"""
    s = (t or "").strip().replace("\n", " ")
    s = re.sub(r"^\s*\d+\s*[.、．]\s*", "", s)
    s = re.sub(r"^(一种|一个|一类|个)\s*", "", s)
    s = re.split(r"[，。；;：:]", s)[0]
    return s if len(s) <= n else s[:n - 1] + "…"


def derive_table_level(rows_a, rows_g, bean_count, e_count, override=None):
    """整表相关度：单一六级 + ≤50 字技术方案简述（规则见 relevance-summary.md 第三节）"""
    lv = Counter(r[8] for r in rows_a if len(r) > 8)
    present = [k for k in TABLE_LEVELS if lv.get(k, 0) > 0]
    level = present[0] if present else "低"

    if override and str(override.get("note", "")).strip():
        ov_level = override.get("level") if override.get("level") in TABLE_LEVELS else level
        return ov_level, clip50(str(override["note"]))

    # 优先用本表专利的实际主题词（与行业无关），不足时退回分类名
    cands = []
    for r in rows_a:
        t = flat_topic(str(r[2]) if len(r) > 2 and r[2] else "")
        if not t or t == "—" or "无关" in t or "不相关" in t:
            continue
        if any(t in c or c in t for c in cands):
            continue
        cands.append(t)
    if not cands:
        ranked = sorted([r for r in (rows_g or []) if r],
                        key=lambda r: int(r[1]) if str(r[1]).isdigit() else 0, reverse=True)
        for r in ranked:
            name = str(r[0])
            short = scheme_name(name)
            if "无关" in short or "不相关" in name:
                continue
            cands.append(short)

    tail = f"；{bean_count}篇与标的直接相关" if bean_count else "；无标的直接相关"
    if e_count and len(tail) + len(f"；{e_count}篇说明书提及备查") + 27 <= 50:
        tail += f"；{e_count}篇说明书提及备查"
    budget = 50 - len(tail) - len("涉及") - len("等技术方案")
    chosen, used = [], 0
    for s in cands:
        add = len(s) + (1 if chosen else 0)
        if chosen and used + add > budget:
            break
        chosen.append(s)
        used += add
        if len(chosen) == 3:
            break
    note = (f"涉及{'、'.join(chosen)}等技术方案" if chosen else "本表均为与标的无关联的主题") + tail
    return level, clip50(note)


def build_workbook(results):
    """按成品版式（xlsx_layout，8 页）导出；本文件只负责把 results 填进去。"""
    wb = L.new_workbook()
    rows_a = results.get("block_a", [])
    bean_count = sum(1 for r in rows_a if len(r) > 8 and r[8] in ("高", "较高", "适中"))
    e_rows = [r for r in (results.get("block_e") or []) if r and r[0] != "（无）"]
    tbl_level, tbl_note = derive_table_level(rows_a, results.get("block_g", []), bean_count,
                                             len(e_rows), results.get("table_summary"))

    # A 总表（补第 14 列来源检索式）
    ws = wb[L.SHEET_A]
    L.overview(ws, tbl_level, tbl_note,
               f"本表 {len(rows_a)} 篇；标的直接相关 {bean_count} 篇；说明书提及 {len(e_rows)} 篇")
    L.add_rows(ws, [list(r) + [""] * (14 - len(r)) for r in rows_a])

    # B 权项比对
    ws = wb[L.SHEET_B]
    L.overview(ws, tbl_level, tbl_note, f"共 {len(results.get('block_b', []))} 行")
    L.add_rows(ws, results.get("block_b", []) or [["（无）", "", "", "", ""]])

    # C 从权相关提示
    ws = wb[L.SHEET_C]
    L.overview(ws, "—", "从权相关提示（跨专利汇总），不重复整表相关度评价",
               f"命中 {len(results.get('block_c', []))} 件")
    L.add_rows(ws, results.get("block_c", []) or [["（无）", "", "", "", ""]])

    # D 差异化比对
    ws = wb[L.SHEET_D]
    L.overview(ws, tbl_level, tbl_note, f"共 {len(results.get('block_d', []))} 篇")
    L.add_rows(ws, results.get("block_d", []) or [["（无）", "", "", "", "", ""]])

    # E 说明书提及
    ws = wb[L.SHEET_E]
    L.overview(ws, "—", f"权项不相关但说明书提及相关结构 {len(e_rows)} 篇，仅陈列不分析",
               "检出来源：说明书全文窗口共现（自动）")
    L.add_rows(ws, e_rows or [["（无）", "", "", "", "", "", "", "本批未检出"]])

    # G 批次技术概况（三区块）
    ws = wb[L.SHEET_G]
    g_rows = []
    for r in results.get("block_g", []):
        g_rows.append(list(r) + [""] * (7 - len(r)))
    done_level, done_note = tbl_level, tbl_note
    blocks = [
        {"title": L.G_BLOCK_CATS, "headers": L.G_BLOCK_CATS_HDR, "rows": g_rows or [["（无）"]]},
        {"title": L.G_BLOCK_DONE, "headers": L.G_BLOCK_DONE_HDR,
         "rows": [["本表（本次输出）", len(rows_a), done_level, done_note, "", "", "", ""]]},
        {"title": L.G_BLOCK_SRC, "headers": L.G_BLOCK_SRC_HDR,
         "rows": [["（未标注来源清单）", len(rows_a), len(rows_a), done_level, done_note, "", "", "", ""]]},
    ]
    L.g_page(ws, tbl_level, tbl_note, results.get("block_g_summary", ""), blocks,
             composition=f"标的直接相关 {bean_count} 篇")

    # 门控汇总（固定 13 项；示例数据按门控编号匹配）
    ws = wb[L.SHEET_GATE]
    vals = {}
    for row in results.get("gates", []):
        code, name = (list(row) + ["", ""])[:2]
        code = str(code).strip()
        for key in L.GATE_KEYS:
            if key.startswith(code):
                vals[key] = (str(row[2]) if len(row) > 2 else "", str(row[3]) if len(row) > 3 else "")
                break
    L.gate_page(ws, vals, "—", "门控为过程校验，不做整表相关度评价",
                f"G1–G4 + R7/R8 + 增量与人工复核共 {len(L.GATE_KEYS)} 项")

    # F 去重追溯
    ws = wb[L.SHEET_F]
    dup = results.get("dup_list") or []
    L.overview(ws, "—", f"去重追溯：排除重复 {len(dup)} 件，不做相关度评价", "仅记录重复来源")
    L.add_rows(ws, [[i, d, "", "", ""] for i, d in enumerate(dup, 1)] or [["（无）", "", "本轮无重复排除", "", ""]])

    return wb


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=os.path.join(os.path.dirname(__file__),
                     "技术方案比对示例输出.xlsx"))
    args = ap.parse_args()
    wb = build_workbook(RESULTS)
    wb.save(args.out)
    print("已导出:", args.out)


# ===================== 示例数据（验证用，实际运行请替换为真实比对结果） =====================
RESULTS = {
    "block_a": [
        [1, "CN101XXXA", "胶囊定位结构", "失效类", "中", "原文即中文", "说明书", "95%", "高",
         "顶针+传感器+防干烧三元全同，说明书全覆盖标的", "三元全同：顶针+传感器+防干烧、问题/效果同；不同点：无", "正常", "—"],
        [2, "CN102XXXA", "胶囊固定结构", "失效类", "中", "原文即中文", "说明书", "70%", "较高",
         "顶针对中定位，缺传感器与防干烧联动", "相似点：顶针对中、解决定位不准；不同点：无传感器与防干烧联动", "正常", "—"],
        [3, "CN103XXXB", "胶囊萃取系统", "有效", "中", "原文即中文", "独权+说明书", "95%", "高",
         "独权全特征对应，胶囊萃取系统全覆盖标的", "独权全特征对应；不同点：无", "正常", "—"],
        [4, "CN104XXXB", "胶囊定位结构", "有效", "中", "原文即中文", "独权+说明书", "70%", "较高",
         "覆盖『顶针对中』局部特征（R3）", "覆盖『顶针对中』局部（R3）；不同点：无传感器/防干烧", "正常", "—"],
        [5, "CN105XXXA", "胶囊萃取系统", "审中", "中", "原文即中文", "独权+说明书", "95%", "高",
         "覆盖且更宽，独权额外含PID温控", "覆盖且更宽；不同点：独权额外含PID温控", "正常", "—"],
        [6, "FR306XXXXX", "胶囊萃取系统(法)", "有效", "法", "已机翻(法→中)", "独权+说明书", "70%", "较高",
         "译后含顶针+光学传感器，未明确防干烧联动", "译后含顶针+光学传感器；不同点：未明确防干烧联动", "翻译过", "—"],
        [7, "CN106XXXB", "整机外壳结构", "有效", "中", "原文即中文", "独权+说明书", "5%", "一般",
         "同领域：独权为整机外壳，对象非标的", "独权(外壳)不相关，但从权3/4覆盖标的；不同点：独权未含萃取系统", "正常", "⚠️从权相关"],
        [8, "CN107XXXB", "胶囊萃取系统", "有效*", "中", "原文即中文", "独权+说明书", "95%", "高",
         "独权全特征对应（状态空白默认有效）", "独权全特征对应；不同点：无（状态空白，保守默认有效）", "法律状态未知", "—"],
        [9, "CN108XXXA", "—", "有效", "中", "原文即中文", "无", "N/A", "低",
         "字段缺失无法比对（权项与说明书双空）", "权项与说明书均空白，无法比对", "权项缺失+说明书缺失", "—"],
    ],
    "block_b": [
        ["CN101XXXA", "不适用（失效）", "—", "—", "—"],
        ["CN102XXXA", "不适用（失效）", "—", "—", "—"],
        ["CN103XXXB", "95%", "完全相同", "无", "—"],
        ["CN104XXXB", "70%", "字面覆盖局部（顶针对中）", "无传感器/防干烧", "—"],
        ["CN105XXXA", "95%", "完全相同（更宽）", "额外含PID温控", "以当前文本为准"],
        ["FR306XXXXX", "70%", "字面覆盖局部（顶针+光学传感器）", "未明确防干烧联动", "—"],
        ["CN106XXXB", "5%", "不相关（独权为外壳）", "独权未含萃取系统", "—"],
        ["CN107XXXB", "95%", "完全相同", "无（状态空白默认有效）", "—"],
        ["CN108XXXA", "无法比对-双空", "权项缺失", "双空", "—"],
    ],
    "block_c": [
        ["CN106XXXB", "权3、权4", "权3顶针对中=特征1；权4传感器到位启动加热=特征2/3",
         "独权定义整机外壳，可能命中项目其他技术点，请确认", "核对独权范围，确认标的仅涉萃取部分"],
    ],
    "block_d": [
        ["CN103XXXB", "弹簧顶针对中/光学传感器到位/联动防干烧", "—（标的含全部关键特征）",
         "特征对应(回归相似度)", "需关注(存在重叠)", "与Block A 95%对应"],
        ["CN106XXXB", "流线型外壳/散热孔/弹簧顶针对中/光学传感器", "流线型外壳、散热孔（标的为萃取系统，无外观壳体特征）",
         "部分差异化", "需关注(部分重叠)", "独权为外壳，与标的萃取部分重叠→回归Block A"],
        ["CN108XXXA", "—", "无法提取-特征缺失", "无法提取", "待补全", "双空，G3标红"],
    ],
    "block_e": [
        [1, "CN109XXXA", "饮品机机架结构", "有效",
         "权利要求书全文为机架/外壳结构，与标的胶囊萃取无关",
         "……说明书第[0032]段载明：顶杆前端设有弹簧顶针与光学传感器，胶囊到位后触发加热……",
         "说明书第 32 段（字符位≈4200）", "关键词共现自动检出，仅陈列不做进一步分析"],
    ],
    "block_g_summary": "本表共 9 篇：主要涵盖 胶囊萃取/定位结构（6 篇，高/较高）、整机外壳（1 篇，一般）、无法比对（1 篇，低）；说明书提及需备查 1 篇（见 E 页，不做进一步分析）。",
    "block_g": [
        ["标的直接相关（高/较高）", 6, "66.7%", "高 / 较高", "CN101XXXA、CN102XXXA、CN103XXXB 等 6 件",
         "胶囊定位/萃取系统，独权层面覆盖标的"],
        ["同领域非标的对象（一般）", 1, "11.1%", "一般", "CN106XXXB", "同属饮品机领域，独权为整机外壳"],
        ["主题不相关（低）", 1, "11.1%", "低", "CN108XXXA", "字段缺失无法比对"],
        ["说明书提及（权项不相关，见 E 页）", 1, "11.1%", "—", "CN109XXXA", "权项不相关但说明书披露标的相关结构"],
    ],
    "gates": [
        ["G1", "小语种遗漏检查", "通过", "非中1件/已译1件/待译0件（FR306XXXXX 已译参与）"],
        ["G2", "从权标记", "通过", "CN106XXXB 已在 Block C 列出并提醒"],
        ["G3", "空字段标红", "需补全", "CN107XXXB(状态空白)、CN108XXXA(双空)"],
        ["G4", "同族去重", "通过", "本样例无同族重复"],
        ["R7", "相关度评价", "通过", "每篇均含等级+≤50字简述（A 表第 9-10 列）"],
        ["R8", "说明书提及单列", "通过", "E 页 1 件，仅陈列不做进一步分析"],
    ],
}


if __name__ == "__main__":
    main()
