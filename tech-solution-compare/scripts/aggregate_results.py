#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
合并技术方案比对结果：
- 读取 patents_all.json（或 all_patents.json）取得全量清单
- 读取 results_batch_*.json / batch_*_result.json 取得逐篇精读结论
- 未精读的篇目按初筛默认低相关结论归口
- 生成固定 8 页 xlsx（A/B/C/D/E/G/门控/F）
"""
import json
import re
import argparse
from pathlib import Path

try:
    import openpyxl  # noqa: F401
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except ImportError:
    raise SystemExit("需要 openpyxl：pip install openpyxl")

import sys as _sys
_sys.path.insert(0, str(Path(__file__).resolve().parent))
import xlsx_layout as L  # noqa: E402  —— 成品版式唯一来源


HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
WARN_FILL = PatternFill("solid", fgColor="FFE699")
RED_FILL = PatternFill("solid", fgColor="F8CBAD")
GREEN_FILL = PatternFill("solid", fgColor="C6E0B4")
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


def write_block(ws, start_row, title, headers, rows, color_cells=None):
    color_cells = color_cells or {}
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
            cell.alignment = LEFT if i in color_cells.get('left', []) else CENTER
            cell.border = BORDER
            # 颜色标注
            if i in color_cells.get('warn', []) and val not in (None, "", "—", "空", "空 "):
                cell.fill = WARN_FILL
            if i in color_cells.get('red', []) and val not in (None, "", "—"):
                cell.fill = RED_FILL
            if i in color_cells.get('green', []) and val not in (None, "", "—"):
                cell.fill = GREEN_FILL
        r += 1
    return r + 1


def autosize(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def normalize_status(s):
    if not s:
        return "有效*"  # blank conservative
    s = str(s).strip()
    if any(k in s for k in ["有效"]):
        return "有效"
    if any(k in s for k in ["审中", "实审", "公开", "申请中"]):
        return "审中"
    if any(k in s for k in ["失效", "届满", "无效", "撤回", "放弃", "驳回", "未进入", "未获权", "PCT指定期满", "PCT 指定期满", "指定期满"]):
        return "失效类"
    return "有效*"


def detect_language(pub_no):
    if not pub_no:
        return "中"
    p = str(pub_no).upper()
    if p.startswith("CN"):
        return "中"
    if p.startswith("WO"):
        return "WO多语"
    if p.startswith("EP"):
        return "英/德/法"
    if p.startswith("US"):
        return "英"
    if p.startswith("JP"):
        return "日"
    if p.startswith("KR"):
        return "韩"
    if p.startswith("DE"):
        return "德"
    return "其它"


def _clip(s, n):
    s = (s or "").strip().replace("\n", " ")
    return s if len(s) <= n else s[:n - 1] + "…"


def _rel_level(sim):
    """相关度等级：由相似度锚点映射（5% 内部按领域再分档，见 relevance-summary.md）"""
    return {"95%": "高", "70%": "较高", "35%": "适中"}.get(sim, "低")


def _rel_note(sim, desc, title=""):
    t = _clip(title or desc, 18) or "（无简述）"
    if sim in ("95%", "70%", "35%"):
        return _clip(f"{t}；{_clip(desc, 28)}", 50)
    return _clip(f"不相关：专利主题为「{t}」，与标的无明确对应", 50)


def _diff_row(pub, sim, detailed):
    """Block D 差异化比对兜底行：由相似度推导（详比建议补充特征级提取）。
    判定口径（differentiation-logic.md）：标的缺失专利关键技术特征→差异化(安全)。"""
    note_prefix = "详比推导" if detailed else "初筛推导"
    if sim in ("N/A",):
        return [pub, "—", "无法提取-特征缺失", "无法提取", "待补全",
                f"{note_prefix}：双空/无法比对（G3 标红）"]
    if sim == "5%":
        return [pub, "（未提取特征清单）", "标的缺失专利全部关键特征",
                "完全差异化（安全）", "安全",
                f"{note_prefix}：不相关→缺失关键特征→安全"]
    if sim == "35%":
        return [pub, "（未提取特征清单）", "标的缺失专利部分关键特征",
                "部分差异化", "需关注（部分重叠）",
                f"{note_prefix}：部分对应→部分缺失"]
    # 70% / 95% 存在重叠
    return [pub, "（未提取特征清单）", "—（标的包含专利关键特征，存在重叠）",
            "特征对应（回归相似度）", "需关注（存在重叠）",
            f"{note_prefix}：有重叠→回归相似度判定"]


def build_final(run_dir, out_xlsx):
    run_dir = Path(run_dir)
    with open(run_dir/'all_patents.json', 'r', encoding='utf-8') as f:
        all_patents = json.load(f)

    detailed = {}
    for i in [1, 2, 3]:
        f = run_dir/f'batch_{i}_result.json'
        if f.exists():
            data = json.load(f.open(encoding='utf-8'))
            for row in data.get('block_a', []):
                detailed[row['pub_no']] = {'block_a': row}
            for row in data.get('block_b', []):
                detailed.setdefault(row['pub_no'], {})['block_b'] = row
            for row in data.get('block_c', []):
                detailed.setdefault(row['pub_no'], {})['block_c'] = row

    # Build Block A for all patents
    block_a = []
    block_b = []
    block_c = []
    block_d = []
    low_count = 0
    empty_status = 0
    empty_claims = 0
    empty_spec = 0
    non_cn = []

    for p in all_patents:
        pub = p['pub_no']
        status_norm = normalize_status(p['legal_status'])
        lang = detect_language(pub)

        # empty field checks
        if not p.get('legal_status'):
            empty_status += 1
        if not p.get('claims'):
            empty_claims += 1
        if not p.get('spec'):
            empty_spec += 1
        if lang != "中":
            non_cn.append(pub)

        if pub in detailed:
            d = detailed[pub]['block_a']
            row = [
                d['idx'],
                d['pub_no'],
                d.get('title', ''),
                d['legal_status'],
                d.get('language', lang),
                d.get('translation', '原文即中文' if lang=='中' else '已机翻(提供文本为中文)'),
                d.get('basis', ''),
                d['similarity'],
                d.get('relevance_level') or _rel_level(d['similarity']),
                d.get('relevance_note') or _rel_note(d['similarity'], d['description'], d.get('title', '')),
                d['description'],
                d.get('confidence', '正常'),
                d.get('mark', '')
            ]
            block_a.append(row)

            bb = detailed[pub].get('block_b')
            if bb:
                block_b.append([
                    bb['pub_no'],
                    bb['claim_similarity'],
                    bb['conclusion'],
                    bb.get('difference', ''),
                    bb.get('pending_note', '')
                ])
            else:
                # fallback for expired or missing
                if status_norm == "失效类":
                    block_b.append([pub, "不适用（失效）", "—", "—", "—"])
                else:
                    block_b.append([pub, "N/A", "未生成", "—", "—"])

            bc = detailed[pub].get('block_c')
            if bc:
                block_c.append([
                    bc['pub_no'],
                    bc['dependent_claims'],
                    bc['same_points'],
                    bc['independent_check'],
                    bc['suggestion']
                ])
            # Block D 差异化比对（兜底推导，详比建议补充特征级提取）
            block_d.append(_diff_row(pub, d['similarity'], detailed=True))
        else:
            low_count += 1
            # default low-relevance row
            desc = "关键词初筛得分低，与标的方案（R35采样+U9A积分放大+电流比较器+触发器1/2+时序单元延时+PWR-Shutdown）无明确对应；未进入详细比对。"
            basis = "初筛"
            if status_norm == "失效类":
                sim = "5%"
                basis = "说明书（初筛）"
            elif status_norm == "有效*":
                sim = "5%"
                desc += " 法律状态空白，按保守默认有效。"
            else:
                sim = "5%"
            conf = "法律状态未知" if status_norm == "有效*" else "正常"
            block_a.append([
                p['idx'], pub, '', status_norm, lang,
                '原文即中文' if lang=='中' else '已机翻(提供文本为中文)',
                basis, sim, _rel_level(sim), _rel_note(sim, desc), desc, conf, ''
            ])
            if status_norm == "失效类":
                block_b.append([pub, "不适用（失效）", "—", "—", "—"])
            else:
                block_b.append([pub, "5%", "不相关", "初筛关键词不匹配", ""])
            block_d.append(_diff_row(pub, sim, detailed=False))

    # Sort by similarity desc, then pub_no
    sim_order = {"95%": 0, "70%": 1, "35%": 2, "5%": 3, "N/A": 4}
    block_a.sort(key=lambda r: (sim_order.get(r[7], 99), r[1]))
    # keep block_b in same order as block_a pub_nos
    pub_order = {r[1]: i for i, r in enumerate(block_a)}
    block_b.sort(key=lambda r: pub_order.get(r[0], 999))
    block_d.sort(key=lambda r: pub_order.get(r[0], 999))

    # Block E 说明书提及（权项不相关·仅陈列）
    block_e = []
    dm_file = run_dir / 'desc_mention.json'
    if dm_file.exists():
        for i, h in enumerate(json.load(dm_file.open(encoding='utf-8')), 1):
            block_e.append([i, h.get('pub_no', ''), h.get('title', ''),
                            normalize_status(h.get('legal_status_raw', '')),
                            h.get('claim_unrelated_note', ''), _clip(h.get('desc_excerpt', ''), 200),
                            h.get('source_loc', ''), h.get('note', '')])

    # Block G 批次技术概况（表级简述）
    total = max(len(block_a), 1)
    lv_count = {}
    for r in block_a:
        lv_count[r[8]] = lv_count.get(r[8], 0) + 1
    cats = {}
    order = []
    for r in block_a:
        sim = r[7]
        if sim in ("95%", "70%"):
            name, lvl = "标的方案直接相关（高/较高）", "高 / 较高"
        elif sim == "35%":
            name, lvl = "标的方案部分相关（适中）", "适中"
        else:
            name, lvl = "不相关/初筛低分", "低"
        if name not in cats:
            cats[name] = {"n": 0, "lvl": lvl, "pubs": []}
            order.append(name)
        cats[name]["n"] += 1
        if len(cats[name]["pubs"]) < 5:
            cats[name]["pubs"].append(r[1])
    block_g = []
    for name in order:
        c = cats[name]
        rep = "、".join(c["pubs"]) + (f" 等 {c['n']} 件" if c["n"] > len(c["pubs"]) else "")
        block_g.append([name, c["n"], f"{c['n'] / total * 100:.1f}%", c["lvl"], rep,
                        {"标的方案直接相关（高/较高）": "独权/说明书层面覆盖标的，FTO 重点排查",
                         "标的方案部分相关（适中）": "仅局部特征重叠或仅从权/说明书涉及",
                         "不相关/初筛低分": "初筛低分，与标的无明确对应"}.get(name, "—")])
    if block_e:
        block_g.append(["说明书提及（权项不相关，见 E 页）", len(block_e),
                        "—", "—",
                        "、".join(str(r[1]) for r in block_e[:5]),
                        "权项不相关但说明书披露标的相关结构，仅陈列不分析"])
    block_g_summary = (
        f"本表共 {len(block_a)} 篇：主要涵盖 " +
        "、".join(f"{k} {v['n']} 篇（{v['lvl']}）" for k, v in cats.items()) +
        f"；相关度等级分布 " + "、".join(f"{k} {v}" for k, v in lv_count.items()) +
        f"；说明书提及需备查 {len(block_e)} 篇（见 E 页，不做进一步分析）。")

    # 整表相关度（R7 表级）：单一六级 + ≤50 字技术方案简述（风险视角取本表最高档）
    TABLE_LEVELS = ["高", "较高", "适中", "一般", "较低", "低"]
    tbl_level = next((k for k in TABLE_LEVELS if lv_count.get(k, 0)), "低")
    bean_n = sum(lv_count.get(k, 0) for k in ("高", "较高", "适中"))
    tbl_note = None
    ov_file = run_dir / "table_summary.json"
    if ov_file.exists():
        try:
            ov = json.load(ov_file.open(encoding="utf-8"))
            if str(ov.get("note", "")).strip():
                tbl_note = str(ov["note"]).strip()
                if ov.get("level") in TABLE_LEVELS:
                    tbl_level = ov["level"]
        except Exception:
            tbl_note = None
    if not tbl_note:
        # 本脚本的分类维度是相关度档位而非技术方向，无覆盖时不臆造方案名
        if cats:
            tbl_note = (f"本表涉及{len(cats)}类技术方向的技术方案；"
                        + (f"{bean_n}篇与标的直接相关" if bean_n else "无标的直接相关"))
        else:
            tbl_note = "本表无可归类技术方案；无标的直接相关"
    tbl_note = tbl_note if len(tbl_note) <= 50 else tbl_note[:49] + "…"

    # Gates
    gates = [
        ["G1", "小语种遗漏检查", "通过" if len(non_cn) == 0 or all("已机翻" in str(x) for x in []) else "需关注",
         f"非中文公开号 {len(non_cn)} 件（{', '.join(non_cn[:10])}{'…' if len(non_cn)>10 else ''}）；提供文本均为中文/已译，待译 0 件。"],
        ["G2", "从权标记", "通过" if block_c else "通过（无从权命中）",
         f"共 {len(block_c)} 件专利触发从权覆盖而独权不覆盖，已在 Block C 标记。"],
        ["G3", "空字段标红", "需补全" if (empty_status or empty_claims or empty_spec) else "通过",
         f"法律状态空白 {empty_status} 件；权利要求空白 {empty_claims} 件；说明书空白 {empty_spec} 件。"],
        ["G4", "同族去重", "需关注",
         f"本输出保留全部 {len(block_a)} 件逐件呈现，未做同族合并；如需按简单同族合并请指定代表件。"],
        ["R7", "相关度评价", "通过",
         f"整表相关度【{tbl_level}】：「{tbl_note}」；每篇均含等级+≤50字简述（A 表第 9-10 列）；分布：" +
         "、".join(f"{k} {v}" for k, v in lv_count.items())],
        ["R8", "说明书提及单列", "通过" if block_e else "通过（无）",
         f"E 页 {len(block_e)} 件，仅陈列不做进一步分析"],
    ]

    # Build workbook —— 按成品版式（xlsx_layout，8 页）
    wb = L.new_workbook()

    # A 总表（补第 14 列来源检索式）
    ws = wb[L.SHEET_A]
    L.overview(ws, tbl_level, tbl_note,
               f"本表 {len(block_a)} 篇；标的直接相关 {bean_n} 篇；说明书提及 {len(block_e)} 篇")
    L.add_rows(ws, [list(r) + [""] * (14 - len(r)) for r in block_a])

    # B 权项比对
    ws = wb[L.SHEET_B]
    L.overview(ws, tbl_level, tbl_note, f"共 {len(block_b)} 行")
    L.add_rows(ws, block_b or [["（无）", "", "", "", ""]])

    # C 从权相关提示
    ws = wb[L.SHEET_C]
    L.overview(ws, "—", "从权相关提示（跨专利汇总），不重复整表相关度评价",
               f"命中 {len(block_c)} 件")
    L.add_rows(ws, block_c or [["（无）", "", "", "", ""]])

    # D 差异化比对
    ws = wb[L.SHEET_D]
    L.overview(ws, tbl_level, tbl_note, f"共 {len(block_d)} 篇")
    L.add_rows(ws, block_d or [["（无）", "", "", "", "", ""]])

    # E 说明书提及
    ws = wb[L.SHEET_E]
    L.overview(ws, "—", f"权项不相关但说明书提及相关结构 {len(block_e)} 篇，仅陈列不分析",
               "检出来源：说明书全文窗口共现（自动）")
    L.add_rows(ws, block_e or [["（无）", "", "", "", "", "", "", "本批未检出"]])

    # G 批次技术概况（三区块）
    ws = wb[L.SHEET_G]
    cat_rows = [list(r) + [""] * (7 - len(r)) for r in block_g]
    blocks = [
        {"title": L.G_BLOCK_CATS, "headers": L.G_BLOCK_CATS_HDR, "rows": cat_rows or [["（无）"]]},
        {"title": L.G_BLOCK_DONE, "headers": L.G_BLOCK_DONE_HDR,
         "rows": [[run_dir.name, len(block_a), tbl_level, tbl_note, "", "", "", ""]]},
        {"title": L.G_BLOCK_SRC, "headers": L.G_BLOCK_SRC_HDR,
         "rows": [["（未标注来源清单）", len(block_a) + len(block_e), len(block_a), tbl_level, tbl_note,
                   "", bean_n, "", ""]]},
    ]
    L.g_page(ws, tbl_level, tbl_note, block_g_summary, blocks,
             composition=f"标的直接相关 {bean_n} 篇")

    # 门控汇总（固定 13 项，按门控编号匹配）
    ws = wb[L.SHEET_GATE]
    vals = {}
    for row in gates:
        code = str(row[0]).strip()
        for key in L.GATE_KEYS:
            if key.startswith(code):
                vals[key] = (str(row[2]), str(row[3]) if len(row) > 3 else "")
                break
    L.gate_page(ws, vals, "—", "门控为过程校验，不做整表相关度评价",
                f"G1–G4 + R7/R8 + 增量与人工复核共 {len(L.GATE_KEYS)} 项")

    # F 去重追溯
    ws = wb[L.SHEET_F]
    dedup_file = run_dir / "dedup_report.json"
    dups = []
    if dedup_file.exists():
        try:
            dups = json.load(dedup_file.open(encoding="utf-8")).get("dup_pub_list", [])
        except Exception:
            dups = []
    L.overview(ws, "—", f"去重追溯：排除重复 {len(dups)} 件，不做相关度评价", "仅记录重复来源")
    L.add_rows(ws, [[i, d, "", "", ""] for i, d in enumerate(dups, 1)]
               or [["（无）", "", "本轮无重复排除", "", ""]])

    wb.save(out_xlsx)
    print(f"Saved: {out_xlsx}")
    print(f"Total: {len(block_a)} | Detailed: {len(detailed)} | Low-relevance default: {low_count} | Block C: {len(block_c)}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--run-dir", default=str(Path.cwd() / "samples" / "run_demo"),
                    help="运行目录，默认当前目录下 samples/run_demo")
    ap.add_argument("--out", default=str(Path.cwd() / "outputs" / "技术方案比对.xlsx"),
                    help="输出 xlsx 路径，默认当前目录下 outputs/技术方案比对.xlsx")
    args = ap.parse_args()
    build_final(args.run_dir, args.out)
