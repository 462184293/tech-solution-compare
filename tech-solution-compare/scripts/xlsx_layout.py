#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
技术方案比对 Skill —— 成品版式（固定资产，v1）

本模块是**唯一版式源**：9 个 sheet 的页序、页名、列头、列宽、三段式版式（横幅概述行 /
构成视角行 / 深蓝表头）、G 页三区块结构、门控汇总固定门控项，全部在此实现。
三个出表器（build_run_xlsx / export_xlsx / aggregate_results）只负责"填数据"，
不得自行定义 sheet 名、列头或样式，以保证任何出表路径产出的成品结构一致。

版式来源：`assets/output_template.xlsx`（人工定版），说明文档：`references/output-template.md`。
如两者不一致，以本模块为准并同步更新模板与文档。
"""
import os

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:  # pragma: no cover
    raise SystemExit("需要 openpyxl：pip install openpyxl")

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(os.path.dirname(HERE), "assets", "output_template.xlsx")


# ---------------------------------------------------------------- 样式常量
XL_BANNER = "FFE2EFDA"      # 横幅浅绿
XL_NOTE = "FFD9E1F2"        # 说明浅蓝
XL_HEAD = "FF1F4E78"        # 表头深蓝
XL_WHITE = "FFFFFFFF"
XL_BORDER = "FFBFBFBF"

_THIN = Side(style="thin", color=XL_BORDER)
BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
WRAP_TOP = Alignment(vertical="top", wrap_text=True)
MID_LEFT = Alignment(vertical="center", wrap_text=True)

BANNER_TPL = "【整表相关度概述】等级：{level} ｜ 本表技术方案（≤50字）：{note}"
NOTE_TPL = "【构成视角】{note}"
PLACEHOLDER = "＿＿＿＿"


def col_w(px):
    """像素列宽 → openpyxl 字符宽度。"""
    return round(max((px - 5) / 7, 4), 1)


def row_h(px):
    """像素行高 → points。"""
    return round(px * 0.75, 1)


# ---------------------------------------------------------------- 页序与列定义
SHEET_A = "A-技术方案比对总表"
SHEET_B = "B-权利要求书比对"
SHEET_C = "C-从权相关提示"
SHEET_D = "D-差异化比对"
SHEET_E = "E-说明书提及(权项不相关)"
SHEET_G = "G-批次技术概况"
SHEET_GATE = "门控汇总"
SHEET_F = "F-去重追溯"

SHEET_ORDER = [SHEET_A, SHEET_B, SHEET_C, SHEET_D, SHEET_E, SHEET_G, SHEET_GATE, SHEET_F]

HEADERS = {
    SHEET_A: ["序号", "公开号", "标题/技术方案简述", "法律状态(归一)", "原文语种", "翻译状态",
              "比对依据", "相似度(%)", "相关度等级", "相关度简述(≤50字)", "相似点 / 不同点",
              "置信度", "标记", "来源检索式"],
    SHEET_B: ["公开号", "独权相似度(%)", "比对结论", "不同点描述", "审中标注"],
    SHEET_C: ["公开号", "相关从权号", "从权与标的相同点", "独权是否涉及项目整体", "建议"],
    SHEET_D: ["公开号", "专利技术特征（独权/说明书）", "标的缺失的专利特征（专利有·标的无）",
              "差异化判定", "不侵权clearance结论", "备注"],
    SHEET_E: ["序号", "公开号", "标题·技术方案简述", "法律状态(归一)", "权项不相关说明",
              "说明书提及的相关技术结构（摘录≤200字）", "出处", "备注"],
    SHEET_GATE: ["门控项", "结果", "明细"],
    SHEET_F: ["序号", "公开号", "出现于哪些检索式", "简单同族", "法律状态(原)"],
}

WIDTHS_PX = {
    SHEET_A: [42, 119, 210, 91, 63, 119, 112, 63, 70, 252, 336, 140, 105, 126],
    SHEET_B: [119, 98, 168, 420, 196],
    SHEET_C: [119, 168, 350, 294, 266],
    SHEET_D: [119, 364, 322, 140, 224, 168],
    SHEET_E: [42, 119, 182, 91, 294, 434, 140, 210],
    SHEET_GATE: [182, 672, 350],
    SHEET_F: [42, 119, 238, 392, 98],
}

# G 页三区块（页宽固定 9 列）
G_COLS = 9
G_WIDTHS_PX = [252, 98, 98, 112, 364, 406, 98, 322, 280]
G_BLOCK_CATS = ""  # 分类明细区块不加横幅，紧接第 2 行统计口径之后
G_BLOCK_CATS_HDR = ["技术主题分类", "篇数", "占比", "相关度等级", "代表公开号", "一句话说明", "处置建议"]
G_BLOCK_DONE = "【R7 逐表概述 · 一】成品表逐表概述（每份成品表一条）"
G_BLOCK_DONE_HDR = ["成品表", "表内条目数", "整表相关度等级", "整表技术方案简述(≤50字)",
                    "构成视角(主要技术方向，前3类)", "代表公开号", "备注", "原统计口径简述(备查)"]
G_BLOCK_SRC = "【R7 逐表概述 · 二】输入检索式逐表概述（每份输入表一条）"
G_BLOCK_SRC_HDR = ["输入检索式", "原始记录数", "该表命中去重专利数", "整表相关度等级",
                   "整表技术方案简述(≤50字)", "构成视角(含原统计口径)", "高·较高篇数",
                   "代表高相关公开号", "备注"]

GATE_KEYS = [
    "G1 小语种遗漏检查", "G2 从权标记", "G3 空字段/低置信标红", "G4 同族去重",
    "R7 相关度评价（逐篇层）", "R7 相关度评价（逐表层）", "R7 逐表简述口径（技术方案视角）",
    "R8 说明书提及单列", "G1b 小语种·增量批次", "增量分析", "人工复核（增量新增篇目）",
    "标的方案特征", "人工复核（指定专利）",
]


# ---------------------------------------------------------------- 骨架构建
def _banner(ws, n, level="＿＿＿＿", note=PLACEHOLDER * 4):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n)
    c = ws.cell(1, 1, BANNER_TPL.format(level=level, note=note))
    c.font = Font(size=11, bold=True, color="FF1F4E78")
    c.alignment = MID_LEFT
    for i in range(1, n + 1):
        ws.cell(1, i).fill = PatternFill("solid", fgColor=XL_BANNER)
    ws.row_dimensions[1].height = row_h(40)


def _note_row(ws, n, note=PLACEHOLDER * 10):
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n)
    c = ws.cell(2, 1, NOTE_TPL.format(note=note))
    c.font = Font(size=10)
    c.alignment = MID_LEFT
    for i in range(1, n + 1):
        ws.cell(2, i).fill = PatternFill("solid", fgColor=XL_NOTE)
    ws.row_dimensions[2].height = row_h(37.3)


def _header(ws, row, headers):
    for i, name in enumerate(headers, 1):
        c = ws.cell(row, i, name)
        c.fill = PatternFill("solid", fgColor=XL_HEAD)
        c.font = Font(size=11, bold=True, color=XL_WHITE)
        c.alignment = CENTER
        c.border = BORDER
    ws.row_dimensions[row].height = row_h(20)


def _widths(ws, widths_px):
    for i, px in enumerate(widths_px, 1):
        ws.column_dimensions[get_column_letter(i)].width = col_w(px)


def _std_sheet(wb, name):
    ws = wb.create_sheet(name)
    headers, widths = HEADERS[name], WIDTHS_PX[name]
    _banner(ws, len(headers))
    _note_row(ws, len(headers))
    _header(ws, 3, headers)
    _widths(ws, widths)
    ws.freeze_panes = "A4"
    return ws


def new_workbook():
    """9 页骨架（横幅 + 构成视角 + 表头齐备、无数据行），页序与模板一致。"""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name in SHEET_ORDER:
        if name == SHEET_G:
            _g_skeleton(wb.create_sheet(SHEET_G))
        elif name == SHEET_GATE:
            _std_sheet(wb, SHEET_GATE)
        else:
            _std_sheet(wb, name)
    wb.properties.title = "技术方案比对结果"
    return wb


def _g_skeleton(ws):
    _widths(ws, G_WIDTHS_PX)
    # 第 1 行：键值式概述（等级 / 简述）
    for i in range(1, G_COLS + 1):
        ws.cell(1, i).fill = PatternFill("solid", fgColor=XL_NOTE)
    c = ws.cell(1, 1, "整表相关度等级")
    c.font = Font(size=11, bold=True)
    c.alignment = CENTER
    c = ws.cell(1, 3, "整表技术方案简述(≤50字)")
    c.font = Font(size=11, bold=True)
    c.alignment = CENTER
    ws.merge_cells("D1:I1")
    ws.cell(1, 2).font = Font(size=11, bold=True)
    ws.cell(1, 2).alignment = CENTER
    ws.cell(1, 4).alignment = MID_LEFT
    ws.row_dimensions[1].height = row_h(42.7)
    # 第 2 行：统计口径总述
    ws.merge_cells("A2:I2")
    c = ws.cell(2, 1, "【统计口径】" + PLACEHOLDER * 8)
    c.font = Font(size=11, bold=True)
    c.alignment = MID_LEFT
    for i in range(1, G_COLS + 1):
        ws.cell(2, i).fill = PatternFill("solid", fgColor=XL_NOTE)
    ws.row_dimensions[2].height = row_h(96)


# ---------------------------------------------------------------- 填充 API
def overview(ws, level="—", note="（本页不做整表相关度评价）", composition=""):
    """填第 1 行横幅与第 2 行构成视角（均保留模板样式）。"""
    ws.cell(1, 1, BANNER_TPL.format(level=level or "—", note=note or "—"))
    ws.cell(2, 1, NOTE_TPL.format(note=composition or "—"))


def add_rows(ws, rows, first_col=1):
    """从当前末行之后追加数据行，套用模板数据行样式（10 号字、顶对齐、细边框）。"""
    r = ws.max_row + 1
    for row in rows:
        ws.row_dimensions[r].height = row_h(20)
        for j, val in enumerate(row, first_col):
            c = ws.cell(r, j, val)
            c.font = Font(size=10)
            c.alignment = WRAP_TOP
            c.border = BORDER
        r += 1
    return r


def ensure_rows(ws, n=1):
    """无数据时补一行占位，保证页面不是空白（不写假结论，只写「（无）」）。"""
    if n > 0:
        return
    add_rows(ws, [["（无）"] + [""] * (ws.max_column - 1)])


def g_page(ws, level, note, summary, blocks, composition=""):
    """G 页三区块动态填充。

    blocks: [{"title": 横幅文字, "headers": [列头…], "rows": [[值…], …]}, …]
    区块之间自动插入横幅行与表头行，行数随数据自适应（模板仅作样式参照）。
    """
    ws.cell(1, 2, level or "—").font = Font(bold=True, size=14, color="FFC00000")
    ws.cell(1, 4, note or "—").alignment = MID_LEFT
    ws.cell(2, 1, "【统计口径】" + (summary or "—")).font = Font(size=11, bold=True)
    ws.cell(2, 1).alignment = MID_LEFT

    r = 3
    for blk in blocks:
        # 区块横幅（title 为空则不加横幅，如首个"分类明细"区块）
        if (blk.get("title") or "").strip():
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=G_COLS)
            c = ws.cell(r, 1, blk["title"])
            c.font = Font(size=12, bold=True, color="FF1F4E78")
            c.alignment = Alignment(vertical="center", wrap_text=False)
            for i in range(1, G_COLS + 1):
                ws.cell(r, i).fill = PatternFill("solid", fgColor=XL_BANNER)
            ws.row_dimensions[r].height = row_h(34.7)
            r += 1
        # 表头
        headers = blk.get("headers") or []
        if headers:
            _header(ws, r, headers)
            r += 1
        # 数据
        rows = blk.get("rows") or [["（无）"]]
        for row in rows:
            ws.row_dimensions[r].height = row_h(20)
            for j, val in enumerate(row, 1):
                c = ws.cell(r, j, val)
                c.font = Font(size=10)
                c.alignment = WRAP_TOP
                c.border = BORDER
            r += 1
    return r


def gate_page(ws, values, level="—", note="（见 A 页整表评价）", composition=""):
    """门控汇总页：固定 13 个门控项，缺项填「—」并注明本轮未涉及，不臆造结论。

    values: {门控项: (结果, 明细)} 或 {门控项: "结果"}；额外键追加在末尾。
    """
    overview(ws, level, note, composition)
    r = 4
    keys = list(GATE_KEYS) + [k for k in values if k not in GATE_KEYS]
    for key in keys:
        v = values.get(key)
        if isinstance(v, (tuple, list)):
            res, det = (list(v) + ["", ""])[:2]
        elif v is None:
            res, det = "—", "本轮未涉及"
        else:
            res, det = str(v), ""
        for j, val in enumerate([key, res, det], 1):
            c = ws.cell(r, j, val)
            c.font = Font(size=10)
            c.alignment = WRAP_TOP
            c.border = BORDER
        ws.row_dimensions[r].height = row_h(20)
        r += 1
    return r


def save(wb, path):
    wb.save(path)
    return path


# ---------------------------------------------------------------- 模板一致性自检
def template_mismatches(path=None):
    """比对模块定义与 assets 模板：页序、页名、列头、列宽。返回差异列表（空=一致）。"""
    path = path or TEMPLATE_PATH
    if not os.path.exists(path):
        return [f"模板不存在: {path}"]
    wb = openpyxl.load_workbook(path)
    diffs = []
    if wb.sheetnames != SHEET_ORDER:
        diffs.append(f"页序不一致: 模板={wb.sheetnames} 模块={SHEET_ORDER}")
    for name in SHEET_ORDER:
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        if name == SHEET_G:
            continue
        exp = HEADERS[name]
        got = [ws.cell(3, i).value for i in range(1, len(exp) + 2)]
        got = [v for v in got[:len(exp)]]
        if [str(v) if v is not None else "" for v in got] != exp:
            diffs.append(f"{name} 列头不一致:\n  模板={got}\n  模块={exp}")
    return diffs
