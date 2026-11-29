#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Block E —— 说明书提及扫描器（权项不相关 × 说明书提及相关技术方案结构）

用途：
  找出「权利要求书与标的方案完全不相关、但说明书披露了标的相关技术结构」的专利，
  单独成页陈列备查（不判相似度、不做权项比对、不进一步分析）。

判定口径：
  目标物词簇 × 手段词簇在同一窗口（由 --terms.window 决定，默认 60 字符）内共现 = 命中。
  - 权项全文【无命中】(权项不相关)
  - 说明书全文【有命中】(说明书提及相关结构)
  → 收录。

词表不绑定任何技术领域：
  本脚本**不内置任何行业词**（DEFAULT_TERMS 为空模板）。词簇必须由当次标的方案派生，
  经 --terms 传入；未传或词簇为空时**拒绝扫描**并提示，不产出 E 页结论（避免用错词表造成漏检）。

用法：
  python scan_desc_mention.py --src <清单.xlsx> --terms <terms.json> \
      [--rundir <运行目录>] [--only-pubs patents_raw.json] [--out desc_mention.json]

terms.json 格式（词表内容随标的方案而定，与行业无关）：
  {"object_terms": ["<目标物词1>", "<目标物词2>"],
   "action_terms": ["<手段词1>", "<手段词2>"], "window": 60}
"""
import argparse
import json
import os
import sys

try:
    import openpyxl
except ImportError:
    raise SystemExit("需要 openpyxl：pip install openpyxl")

# ---- 默认词簇：中性空模板（不含任何技术领域词） ----
# 任何行业、任何标的都必须由标的方案派生词簇并经 --terms 传入；
# 空模板 = 未配置，脚本会拒绝扫描，不产出 E 页结果。
DEFAULT_TERMS = {
    "object_terms": [],
    "action_terms": [],
    "window": 60,
}

PUB_COLS = ["公开(公告)号", "公开号", "专利号", "申请号", "公开（公告）号"]
CLAIM_COLS = ["权利要求", "权利要求书", "权项", "claims", "claim"]
DESC_COLS = ["说明书", "描述", "description", "说明书全文"]
BRIEF_COLS = ["技术方案简述", "技术方案", "摘要", "标题", "名称"]
LEGAL_COLS = ["简单法律状态", "法律状态", "legal status"]


def pick_col(header, candidates, fallback):
    idx = {str(n).strip(): i for i, n in enumerate(header) if n is not None}
    for c in candidates:
        if c in idx:
            return idx[c]
    for c in candidates:
        for name, i in idx.items():
            if c in name:
                return i
    return fallback


def find_hit(text, obj_terms, act_terms, window):
    """窗口内共现检测：返回 (是否命中, 命中位置, 命中词对)"""
    if not text:
        return False, -1, ""
    obj_pos = []
    for t in obj_terms:
        start = 0
        while True:
            p = text.find(t, start)
            if p < 0:
                break
            obj_pos.append((p, t))
            start = p + 1
            if len(obj_pos) > 400:
                break
    act_pos = []
    for t in act_terms:
        start = 0
        while True:
            p = text.find(t, start)
            if p < 0:
                break
            act_pos.append((p, t))
            start = p + 1
            if len(act_pos) > 400:
                break
    if not obj_pos or not act_pos:
        return False, -1, ""
    best = None
    for op, ot in obj_pos:
        for ap, at in act_pos:
            d = abs(op - ap)
            if d <= window:
                if best is None or d < best[0]:
                    best = (d, min(op, ap), f"{ot}×{at}")
    if best is None:
        return False, -1, ""
    return True, best[1], best[2]


def excerpt(text, pos, span=100, limit=200):
    s = max(0, pos - span)
    e = min(len(text), pos + span)
    ex = text[s:e].strip()
    if len(ex) > limit:
        ex = ex[:limit] + "…"
    return ex


def para_index(text, pos):
    if pos < 0:
        return "—"
    pre = text[:pos]
    return f"第 {pre.count(chr(10)) + 1} 段"


def clip(s, n):
    s = (s or "").strip()
    return s if len(s) <= n else s[:n - 1] + "…"


def load_terms(path):
    """读取词簇；缺省键回落到中性空模板（空列表 = 未配置）。"""
    base = {k: (list(v) if isinstance(v, list) else v) for k, v in DEFAULT_TERMS.items()}
    if path and os.path.exists(path):
        t = json.load(open(path, encoding="utf-8"))
        base.update({k: v for k, v in t.items() if k in base})
    return base


def terms_missing(terms):
    """词簇未配置：目标物或手段任一侧为空即视为未配置（不绑定任何领域的空模板）。"""
    return not terms.get("object_terms") or not terms.get("action_terms")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--src", required=True, help="专利清单 xlsx（含完整说明书列）")
    ap.add_argument("--rundir", default="", help="运行目录（用于限定篇目与默认输出位置）")
    ap.add_argument("--terms", default="", help="词簇 JSON")
    ap.add_argument("--only-pubs", default="", help="仅扫描这些公开号（JSON 列表或 patents_raw.json）")
    ap.add_argument("--out", default="")
    a = ap.parse_args()

    terms = load_terms(a.terms)
    if terms_missing(terms):
        print("[未配置词表] 本脚本不内置任何技术领域词表，拒绝扫描以免误判。\n"
              "  请由标的方案派生词簇后传入 --terms，例如：\n"
              "  {\"object_terms\": [\"<目标物词>\"], \"action_terms\": [\"<手段词>\"], \"window\": 60}\n"
              "  未配置时本次不产出 Block E（说明书提及）结果。", file=sys.stderr)
        return 2
    obj_terms = terms["object_terms"]
    act_terms = terms["action_terms"]
    window = int(terms.get("window", 60))

    # 限定篇目
    only = None
    if a.only_pubs and os.path.exists(a.only_pubs):
        data = json.load(open(a.only_pubs, encoding="utf-8"))
        only = {d["pub_no"] for d in data if isinstance(d, dict) and d.get("pub_no")}
    elif a.rundir:
        p = os.path.join(a.rundir, "patents_raw.json")
        if os.path.exists(p):
            only = {d["pub_no"] for d in json.load(open(p, encoding="utf-8"))}

    wb = openpyxl.load_workbook(a.src, read_only=False, data_only=True)
    ws = wb["sheet1"] if "sheet1" in wb.sheetnames else wb.active
    it = ws.iter_rows(values_only=True)
    header = list(next(it))
    i_pub = pick_col(header, PUB_COLS, 1)
    i_claim = pick_col(header, CLAIM_COLS, 3)
    i_desc = pick_col(header, DESC_COLS, 4)
    i_brief = pick_col(header, BRIEF_COLS, 5)
    i_legal = pick_col(header, LEGAL_COLS, 9)

    hits, scanned, no_desc = [], 0, 0
    for row in it:
        if row is None:
            continue
        pub = row[i_pub] if i_pub < len(row) else None
        if pub is None:
            continue
        pub = str(pub).strip()
        if not pub:
            continue
        if only is not None and pub not in only:
            continue
        claim = str(row[i_claim] if i_claim < len(row) and row[i_claim] else "")
        desc = str(row[i_desc] if i_desc < len(row) and row[i_desc] else "")
        brief = str(row[i_brief] if i_brief < len(row) and row[i_brief] else "")
        legal = str(row[i_legal] if i_legal < len(row) and row[i_legal] else "")
        scanned += 1
        if not desc:
            no_desc += 1
            continue
        c_hit, _, _ = find_hit(claim, obj_terms, act_terms, window)
        if c_hit:
            continue  # 权项已涉及 → 属正常比对对象，不进 Block E
        d_hit, d_pos, pair = find_hit(desc, obj_terms, act_terms, window)
        if not d_hit:
            continue
        topic = clip(brief or claim.replace("\n", " "), 40)
        hits.append({
            "pub_no": pub,
            "title": clip(brief or topic, 60),
            "legal_status_raw": legal,
            "claim_unrelated_note": f"权利要求书全文未出现「{pair}」类相关技术组合；权项主题：{topic or '（空）'}",
            "desc_excerpt": excerpt(desc, d_pos),
            "source_loc": f"说明书{para_index(desc, d_pos)}（字符位≈{d_pos}）",
            "match_pair": pair,
            "note": "关键词共现自动检出，仅陈列不做进一步分析；建议人工复核",
        })
    wb.close()

    out = a.out or (os.path.join(a.rundir, "desc_mention.json") if a.rundir else "desc_mention.json")
    json.dump(hits, open(out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(f"已扫描 {scanned} 篇（说明书缺失 {no_desc} 篇）")
    print(f"Block E 说明书提及命中: {len(hits)} 篇 -> {out}")
    for h in hits[:10]:
        print(f"  - {h['pub_no']} | {h['match_pair']} | {h['desc_excerpt'][:60]}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
