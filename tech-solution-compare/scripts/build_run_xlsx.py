#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
技术方案比对 Skill —— 规范化聚合出表器（成品版式：8 页，见 references/output-template.md）

输入（运行目录 rundir 中）：
  patents_raw.json      去重后的新专利（含 brief/claim/desc_head/legal_status_raw/triage_*）
  results_batch_*.json  LLM 精读结果（每篇一条，含 similarity/relevance/block_b/c/d，
                        可选 relevance_level / relevance_note / desc_mention）
  dedup_report.json     去重报告（含 src_file / dup_pub_list）
  patents_all.json      本文件全部专利（用于 F 页标注来源）
  desc_mention.json     可选的说明书提及扫描结果（由 scan_desc_mention.py 产出）
  table_summary.json    可选：人工/精读归纳的整表简述 {"level": "...", "note": "..."}
  category_map.json     可选：标的专属分类名 {"高": "…", "较高": "…", …}（不填则用领域无关的通用分类）

用法：
  python build_run_xlsx.py --rundir <运行目录> [--out <输出.xlsx>] [--src <源清单.xlsx>] [--terms <词簇.json>]

说明：E 页扫描需要 --terms 传入由标的方案派生的词簇（扫描器不内置任何领域词表）；
缺失时扫描器拒绝执行，本脚本在终端提示并留空 E 页。

版式固定：所有 sheet 名、列头、列宽、三段式横幅、G 页三区块、门控固定项
均由 `scripts/xlsx_layout.py` 提供，本文件只负责填数据，不自定义版式。
"""
import argparse
import glob
import json
import os
import re
import subprocess
import sys
from collections import Counter

try:
    import openpyxl  # noqa: F401  (供 xlsx_layout 使用)
except ImportError:
    raise SystemExit("需要 openpyxl：pip install openpyxl")

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import xlsx_layout as L  # noqa: E402

LEVELS = ["高", "较高", "适中", "一般", "较低", "低"]
SIM_ORDER = {95: 0, 70: 1, 35: 2, 5: 3, "N/A": 4}

# 分类只按「逐篇相关度等级」归口，不内置任何技术领域词，换行业无需改脚本。
# 需要标的专属分类名时，在运行目录放 category_map.json：{"高": "…", "较高": "…", …}
CAT_HIGH = "标的直接相关（高/较高）"
CAT_MID = "标的直接相关（适中·从权或说明书涉及）"
CAT_SAME = "同领域非标的对象（一般）"
CAT_CROSS = "跨领域背景（较低）"
CAT_NONE = "主题不相关（低）"

CAT_BY_LEVEL = {
    "高": CAT_HIGH, "较高": CAT_HIGH, "适中": CAT_MID,
    "一般": CAT_SAME, "较低": CAT_CROSS, "低": CAT_NONE,
}


def clip(s, n):
    s = (s or "").strip().replace("\n", " ")
    return s if len(s) <= n else s[:n - 1] + "…"


SHORT_CAT = {
    CAT_HIGH: "标的直接相关方案",
    CAT_MID: "从权/说明书涉及方案",
    CAT_SAME: "同领域非标的方案",
    CAT_CROSS: "跨领域背景方案",
    CAT_NONE: "其他主题",
}

DISPOSITION = {
    CAT_HIGH: "FTO 重点排查，逐篇精读",
    CAT_MID: "核对从权与说明书披露",
    CAT_SAME: "同领域备查，不作 FTO 主对象",
    CAT_CROSS: "可忽略，仅通用手段借鉴",
    CAT_NONE: "无需处理",
}


def scheme_name(cat):
    """分类名 → 技术方案短语：去括号补充、截断 10 字。"""
    s = re.sub(r"[（(].*?[)）]", "", str(cat)).strip()
    return clip(s, 10)


def clean_topic(t, n=12):
    """主题词清洗：去权项编号、「一种」开头与首句标点，截断 n 字。"""
    s = (t or "").strip().replace("\n", " ")
    s = re.sub(r"^\s*\d+\s*[.、．]\s*", "", s)
    s = re.sub(r"^(一种|一个|一类|个)\s*", "", s)
    s = re.split(r"[，。；;：:]", s)[0]
    return clip(s.strip(), n)


def table_level(rows, cats, bean_count, desc_count, override=None):
    """整表（每份输入表格）相关度：单一六级 + ≤50 字技术方案简述。

    等级由本表最高相似度锚点主导；简述描述「本表涉及哪些技术方案」（2–3 类），
    不是占比统计。override 为精读/人工归纳的 {"level":…, "note":…}，优先采用。
    规则见 references/relevance-summary.md 第三节。
    """
    lv = Counter(x["level"] for x in rows)
    present = [k for k in LEVELS if lv.get(k, 0) > 0]
    level = present[0] if present else "低"

    if override and str(override.get("note", "")).strip():
        ov_level = override.get("level") if override.get("level") in LEVELS else level
        return ov_level, clip(str(override["note"]), 50)

    items = sorted(cats.items(), key=lambda kv: kv[1]["n"], reverse=True) if cats else []
    candidates = []
    # 优先用本表专利的实际主题词（与行业无关，来自 brief/权项摘录）
    for x in sorted(rows, key=lambda y: LEVELS.index(y["level"]) if y["level"] in LEVELS else 9):
        t = clean_topic(x.get("topic"))
        if not t or t == "—" or "无关" in t or "不相关" in t:
            continue
        if any(t in c or c in t for c in candidates):   # 去包含关系（如「X」与「X配料」）
            continue
        candidates.append(t)
    # 主题词不足时，退回按等级归口的分类名
    if not candidates:
        for name, _meta in items:
            short = SHORT_CAT.get(name, scheme_name(name))
            if "无关" in short or "不相关" in name:
                continue
            candidates.append(short)

    # 先算尾部固定部分，再按剩余字数预算选技术方案，保证「N 篇与标的直接相关」不被截断
    tail = f"；{bean_count}篇与标的直接相关" if bean_count else "；无标的直接相关"
    if desc_count and len(tail) + len(f"；{desc_count}篇说明书提及备查") + 27 <= 50:
        tail += f"；{desc_count}篇说明书提及备查"
    budget = 50 - len(tail) - len("涉及") - len("等技术方案")
    chosen, used = [], 0
    for s in candidates:
        add = len(s) + (1 if chosen else 0)
        if chosen and used + add > budget:
            break
        chosen.append(s)
        used += add
        if len(chosen) == 3:
            break
    note = (f"涉及{'、'.join(chosen)}等技术方案" if chosen else "本表均为与标的无关联的主题") + tail
    return level, clip(note, 50)


def norm_legal(s):
    s = (s or "").strip()
    if not s:
        return "未知"
    if any(k in s for k in ["失效", "届满", "放弃", "驳回", "撤回", "未缴年费", "权利终止", "终止", "期满"]):
        return "失效类"
    if any(k in s for k in ["有效", "授权", "维持"]):
        return "有效"
    if any(k in s for k in ["审中", "公开", "实质审查", "申请中", "pending", "进入实质"]):
        return "审中"
    return "未知"


def lang_of(pub):
    return "中" if pub.upper().startswith(("CN", "TW")) else "外"


def derive_level(sim, rel, reason, text=""):
    """由相似度锚点映射相关度等级；5% 内部按「同领域 / 跨领域 / 无关」再分三档。

    只依据精读给出的判定与初筛理由中的中性标记，不依赖任何行业词。
    """
    if sim == 95:
        return "高"
    if sim == 70:
        return "较高"
    if sim == 35:
        return "适中"
    if sim in (5, "5%"):
        r = reason or ""
        if "跨领域" in r:
            return "较低"
        if "同领域" in r or rel in ("same_field", "same_field_other_object", "powder_or_other"):
            # powder_or_other 为早期运行数据的兼容别名（表示「同领域但对象不同」），不参与词表匹配
            return "一般"
        return "低"
    return "低"


def derive_note(level, topic, sp="", dp=""):
    t = clip(topic, 18) or "（无简述）"
    if level == "一般":
        return clip(f"同领域：专利主题为「{t}」，保护对象与标的不同", 50)
    if level == "较低":
        return clip(f"跨领域：专利为「{t}」类通用手段，仅可借鉴", 50)
    if level == "低":
        return clip(f"主题无关：专利主题为「{t}」，未检出对应技术特征", 50)
    body = clip(sp if sp and sp != "—" else dp, 30)
    return clip(f"{t}；{body}", 50)


def classify(x, cat_map=None):
    """按逐篇相关度等级归口（领域无关）；cat_map 可覆盖为标的专属分类名。"""
    lv = x["level"]
    name = (cat_map or {}).get(lv) or CAT_BY_LEVEL.get(lv, CAT_NONE)
    return name, ("高 / 较高" if lv in ("高", "较高") else lv)


def load_category_map(rundir):
    """可选：<rundir>/category_map.json {"高": "…", "较高": "…", …} 覆盖分类名。"""
    p = os.path.join(rundir, "category_map.json")
    if not os.path.exists(p):
        return {}
    try:
        d = json.load(open(p, encoding="utf-8"))
    except Exception:
        return {}
    return {k: str(v) for k, v in d.items() if k in LEVELS and str(v).strip()}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--rundir", default=".")
    ap.add_argument("--out", default="")
    ap.add_argument("--src", default="", help="源清单 xlsx（用于说明书提及扫描）")
    ap.add_argument("--terms", default="")
    ap.add_argument("--no-scan", action="store_true", help="跳过说明书提及扫描")
    a = ap.parse_args()

    HERE = os.path.abspath(a.rundir)
    raw = json.load(open(os.path.join(HERE, "patents_raw.json"), encoding="utf-8"))
    raw_by_pub = {r["pub_no"]: r for r in raw}
    results = []
    for f in sorted(glob.glob(os.path.join(HERE, "results_batch_*.json"))):
        results.extend(json.load(open(f, encoding="utf-8")))
    res_by_pub = {d["pub_no"]: d for d in results}
    analyzed = set(res_by_pub)

    dedup_path = os.path.join(HERE, "dedup_report.json")
    dedup = json.load(open(dedup_path, encoding="utf-8")) if os.path.exists(dedup_path) else {}
    src_file = a.src or dedup.get("src_file", "")
    src_label = os.path.basename(src_file) if src_file else "（未标注来源清单）"

    # ---- 说明书提及扫描（Block E） ----
    dm_path = os.path.join(HERE, "desc_mention.json")
    if not a.no_scan and src_file and os.path.exists(src_file) and not os.path.exists(dm_path):
        scanner = os.path.join(os.path.dirname(os.path.abspath(__file__)), "scan_desc_mention.py")
        cmd = [sys.executable, scanner, "--src", src_file, "--rundir", HERE]
        if a.terms:
            cmd += ["--terms", a.terms]
        try:
            r = subprocess.run(cmd, check=False, capture_output=True, text=True)
            if r.returncode != 0:
                tail = [x for x in (r.stderr or r.stdout or "").strip().splitlines() if x.strip()]
                print("[提示] 说明书提及扫描未执行（E 页留空）：" +
                      (tail[0] if tail else f"返回码 {r.returncode}"))
        except Exception as e:
            print(f"[警告] 说明书提及扫描失败：{e}")
    desc_mention = {}
    if os.path.exists(dm_path):
        for h in json.load(open(dm_path, encoding="utf-8")):
            desc_mention[h["pub_no"]] = h
    for pub, d in res_by_pub.items():  # 精读代理给出的优先
        dm = d.get("desc_mention")
        if isinstance(dm, dict) and dm.get("desc_excerpt"):
            desc_mention[pub] = {
                "pub_no": pub,
                "title": dm.get("title", raw_by_pub.get(pub, {}).get("brief", "")),
                "legal_status_raw": dm.get("legal_status_raw", raw_by_pub.get(pub, {}).get("legal_status_raw", "")),
                "claim_unrelated_note": dm.get("claim_unrelated_note", ""),
                "desc_excerpt": dm.get("desc_excerpt", ""),
                "source_loc": dm.get("source_loc", ""),
                "note": dm.get("note", "精读标注，仅陈列不做进一步分析"),
            }

    # ---- 组装逐篇 ----
    rows = []
    for r in raw:
        pub = r["pub_no"]
        legal = norm_legal(r.get("legal_status_raw"))
        lang = lang_of(pub)
        trans = "原文即中文" if lang == "中" else "已机翻(清单含中文)"
        basis = "说明书（失效）" if legal == "失效类" else "独权+说明书"
        reason = r.get("triage_reason") or ""
        topic = (r.get("brief") or "").strip() or (r.get("claim") or "").strip()[:40] or "—"
        text = f"{r.get('brief','')}\n{r.get('claim','')}\n{r.get('desc_head','')}"
        if pub in analyzed:
            d = res_by_pub[pub]
            legal = d.get("legal_status_norm") or legal
            sim = d.get("similarity", 5)
            rel = d.get("relevance", "irrelevant")
            conf = d.get("confidence", "中")
            sp, dp = d.get("same_points", ""), d.get("diff_points", "")
            bb, bd, bc = d.get("block_b"), d.get("block_d", {}), d.get("block_c")
            level = d.get("relevance_level") if d.get("relevance_level") in LEVELS else derive_level(sim, rel, reason, text)
            note = d.get("relevance_note") or derive_note(level, topic, sp, dp)
            title = (r.get("brief") or "").strip() or "—"
        else:
            sim, rel, conf = 5, "irrelevant", "中（初筛）"
            sp = "—"
            if "跨领域" in reason:
                dp = "跨领域：全文未检出标的领域特征，与标的属不同技术领域"
            else:
                dp = "专利主题与标的对象不同，技术特征无对应（初筛，未逐篇比对）"
            title = (r.get("brief") or "").strip() or "—"
            bb = {"independent_claim_sim": 5, "same": "无对应特征", "diff": dp, "note": "初筛：主题与标的对象不同"}
            bd = {"patent_features": clip(topic, 60), "target_missing_features": "—（主题不同，不重叠）",
                  "diff_judgment": "完全差异化（安全）", "clearance": "安全（主题不同，不重叠）"}
            bc = None
            level = derive_level(sim, rel, reason, text)
            note = derive_note(level, topic, "", dp)
        rows.append({
            "pub": pub, "legal": legal, "lang": lang, "trans": trans, "basis": basis,
            "sim": sim, "rel": rel, "conf": conf, "sp": sp, "dp": dp, "title": title,
            "topic": topic, "reason": reason, "level": level, "note": clip(note, 50),
            "bb": bb, "bd": bd, "bc": bc, "flag": bc is not None,
            "dm": None, "applicant": r.get("applicant", ""), "text": text,
        })

    # E 页只收「权项与标的完全不相关」者：已被判为标的直接相关（高/较高/适中）的篇目不重复进 E 页
    bean_pubs = {x["pub"] for x in rows if x["level"] in ("高", "较高", "适中")}
    desc_mention = {k: v for k, v in desc_mention.items() if k not in bean_pubs}
    for x in rows:
        x["dm"] = desc_mention.get(x["pub"])

    rows.sort(key=lambda x: (SIM_ORDER.get(x["sim"], 9), x["pub"]))
    for i, x in enumerate(rows, 1):
        x["idx"] = i

    # ---- 统计（分类按逐篇等级归口，可选 category_map.json 覆盖分类名）----
    cat_map = load_category_map(HERE)
    bean = [x for x in rows if x["level"] in ("高", "较高", "适中")]
    lv = Counter(x["level"] for x in rows)
    cats, cat_order = {}, []
    for x in rows:
        name, lvl = classify(x, cat_map)
        if name not in cats:
            cats[name] = {"n": 0, "lvl": lvl, "pubs": []}
            cat_order.append(name)
        cats[name]["n"] += 1
        if len(cats[name]["pubs"]) < 5:
            cats[name]["pubs"].append(x["pub"])
    total = len(rows)
    parts = [f"{k} {v['n']} 篇（{v['lvl']}）" for k, v in cats.items()]
    summary = (f"本表共 {total} 篇（去重后新专利）：主要涵盖 " + "、".join(parts) +
               f"。其中与标的直接相关 {len(bean)} 篇"
               f"（高 {lv.get('高',0)} / 较高 {lv.get('较高',0)} / 适中 {lv.get('适中',0)}）；"
               f"说明书提及需备查 {len(desc_mention)} 篇（见 E 页，不做进一步分析）。")

    ov = None
    p_ov = os.path.join(HERE, "table_summary.json")
    if os.path.exists(p_ov):
        try:
            ov = json.load(open(p_ov, encoding="utf-8"))
        except Exception:
            ov = None
    tbl_level, tbl_note = table_level(rows, cats, len(bean), len(desc_mention), ov)

    # ================================================================ 成品版式
    wb = L.new_workbook()

    # ---- A 总表（14 列，第 14 列「来源检索式」）----
    ws = wb[L.SHEET_A]
    L.overview(ws, tbl_level, tbl_note,
               f"本表 {total} 篇；相关度分布 高 {lv.get('高',0)} / 较高 {lv.get('较高',0)} / "
               f"适中 {lv.get('适中',0)} / 一般 {lv.get('一般',0)} / 较低 {lv.get('较低',0)} / "
               f"低 {lv.get('低',0)}；标的直接相关 {len(bean)} 篇；说明书提及 {len(desc_mention)} 篇")
    a_rows = []
    for x in rows:
        sd = f"【相似】{x['sp']}\n【不同】{x['dp']}" if x["sp"] != "—" else f"【不同】{x['dp']}"
        flag = "⚠️从权相关" if x["flag"] else ""
        if x["dm"]:
            flag = (flag + " 📄说明书提及").strip()
        a_rows.append([x["idx"], x["pub"], x["title"], x["legal"], x["lang"], x["trans"],
                       x["basis"], x["sim"], x["level"], x["note"], sd, x["conf"], flag, src_label])
    L.add_rows(ws, a_rows)

    # ---- B 权项比对 ----
    ws = wb[L.SHEET_B]
    b_rows = []
    for x in rows:
        bb = x["bb"]
        if isinstance(bb, str):
            b_rows.append([x["pub"], "—", bb, "—", ""])
            continue
        sim_b = bb.get("independent_claim_sim", x["sim"])
        sim_b = "—" if sim_b in (None, "N/A") else sim_b
        concl = {95: "实质相同/字面覆盖", 70: "高度相似/特征大部分对应",
                 35: "特征部分对应", 5: "不相关"}.get(sim_b, "—")
        b_rows.append([x["pub"], sim_b, concl, bb.get("diff", ""),
                       "以当前文本为准，权项可能变动" if x["legal"] == "审中" else ""])
    L.overview(ws, tbl_level, tbl_note,
               f"仅有效/审中专利 {sum(1 for x in rows if x['legal'] in ('有效','审中'))} 篇；"
               f"失效 {sum(1 for x in rows if x['legal'] == '失效类')} 篇整行填「不适用（失效）」")
    L.add_rows(ws, b_rows)

    # ---- C 从权相关提示 ----
    ws = wb[L.SHEET_C]
    c_rows = []
    for x in rows:
        bc = x["bc"]
        if not bc:
            continue
        if isinstance(bc, dict):
            c_rows.append([x["pub"], bc.get("dependent_claims", bc.get("object", "")), bc.get("same", ""),
                           bc.get("independent_check", bc.get("note", "")), bc.get("suggestion", "")])
        else:
            c_rows.append([x["pub"], str(bc), "", "", ""])
    L.overview(ws, "—", "从权相关提示（跨专利汇总），不重复整表相关度评价",
               f"命中 {len(c_rows)} 件：从权涉及标的而独权不涉及")
    L.add_rows(ws, c_rows or [["（无）", "", "", "", "本批无从权相关命中"]])

    # ---- D 差异化比对 ----
    ws = wb[L.SHEET_D]
    d_rows, dj_count = [], Counter()
    for x in rows:
        bd = x["bd"]
        if isinstance(bd, str):
            bd = {"patent_features": bd, "target_missing_features": "—",
                  "diff_judgment": "完全差异化（安全）", "clearance": "安全"}
        dj = (bd.get("diff_judgment", "") or "").replace("(安全)", "（安全）")
        dj_count[dj] += 1
        rem = {"完全差异化（安全）": "缺失关键特征→对应5%", "部分差异化": "部分缺失→对应35%"}.get(
            dj, f"存在重叠→回归相似度{x['sim']}%" if dj == "特征对应" else "")
        d_rows.append([x["pub"], bd.get("patent_features", ""), bd.get("target_missing_features", ""),
                       dj, bd.get("clearance", ""), rem])
    L.overview(ws, tbl_level, tbl_note,
               "；".join(f"{k} {v} 篇" for k, v in dj_count.items() if k) or "本页无判定")
    L.add_rows(ws, d_rows)

    # ---- E 说明书提及（仅陈列）----
    ws = wb[L.SHEET_E]
    e_rows = []
    for i, (pub, h) in enumerate(sorted(desc_mention.items()), 1):
        e_rows.append([i, pub, h.get("title", ""), norm_legal(h.get("legal_status_raw", "")),
                       h.get("claim_unrelated_note", ""), clip(h.get("desc_excerpt", ""), 200),
                       h.get("source_loc", ""), h.get("note", "")])
    L.overview(ws, "—", f"权项不相关但说明书提及相关结构 {len(e_rows)} 篇，仅陈列不做进一步分析（不判相似度）",
               "检出来源：说明书全文窗口共现（自动）+ 精读标注")
    L.add_rows(ws, e_rows or [["（无）", "", "", "", "", "", "", "本批未检出"]])

    # ---- G 批次技术概况（三区块）----
    ws = wb[L.SHEET_G]
    cat_rows = []
    for name in cat_order:
        v = cats[name]
        rest = v["n"] - len(v["pubs"])
        rep = "、".join(v["pubs"]) + (f" 等 {v['n']} 件" if rest > 0 else "")
        desc = {CAT_HIGH: "独权或说明书与标的核心特征高度对应，FTO 重点排查",
                CAT_MID: "标的方案仅出现在从权或说明书，独权主旨不同",
                CAT_SAME: "同属标的所在技术领域，但保护对象与标的不同",
                CAT_CROSS: "技术领域不同，仅通用手段具借鉴价值",
                CAT_NONE: "主题与标的无关，未检出对应技术特征"}.get(name, "—")
        cat_rows.append([name, v["n"], f"{v['n'] / total * 100:.1f}%", v["lvl"], rep,
                         clip(desc, 50), DISPOSITION.get(name, "—")])
    if desc_mention:
        cat_rows.append(["说明书提及（权项不相关，见 E 页）", len(desc_mention),
                         "—", "—",
                         "、".join(list(desc_mention)[:5]),
                         "权项不相关但说明书披露标的相关结构，仅陈列不分析",
                         "人工复核 E 页（不重复计入上方占比）"])

    top3 = [SHORT_CAT.get(k, scheme_name(k)) for k in cat_order[:3]]
    high_pubs = [x["pub"] for x in rows if x["level"] in ("高", "较高")][:5]
    blocks = [
        {"title": L.G_BLOCK_CATS, "headers": L.G_BLOCK_CATS_HDR, "rows": cat_rows},
        {"title": L.G_BLOCK_DONE, "headers": L.G_BLOCK_DONE_HDR,
         "rows": [["本表（本次输出）", total, tbl_level, tbl_note, "、".join(top3),
                   "、".join(high_pubs) or "—",
                   f"说明书记载 {len(desc_mention)} 篇另列 E 页", "见 A 页第 1-2 行原文"]]},
        {"title": L.G_BLOCK_SRC, "headers": L.G_BLOCK_SRC_HDR,
         "rows": [[src_label, dedup.get("raw_count", total + len(dedup.get("dup_pub_list", []))),
                   total, tbl_level, tbl_note, "、".join(top3),
                   lv.get("高", 0) + lv.get("较高", 0), "、".join(high_pubs) or "—",
                   f"排除重复 {len(dedup.get('dup_pub_list', []))} 件（见 F 页）"]]},
    ]
    L.g_page(ws, tbl_level, tbl_note, summary, blocks,
             composition=f"{'、'.join(top3)} 为主；标的直接相关 {len(bean)} 篇")

    # ---- 门控汇总（固定 13 项）----
    ws = wb[L.SHEET_GATE]
    non_cn = [x["pub"] for x in rows if x["lang"] == "外"]
    no_desc_scan = [x["pub"] for x in rows if not raw_by_pub.get(x["pub"], {}).get("desc_head")]
    low_conf = [x["pub"] for x in rows if "低" in str(x["conf"]) or x["legal"] == "未知"]
    c_pubs = [x["pub"] for x in rows if x["flag"]]
    inc_new = [x for x in rows if x["sim"] in (95, 70, 35)]
    gate_vals = {
        "G1 小语种遗漏检查": (f"非中文件 {len(non_cn)} 件；已含清单中文译本；待译 0 件",
                          "、".join(non_cn[:20]) or "无"),
        "G2 从权标记": (f"从权相关 {len(c_pubs)} 件（见 C 页）", "、".join(c_pubs[:20]) or "无"),
        "G3 空字段/低置信标红": (f"低置信·待补全 {len(low_conf)} 件",
                            (f"说明书缺失无法做 E 页扫描 {len(no_desc_scan)} 件；" if no_desc_scan else "") +
                            ("、".join(low_conf[:20]) or "无")),
        "G4 同族去重": (f"含同族信息 {sum(1 for x in rows if raw_by_pub.get(x['pub'], {}).get('family'))} 件（未重复计数）",
                     f"F 页排除重复 {len(dedup.get('dup_pub_list', []))} 件"),
        "R7 相关度评价（逐篇层）": ("、".join(f"{k} {lv.get(k, 0)} 件" for k in LEVELS),
                               "每篇简述 ≤50 字（A 页第 10 列）"),
        "R7 相关度评价（逐表层）": (f"整表相关度【{tbl_level}】", f"「{tbl_note}」（G 页第 1 行）"),
        "R7 逐表简述口径（技术方案视角）": ("技术方案视角（2–3 类手段/对象）",
                                    "优先取 table_summary.json；缺失时按 G 页分类名兜底"),
        "R8 说明书提及单列": (f"E 页 {len(desc_mention)} 件", "仅陈列，不做进一步分析"),
        "G1b 小语种·增量批次": ("—", "本轮非增量批次"),
        "增量分析": (f"本批全部为去重后新专利 {total} 篇", "相对上一批无重叠篇目进入本表"),
        "人工复核（增量新增篇目）": (f"高相关新增 {len(inc_new)} 件（95/70/35）",
                             "、".join(x["pub"] for x in inc_new[:20]) or "无"),
        "标的方案特征": ("—", "由步骤 0 的标的方案三元/特征清单定义"),
        "人工复核（指定专利）": ("—", "按用户点名的公开号补充核对"),
    }
    L.gate_page(ws, gate_vals, "—", "门控为过程校验，不做整表相关度评价",
                f"G1–G4 + R7/R8 + 增量与人工复核共 {len(L.GATE_KEYS)} 项")

    # ---- F 去重追溯 ----
    ws = wb[L.SHEET_F]
    all_recs = []
    p_all = os.path.join(HERE, "patents_all.json")
    if os.path.exists(p_all):
        all_recs = json.load(open(p_all, encoding="utf-8"))
    src_by = {r.get("pub_no"): "、".join(r.get("dup_from", [])) for r in all_recs}
    fam_by = {r.get("pub_no"): r.get("family", "") for r in all_recs}
    legal_by = {r.get("pub_no"): r.get("legal_status_raw", "") for r in all_recs}
    f_rows = []
    for i, pub in enumerate(dedup.get("dup_pub_list", []), 1):
        raw_rec = raw_by_pub.get(pub, {})
        f_rows.append([i, pub, src_by.get(pub, "") or "此前已在清单",
                       fam_by.get(pub, "") or raw_rec.get("family", ""),
                       raw_rec.get("legal_status_raw", "") or legal_by.get(pub, "")])
    L.overview(ws, "—", f"去重追溯：排除重复 {len(f_rows)} 件，不做相关度评价",
               "仅记录重复来源，不参与本轮比对")
    L.add_rows(ws, f_rows or [["（无）", "", "本轮无重复排除", "", ""]])

    out = a.out or os.path.join(HERE, "技术方案比对_结果.xlsx")
    L.save(wb, out)

    print(f"已生成: {out}")
    print(f"总篇数 {len(rows)} | 标的直接相关 {len(bean)} | 说明书提及(E页) {len(desc_mention)}")
    print(f"相似度分布: {dict(Counter(x['sim'] for x in rows))}")
    print("相关度等级分布: " + "、".join(f"{k}:{lv.get(k, 0)}" for k in LEVELS))
    print(f"整表相关度: 【{tbl_level}】 {tbl_note}")
    print(f"工作表: {[w.title for w in wb.worksheets]}")


if __name__ == "__main__":
    main()
