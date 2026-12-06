# -*- coding: utf-8 -*-
"""把采到的语料统计成「人写实验报告」的量化基线。

用法：
    python scripts/learn_corpus.py
    python scripts/learn_corpus.py --min-chars 800

输入：corpus/texts.jsonl.gz（collect_corpus.py 产出）
输出：
    corpus/style_profile.json   机器可读基线
    corpus/style_profile.md     人可读摘要（可直接贴进 references/）

统计维度都是「写报告时真能拿来对表」的：
    篇幅、章节覆盖与顺序、句长、段长、图表密度、套话密度、AI 味词密度
"""

import argparse
import gzip
import json
import os
import re
import statistics as st
import sys
from collections import Counter, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
CORPUS = os.path.join(SKILL, "corpus")


# ---------------------------------------------------------------- 章节识别

# 章节类别 -> 命中该类的正则（中文实验报告的实际写法，覆盖教学模板的常见变体）
SECTION_PATTERNS = {
    "目的": [r"实验目的", r"实验目标", r"^\s*目\s*的\s*$", r"实验要求"],
    "原理": [r"实验原理", r"基本原理", r"理论(基础|依据|分析)", r"^\s*原\s*理\s*$"],
    "仪器": [r"实验仪器", r"实验设备", r"仪器(与)?(设备|器材)", r"实验器材",
             r"实验装置"],
    "步骤": [r"实验步骤", r"操作步骤", r"实验内容", r"实验过程", r"实验方法",
             r"^\s*步\s*骤\s*$"],
    "数据": [r"实验数据", r"原始数据", r"数据(记录|测量)", r"测量数据",
             r"记录(数据|表)"],
    "处理": [r"数据处理", r"数据(分析|处理)", r"结果(分析|与讨论|与处理)",
             r"分析(与)?讨论", r"实验结果"],
    "误差": [r"误差(分析|来源|讨论)", r"不确定度"],
    "小结": [r"实验小结", r"小\s*结", r"总\s*结", r"结\s*论", r"心得体会",
             r"实验心得", r"收获与体会"],
    "思考": [r"思考题", r"问题(与)?讨论", r"讨论题"],
    "参考": [r"参考文献", r"参考资料"],
}

NUM_PREFIX = re.compile(
    r"^\s*(?:[一二三四五六七八九十]+\s*[、.．]|"
    r"第[一二三四五六七八九十\d]+[章节部分]\s*|"
    r"\d+(?:\.\d+)*\s*[、.．]?\s*|"
    r"[（(]\s*[一二三四五六七八九十\d]+\s*[）)]\s*)")

SENT_SPLIT = re.compile(r"[。！？!?；;]")
CAP_FIG = re.compile(r"^\s*图\s*\d+(?:[-－.．]\d+)?", re.M)
MD_IMG = re.compile(r"!\[[^\]]*\]\([^)]+\)|<img\b", re.I)
CAP_TAB = re.compile(r"^\s*表\s*\d+(?:[-－.．]\d+)?", re.M)
FORMULA_HINT = re.compile(r"\$\$|\\frac|＝|=.*[×÷/]|\^\s*\d|√")

# 语料里混进了大量「教人写报告的 skill / README」，它们含「实验目的」但并不是报告，
# 会把句长、章节覆盖率全带偏。命中 2 个以上就判定为元文档。
META_HINTS = ("SKILL.md", "Agent Skill", "skill 的", "触发词", "frontmatter",
              "description:", "本 skill", "本技能", "用法：", "命令行")

# 套话（教学报告里真实存在的高频句骨架，不是 AI 味）
TEMPLATE_PHRASES = [
    "通过本次实验", "通过这次实验", "本次实验", "本实验",
    "加深了?对", "掌握了", "了解了", "熟悉了",
    "验证了", "与理论(值|分析)?(基本)?(相符|一致|吻合)",
    "误差(在)?(允许|合理)(的)?范围内", "产生误差的(主要)?原因",
    "改进(措施|方法)", "实验(结果|数据)(表明|显示)",
    "理论(值|计算)", "实际(测量|值)",
]

# AI 味标记词（与 references 里 13 条规则对应，这里只做密度基线）
AI_MARKERS = [
    "首先", "其次", "最后", "综上所述", "总而言之", "总的来说",
    "值得注意的是", "需要指出的是", "不仅如此", "此外",
    "旨在", "至关重要", "起到了关键作用", "具有重要意义",
    "深入探讨", "全面分析", "有效地", "显著提升", "充分说明",
    "不仅", "而且", "从而", "进而",
]

AI_SENT_PATTERNS = [
    r"不仅.{0,30}而且", r"既.{0,20}又", r"首先.{0,80}其次",
    r"通过.{0,20}可以(看出|发现|得出)", r"这(一|个)?(点|现象).{0,15}(说明|表明)",
]


def norm(text):
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t\u3000]+", " ", text)
    return text.strip()


def section_of(line):
    """判断某一行是哪个章节标题；不是标题返回 None。"""
    s = line.strip().strip("#").strip("*").strip()
    if not s or len(s) > 30:
        return None
    if s.endswith("。") or s.endswith("，") or s.endswith("：") and len(s) > 20:
        return None
    body = NUM_PREFIX.sub("", s).strip()
    if not body or len(body) > 24:
        return None
    for cat, pats in SECTION_PATTERNS.items():
        for p in pats:
            if re.search(p, body):
                # 标题行一般很短；正文里出现「实验目的」也多半是标题
                if len(body) <= 14 or re.match(p, body):
                    return cat
    return None


def is_meta_doc(text):
    low = text.lower()
    return sum(1 for k in META_HINTS if k.lower() in low) >= 2


def analyze_one(text):
    lines = [l for l in text.split("\n")]
    secs, order = [], []
    for l in lines:
        c = section_of(l)
        if c:
            if c not in secs:
                secs.append(c)
                order.append(c)

    body = "\n".join(l for l in lines if not section_of(l))
    sents = [s.strip() for s in SENT_SPLIT.split(body)]
    sents = [s for s in sents if 8 <= len(s) <= 200]

    paras = [p.strip() for p in re.split(r"\n\s*\n|\n", body) if len(p.strip()) >= 20]

    return {
        "chars": len(text),
        "sections": secs,
        "order": order,
        "n_fig": len(CAP_FIG.findall(text)) + len(MD_IMG.findall(text)),
        "n_tab": len(CAP_TAB.findall(text)),
        "n_table_rows": len(re.findall(r"^\s*\|.*\|\s*$", text, re.M)),
        "has_formula": bool(FORMULA_HINT.search(text)),
        "sent_lens": [len(s) for s in sents],
        "para_lens": [len(p) for p in paras],
        "n_sent": len(sents),
        "n_para": len(paras),
    }


def pct(vals, q):
    if not vals:
        return 0
    vals = sorted(vals)
    k = (len(vals) - 1) * q
    lo, hi = int(k), min(int(k) + 1, len(vals) - 1)
    return round(vals[lo] + (vals[hi] - vals[lo]) * (k - lo), 1)


def main(argv=None):
    ap = argparse.ArgumentParser(description="统计实验报告语料基线")
    ap.add_argument("--min-chars", type=int, default=800)
    ap.add_argument("--max-docs", type=int, default=0, help="只统计前 N 份（调试用）")
    ap.add_argument("--keep-meta", action="store_true",
                    help="保留 skill/README 元文档（默认剔除，它们不是真报告）")
    args = ap.parse_args(argv)

    path = os.path.join(CORPUS, "texts.jsonl.gz")
    if not os.path.exists(path):
        print("没有语料：先跑 collect_corpus.py", file=sys.stderr)
        return 1

    docs = []
    skipped_meta = skipped_short = 0
    with gzip.open(path, "rt", encoding="utf-8") as f:
        for line in f:
            try:
                row = json.loads(line)
            except Exception:
                continue
            t = norm(row.get("text") or "")
            if len(t) < args.min_chars:
                skipped_short += 1
                continue
            if not args.keep_meta and is_meta_doc(t):
                skipped_meta += 1
                continue
            docs.append({"repo": row.get("repo"), "path": row.get("path"),
                         "url": row.get("url"), "text": t})
            if args.max_docs and len(docs) >= args.max_docs:
                break
    if skipped_meta:
        print("      剔掉 %d 份 skill/README 元文档，%d 份过短"
              % (skipped_meta, skipped_short), file=sys.stderr)

    if not docs:
        print("语料为空或都短于 %d 字" % args.min_chars, file=sys.stderr)
        return 1

    n = len(docs)
    chars, sent_lens, para_lens = [], [], []
    sec_docs = Counter()
    sec_first = Counter()          # 章节作为第 1 个出现的次数 → 推典型顺序
    order_pairs = Counter()
    fig_docs = tab_docs = formula_docs = 0
    fig_total = tab_total = 0
    phrase_docs = Counter()
    ai_word_total = 0
    ai_sent_hits = 0
    total_chars = 0

    for d in docs:
        a = analyze_one(d["text"])
        d["stats"] = a
        chars.append(a["chars"])
        sent_lens.extend(a["sent_lens"])
        para_lens.extend(a["para_lens"])
        total_chars += a["chars"]
        for c in a["sections"]:
            sec_docs[c] += 1
        if a["order"]:
            sec_first[a["order"][0]] += 1
            for i in range(len(a["order"]) - 1):
                order_pairs[(a["order"][i], a["order"][i + 1])] += 1
        if a["n_fig"]:
            fig_docs += 1
            fig_total += a["n_fig"]
        if a["n_tab"] or a["n_table_rows"]:
            tab_docs += 1
            tab_total += max(a["n_tab"], 1)
        if a["has_formula"]:
            formula_docs += 1
        for ph in TEMPLATE_PHRASES:
            if re.search(ph, d["text"]):
                phrase_docs[ph] += 1
        ai_word_total += sum(d["text"].count(w) for w in AI_MARKERS)
        ai_sent_hits += sum(len(re.findall(p, d["text"])) for p in AI_SENT_PATTERNS)

    order_top = [{"from": k[0], "to": k[1], "docs": v}
                 for k, v in order_pairs.most_common(12)]

    prof = {
        "corpus": {
            "docs": n,
            "source_repos": len({d["repo"] for d in docs}),
            "chars_total": total_chars,
            "generated_at": __import__("time").strftime("%Y-%m-%d %H:%M:%S"),
        },
        "length": {
            "chars_p10": pct(chars, .10), "chars_p25": pct(chars, .25),
            "chars_median": pct(chars, .50), "chars_p75": pct(chars, .75),
            "chars_p90": pct(chars, .90),
            "chars_mean": round(st.mean(chars), 1),
        },
        "sentence": {
            "count": len(sent_lens),
            "median": pct(sent_lens, .50), "p75": pct(sent_lens, .75),
            "p90": pct(sent_lens, .90),
            "share_over_60": round(
                sum(1 for x in sent_lens if x > 60) / max(len(sent_lens), 1) * 100, 1),
        },
        "paragraph": {
            "count": len(para_lens),
            "median": pct(para_lens, .50), "p75": pct(para_lens, .75),
            "median_per_doc": round(st.median(
                [a["n_para"] for a in (d["stats"] for d in docs)]), 1),
        },
        "sections": [
            {"name": k, "coverage_pct": round(v / n * 100, 1), "docs": v}
            for k, v in sec_docs.most_common()
        ],
        "section_first": [
            {"name": k, "docs": v} for k, v in sec_first.most_common(6)
        ],
        "order_pairs": order_top,
        "figures": {
            "docs_with_fig_pct": round(fig_docs / n * 100, 1),
            "avg_fig_per_doc": round(fig_total / max(fig_docs, 1), 1),
        },
        "tables": {
            "docs_with_tab_pct": round(tab_docs / n * 100, 1),
            "avg_tab_per_doc": round(tab_total / max(tab_docs, 1), 1),
        },
        "formula_docs_pct": round(formula_docs / n * 100, 1),
        "template_phrases": [
            {"phrase": k, "docs_pct": round(v / n * 100, 1)}
            for k, v in phrase_docs.most_common()
        ],
        "ai_tone": {
            "marker_per_1k_chars": round(ai_word_total / max(total_chars / 1000, 1), 2),
            "pattern_hits_per_doc": round(ai_sent_hits / n, 2),
        },
    }

    os.makedirs(CORPUS, exist_ok=True)
    with open(os.path.join(CORPUS, "style_profile.json"), "w", encoding="utf-8") as f:
        json.dump(prof, f, ensure_ascii=False, indent=1)

    md = build_markdown(prof)
    with open(os.path.join(CORPUS, "style_profile.md"), "w", encoding="utf-8") as f:
        f.write(md)

    print(md)
    print(json.dumps({"docs": n, "repos": prof["corpus"]["source_repos"]},
                     ensure_ascii=False))
    return 0


def build_markdown(prof):
    L = prof["length"]
    S = prof["sentence"]
    P = prof["paragraph"]
    lines = []
    lines.append("# 实验报告语料基线（自动统计）\n")
    lines.append("样本：%d 份文本，来自 %d 个公开仓库，合计 %s 万字。生成于 %s。\n"
                 % (prof["corpus"]["docs"], prof["corpus"]["source_repos"],
                    round(prof["corpus"]["chars_total"] / 10000, 1),
                    prof["corpus"]["generated_at"]))
    lines.append("## 篇幅\n")
    lines.append("| 指标 | 字数 |\n|---|---|")
    for k, label in (("chars_p10", "10 分位"), ("chars_p25", "25 分位"),
                     ("chars_median", "中位数"), ("chars_p75", "75 分位"),
                     ("chars_p90", "90 分位"), ("chars_mean", "均值")):
        lines.append("| %s | %s |" % (label, L[k]))
    lines.append("")
    lines.append("> 单实验报告正文落在 %s–%s 字之间最像真作业，中位数 %s。"
                 "超过 90 分位（%s）基本是多实验合并或含大量原始数据。\n"
                 % (L["chars_p25"], L["chars_p75"], L["chars_median"], L["chars_p90"]))
    lines.append("## 句长与段长\n")
    lines.append("- 句长中位数 **%s** 字，75 分位 %s，90 分位 %s；超过 60 字的长句占 **%s%%**。"
                 % (S["median"], S["p75"], S["p90"], S["share_over_60"]))
    lines.append("- 段长中位数 **%s** 字；单份报告平均 %s 段。"
                 % (P["median"], P["median_per_doc"]))
    lines.append("- 写作含义：一段 3–6 句、每句 20–45 字最接近真人密度；"
                 "连续出现 60 字以上的复句是最明显的机器痕迹之一。\n")
    lines.append("## 章节覆盖\n")
    lines.append("| 章节 | 出现率 |\n|---|---|")
    for s in prof["sections"]:
        lines.append("| %s | %s%% |" % (s["name"], s["coverage_pct"]))
    lines.append("")
    if prof["section_first"]:
        top_first = "、".join("%s(%d)" % (x["name"], x["docs"])
                              for x in prof["section_first"][:3])
        lines.append("> 开篇章节统计：%s —— 说明绝大多数报告以「目的」起头。\n" % top_first)
    lines.append("## 常见章节顺序\n")
    for p in prof["order_pairs"][:8]:
        lines.append("- %s → %s（%d 份）" % (p["from"], p["to"], p["docs"]))
    lines.append("")
    lines.append("## 图表与公式\n")
    lines.append("- 含图报告 **%s%%**，有图的报告平均 %s 张图。"
                 % (prof["figures"]["docs_with_fig_pct"],
                    prof["figures"]["avg_fig_per_doc"]))
    lines.append("- 含表报告 **%s%%**，有表的报告平均 %s 张表。"
                 % (prof["tables"]["docs_with_tab_pct"],
                    prof["tables"]["avg_tab_per_doc"]))
    lines.append("- 含公式（行内/独立/根号等）的报告 **%s%%**。"
                 % prof["formula_docs_pct"])
    lines.append("- 写作含义：不配图表的报告在同类样本里是少数派；"
                 "工科报告每实验 1–3 图 + 1–2 表是常态。\n")
    lines.append("## 套话（真人也在用，别当 AI 味删）\n")
    lines.append("| 句式 | 出现率 |\n|---|---|")
    for t in prof["template_phrases"][:10]:
        lines.append("| %s | %s%% |" % (t["phrase"], t["docs_pct"]))
    lines.append("")
    lines.append("## AI 味密度基线\n")
    ai = prof["ai_tone"]
    lines.append("- 标记词密度 **%s 次/千字**；- 句式模板命中 **%s 次/份**。"
                 % (ai["marker_per_1k_chars"], ai["pattern_hits_per_doc"]))
    lines.append("- 用法：成稿后按同一口径统计，明显高于该基线就回头删虚词，"
                 "低于则说明写得过于干瘪，也不是人写的密度。\n")
    return "\n".join(lines)


if __name__ == "__main__":
    raise SystemExit(main())
