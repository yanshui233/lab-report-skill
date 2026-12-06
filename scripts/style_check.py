# -*- coding: utf-8 -*-
"""写作体检：拿草稿和语料基线对表，看「像不像真人写的」和「够不够科研报告」。

用法：
    python scripts/style_check.py 正文.md
    python scripts/style_check.py 正文.md --json

判据全部来自 corpus/style_profile.json（由 learn_corpus.py 统计）。
没有基线文件时退回到写死的保守阈值，保证脚本永远可跑。

退出码：0 全过；1 有 FAIL；2 只有 WARN。
"""

import argparse
import gzip
import json
import os
import re
import statistics as st
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
CORPUS = os.path.join(SKILL, "corpus")

SENT_SPLIT = re.compile(r"[。！？!?；;]")

# 与 learn_corpus.py 保持一致的口径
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

SECTION_PATTERNS = {
    "目的": [r"实验目的", r"实验目标", r"^\s*目\s*的\s*$", r"实验要求"],
    "原理": [r"实验原理", r"基本原理", r"理论(基础|依据|分析)", r"^\s*原\s*理\s*$"],
    "仪器": [r"实验仪器", r"实验设备", r"仪器(与)?(设备|器材)", r"实验器材",
             r"实验装置"],
    "步骤": [r"实验步骤", r"操作步骤", r"实验内容", r"实验过程", r"实验方法"],
    "数据": [r"实验数据", r"原始数据", r"数据(记录|测量)", r"测量数据", r"记录(数据|表)"],
    "处理": [r"数据处理", r"数据(分析|处理)", r"结果(分析|与讨论|与处理)",
             r"分析(与)?讨论", r"实验结果"],
    "误差": [r"误差(分析|来源|讨论)", r"不确定度"],
    "小结": [r"实验小结", r"小\s*结", r"总\s*结", r"结\s*论", r"心得体会", r"实验心得"],
    "思考": [r"思考题", r"问题(与)?讨论", r"讨论题"],
    "参考": [r"参考文献", r"参考资料"],
}
NUM_PREFIX = re.compile(
    r"^\s*(?:[一二三四五六七八九十]+\s*[、.．]|"
    r"第[一二三四五六七八九十\d]+[章节部分]\s*|"
    r"\d+(?:\.\d+)*\s*[、.．]?\s*|"
    r"[（(]\s*[一二三四五六七八九十\d]+\s*[）)]\s*)")

# 没有基线时的兜底阈值（保守，不误杀）
FALLBACK = {
    "sent_median": (18, 45),
    "long_share": (0, 18),          # >60 字句子占比上限 %
    "para_median": (30, 220),
    "ai_per_1k": (0.0, 8.0),
}


def load_profile():
    p = os.path.join(CORPUS, "style_profile.json")
    if os.path.exists(p):
        try:
            with open(p, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return None


def is_heading(line):
    s = line.strip().strip("#").strip("*").strip()
    if not s or len(s) > 30:
        return False
    if s.endswith("。") or s.endswith("，"):
        return False
    body = NUM_PREFIX.sub("", s).strip()
    if not body or len(body) > 24:
        return False
    for cat, pats in SECTION_PATTERNS.items():
        for p in pats:
            if re.search(p, body) and (len(body) <= 14 or re.match(p, body)):
                return cat
    return False


_FIG_NUM = re.compile(
    r"(?:^\s*|\]\s*)(?:图注\s*[|｜:：]\s*)?图\s*([0-9]+(?:[-－.][0-9]+)?)", re.M)
_TAB_NUM = re.compile(
    r"(?:^\s*|\]\s*)(?:表注\s*[|｜:：]\s*)?表\s*([0-9]+(?:[-－.][0-9]+)?)", re.M)


def _count_fig(raw):
    """图数 = [IMAGE_x] 标签 ∪ 图题「图X-X」，按编号去重。

    老口径只认行首「图1-1」，因此「图注 | 图1-1 …」、`[IMAGE_1-1]`、
    以及 `[CHART_SCATTER] 图1-1 …` 全被漏掉，18 张图被算成 4 张，
    体检结论直接反了。
    """
    nums = set(m.group(1) for m in re.finditer(
        r"\[IMAGE_([0-9]+(?:[-－.][0-9]+)?)\]", raw, re.I))
    nums |= set(m.group(1) for m in _FIG_NUM.finditer(raw))
    return len(nums)


def _count_tab(raw):
    """表数 = [TABLE_x] 标签数；没有标签时退回表题行「表X-X」。"""
    nums = set(m.group(1) for m in re.finditer(
        r"\[TABLE_([0-9]+(?:[-－.][0-9]+)?)\]", raw, re.I))
    if nums:
        return len(nums)
    return len(set(m.group(1) for m in _TAB_NUM.finditer(raw)))


def strip_markup(text):
    """去掉本技能的 DSL 标签和表格分隔行，只留下人读正文。"""
    out = []
    for line in text.split("\n"):
        s = line.strip()
        if re.match(r"^\[(TABLE|CHART|FIGURE|FORMULA|IMAGE|TOC|PAGEBREAK|"
                    r"SECTIONBREAK)", s, re.I):
            continue
        if re.match(r"^[\|\-\s:]+$", s) and "|" in s:
            continue
        if s.startswith("|"):
            s = s.strip("|").replace("|", " ")
        out.append(s)
    return "\n".join(out)


def metrics(text):
    text = text.replace("\r\n", "\n")
    raw = text
    body_lines = []
    secs = []
    for line in text.split("\n"):
        c = is_heading(line)
        if c:
            if c not in secs:
                secs.append(c)
        else:
            body_lines.append(line)
    body = strip_markup("\n".join(body_lines))

    sents = [s.strip() for s in SENT_SPLIT.split(body)]
    sents = [s for s in sents if 8 <= len(s) <= 200]
    paras = [p.strip() for p in re.split(r"\n\s*\n|\n", body) if len(p.strip()) >= 20]

    n_fig = _count_fig(raw)
    n_tab = _count_tab(raw)

    ai_words = sum(body.count(w) for w in AI_MARKERS)
    ai_pat = sum(len(re.findall(p, body)) for p in AI_SENT_PATTERNS)

    return {
        "chars": len(re.sub(r"\s", "", body)),
        "sections": secs,
        "n_sent": len(sents),
        "sent_median": round(st.median([len(s) for s in sents]), 1) if sents else 0,
        "sent_p90": (sorted(len(s) for s in sents)[int(len(sents) * .9)]
                     if len(sents) > 3 else 0),
        "long_share": round(
            sum(1 for s in sents if len(s) > 60) / max(len(sents), 1) * 100, 1),
        "n_para": len(paras),
        "para_median": round(st.median([len(p) for p in paras]), 1) if paras else 0,
        "n_fig": n_fig,
        "n_tab": n_tab,
        "ai_per_1k": round(ai_words / max(len(re.sub(r"\s", "", body)) / 1000, 1), 2),
        "ai_pat": ai_pat,
    }


def check(m, prof):
    rows = []

    def add(name, val, target, ok, hint):
        rows.append({"item": name, "value": val, "target": target,
                     "level": "PASS" if ok else "WARN", "hint": hint})

    if prof:
        L, S, P = prof["length"], prof["sentence"], prof["paragraph"]
        lo, hi = L["chars_p25"], L["chars_p90"]
        add("正文字数", m["chars"], "%d–%d（语料 25–90 分位）" % (lo, hi),
            lo * 0.7 <= m["chars"] <= hi * 1.5,
            "太短撑不起分析，太长要被怀疑注水")
        add("句长中位数", m["sent_median"], "%s 附近（语料中位数）" % S["median"],
            max(12, S["median"] * 0.7) <= m["sent_median"] <= S["median"] * 1.35,
            "句子普遍偏长 → 拆句；普遍偏短 → 像提纲")
        add("超长句占比", "%s%%" % m["long_share"],
            "≤ %s%%（语料 %s%%）" % (max(6, S["share_over_60"] * 2), S["share_over_60"]),
            m["long_share"] <= max(6, S["share_over_60"] * 2),
            ">60 字复句是机器痕迹的高发区")
        add("段长中位数", m["para_median"], "%s 附近（语料中位数）" % P["median"],
            P["median"] * 0.4 <= m["para_median"] <= P["median"] * 2.0,
            "段落过长 → 拆；过碎 → 合并")
        ai_hi = max(3.0, prof["ai_tone"]["marker_per_1k_chars"] * 1.6)
        add("AI 味词密度", "%s/千字" % m["ai_per_1k"],
            "≤ %s/千字（语料 %s）" % (round(ai_hi, 1),
                                     prof["ai_tone"]["marker_per_1k_chars"]),
            m["ai_per_1k"] <= ai_hi,
            "首先/其次/综上所述/此外 这类词堆多了一眼假")
        add("AI 句式命中", "%s 次" % m["ai_pat"],
            "≤ %s 次/份" % round(max(1, prof["ai_tone"]["pattern_hits_per_doc"] * 2), 1),
            m["ai_pat"] <= max(1, prof["ai_tone"]["pattern_hits_per_doc"] * 2),
            "「不仅…而且」「既…又」是模板句")
    else:
        add("句长中位数", m["sent_median"], "%d–%d（兜底）" % FALLBACK["sent_median"],
            FALLBACK["sent_median"][0] <= m["sent_median"] <= FALLBACK["sent_median"][1],
            "缺语料基线，用保守阈值")
        add("超长句占比", "%s%%" % m["long_share"], "≤ %d%%" % FALLBACK["long_share"][1],
            m["long_share"] <= FALLBACK["long_share"][1], "拆长句")
        add("段长中位数", m["para_median"],
            "%d–%d（兜底）" % FALLBACK["para_median"],
            FALLBACK["para_median"][0] <= m["para_median"] <= FALLBACK["para_median"][1],
            "段落要能一眼读完")
        add("AI 味词密度", "%s/千字" % m["ai_per_1k"],
            "≤ %s/千字（兜底）" % FALLBACK["ai_per_1k"][1],
            m["ai_per_1k"] <= FALLBACK["ai_per_1k"][1], "删虚词")

    # 结构项：不管有没有语料都必须有。
    # 「原理」在语料里只有约四分之一出现（大量编程/课程设计类报告没有独立原理节），
    # 所以它是 WARN 而不是 FAIL；目的、步骤、结果分析才是硬要求。
    hard = ["目的", "步骤"]
    miss = [s for s in hard if s not in m["sections"]]
    rows.append({"item": "必备章节", "value": "、".join(m["sections"]) or "无",
                 "target": "至少含 " + "/".join(hard),
                 "level": "PASS" if not miss else "FAIL",
                 "hint": "缺：" + "、".join(miss) if miss else "齐"})

    if "原理" not in m["sections"]:
        rows.append({"item": "原理节", "value": "无", "target": "建议有实验原理/理论依据",
                     "level": "WARN", "hint": "没有原理节，分析会缺理论支撑"})

    has_result = any(s in m["sections"] for s in ("处理", "数据", "误差"))
    rows.append({"item": "结果与分析", "value": "有" if has_result else "无",
                 "target": "必须有数据处理/结果分析",
                 "level": "PASS" if has_result else "FAIL",
                 "hint": "只有步骤没有分析，分数上不去"})

    rows.append({"item": "图表", "value": "%d 图 / %d 表" % (m["n_fig"], m["n_tab"]),
                 "target": "≥1 图 或 ≥1 表",
                 "level": "PASS" if (m["n_fig"] or m["n_tab"]) else "WARN",
                 "hint": "工科报告无图表几乎不可能得高分"})
    return rows


def main(argv=None):
    ap = argparse.ArgumentParser(description="写作体检：草稿 vs 语料基线")
    ap.add_argument("path", help="正文 md 文件")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args(argv)

    if not os.path.exists(args.path):
        print("找不到文件：%s" % args.path, file=sys.stderr)
        return 1
    with open(args.path, encoding="utf-8") as f:
        text = f.read()

    prof = load_profile()
    m = metrics(text)
    rows = check(m, prof)

    if args.json:
        print(json.dumps({"metrics": m, "rows": rows,
                          "profile_used": bool(prof)}, ensure_ascii=False, indent=1))
    else:
        print("写作体检（基线：%s）\n" % ("语料 %d 份" % prof["corpus"]["docs"]
                                          if prof else "无，用兜底阈值"))
        print("| 项目 | 草稿 | 目标 | 判定 |")
        print("|---|---|---|---|")
        for r in rows:
            print("| %s | %s | %s | %s |" % (r["item"], r["value"], r["target"],
                                             r["level"]))
        warns = [r for r in rows if r["level"] == "WARN"]
        fails = [r for r in rows if r["level"] == "FAIL"]
        if fails:
            print("\n必须先改：")
            for r in fails:
                print("- %s：%s" % (r["item"], r["hint"]))
        if warns:
            print("\n建议改：")
            for r in warns:
                print("- %s：%s（当前 %s，目标 %s）"
                      % (r["item"], r["hint"], r["value"], r["target"]))

    if any(r["level"] == "FAIL" for r in rows):
        return 1
    if any(r["level"] == "WARN" for r in rows):
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
