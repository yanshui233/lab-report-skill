# -*- coding: utf-8 -*-
"""把实验指导书拆成可写的骨架：实验清单 + 每节要回答什么 + 要插什么图表。

用法：
    python scripts/outline.py 指导书.docx --out 作业包
    python scripts/outline.py 指导书.pdf  --out 作业包 --title 传感器实验报告
    python scripts/outline.py 指导书.txt  --out 作业包 --json

产出（都在 --out 目录里）：
    outline.json   机器可读：实验、小节、原文、要回答的问题、要插的图表
    骨架.md        喂给 agent 的写作骨架，只留标题和「这一节要写什么」
    素材.md        指导书里对应小节的原文摘录，写的时候照抄意思、不要照抄句子

为什么要这一步：指导书里混着「实验要求」「操作步骤」「要你回答的问题」三种东西，
人工分不清就会写偏。脚本把它们分开，agent 才知道哪句是题目、哪句是答案区。
"""

import argparse
import json
import os
import re
import sys

# 实验标题：实验一 / 实验 1 / 实验十　xxx
EXP_RE = re.compile(r"^\s*实验\s*([一二三四五六七八九十\d]+)\s*[　 、.．:：]*\s*(\S.*)$")
# 一级小节：一、实验目的
SEC_RE = re.compile(r"^\s*([一二三四五六七八九十]+)\s*[、.．]\s*(\S.{0,30})$")
# 二级小节：1.1 / （一） / 4.2 比例环节
SUB_RE = re.compile(r"^\s*(?:(\d+(?:\.\d+)+)\s*[、.．]?\s*|（([一二三四五六七八九十]+)）\s*)(\S.{0,30})$")

# 小节归类（决定骨架里给什么写作提示）。
# 顺序有讲究：「实验内容（要求：手写）」要先命中「内容」，否则会被「要求」抢成「目的」。
SEC_KIND = [
    ("内容", r"内容|任务书"),
    ("步骤", r"步骤|过程|方法|操作"),
    ("仪器", r"仪器|设备|器材|装置|环境"),
    ("原理", r"原理|理论|基础|依据"),
    ("数据", r"数据|记录|测量值"),
    ("处理", r"处理|结果|分析|讨论"),
    ("小结", r"小结|总结|结论|心得|体会"),
    ("思考", r"思考|讨论题|作业"),
    ("参考", r"参考"),
    ("目的", r"目的|目标|预习|要求|任务"),
]

# 写作提示：这一类小节该怎么写（给 agent 的指令）
KIND_HINT = {
    "目的": "照指导书条目逐条写，意思不变、句子重写；不扩充指导书没说的目的。",
    "仪器": "列成清单，写清型号/量程/精度（指导书给了就照写，没给就写通用名）。",
    "原理": "先给公式再解释符号与成立条件，公式用 [FORMULA] 或 $$…$$；"
             "推导要能对上指导书里的式号。",
    "内容": "写清要做什么、被测对象、测量点布置；这一步不放结果。",
    "步骤": "按实际操作顺序写，每步带参数（电阻、电容、频率、电压）；"
             "有仿真就写清模型搭建与参数设置。",
    "数据": "原始数据必须逐格来自实测记录，用 [TABLE] 排；不要在这里下结论。",
    "处理": "先算再写：拟合、灵敏度、误差、超调量…每个结论后面跟数字；"
             "图用 [CHART_*]，图题写在图下方。",
    "小结": "逐条回答指导书提出的问题，每条一句结论 + 一个数字；"
             "不写「收获很大」这类空话。",
    "思考": "一问一答，答案要有依据（公式或数据），不要泛泛而谈。",
    "参考": "列实际参考过的资料。",
    "其他": "按指导书原意写，不扩写。",
}

# 没有指导书时（论文、课程设计常见）用内置骨架顶住
BUILTIN_SKELETON = {
    "paper": [
        ("一、引言", "研究背景 + 问题是什么 + 本文要解决什么；最后一句点明结论方向。"),
        ("二、相关工作", "按方法流派分组，每组交代代表做法与不足；不写流水账。"),
        ("三、方法", "先给总体框架图，再逐个模块写公式与符号含义。"),
        ("四、实验与分析", "数据来源、评价指标、对照设置；结果用表和图，每段带数字。"),
        ("五、讨论", "解释为什么有效、在什么条件下失效，不回避局限。"),
        ("六、结论", "回答引言提出的问题，一句一个结论。"),
        ("参考文献", "只列实际引用过的；格式统一。"),
    ],
    "course-design": [
        ("一、需求分析", "功能需求 + 非功能需求，列成条目；给出验收标准。"),
        ("二、总体设计", "系统框图 + 模块划分 + 数据流；说明为什么这样分。"),
        ("三、详细设计", "关键模块的流程、数据结构、算法与接口。"),
        ("四、实现", "开发环境、关键代码片段、遇到的问题与解决。"),
        ("五、测试", "测试用例表 + 实际结果 + 覆盖率；失败用例要写。"),
        ("六、总结", "做到了什么、没做到什么、下一步。"),
    ],
    "experiment": [
        ("一、实验目的", "照指导书条目逐条写，意思不变、句子重写。"),
        ("二、实验仪器", "列成清单，写清型号/量程/精度。"),
        ("三、实验原理", "先给公式再解释符号与成立条件。"),
        ("四、实验内容与步骤", "按操作顺序写，每步带参数。"),
        ("五、实验结果与分析", "先算再写：拟合、误差、指标；每个结论跟数字。"),
        ("六、实验小结", "逐条回答指导书的问题。"),
    ],
}


MODE_TITLE = {
    "paper": "课程论文",
    "course-design": "课程设计报告",
    "experiment": "实验报告",
}


def builtin_parsed(mode, title=""):
    """没有指导书时，用内置骨架造一份 parsed 结构（论文/课程设计常用）。"""
    mode = mode if mode in BUILTIN_SKELETON else "experiment"
    secs = BUILTIN_SKELETON[mode]
    head = (title or "").strip() or MODE_TITLE[mode]
    exp = {"no": "", "title": head, "name": head, "sections": [], "items": [],
           "asks": [], "fills": [], "hands": [], "figures": [], "tables": []}
    for sec_title, hint in secs:
        # kind 记成「内置」，提示直接走 hint 字段，不再套 KIND_HINT 的通用话术
        exp["sections"].append({
            "no": sec_title.split("、")[0], "title": sec_title, "kind": "内置",
            "hint": hint, "items": [], "asks": [], "fills": [], "hands": [],
        })
    return {"preamble": [], "experiments": [exp], "builtin": mode}


# 作答指令：括号里的「书写/插入/画出/标注」，以及「分析/说明/推导/比较」。
# 注意「计算机」里含「计算」，匹配前要把这个词抠掉，否则「计算机一台」会被当成题目。
ASK_PAREN = re.compile(r"[（(][^）)]*(?:书写|写出|插入|画出|绘制|标注|填写|手写)[^）)]*[）)]")
ASK_VERB = re.compile(r"(分析|说明|推导|比较|讨论|解释|回答|计算|求出|判断|验证|画出|绘制|标注)")
# 明确要手写的部分
HAND_RE = re.compile(r"手写|书写")

FIG_RE = re.compile(r"图\s*(\d+)\s*[-－.．]\s*(\d+)")
TAB_RE = re.compile(r"表\s*(\d+)\s*[-－.．]\s*(\d+)")


# ---------------------------------------------------------------- 读入

def read_text(path):
    """读文档正文。.doc/.docx/.pdf 统一走 office.py（含 .doc 转换）。"""
    low = path.lower()
    if low.endswith((".doc", ".docx", ".docm", ".pdf")):
        import office
        return office.to_text(path)
    with open(path, encoding="utf-8", errors="ignore") as f:
        return f.read()


def norm_lines(text):
    out = []
    for raw in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        s = raw.strip()
        s = s.replace("\u3000", " ")
        s = re.sub(r"\s+", " ", s)
        if s:
            out.append(s)
    return out


def sec_kind(title):
    for kind, pat in SEC_KIND:
        if re.search(pat, title):
            return kind
    return "其他"


# ---------------------------------------------------------------- 解析

def parse(text):
    lines = norm_lines(text)
    experiments = []
    cur_exp = None
    cur_sec = None
    preamble = []

    for line in lines:
        m = EXP_RE.match(line)
        # 「实验一 典型环节…」当标题；「实验一（续）」或过长的不算
        if m and len(line) <= 40 and not line.startswith("实验要求"):
            cur_exp = {
                "no": m.group(1), "title": line.strip(),
                "name": m.group(2).strip(), "sections": [], "items": [],
                "asks": [], "fills": [], "hands": [],
            }
            experiments.append(cur_exp)
            cur_sec = None
            continue
        if cur_exp is None:
            preamble.append(line)
            continue

        ms = SEC_RE.match(line)
        if ms and len(line) <= 40:
            cur_sec = {"no": ms.group(1), "title": line.strip(),
                       "kind": sec_kind(ms.group(2)), "items": [],
                       "asks": [], "fills": [], "hands": []}
            cur_exp["sections"].append(cur_sec)
            continue

        # 正文行归到当前小节；没有小节就先挂在实验下
        target = cur_sec if cur_sec else cur_exp
        target["items"].append(line)

        if ASK_PAREN.search(line):
            target["fills"].append(line)
        if HAND_RE.search(line) and ASK_PAREN.search(line):
            target["hands"].append(line)

        # 问句 / 作答动词 → 当成「要回答的问题」。
        # 步骤节里的「1. 取 n=10…」是操作，不是题目，不能算回答项。
        kind = target.get("kind", "其他")
        numbered = re.match(r"^\d+\s*[、.．]", line) is not None
        probe = line.replace("计算机", "").replace("微机", "")
        is_ask = ("？" in line or "?" in line or ASK_VERB.search(probe)
                  or (numbered and kind in ("小结", "思考")))
        # 超过 80 字还没问号的，多是背景说明，不是要回答的东西
        if is_ask and (len(line) <= 80 or "？" in line or "?" in line):
            target["asks"].append(line)

    # 同一份指导书常把「正文」和「报告要求」分两段，实验标题会重复出现。
    # 按实验号合并，后面那段的小节并进同一个实验，避免骨架里出现 24 个实验。
    merged, order = {}, []
    for e in experiments:
        key = "实验%s" % e["no"]
        if key in merged:
            m = merged[key]
            have = {s["title"] for s in m["sections"]}
            for s in e["sections"]:
                if s["title"] not in have:
                    m["sections"].append(s)
            for f in ("items", "asks", "fills", "hands"):
                m[f].extend(e[f])
        else:
            merged[key] = e
            order.append(key)
    experiments = [merged[k] for k in order]

    # 合并后小节编号会重复（正文一段是「一、二、三」，报告要求一段又从「一」开始），
    # 统一按出现顺序重编，避免报告里出现两个「一、」。
    CN = "一二三四五六七八九十"
    for e in experiments:
        for i, s in enumerate(e["sections"]):
            body = re.sub(r"^\s*[一二三四五六七八九十]+\s*[、.．]\s*", "", s["title"])
            s["no"] = CN[i] if i < len(CN) else str(i + 1)
            s["title"] = "%s、%s" % (s["no"], body.strip())

    # 图/表编号收集
    for exp in experiments:
        exp["figures"] = sorted({"%s-%s" % (a, b)
                                 for sec in exp["sections"]
                                 for ln in sec["items"]
                                 for a, b in FIG_RE.findall(ln)})
        exp["tables"] = sorted({"%s-%s" % (a, b)
                                for sec in exp["sections"]
                                for ln in sec["items"]
                                for a, b in TAB_RE.findall(ln)})
    return {"preamble": preamble, "experiments": experiments}


# ---------------------------------------------------------------- 输出

def build_skeleton(parsed, report_title):
    L = []
    L.append("<!-- 这是写作骨架：标题和括号里的提示是给你的任务，正文留空待写。")
    L.append("     写完后把本文件另存为 正文.md，删掉所有括号提示再交给 build.py。 -->")
    L.append("")
    L.append("目　　录")
    L.append("")
    L.append("[TOC]")
    L.append("")
    L.append("[SECTIONBREAK]")
    L.append("")
    for exp in parsed["experiments"]:
        L.append("# %s" % (exp["title"] or report_title or "课程报告"))
        L.append("")
        for sec in exp["sections"]:
            L.append("## %s" % sec["title"])
            L.append("")
            L.append("<!-- 写什么：%s -->"
                     % (sec.get("hint") or KIND_HINT.get(sec["kind"], KIND_HINT["其他"])))
            if sec["asks"]:
                L.append("<!-- 必须回答（来自指导书）：")
                for a in sec["asks"][:12]:
                    L.append("     · %s" % a)
                L.append("-->")
            if sec["hands"]:
                L.append("<!-- 这节指导书要求手写：%s -->" % sec["hands"][0][:60])
            L.append("")
            L.append("（待写）")
            L.append("")
        if exp["figures"] or exp["tables"]:
            L.append("<!-- 指导书里提到的图表：图 %s；表 %s -->"
                     % ("、".join(exp["figures"]) or "无",
                        "、".join(exp["tables"]) or "无"))
            L.append("")
    return "\n".join(L)


def build_material(parsed):
    L = ["# 指导书原文摘录（照意思重写，不要照抄句子）", ""]
    for exp in parsed["experiments"]:
        L.append("## %s" % exp["title"])
        L.append("")
        for sec in exp["sections"]:
            L.append("### %s" % sec["title"])
            L.append("")
            for it in sec["items"][:60]:
                L.append("- %s" % it)
            L.append("")
    return "\n".join(L)


def summarize(parsed):
    exps = parsed["experiments"]
    print("实验 %d 个：" % len(exps))
    for e in exps:
        kinds = "、".join("%s(%s)" % (s["title"].split("、")[-1][:8], s["kind"])
                         for s in e["sections"])
        print("  %s" % e["title"])
        print("     小节 %d：%s" % (len(e["sections"]), kinds or "无"))
        asks = sum(len(s["asks"]) for s in e["sections"]) + len(e["asks"])
        hands = sum(len(s["hands"]) for s in e["sections"])
        print("     要回答 %d 处，手写要求 %d 处，图 %s 表 %s"
              % (asks, hands, "、".join(e.get("figures") or []) or "无",
                 "、".join(e.get("tables") or []) or "无"))


def main(argv=None):
    ap = argparse.ArgumentParser(description="指导书 → 写作骨架")
    ap.add_argument("guide", nargs="?", help="指导书：.docx / .pdf / .txt（论文/课设可省）")
    ap.add_argument("--out", default="作业包", help="输出目录")
    ap.add_argument("--title", default="", help="报告标题（写进骨架开头）")
    ap.add_argument("--mode", choices=("experiment", "course-design", "paper"),
                    default="", help="作业类型：没有指导书时按它出内置骨架")
    ap.add_argument("--json", action="store_true", help="只打印 JSON 摘要")
    args = ap.parse_args(argv)

    parsed = None
    if args.guide:
        if not os.path.exists(args.guide):
            print("找不到指导书：%s" % args.guide, file=sys.stderr)
            return 1
        parsed = parse(read_text(args.guide))
        if not parsed["experiments"]:
            if args.mode:
                print("指导书里没识别出实验标题，按 --mode %s 用内置骨架。" % args.mode,
                      file=sys.stderr)
                parsed = builtin_parsed(args.mode, args.title)
            else:
                print("没识别出实验标题。检查标题写法是否为「实验一　xxx」；"
                      "或者用 --mode paper/course-design 走内置骨架。", file=sys.stderr)
                return 2
    else:
        if not args.mode:
            print("没有指导书时必须指定 --mode（experiment / course-design / paper）。",
                  file=sys.stderr)
            return 2
        parsed = builtin_parsed(args.mode, args.title)

    os.makedirs(args.out, exist_ok=True)
    pj = os.path.join(args.out, "outline.json")
    with open(pj, "w", encoding="utf-8") as f:
        json.dump(parsed, f, ensure_ascii=False, indent=1)

    sk = os.path.join(args.out, "骨架.md")
    with open(sk, "w", encoding="utf-8") as f:
        f.write(build_skeleton(parsed, args.title))

    mt = os.path.join(args.out, "素材.md")
    with open(mt, "w", encoding="utf-8") as f:
        f.write(build_material(parsed))

    if args.json:
        print(json.dumps({"experiments": [
            {"title": e["title"], "sections": len(e["sections"]),
             "asks": sum(len(s["asks"]) for s in e["sections"]) + len(e["asks"])}
            for e in parsed["experiments"]]}, ensure_ascii=False))
        return 0

    summarize(parsed)
    print("\n写出：\n  %s\n  %s\n  %s" % (pj, sk, mt))
    print("\n下一步：按 骨架.md 写正文（参考 素材.md），存成 正文.md 后跑 build.py。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
