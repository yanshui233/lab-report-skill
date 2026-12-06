# -*- coding: utf-8 -*-
"""材料接入：用户一股脑丢进来的文件，先认一遍是什么，再决定问什么。

用法：
    python scripts/intake.py --materials 材料目录 --out 作业包
    python scripts/intake.py --materials a.pdf --materials b.jpg --materials 数据.csv
    python scripts/intake.py --materials 材料目录 --out 作业包 --json

为什么要有这一步：用户发材料是乱的——指导书、手写数据照片、老师模板、往届范例
可能同一个文件夹、也可能散在几条消息里。不先分类就会出现三种错：
  ① 把老师的模板当成范本去仿写；② 把截图当成原始数据；③ 缺封面信息却直接开工。

产出：
    intake.json   每份材料的判定（类型 + 依据）+ 模式推测 + 待确认问题
    打印一份「确认单」，agent 照这个问用户，问完再跑 pipeline
"""

import argparse
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import outline as ol  # 复用它的 docx/pdf/txt 读取

EXTS = (".docx", ".doc", ".pdf", ".txt", ".md", ".xlsx", ".xls", ".csv",
        ".jpg", ".jpeg", ".png", ".bmp", ".webp", ".heic")

# 各类材料的判定词。用「命中数」而不是「命中即算」，避免单个词误判。
SIGN = {
    "guide": {
        "file": ("指导书", "指导", "讲义", "手册", "实验教程", "任务书"),
        "text": ("实验目的", "实验步骤", "实验内容", "实验原理", "实验仪器"),
        "strong": ("实验目的", "实验步骤"),
    },
    "template": {
        "file": ("模板", "封面", "格式要求", "报告格式"),
        "text": ("课程名称", "指导教师", "学号", "姓　名", "姓 名", "实验名称"),
        "strong": ("课程名称", "指导教师"),
    },
    "sample": {
        "file": ("范例", "样例", "范文", "往届", "参考报告"),
        "text": ("评分", "成绩", "批阅", "评语"),
        "strong": ("评语", "批阅"),
    },
    "requirement": {
        "file": ("要求", "说明", "评分标准", "考核"),
        "text": ("评分标准", "占比", "提交", "格式要求", "不得", "字数"),
        "strong": ("评分标准", "占比"),
    },
    "data": {
        "file": ("数据", "记录", "读数", "测量", "表格"),
        "text": (),
        "strong": (),
    },
}

# 模式判定：先看有没有「课程设计/论文」的硬特征，剩下都当实验报告
MODE_SIGN = {
    "course-design": ("课程设计", "任务书", "需求分析", "总体设计", "详细设计",
                      "系统测试", "概要设计"),
    "paper": ("摘要", "关键词", "引言", "文献综述", "参考文献", "研究方法"),
    "experiment": ("实验目的", "实验步骤", "实验数据", "实验报告"),
}


def _read_head(path, limit=4000):
    """只读前 limit 字判类型，别为了分类把整个 pdf 抽一遍。

    注意别把空白全删掉：删了之后「实验一　典型环节」就变成「实验一典型环节」，
    数实验个数的正则再也匹配不上。
    """
    low = path.lower()
    try:
        if low.endswith((".docx", ".pdf", ".txt", ".md")):
            t = ol.read_text(path)[:limit]
            t = re.sub(r"[ \t]+", " ", t)
            return t
    except Exception:
        pass
    return ""


def _img_info(path):
    try:
        from PIL import Image
        with Image.open(path) as im:
            w, h = im.size
        return {"w": w, "h": h, "ratio": round(w / max(h, 1), 2)}
    except Exception:
        return {}


def classify(path):
    """返回 {kind, why, signals, meta}。kind ∈ guide/template/sample/requirement/data/image/unknown"""
    name = os.path.basename(path)
    low = name.lower()
    size = os.path.getsize(path)
    ext = os.path.splitext(low)[1]

    if ext in (".jpg", ".jpeg", ".png", ".bmp", ".webp", ".heic"):
        info = _img_info(path)
        # 文件名带「记录/数据/读数」的多半是要 OCR 的表；截图/仪器图直接当插图用
        looks_record = any(k in name for k in ("记录", "数据", "表", "读数", "手写"))
        kind = "data" if looks_record else "image"
        if looks_record:
            why = "文件名像数据记录表，需 OCR 读数"
        elif any(k in name for k in ("截图", "波形", "界面", "曲线")):
            why = "图片：软件截图/波形，直接当插图"
        else:
            why = "图片：手写稿或仪器图，请确认用途"
        return {"kind": kind, "why": why, "signals": {}, "meta": info,
                "ocr": looks_record, "size": size}

    text = _read_head(path)
    hits = {}
    for kind, spec in SIGN.items():
        f = sum(1 for k in spec["file"] if k in name)
        t = sum(1 for k in spec["text"] if k in text)
        s = sum(1 for k in spec["strong"] if k in text)
        if f or t or s:
            hits[kind] = {"file": f, "text": t, "strong": s,
                          "score": f * 4 + t + s * 3}

    # 表格类文件直接算数据
    if ext in (".xlsx", ".xls", ".csv"):
        return {"kind": "data", "why": "表格文件，按原始数据处理",
                "signals": {"ext": ext}, "meta": {}, "ocr": False, "size": size}

    if not hits:
        # 文本型 docx/pdf 又没任何特征：可能是指导书排版怪，也可能是无关文件
        return {"kind": "unknown",
                "why": "没有命中任何材料特征，需要用户说明",
                "signals": {}, "meta": {"chars": len(text)}, "ocr": False,
                "size": size}

    # 分数最高者胜；同分时按优先级 guide > template > requirement > sample > data
    prio = {"guide": 5, "template": 4, "requirement": 3, "sample": 2, "data": 1}
    best = max(hits.items(), key=lambda kv: (kv[1]["score"], prio.get(kv[0], 0)))
    kind, sig = best
    marks = ([k for k in SIGN[kind]["file"] if k in name]
             + [k for k in SIGN[kind]["text"] if k in text]
             + [k for k in SIGN[kind]["strong"] if k in text])
    why = ("命中：" + "、".join(marks[:4])) if marks else "特征明显"
    return {"kind": kind, "why": why, "signals": hits,
            "meta": {"chars": len(text)}, "ocr": False, "size": size}


def guess_mode(texts, names):
    blob = "".join(texts) + "".join(names)
    score = {m: sum(1 for k in ks if k in blob) for m, ks in MODE_SIGN.items()}
    # 有「实验」关键词的实验报告，不该被论文/课设的零散词抢走
    if score["experiment"] >= 2 and score["paper"] <= 2:
        return "experiment", score
    best = max(score, key=lambda m: score[m])
    return (best if score[best] else "experiment"), score


def count_experiments(guide_text):
    no = ["一", "二", "三", "四", "五", "六", "七", "八", "九", "十",
          "十一", "十二", "十三", "十四", "十五"]
    found = []
    for n in no:
        if re.search(r"实验\s*%s\s*[　 、.．:：]" % n, guide_text):
            found.append(n)
    return len(set(found))


def build_questions(files, mode, guide, template, images, data_files):
    q = []
    if not guide:
        q.append("没认出实验指导书。能发一份指导书（pdf/doc/docx 都行）吗？"
                 "没有指导书我只能按通用结构写，容易跑题。")
    if len(guide) > 1:
        q.append("认出 %d 份像指导书的文件（%s），用哪一份？"
                 % (len(guide), "、".join(os.path.basename(p) for p in guide[:3])))
    if mode == "experiment" and guide:
        txt = _read_head(guide[0], 20000)
        n = count_experiments(txt)
        if n > 1:
            q.append("指导书里有 %d 个实验。要全写，还是只写其中几个？" % n)
    if len(template) > 1:
        q.append("有 %d 份像模板的文件，用老师那份还是用内置版式？" % len(template))
    if images:
        n_rec = sum(1 for r in images if r.get("ocr"))
        q.append("收到 %d 张图片（其中 %d 张疑似手写数据表）。"
                 "确认哪些要 OCR 读数、哪些是仪器截图直接插图？"
                 % (len(images), n_rec))
    if not data_files and not images:
        q.append("还没看到原始数据。有手写记录照片、Excel/CSV 或仪器截图吗？"
                 "没有实测数据我只能写方法，不能编数字。")
    q.append("封面信息：姓名、学号、班级、指导教师，缺的现在给一下（一次填好以后复用）。")
    return q[:5]


def main(argv=None):
    ap = argparse.ArgumentParser(description="材料接入与分类")
    ap.add_argument("--materials", action="append", default=[],
                    help="材料目录或文件，可重复")
    ap.add_argument("--out", default="作业包", help="输出目录")
    ap.add_argument("--json", action="store_true", help="只输出 JSON")
    args = ap.parse_args(argv)

    paths = []
    for m in args.materials:
        if not os.path.exists(m):
            print("跳过不存在的路径：%s" % m, file=sys.stderr)
            continue
        if os.path.isdir(m):
            for root, dirs, fs in os.walk(m):
                if root[len(m):].count(os.sep) > 2:
                    dirs[:] = []
                    continue
                for f in fs:
                    if f.lower().endswith(EXTS) and not f.startswith("~$"):
                        paths.append(os.path.join(root, f))
        else:
            paths.append(m)

    if not paths:
        print("没有可读材料。把指导书/数据/模板丢进一个目录再试。", file=sys.stderr)
        return 1

    results = []
    texts, names = [], []
    for p in paths:
        c = classify(p)
        c["path"] = p
        c["name"] = os.path.basename(p)
        results.append(c)
        if c["kind"] in ("guide", "template", "requirement", "sample"):
            texts.append(_read_head(p, 20000))
        names.append(c["name"])

    mode, mode_score = guess_mode(texts, names)
    by = {}
    for r in results:
        by.setdefault(r["kind"], []).append(r["path"])

    ocr_targets = [r["path"] for r in results if r.get("ocr")]
    IMG_EXT = (".jpg", ".jpeg", ".png", ".bmp", ".webp", ".heic")
    img_files = [r for r in results if r["path"].lower().endswith(IMG_EXT)]
    hints = []
    for r in results:
        if r["kind"] == "template":
            hints.append("模板：%s —— 排版按它走（字号/页边距/题注）" % r["name"])
        if r["kind"] == "sample":
            hints.append("范例：%s —— 只参考体例，不抄内容" % r["name"])

    payload = {
        "materials": results,
        "mode": mode,
        "mode_score": mode_score,
        "summary": {k: len(v) for k, v in by.items()},
        "guide": by.get("guide", []),
        "template": by.get("template", []),
        "data": by.get("data", []),
        "images": [r["path"] for r in img_files],
        "ocr_targets": ocr_targets,
        "hints": hints,
        "questions": build_questions(by.get("guide", []), mode,
                                     by.get("guide", []), by.get("template", []),
                                     img_files, by.get("data", [])),
    }
    os.makedirs(args.out, exist_ok=True)
    with open(os.path.join(args.out, "intake.json"), "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=1)

    if args.json:
        print(json.dumps(payload, ensure_ascii=False, indent=1))
        return 0

    print("收到 %d 份材料：" % len(results))
    for r in results:
        tag = {"guide": "指导书", "template": "模板", "data": "数据",
               "image": "图片", "sample": "范例", "requirement": "要求",
               "unknown": "未识别"}[r["kind"]]
        print("  [%-4s] %-34s %s" % (tag, r["name"][:34], r["why"][:40]))
    print("\n推测作业类型：%s（依据 %s）" % (
        {"experiment": "实验报告", "course-design": "课程设计",
         "paper": "论文"}.get(mode, mode), mode_score))
    if ocr_targets:
        print("需要 OCR 的 %d 份：%s" % (len(ocr_targets), "、".join(
            os.path.basename(p) for p in ocr_targets[:4])))
    print("\n要问用户的：")
    for i, q in enumerate(payload["questions"], 1):
        print("  %d. %s" % (i, q))
    print("\n写出：%s" % os.path.join(args.out, "intake.json"))
    print("问完再跑：pipeline.py --materials %s --out %s --body 正文.md"
          % (args.materials[0], args.out))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
