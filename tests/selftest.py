# -*- coding: utf-8 -*-
"""最小测试集：改完代码先跑这个，再谈交付。

用法：
    python tests/selftest.py
    python tests/selftest.py --only datasheet,outline
    python tests/selftest.py --json

覆盖：
    office_doc        .doc → 文本（Word COM / LibreOffice），没有样本自动跳过
    outline_modes     三种模式都能出骨架（paper / course-design / experiment）
    datasheet_csv     CSV → [TABLE_x] + [CHART_x] 块
    audit_gate        P13 图数对账、缺图检测、严重度映射与闸门
    style_count       图/表计数口径与 audit 一致

设计原则：不联网、不依赖用户材料；需要外部样本的用例找不到就 SKIP 并说明原因。
"""

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SCRIPTS = os.path.join(ROOT, "scripts")
PY = sys.executable
sys.path.insert(0, SCRIPTS)

RESULT = []


def record(name, status, detail=""):
    RESULT.append({"test": name, "status": status, "detail": detail})
    mark = {"PASS": "PASS", "FAIL": "FAIL", "SKIP": "SKIP"}[status]
    print("  %-4s %-16s %s" % (mark, name, detail))


def run(script, args, cwd=None):
    p = subprocess.run([PY, os.path.join(SCRIPTS, script)] + args,
                       capture_output=True, text=True, encoding="utf-8",
                       errors="replace", cwd=cwd)
    return p.returncode, p.stdout, p.stderr


# ---------------------------------------------------------------- 用例

def test_office_doc(tmp):
    """老 .doc 必须能读出正文，而不是靠 agent 抠字节。"""
    cands = []
    for base in (os.path.expanduser("~/Documents"), os.path.expanduser("~/Desktop")):
        if not os.path.isdir(base):
            continue
        for dp, dn, fn in os.walk(base):
            if "_work" in dp:
                continue
            for f in fn:
                if f.lower().endswith(".doc"):
                    cands.append(os.path.join(dp, f))
            if len(cands) > 3:
                break
    if not cands:
        return "SKIP", "本机没有 .doc 样本，跳过（打包后应补一个 fixture）"
    src = cands[0]
    import office
    txt = office.to_text(src, cache_root=tmp)
    if len(txt) < 200:
        return "FAIL", "%s 只读出 %d 字" % (os.path.basename(src), len(txt))
    return "PASS", "%s → %d 字（引擎 %s）" % (
        os.path.basename(src), len(txt), office.which_engine())


def test_outline_modes(tmp):
    """三种作业模式都要能从零出骨架。"""
    bad = []
    for mode in ("paper", "course-design", "experiment"):
        out = os.path.join(tmp, "outline_" + mode)
        rc, so, se = run("outline.py", ["--mode", mode, "--out", out])
        sk = os.path.join(out, "骨架.md")
        if rc != 0 or not os.path.exists(sk):
            bad.append("%s: rc=%d %s" % (mode, rc, (se or "").strip()[:80]))
            continue
        body = open(sk, encoding="utf-8").read()
        if len(body) < 200:
            bad.append("%s: 骨架只有 %d 字" % (mode, len(body)))
    if bad:
        return "FAIL", "；".join(bad)
    return "PASS", "paper / course-design / experiment 均生成骨架"


def test_datasheet_csv(tmp):
    """CSV → 表块 + 曲线块，编号正确。"""
    out = os.path.join(tmp, "ds")
    csv = os.path.join(tmp, "单臂电桥.csv")
    with open(csv, "w", encoding="utf-8") as f:
        f.write("位移/mm,电压/mV\n0,0.0\n10,2.0\n20,4.0\n30,6.0\n")
    rc, so, se = run("datasheet.py", ["--csv", csv, "--out", out,
                                      "--tag", "2-1", "--chart"])
    md = os.path.join(out, "数据", "2-1.md")
    if rc != 0 or not os.path.exists(md):
        return "FAIL", "rc=%d %s" % (rc, (se or "").strip()[:120])
    body = open(md, encoding="utf-8").read()
    miss = [t for t in ("[TABLE_2-1]", "[CHART_SCATTER]") if t not in body]
    if miss:
        return "FAIL", "缺块：%s" % "、".join(miss)
    j = json.load(open(os.path.join(out, "datasheet.json"), encoding="utf-8"))
    n = len(j.get("tables") or [])
    if n != 1:
        return "FAIL", "datasheet.json 记了 %d 张表" % n
    return "PASS", "1 表 + 1 图，编号 2-1"


def test_audit_gate(tmp):
    """P13：缺图必须点名；计划数对不上要提醒；严重度映射对。"""
    import audit
    md = ("# T\n[IMAGE_3-1] C:/no/such/path/曲线.png\n图3-1　不存在\n\n"
          "[CHART_SCATTER] 图3-2　好的\nx轴 | t/s\n1 | 1\n")
    miss = audit._missing_images(md, "x/正文.md")
    if not any(no == "3-1" for no, _ in miss):
        return "FAIL", "缺图没被检出"
    if audit._plan_count(md, "fig") != 2:
        return "FAIL", "计划图数算成 %d（应为 2）" % audit._plan_count(md, "fig")
    if audit._sev("P13 图片路径不存在") != "P0":
        return "FAIL", "P13 严重度不是 P0，闸门拦不住"
    if audit._sev("P8 插图偏糊") != "P2":
        return "FAIL", "P8 严重度映射错了"
    return "PASS", "缺图检出、计划图数 2、P13=P0"


def test_style_count(tmp):
    """图/表计数要与 audit 口径一致（含 [CHART] 图题、[IMAGE] 标签）。"""
    import style_check
    md = ("# 报告\n\n[IMAGE_1-1] a.png\n图1-1　一\n\n"
          "[CHART_SCATTER] 图1-2　二\nx | y\n\n"
          "[TABLE_1-1] 表\n| a | b |\n| 1 | 2 |\n")
    m = style_check.metrics(md)
    if m["n_fig"] != 2:
        return "FAIL", "图数 %d（应为 2）" % m["n_fig"]
    if m["n_tab"] != 1:
        return "FAIL", "表数 %d（应为 1）" % m["n_tab"]
    return "PASS", "图 2 / 表 1，与 audit 一致"


TESTS = [
    ("office_doc", test_office_doc),
    ("outline_modes", test_outline_modes),
    ("datasheet_csv", test_datasheet_csv),
    ("audit_gate", test_audit_gate),
    ("style_count", test_style_count),
]


def main(argv=None):
    ap = argparse.ArgumentParser(description="最小测试集")
    ap.add_argument("--only", default="", help="逗号分隔，只跑指定用例")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--keep", action="store_true", help="保留临时目录便于排查")
    args = ap.parse_args(argv)

    want = [w.strip() for w in args.only.split(",") if w.strip()]
    tmp = tempfile.mkdtemp(prefix="labreport_selftest_")
    print("== 最小测试集（%s）==" % ROOT)
    try:
        for name, fn in TESTS:
            if want and name not in want:
                continue
            try:
                status, detail = fn(tmp)
            except Exception as e:
                status, detail = "FAIL", "%s: %s" % (type(e).__name__, e)
            record(name, status, detail)
    finally:
        if not args.keep:
            shutil.rmtree(tmp, ignore_errors=True)
        else:
            print("\n临时目录：%s" % tmp)

    if args.json:
        print(json.dumps(RESULT, ensure_ascii=False, indent=1))
    bad = [r for r in RESULT if r["status"] == "FAIL"]
    n_pass = sum(1 for r in RESULT if r["status"] == "PASS")
    n_skip = sum(1 for r in RESULT if r["status"] == "SKIP")
    print("\n结果：%d 通过，%d 失败，%d 跳过" % (n_pass, len(bad), n_skip))
    return 1 if bad else 0


if __name__ == "__main__":
    raise SystemExit(main())
