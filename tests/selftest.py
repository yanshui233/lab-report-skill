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
    fit_provenance    拟合数据标注 + P15 拦截「缺表注 / 写成实测」
    ocr_confirm       OCR 两遍逐格比对 → 回显 → --confirm 改值重算
    pipeline_resume   流水线断点缓存：二跑跳过、--force 全量重跑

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


def test_fit_provenance(tmp):
    """拟合数据必须自带标注，P15 要能拦住「没标」和「写成实测」。"""
    import audit
    out = os.path.join(tmp, "fit")
    rc, so, se = run("datasheet.py", ["--simulate", "0.2*x+0.5",
                                      "--x-values", "0,10,20,30",
                                      "--tag", "2-1", "--chart", "--out", out])
    md_path = os.path.join(out, "数据", "2-1.md")
    if rc != 0 or not os.path.exists(md_path):
        return "FAIL", "rc=%d %s" % (rc, (se or "").strip()[:120])
    md = open(md_path, encoding="utf-8").read()
    if "【拟合数据｜非实测】" not in md:
        return "FAIL", "表注缺【拟合数据｜非实测】"
    if "系列 | 拟合数据" not in md:
        return "FAIL", "图例没写「拟合数据」"
    ds = json.load(open(os.path.join(out, "datasheet.json"), encoding="utf-8"))
    if (ds.get("provenance") or {}).get("fitted") != 1:
        return "FAIL", "datasheet.json provenance 不对：%s" % ds.get("provenance")
    if audit._sev("P15 把拟合数据写成了实测") != "P0":
        return "FAIL", "P15 不是 P0"
    ds_path = os.path.join(out, "datasheet.json")
    good = md + "\n结论：本组数据为按公式拟合，非实测。\n"
    probs, ok_msg = audit.check_provenance(good, ["拟合数据"], ds_path)
    if probs or not ok_msg:
        return "FAIL", "合规正文被误报：%s" % probs
    bad_note = "[TABLE_2-1] 拟合数据\n| 位移/mm | 电压/mV |\n| 0 | 0.5 |\n"
    probs2, _ = audit.check_provenance(bad_note, ["拟合数据"], ds_path)
    if not any("缺" in x for x in probs2):
        return "FAIL", "缺表注没被拦住：%s" % probs2
    probs3, _ = audit.check_provenance(
        good + "\n本实验实测灵敏度为 0.2 mV/mm。", ["拟合数据"], ds_path)
    if not any("写成了实测" in x for x in probs3):
        return "FAIL", "正文写成实测没被拦住：%s" % probs3
    return "PASS", "标注齐全；缺表注 / 写成实测均被 P15 拦截"


def test_ocr_confirm(tmp):
    """两遍读数不一致 → 逐格回显 → --confirm --set 改值重算。"""
    import datasheet as D
    from PIL import Image
    a = [["位移/mm", "电压/mV"], ["0", "0.50"], ["10", "2.50"], ["20", "4.60"]]
    b = [["位移/mm", "电压/mV"], ["0", "0.50"], ["10", "2.50"], ["20", "4.50"]]
    conflicts = D.compare_tables(a, b)
    if len(conflicts) != 1 or (conflicts[0]["r"], conflicts[0]["c"]) != (3, 1):
        return "FAIL", "逐格比对结果不对：%s" % conflicts
    issues, lows = D.conflicts_to_issues(a, conflicts)
    if len(lows) != 1 or (lows[0]["row"], lows[0]["col"]) != (3, 2):
        return "FAIL", "低置信格定位不对：%s" % lows
    out = os.path.join(tmp, "ocr")
    ddir = os.path.join(out, "数据")
    os.makedirs(ddir, exist_ok=True)
    img = os.path.join(out, "src.jpg")
    im = Image.new("RGB", (420, 320), "white")
    im.save(img)
    jp = os.path.join(ddir, "1-1.json")
    with open(jp, "w", encoding="utf-8") as f:
        json.dump({"tag": "1-1", "title": "单臂电桥实测", "header": a[0],
                   "rows": a[1:], "provenance": "user", "path": img,
                   "with_chart": True, "source_image": img, "ocr_passes": 2,
                   "conflicts": conflicts, "lows": lows, "confirmed": [],
                   "issues": issues}, f, ensure_ascii=False)
    rc, so, se = run("datasheet.py", ["--confirm", jp, "--set", "3,2=4.50", "--json"])
    if rc != 0:
        return "FAIL", "confirm rc=%d %s" % (rc, (se or "").strip()[:120])
    res = json.loads(so[so.find("{"):])
    t = (res.get("tables") or [{}])[0]
    if str((t.get("lows") or 0)) != "0":
        return "FAIL", "确认后还有 %s 格低置信" % t.get("lows")
    j2 = json.load(open(jp, encoding="utf-8"))
    if j2["rows"][2][1] != "4.50":
        return "FAIL", "改值没写回：%s" % j2["rows"][2]
    if not j2.get("confirmed"):
        return "FAIL", "confirmed 没记录"
    if not os.path.exists(os.path.join(ddir, "1-1.review.png")):
        return "FAIL", "OCR 复核图没生成"
    return "PASS", "命中第3行第2列 → 改值 4.50 → 低置信清零 + 复核图已出"


def test_pipeline_resume(tmp):
    """断点缓存：第二次跑同一命令要跳过未变阶段，--force 才全部重跑。"""
    out = os.path.join(tmp, "resume")
    base = ["--out", out, "--mode", "experiment", "--title", "断点测试"]
    rc1, so1, se1 = run("pipeline.py", base)
    j1 = json.loads(so1[so1.find("{"):]) if "{" in so1 else {}
    if rc1 != 0 or j1.get("stage") != "outline-ready":
        return "FAIL", "首跑 rc=%d %s" % (rc1, (se1 or "").strip()[:100])
    if j1.get("skipped"):
        return "FAIL", "首跑不该跳过任何阶段：%s" % j1.get("skipped")
    rc2, so2, se2 = run("pipeline.py", base)
    j2 = json.loads(so2[so2.find("{"):]) if "{" in so2 else {}
    if rc2 != 0 or "outline" not in (j2.get("skipped") or []):
        return "FAIL", "二跑没跳过 outline：%s" % j2.get("skipped")
    rc3, so3, se3 = run("pipeline.py", base + ["--force"])
    j3 = json.loads(so3[so3.find("{"):]) if "{" in so3 else {}
    if rc3 != 0 or j3.get("skipped"):
        return "FAIL", "--force 还跳过：%s" % j3.get("skipped")
    if not os.path.exists(os.path.join(out, "pipeline_state.json")):
        return "FAIL", "没写 pipeline_state.json"
    return "PASS", "二跑跳过 outline，--force 全量重跑"


def test_omml_formula(tmp):
    """公式默认生成原生 OMML（可编辑），不再是一堆图片；套样式时字号同步。"""
    import zipfile
    import engine as E
    E.bootstrap()
    from core.omml import build_omml_para, latex_to_omml, OmmlError

    for tex in (r"R_x=\frac{U}{I}",
                r"U_r=\left|\frac{207.6-200}{200}\right|\times100\%=3.8\%",
                r"\sum_{i=1}^{n} x_i",
                r"\begin{cases} a & x>0 \\ b & x\le 0 \end{cases}"):
        if not build_omml_para(tex):
            return "FAIL", "OMML 没生成：%s" % tex
    try:
        latex_to_omml(r"\begin{tikzpicture} x \end{tikzpicture}")
        return "FAIL", "不支持的环境没有抛 OmmlError，无法回退"
    except OmmlError:
        pass
    if build_omml_para(r"\unknowncommand{x}") is not None:
        return "FAIL", "不支持的公式没有返回 None 供上层回退"

    out = os.path.join(tmp, "omml")
    md = os.path.join(tmp, "omml.md")
    with open(md, "w", encoding="utf-8") as f:
        f.write("# 公式测试\n\n"
                "[FORMULA] R_x=\\frac{U}{I}\n\n"
                "[FORMULA] U_r=\\left|\\frac{207.6-200}{200}\\right|\\times100\\%=3.8\\%\n\n"
                "[FORMULA] \\sum_{i=1}^{n} x_i\n\n"
                "[FORMULA] \\begin{cases} a & x>0 \\\\ b & x\\le 0 \\end{cases}\n")
    rc, so, se = run("build.py", [md, "--out", out, "--name", "omml测试", "--no-pdf"])
    docx = os.path.join(out, "omml测试.docx")
    if rc != 0 or not os.path.exists(docx):
        return "FAIL", "build rc=%d %s" % (rc, (se or so or "").strip()[:120])
    with zipfile.ZipFile(docx) as z:
        xml = z.read("word/document.xml").decode("utf-8", "replace")
        media = [n for n in z.namelist() if "formula_" in n or n.startswith("word/media/")]
    n_omml = xml.count("<m:oMathPara>") + xml.count("<m:oMathPara ")
    if n_omml < 4:
        return "FAIL", "docx 里只有 %d 个 OMML 公式（应为 4）" % n_omml
    if media:
        return "FAIL", "公式仍落成了图片：%s" % media[:3]
    for tag in ("<m:f>", "<m:nary>", "<m:eqArr>", "<m:d>"):
        if tag not in xml:
            return "FAIL", "OMML 缺结构 %s" % tag

    # 套样式：正文 10.5pt → 公式 run 的 w:sz 同步成 21 half-points
    sys.path.insert(0, SCRIPTS)
    import apply_style
    st = apply_style.apply_contract(
        docx, {"roles": {"body": {"size_pt": 10.5}}},
        backup_dir=os.path.join(out, "_work", "备份"))
    if st.get("omml_runs", 0) < 4:
        return "FAIL", "没同步到 OMML 公式字号：%s" % st
    with zipfile.ZipFile(docx) as z:
        xml2 = z.read("word/document.xml").decode("utf-8", "replace")
    if 'w:sz w:val="21"' not in xml2:
        return "FAIL", "OMML 字号没改成 10.5pt（21 half-points）"

    # 最终确认 Word 真的认得这些 OMML：导成 PDF 后公式里的数字应能提取到
    from core.word_pdf_export import word_available
    if word_available():
        pdf = os.path.join(out, "omml测试.pdf")
        rc3, so3, se3 = run("reexport.py", [docx, "--pdf", pdf])
        if rc3 != 0 or not os.path.exists(pdf) or os.path.getsize(pdf) < 10240:
            return "FAIL", "OMML docx 导 PDF 失败：%s" % (se3 or so3 or "").strip()[:160]
        import fitz
        with fitz.open(pdf) as d:
            pdf_txt = "".join(p.get_text() for p in d)
        if "207.6" not in pdf_txt or "3.8" not in pdf_txt:
            return "FAIL", "Word 没把 OMML 公式渲染进 PDF（提取文本：%r）" % pdf_txt[:80]
        return "PASS", "4 条公式为原生 OMML（无图片），套样式字号同步，Word 导 PDF 渲染正常"
    return "PASS", "4 条公式均为原生 OMML（分式/定界符/求和/cases），无图片；套样式字号同步"


def test_reexport_docx(tmp):
    """已有 docx：重套样式（备份进 _work）→ 更新目录域 → 重导 PDF。"""
    pkg = os.path.join(tmp, "reexport_pkg")
    out = os.path.join(pkg, "交付")
    md = os.path.join(tmp, "reexport.md")
    with open(md, "w", encoding="utf-8") as f:
        f.write("# 重导出测试报告\n\n[TOC]\n\n# 实验一 重导出测试\n\n"
                "## 一、实验目的\n\n"
                "这一段是用来测试重导出的正文，长度必须超过十五个字，套样式时才会被识别成正文段落。\n")
    rc, so, se = run("build.py", [md, "--out", out, "--name", "重导出测试", "--no-pdf"])
    docx = os.path.join(out, "重导出测试.docx")
    if rc != 0 or not os.path.exists(docx):
        return "FAIL", "准备 docx 失败 rc=%d %s" % (rc, (se or so or "").strip()[:120])

    contract = os.path.join(tmp, "reexport_style.json")
    with open(contract, "w", encoding="utf-8") as f:
        json.dump({"roles": {"body": {"size_pt": 10.5, "cn": "宋体",
                                      "en": "Times New Roman"}},
                   "page": {"width_cm": 21.0, "height_cm": 29.7}}, f, ensure_ascii=False)
    rc1, so1, se1 = run("reexport.py", [docx, "--style", contract, "--no-pdf"])
    j1 = json.loads(so1[so1.find("{"):]) if "{" in so1 else {}
    if rc1 != 0 or not (j1.get("style_applied") or {}).get("body"):
        return "FAIL", "重套样式失败 rc=%d %s" % (rc1, (se1 or so1 or "").strip()[:120])
    bak = os.path.join(pkg, "_work", "备份", "重导出测试.docx.bak_style")
    if not os.path.exists(bak):
        return "FAIL", "备份没进 作业包/_work/备份：%s" % j1.get("backup")
    if os.path.exists(os.path.join(out, "重导出测试.docx.bak_style")):
        return "FAIL", "备份污染了交付目录"

    import engine as E
    E.bootstrap()
    from core.word_pdf_export import word_available
    if not word_available():
        return "PASS", "样式重套 + 备份隔离 OK；本机没有 Word COM，PDF 重导跳过"
    pdf = os.path.join(out, "重导出测试.pdf")
    rc2, so2, se2 = run("reexport.py", [docx, "--style", contract, "--pdf", pdf])
    j2 = json.loads(so2[so2.find("{"):]) if "{" in so2 else {}
    if rc2 != 0 or not os.path.exists(pdf) or os.path.getsize(pdf) < 10240:
        return "FAIL", "重导 PDF 失败 rc=%d %s" % (rc2, (se2 or j2.get("errors") or "").__str__()[:160])
    if not j2.get("pages"):
        return "FAIL", "重导后没读到页数：%s" % j2
    return "PASS", "样式重套 + 备份到 _work + 更新目录域 + 重导 PDF（%d 页）" % j2["pages"]


def test_host_targets(tmp):
    """跨宿主：四个宿主的技能目录、项目级目录、安装脚本参数都要对得上。"""
    import doctor
    expect = {
        "workbuddy": (".workbuddy", "skills", "lab-report"),
        "codex": (".codex", "skills", "lab-report"),
        "dsh": (".dsh", "skills", "lab-report"),
        "agents": (".agents", "skills", "lab-report"),
    }
    for host, parts in expect.items():
        hi = doctor.host_info(host)
        if not hi or not hi["skill_dir"].endswith(os.path.join(*parts)):
            return "FAIL", "%s 技能目录不对：%s" % (host, hi and hi.get("skill_dir"))
        if not hi["font_dir"].endswith(os.path.join("engine", "字体")):
            return "FAIL", "%s 字体目录不对：%s" % (host, hi["font_dir"])
        if "-Target %s" % host not in hi["install_cmd"]:
            return "FAIL", "%s 安装命令不对：%s" % (host, hi["install_cmd"])
    proj = os.path.join(tmp, "proj")
    hi = doctor.host_info("dsh", proj)
    if hi["scope"] != "project" or not hi["skill_dir"].endswith(
            os.path.join("proj", ".dsh", "skills", "lab-report")):
        return "FAIL", "dsh 项目级目录不对：%s" % hi
    hi = doctor.host_info("agents", proj)
    if not hi["skill_dir"].endswith(os.path.join("proj", ".agents", "skills", "lab-report")):
        return "FAIL", "agents 项目级目录不对：%s" % hi

    ps1 = open(os.path.join(ROOT, "install.ps1"), encoding="utf-8-sig").read()
    for token in ("workbuddy", "codex", "dsh", "agents", "all",
                  "-ProjectDir", "-TargetDir", "doctor.py --host"):
        if token not in ps1:
            return "FAIL", "install.ps1 缺 %s" % token
    rc, so, se = run("doctor.py", ["--host", "dsh", "--json"])
    j = json.loads(so[so.find("{"):]) if "{" in so else {}
    if (j.get("host") or {}).get("host") != "dsh":
        return "FAIL", "doctor --host dsh 没输出宿主信息：%s" % (se or so)[:120]
    if not (j.get("host") or {}).get("skill_dir", "").endswith(
            os.path.join(".dsh", "skills", "lab-report")):
        return "FAIL", "doctor --host dsh 目录不对"
    return "PASS", "workbuddy/codex/dsh/agents 目录、项目级目录、install.ps1 与 doctor --host 对齐"


TESTS = [
    ("office_doc", test_office_doc),
    ("outline_modes", test_outline_modes),
    ("datasheet_csv", test_datasheet_csv),
    ("audit_gate", test_audit_gate),
    ("style_count", test_style_count),
    ("fit_provenance", test_fit_provenance),
    ("ocr_confirm", test_ocr_confirm),
    ("pipeline_resume", test_pipeline_resume),
    ("omml_formula", test_omml_formula),
    ("reexport_docx", test_reexport_docx),
    ("host_targets", test_host_targets),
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
