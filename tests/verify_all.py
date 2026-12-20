# -*- coding: utf-8 -*-
"""全环节验证：每个脚本、每条闸门都真跑一遍，出成绩单。

用法：
    python tests/verify_all.py
    python tests/verify_all.py --json
    python tests/verify_all.py --no-handwrite    # 机器没有手写字体时跳过手写体

和 selftest.py 的区别：
    selftest 是「改代码时快速回归」（5 个断言，10 秒）；
    verify_all 是「交付前整体验收」——真材料走完 7 步流水线，并验证闸门真的会拦。

覆盖：
    环境 / .doc 转换 / 拆骨架 / 材料分类 / 数据块 / 指标 / 插图预处理 / .slx
    流水线备料 / 流水线出稿（含模板+手写体）/ audit 与 style_check 口径一致
    负例：缺图必须 BLOCKED / 交付目录混入调试件必须 FAIL
    自检：tests/selftest + validate_skill
    冷启动：没有材料、没有指导书时只按 --mode 出内置骨架，不许崩
    批一：拟合数据标注 + P15 拦截 / OCR 两遍逐格比对与确认改写 / 流水线断点跳过
    批二：OMML 原生公式（Word 导 PDF 可读）/ 已有 docx 一键重导 / 跨宿主安装与 doctor
"""

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
SCRIPTS = os.path.join(ROOT, "scripts")
PY = sys.executable
sys.path.insert(0, SCRIPTS)

MATERIALS = os.path.join(ROOT, "_t2", "材料")   # 本机自测材料（不入库）
DOC_GUIDE_HINT = "自动控制"                      # 用来找 .doc 样本
SLX_HINT = "自动控制原理"                        # 用来找 .slx 目录

ROWS = []


def rec(step, ok, detail, level="PASS"):
    ROWS.append({"step": step, "ok": bool(ok), "detail": detail, "level": level})
    flag = level if ok else "FAIL"
    print("  %-6s %-22s %s" % (flag, step, detail))


def skip(step, detail):
    ROWS.append({"step": step, "ok": True, "detail": detail, "level": "SKIP"})
    print("  %-6s %-22s %s" % ("SKIP", step, detail))


def run(script, args=None, timeout=240):
    p = subprocess.run([PY, os.path.join(SCRIPTS, script)] + list(args or []),
                       capture_output=True, text=True, encoding="utf-8",
                       errors="replace", timeout=timeout)
    return p.returncode, p.stdout, p.stderr


def json_of(out):
    i = out.find("{")
    if i < 0:
        return None
    try:
        return json.loads(out[i:])
    except Exception:
        return None


def find_file(root, suffix, hint=""):
    for dp, dn, fn in os.walk(root):
        if "_work" in dp or "__pycache__" in dp:
            continue
        for f in fn:
            if f.lower().endswith(suffix) and (not hint or hint in f or hint in dp):
                return os.path.join(dp, f)
    return None


BODY = """# 单臂电桥实验

## 一、实验目的

掌握金属箔式应变片单臂电桥的接法与输出特性，验证其线性。

## 二、实验原理

单臂电桥的输出电压与应变片的电阻相对变化近似成正比，理想情况下
$U_o = \\frac{U}{4}K\\varepsilon$，其中 K 为灵敏度系数，ε 为应变。

## 三、实验数据

[TABLE_1-1] 单臂电桥数据
| 位移/mm | 电压/mV |
| 0 | 0.0 |
| 10 | 2.0 |
| 20 | 4.0 |
| 30 | 6.0 |
表注 | 单臂电桥数据.csv　共 4 组读数

## 四、数据处理

[CHART_SCATTER] 图1-1　单臂电桥输出特性
x轴 | 位移/mm
y轴 | 电压/mV
系列 | 实测值
拟合 | 是
0 | 0
10 | 2
20 | 4
30 | 6

用最小二乘法对 4 组数据作线性拟合，得 U = 0.2000·x，灵敏度 S = 0.2000 mV/mm，
截距 0.0000 mV，R² = 1.00000，线性度 0.00%，说明该桥在 0–30 mm 量程内线性良好。

## 五、结论

单臂电桥输出与位移严格线性，实测灵敏度 0.2 mV/mm。
"""


# ---------------------------------------------------------------- 各环节

def step_env():
    rc, out, err = run("doctor.py")
    lines = [l for l in out.splitlines() if l.strip().startswith("[")]
    bad = [l for l in lines if l.strip().startswith("[缺]")]
    if rc == 0 and not bad:
        rec("0 环境自检", True, "doctor exit 0，依赖/字体/办公引擎齐全")
    else:
        rec("0 环境自检", False, "doctor exit %d，缺：%s" % (rc, "；".join(bad[:3])))
    return rc == 0


def step_office(tmp):
    src = find_file(os.path.expanduser("~/Documents"), ".doc", DOC_GUIDE_HINT) \
        or find_file(os.path.expanduser("~/Desktop"), ".doc", DOC_GUIDE_HINT)
    if not src:
        skip("1 .doc 转换", "本机无 .doc 样本")
        return None
    import office
    txt = office.to_text(src, cache_root=tmp)
    ok = len(txt) > 1000
    rec("1 .doc 转换", ok, "%s → %d 字（引擎 %s）"
        % (os.path.basename(src), len(txt), office.which_engine()))
    return src


def step_outline(tmp, guide):
    if not guide:
        skip("2 拆指导书", "无 .doc 样本")
        return 0
    out = os.path.join(tmp, "outline")
    rc, so, se = run("outline.py", [guide, "--out", out, "--json"])
    j = json_of(so)
    n = len((j or {}).get("experiments") or [])
    has_sk = os.path.exists(os.path.join(out, "骨架.md"))
    ok = rc == 0 and n >= 5 and has_sk
    if ok:
        detail = "%d 个实验，骨架.md 有" % n
    else:
        detail = "%d 个实验，骨架.md %s（rc=%d %s）" % (
            n, "有" if has_sk else "缺", rc, (se or so).strip().replace("\n", " ")[:120])
    rec("2 拆指导书", ok, detail)
    return n


def step_intake(tmp):
    if not os.path.isdir(MATERIALS):
        skip("3 材料分类", "无 _t2/材料")
        return False
    out = os.path.join(tmp, "intake")
    rc, so, se = run("intake.py", ["--materials", MATERIALS, "--out", out])
    j = json_of(so) or {}
    if not j and os.path.exists(os.path.join(out, "intake.json")):
        j = json.load(open(os.path.join(out, "intake.json"), encoding="utf-8"))
    summary = j.get("summary") or {}
    ok = rc == 0 and bool(summary)
    rec("3 材料分类", ok, "认出 %s，%d 条待问"
        % ("、".join("%s×%d" % (k, v) for k, v in summary.items()) or "无",
           len(j.get("questions") or [])))
    return ok


def step_datasheet(tmp):
    out = os.path.join(tmp, "ds")
    csv = os.path.join(tmp, "数据.csv")
    open(csv, "w", encoding="utf-8").write(
        "位移/mm,电压/mV\n0,0.0\n10,2.0\n20,4.0\n30,6.0\n")
    rc, so, se = run("datasheet.py", ["--csv", csv, "--out", out, "--tag", "1-1", "--chart"])
    md = os.path.join(out, "数据", "1-1.md")
    body = open(md, encoding="utf-8").read() if os.path.exists(md) else ""
    ok = rc == 0 and "[TABLE_1-1]" in body and "[CHART_SCATTER]" in body
    rec("4 数据块", ok, "表块 %s / 图块 %s"
        % ("有" if "[TABLE_1-1]" in body else "缺",
           "有" if "[CHART_SCATTER]" in body else "缺"))


def step_analyze(tmp):
    csv = os.path.join(tmp, "分析.csv")
    open(csv, "w", encoding="utf-8").write(
        "位移/mm,电压/mV\n0,0.0\n10,2.0\n20,4.0\n30,6.0\n")
    # 故意用不带单位的「位移/电压」：表头是「位移/mm」，这里顺带验证列名容错
    rc, so, se = run("analyze.py", [csv, "--x", "位移", "--y", "电压", "--header"])
    ok = rc == 0 and "灵敏度" in so and "R^2" in so
    rec("5 指标计算", ok, "灵敏度/线性度/R² 均在输出中" if ok else (se or so)[:100])


def step_image_prep(tmp):
    import image_prep
    from PIL import Image, ImageDraw
    d = os.path.join(tmp, "img")
    os.makedirs(d, exist_ok=True)
    p = os.path.join(d, "shot.png")
    im = Image.new("RGB", (900, 600), "white")
    dr = ImageDraw.Draw(im)
    dr.rectangle([60, 40, 860, 560], outline=(200, 200, 200))
    dr.line([100, 500, 820, 100], fill=(220, 60, 60), width=3)
    im.save(p)
    r = image_prep.prep_one(p, os.path.join(tmp, "img_out"), dpi=300, width_cm=14.5)
    ok = bool(r.get("out")) and (r.get("effective_dpi") or 0) >= 250 and bool(r.get("crop_box"))
    rec("6 插图预处理", ok, "裁边 %s，×%s，≈%s dpi"
        % ("是" if r.get("crop_box") else "否", r.get("scale") or 1,
           r.get("effective_dpi")))


def step_slx(tmp):
    base = find_file(os.path.expanduser("~/Documents"), "", SLX_HINT)
    root = os.path.dirname(base) if base else None
    if not root:
        # 找目录里含 .slx 的
        for dp, dn, fn in os.walk(os.path.expanduser("~/Documents")):
            if any(f.lower().endswith(".slx") for f in fn):
                root = dp
                break
    if not root:
        skip("7 .slx 参数", "本机无 .slx 样本")
        return
    out = os.path.join(tmp, "slx")
    rc, so, se = run("slx.py", [root, "--out", out])
    bad = so.count("= ? /") + so.count("? /")
    ntf = 0
    for line in so.splitlines():
        if "G(s) =" in line:
            ntf += 1
    ok = rc == 0 and ntf > 0 and bad == 0
    rec("7 .slx 参数", ok, "%d 条传递函数，%d 个 `?`" % (ntf, bad))


def step_pipeline_prep(tmp):
    out = os.path.join(tmp, "prep")
    rc, so, se = run("pipeline.py", ["--materials", MATERIALS, "--out", out])
    j = json_of(so) or {}
    ok = rc == 0 and j.get("stage") == "outline-ready" and j.get("数据")
    rec("8 流水线·备料", ok, "骨架+数据(%s)+分析(%s)"
        % ("有" if j.get("数据") else "缺", "有" if j.get("分析") else "缺"))


def step_pipeline_build(tmp, body, handwrite=True):
    out = os.path.join(tmp, "build")
    args = ["--materials", MATERIALS, "--out", out, "--body", body,
            "--title", "单臂电桥实验", "--name", "单臂电桥实验", "--render",
            "--template", os.path.join(MATERIALS, "实验报告模板.docx")]
    if handwrite:
        args.append("--handwrite")
    rc, so, se = run("pipeline.py", args, timeout=600)
    j = json_of(so) or {}
    pdf = j.get("pdf")
    ok = (rc == 0 and j.get("gate") == "OPEN" and j.get("verdict") == "PASS"
          and pdf and os.path.exists(pdf) and os.path.exists(j.get("zip") or ""))
    detail = "PDF %s 页 / gate %s / %s" % (j.get("pages"), j.get("gate"), j.get("verdict"))
    if handwrite:
        hp = j.get("handwrite_pdf")
        detail += " / 手写体 %s" % ("有" if hp and os.path.exists(hp) else "缺")
        ok = ok and bool(hp) and os.path.exists(hp)
    rec("9 流水线·出稿", ok, detail)
    return j


def step_delivery_clean(j):
    pdf = j.get("pdf")
    if not pdf:
        rec("10 交付目录", False, "没有 PDF 可查")
        return
    d = os.path.dirname(pdf)
    junk = []
    for f in os.listdir(d):
        low = f.lower()
        if os.path.isdir(os.path.join(d, f)) or ".bak" in low or low.endswith(".py"):
            junk.append(f)
    ok = not junk
    rec("10 交付目录", ok, "只有 %s" % "、".join(
        sorted(x for x in os.listdir(d) if x not in junk)) if ok else "混入 %s" % junk)


def step_consistency(j):
    pdf = j.get("pdf")
    md = j.get("正文") or "正文.md"
    st = (j.get("写作体检") or {})
    audit = json.load(open(os.path.join(os.path.dirname(os.path.dirname(pdf)),
                                        "audit.json"), encoding="utf-8")) \
        if pdf and os.path.exists(os.path.join(os.path.dirname(os.path.dirname(pdf)),
                                               "audit.json")) else {}
    fig_a = (audit.get("stats") or {}).get("figures")
    fig_s = st.get("n_fig")
    tab_a = (audit.get("stats") or {}).get("tables")
    tab_s = st.get("n_tab")
    ok = fig_a is not None and fig_a == fig_s and tab_a == tab_s
    rec("11 口径一致", ok, "audit 图%s/表%s vs 体检 图%s/表%s"
        % (fig_a, tab_a, fig_s, tab_s))


def step_negative_gate(tmp, j):
    """负例：缺图必须 BLOCKED；交付目录有调试件必须 FAIL。"""
    pdf = j.get("pdf")
    if not pdf:
        skip("12 负例·缺图", "无 PDF")
        return
    bad_md = os.path.join(tmp, "坏正文.md")
    open(bad_md, "w", encoding="utf-8").write(
        "# T\n\n## 1 数据\n\n[IMAGE_9-9] C:/no/such/dir/曲线.png\n图9-9　不存在的图\n")
    rc, so, se = run("audit.py", [pdf, "--markdown", bad_md, "--json"])
    res = json_of(so) or {}
    ok = res.get("gate") == "BLOCKED" and any("P13" in x for x in (res.get("fail") or []))
    rec("12 负例·缺图拦截", ok, "gate=%s，P13 %s"
        % (res.get("gate"), "命中" if ok else "没命中"))

    d = os.path.join(tmp, "脏交付")
    os.makedirs(d, exist_ok=True)
    shutil.copy2(pdf, os.path.join(d, "报告.pdf"))
    open(os.path.join(d, "dbg.pdf"), "wb").write(b"%PDF-1.4\n%%EOF\n")
    rc, so, se = run("audit.py", [os.path.join(d, "报告.pdf"), "--json"])
    res = json_of(so) or {}
    ok2 = any("P14" in x for x in (res.get("fail") or []))
    rec("13 负例·脏目录", ok2, "P14 %s" % ("命中" if ok2 else "没命中"))


def step_suites():
    rc, so, se = run("validate_skill.py")
    rec("14 skill 静态自检", rc == 0, (so.strip().splitlines() or ["无输出"])[-1])

    p = subprocess.run([PY, os.path.join(HERE, "selftest.py")],
                       capture_output=True, text=True, encoding="utf-8",
                       errors="replace", timeout=300)
    tail = [l for l in p.stdout.splitlines() if l.startswith("结果：")]
    rec("15 最小测试集", p.returncode == 0, tail[0] if tail else p.stdout[-120:])


def step_cold_start(tmp):
    """干净机器场景：没有材料、没有指导书，只给 --mode，工具必须能出骨架而不是崩。"""
    out = os.path.join(tmp, "cold")
    rc, so, se = run("pipeline.py", ["--out", out, "--mode", "experiment",
                                     "--title", "冷启动实验"])
    j = json_of(so) or {}
    sk = os.path.join(out, "骨架.md")
    body = open(sk, encoding="utf-8").read() if os.path.exists(sk) else ""
    ok = (rc == 0 and j.get("stage") == "outline-ready" and "实验原理" in body
          and j.get("experiments") == 1)
    rec("16 冷启动·无材料", ok, "stage=%s，内置骨架 %s"
        % (j.get("stage"),
           "有（实验原理等 6 节）" if "实验原理" in body else "缺"))


def step_fit_provenance(tmp):
    """拟合数据（非实测）必须带标注；缺标注 / 写成实测都要被 P15 拦截。"""
    import audit
    out = os.path.join(tmp, "fit")
    rc, so, se = run("datasheet.py", ["--simulate", "0.2*x+0.5",
                                      "--x-values", "0:30:10", "--out", out,
                                      "--tag", "2-1", "--chart", "--json"])
    md_p = os.path.join(out, "数据", "2-1.md")
    md = open(md_p, encoding="utf-8").read() if os.path.exists(md_p) else ""
    j = json_of(so) or {}
    t = (j.get("tables") or [{}])[0]
    ds = os.path.join(out, "datasheet.json")
    good = md + "\n结论：本组数据为公式拟合（非实测）。"
    p_ok, msg = audit.check_provenance(good, ["拟合数据"], ds)
    p_bad, _ = audit.check_provenance(good + "\n实测灵敏度 0.20 mV/mm。",
                                      ["拟合数据"], ds)
    p_nonote, _ = audit.check_provenance("[TABLE_2-1] x\n| a | b |\n| 0 | 1 |\n",
                                         ["拟合数据"], ds)
    ok = (rc == 0 and t.get("provenance") == "fitted"
          and "【拟合数据｜非实测】" in md and "系列 | 拟合数据" in md
          and not p_ok and bool(msg)
          and any("写成了实测" in x for x in p_bad)
          and any("缺" in x for x in p_nonote)
          and audit._sev("P15 把拟合数据写成了实测") == "P0")
    rec("17 拟合数据·P15", ok,
        "标注%s，合规放行%s，写成实测%s，缺表注%s"
        % ("齐全" if "【拟合数据｜非实测】" in md else "缺",
           "是" if not p_ok else "否",
           "拦截" if p_bad else "漏过",
           "拦截" if p_nonote else "漏过"))


def step_ocr_confirm(tmp):
    """OCR 两遍比对 → 逐格回显 → 按确认改值 → 低置信清零并重算。"""
    import datasheet as D
    from PIL import Image
    a = [["位移/mm", "电压/mV"], ["0", "0.50"], ["10", "2.50"], ["20", "4.60"]]
    b = [["位移/mm", "电压/mV"], ["0", "0.50"], ["10", "2.50"], ["20", "4.50"]]
    conflicts = D.compare_tables(a, b)
    issues, lows = D.conflicts_to_issues(a, conflicts)
    out = os.path.join(tmp, "ocr")
    ddir = os.path.join(out, "数据")
    os.makedirs(ddir, exist_ok=True)
    img = os.path.join(out, "记录.jpg")
    Image.new("RGB", (420, 320), "white").save(img)
    jp = os.path.join(ddir, "1-1.json")
    json.dump({"tag": "1-1", "title": "单臂电桥实测", "header": a[0],
               "rows": a[1:], "provenance": "user", "path": img,
               "with_chart": True, "source_image": img, "ocr_passes": 2,
               "conflicts": conflicts, "lows": lows, "confirmed": [],
               "issues": issues}, open(jp, "w", encoding="utf-8"),
              ensure_ascii=False)
    rc, so, se = run("datasheet.py", ["--confirm", jp, "--set", "3,2=4.50",
                                      "--json"])
    j = json_of(so) or {}
    t = (j.get("tables") or [{}])[0]
    j2 = json.load(open(jp, encoding="utf-8"))
    ok = (rc == 0 and len(conflicts) == 1 and len(lows) == 1
          and (lows[0]["row"], lows[0]["col"]) == (3, 2)
          and (t.get("lows") or 0) == 0 and j2["rows"][2][1] == "4.50"
          and bool(j2.get("confirmed"))
          and os.path.exists(os.path.join(ddir, "1-1.review.png")))
    rec("18 OCR 两遍·确认", ok,
        "差异 %d 格 → 回显第3行第2列 → 改 4.50 → 剩余低置信 %s"
        % (len(conflicts), t.get("lows")))


def _build_args(out_dir, body, handwrite):
    args = ["--materials", MATERIALS, "--out", out_dir, "--body", body,
            "--title", "单臂电桥实验", "--name", "单臂电桥实验", "--render",
            "--template", os.path.join(MATERIALS, "实验报告模板.docx")]
    if handwrite:
        args.append("--handwrite")
    return args


def step_pipeline_resume(tmp, body, handwrite):
    """断点缓存：同命令二跑全跳过；--only style 只重跑体检，其余仍跳过。"""
    out = os.path.join(tmp, "build")
    args = _build_args(out, body, handwrite)
    rc, so, se = run("pipeline.py", args, timeout=600)
    j = json_of(so) or {}
    sk = set(j.get("skipped") or [])
    need = {"outline", "build", "style", "pack"}
    ok1 = rc == 0 and need <= sk
    rc2, so2, se2 = run("pipeline.py", args + ["--only", "style"], timeout=600)
    j2 = json_of(so2) or {}
    sk2 = set(j2.get("skipped") or [])
    ok2 = (rc2 == 0 and "build" in sk2 and "pack" in sk2
           and "style" not in sk2)
    ok = ok1 and ok2 and os.path.exists(os.path.join(out, "pipeline_state.json"))
    detail = "二跑跳过 %s" % ("/".join(sorted(sk & need)) or "无")
    if not ok2:
        detail += "；--only style 后跳过 %s" % ("/".join(sorted(sk2)) or "无")
    rec("19 流水线·断点跳过", ok, detail)


def step_omml_formula(tmp):
    """公式必须是原生 OMML：docx 里无公式图片；Word 导出的 PDF 能提取公式文字。"""
    import zipfile
    out = os.path.join(tmp, "omml_verify")
    md = os.path.join(tmp, "omml_verify.md")
    open(md, "w", encoding="utf-8").write(
        "# 公式验收\n\n"
        "[FORMULA] R_x=\\frac{U}{I}\n\n"
        "[FORMULA] U_r=\\left|\\frac{207.6-200}{200}\\right|\\times100\\%=3.8\\%\n\n"
        "[FORMULA] \\sum_{i=1}^{n} x_i\n\n"
        "[FORMULA] \\begin{cases} a & x>0 \\\\ b & x\\le 0 \\end{cases}\n")
    rc, so, se = run("build.py", [md, "--out", out, "--name", "omml_report", "--no-pdf"])
    docx = os.path.join(out, "omml_report.docx")
    if rc != 0 or not os.path.exists(docx):
        rec("20 OMML 原生公式", False, "build rc=%d %s" % (rc, (se or so).strip()[:100]))
        return
    with zipfile.ZipFile(docx) as z:
        xml = z.read("word/document.xml").decode("utf-8", "replace")
        media = [n for n in z.namelist() if n.startswith("word/media/")]
    n = xml.count("<m:oMathPara>") + xml.count("<m:oMathPara ")
    ok = n >= 4 and not media and all(t in xml for t in ("<m:f>", "<m:nary>", "<m:eqArr>"))
    detail = "%d 条 OMML，公式图片 %d 张" % (n, len(media))
    if ok:
        try:
            import engine as E
            E.bootstrap()
            from core.word_pdf_export import word_available
        except Exception:
            word_available = lambda: False
        if word_available():
            pdf = os.path.join(out, "omml_report.pdf")
            rc2, so2, se2 = run("reexport.py", [docx, "--pdf", pdf])
            if rc2 == 0 and os.path.exists(pdf):
                import fitz
                with fitz.open(pdf) as d:
                    txt = "".join(p.get_text() for p in d)
                ok = "207.6" in txt and "3.8" in txt
                detail += "，Word 导 PDF %s" % ("渲染正常" if ok else "读不到公式文字")
            else:
                ok = False
                detail += "，Word 导 PDF 失败"
        else:
            detail += "，本机无 Word COM 跳过 PDF 渲染核对"
    rec("20 OMML 原生公式", ok, detail)


def step_reexport(tmp, j):
    """已有 docx：重套模板 + 更新目录域 + 重导 PDF，备份不污染交付目录。"""
    docx = (j or {}).get("docx")
    template = os.path.join(MATERIALS, "实验报告模板.docx")
    if not docx or not os.path.exists(docx) or not os.path.exists(template):
        skip("21 已有docx重导", "缺少上一步 docx 或模板")
        return
    d = os.path.dirname(docx)
    pdf = os.path.join(d, "重导出验收.pdf")
    rc, so, se = run("reexport.py", [docx, "--template", template, "--pdf", pdf])
    r = json_of(so) or {}
    out_dirty = [f for f in os.listdir(d) if ".bak" in f.lower()]
    bak = r.get("backup") or ""
    work_root = os.path.join(os.path.dirname(d), "_work")
    ok = (rc == 0 and os.path.exists(pdf) and (r.get("pages") or 0) > 0
          and r.get("style_applied") and not out_dirty
          and os.path.abspath(bak).startswith(os.path.abspath(work_root)))
    rec("21 已有docx重导", ok,
        "重套样式 body=%s，重导 %s 页，备份%s，交付目录%s"
        % ((r.get("style_applied") or {}).get("body"), r.get("pages"),
           "在 _work" if os.path.abspath(bak).startswith(os.path.abspath(work_root)) else "位置不对",
           "干净" if not out_dirty else "有残留"))


def step_host_adapters(tmp):
    """跨宿主目录 + install.ps1 真装到临时目录（字体/语料/自测产物不得被复制）。"""
    import doctor
    bad = []
    for host in ("workbuddy", "codex", "dsh", "agents"):
        hi = doctor.host_info(host)
        if not hi or not hi["skill_dir"] or not hi["font_dir"]:
            bad.append(host)
    hi = doctor.host_info("dsh", os.path.join(tmp, "proj"))
    if hi["scope"] != "project":
        bad.append("dsh-project")
    if bad:
        rec("22 跨宿主安装", False, "宿主信息不对：%s" % "、".join(bad))
        return
    script = os.path.join(ROOT, "install.ps1")
    raw = open(script, "rb").read()
    if not raw.startswith(b"\xef\xbb\xbf") or b"\r\n" not in raw:
        rec("22 跨宿主安装", False, "install.ps1 不是 UTF-8 BOM + CRLF（PS 5.1 会乱码）")
        return
    dest = os.path.join(tmp, "installed")
    p = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
         "-File", script, "-TargetDir", dest],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
        timeout=180)
    need = ("SKILL.md", r"engine\core\omml.py", r"scripts\reexport.py",
            r"references\host-adapters.md", r"scripts\doctor.py")
    miss = [x for x in need if not os.path.exists(os.path.join(dest, x))]
    leaked = [x for x in ("字体", "corpus", "_t2") if os.path.exists(os.path.join(dest, x))]
    fdir = os.path.join(dest, "engine", "字体")
    # 安装脚本会主动建一个空的 engine\字体 目录提示用户放字体；不能把字体文件复制过去
    if os.path.isdir(fdir) and any(f.lower().endswith((".ttf", ".otf"))
                                  for f in os.listdir(fdir)):
        leaked.append(r"engine\字体 字体文件")
    ok = not miss and not leaked
    rec("22 跨宿主安装", ok,
        "临时安装 %s；缺 %s；不该复制却带入 %s"
        % ("成功" if not miss else "不完整", "、".join(miss) or "无", "、".join(leaked) or "无"))


def preflight():
    """先报用的是哪个解释器、缺哪些硬依赖。

    跑错解释器（比如系统里装了三个 python）会让十几步一起红，最后还得一个个查，
    不如开头一句说清楚。
    """
    miss = []
    for m in ("docx", "matplotlib", "fitz", "reportlab"):
        try:
            __import__(m)
        except Exception:
            miss.append(m)
    print("   解释器：%s" % PY)
    try:
        import office
        print("   办公引擎：%s" % office.which_engine())
    except Exception as e:
        print("   办公引擎：探测失败（%s）" % e)
    if miss:
        print("   缺依赖：%s —— 这些环节会红，换装齐依赖的解释器跑" % "、".join(miss))
    return miss


def main(argv=None):
    ap = argparse.ArgumentParser(description="全环节验证")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--no-handwrite", action="store_true")
    ap.add_argument("--keep", action="store_true")
    args = ap.parse_args(argv)

    tmp = tempfile.mkdtemp(prefix="labreport_verify_")
    body = os.path.join(tmp, "正文.md")
    open(body, "w", encoding="utf-8").write(BODY)

    print("== 全环节验证（%s）==" % ROOT)
    miss = preflight()
    print("   临时目录：%s\n" % tmp)
    handwrite = not args.no_handwrite and "reportlab" not in miss
    try:
        step_env()
        guide = step_office(tmp)
        step_outline(tmp, guide)
        if os.path.isdir(MATERIALS):
            step_intake(tmp)
        else:
            skip("3 材料分类", "无 _t2/材料")
        step_datasheet(tmp)
        step_analyze(tmp)
        step_image_prep(tmp)
        step_slx(tmp)

        j = None
        if os.path.isdir(MATERIALS):
            step_pipeline_prep(tmp)
            j = step_pipeline_build(tmp, body, handwrite=handwrite)
            if not handwrite and not args.no_handwrite:
                skip("9b 手写体", "解释器缺 reportlab，跳过手写体检查")
            step_delivery_clean(j)
            step_consistency(j)
            step_negative_gate(tmp, j)
        else:
            for s in ("8 流水线·备料", "9 流水线·出稿", "10 交付目录",
                      "11 口径一致", "12 负例·缺图拦截", "13 负例·脏目录"):
                skip(s, "无 _t2/材料")
        step_suites()
        step_cold_start(tmp)
        step_fit_provenance(tmp)
        step_ocr_confirm(tmp)
        if os.path.isdir(MATERIALS):
            step_pipeline_resume(tmp, body, handwrite)
        else:
            skip("19 流水线·断点跳过", "无 _t2/材料")
        step_omml_formula(tmp)
        step_reexport(tmp, j)
        step_host_adapters(tmp)
    finally:
        if args.keep:
            print("\n保留临时目录：%s" % tmp)
        else:
            shutil.rmtree(tmp, ignore_errors=True)

    fail = [r for r in ROWS if not r["ok"]]
    skipn = [r for r in ROWS if r["level"] == "SKIP"]
    print("\n结果：%d 通过，%d 失败，%d 跳过"
          % (len(ROWS) - len(fail) - len(skipn), len(fail), len(skipn)))
    if fail:
        print("失败项：")
        for r in fail:
            print("  · %s —— %s" % (r["step"], r["detail"]))
    if args.json:
        print(json.dumps(ROWS, ensure_ascii=False, indent=1))
    return 1 if fail else 0


if __name__ == "__main__":
    raise SystemExit(main())
