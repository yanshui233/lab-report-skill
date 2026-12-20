# -*- coding: utf-8 -*-
"""环境自检：跑报告之前先确认「这台机器到底能不能出活」。

用法：
    python scripts/doctor.py
    python scripts/doctor.py --json
    python scripts/doctor.py --fix-plan          # 只打印要交给用户的安装清单

检查项：
    1) Python 版本与平台
    2) 依赖模块（必需 / 条件必需 / 可选），缺什么给什么命令
    3) 手写字体（中文字写体 + 拉丁手写体），缺失时给下载与放置路径
    4) 办公引擎（Word / WPS / LibreOffice）—— 导 PDF、转 .doc 靠它
    5) config.json 与 API Key（可选，只影响引擎自带的 AI 功能）
    6) 语料基线（style_check 要用）

原则：**只诊断，不安装**。
    缺包缺字体时输出「请用户执行」的命令，绝不自己 pip install / 建 venv / 下字体。
    智能体擅自装环境会把用户的机器搞乱，也会掩盖打包缺陷——缺的东西应该由
    开发侧补进 requirements.txt / 安装说明，由用户决定装不装。
"""

import argparse
import json
import os
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)                    # skills/lab-report
ENGINE = os.path.join(ROOT, "engine")
FONT_DIR_DEFAULT = os.path.join(ENGINE, "字体")
CORPUS_PROFILE = os.path.join(ROOT, "corpus", "style_profile.json")
CONFIG_PATH = os.path.join(ENGINE, "config.json")

# (模块名, 用途, 必需?, pip 包名)
DEPS = [
    ("PIL",              "插图预处理 / 图片尺寸",        True,  "pillow"),
    ("numpy",            "数据处理与拟合",                True,  "numpy"),
    ("docx",             "生成 Word",                     True,  "python-docx"),
    ("matplotlib",       "画曲线/散点/流程",              True,  "matplotlib"),
    ("reportlab",        "手写体 PDF",                    True,  "reportlab"),
    ("fitz",             "PDF 校验与逐页出图",            True,  "pymupdf"),
    ("openpyxl",         "读 .xlsx 数据表",               False, "openpyxl"),
    ("cv2",              "图像方向/裁剪增强",             False, "opencv-python"),
    ("win32com.client",  "Word 更新目录 + 导 PDF",        False, "pywin32"),
]

FONTS = [
    ("李国夫手写体.ttf", "中文手写主字体", True),
    ("手写_拉丁.ttf",    "拉丁字母手写体（F/V/mV 等）", True),
    ("李国夫_变体_v2_1.ttf", "手写变体（可选，增加自然度）", False),
    ("李国夫_变体_v2_2.ttf", "手写变体（可选）", False),
    ("李国夫_变体_v2_3.ttf", "手写变体（可选）", False),
]


# 宿主目录约定：不同 agent 扫描技能的位置不一样，安装/排障时按宿主给出
# 真实路径。dsh 和通用 agents 还支持项目级目录（装在项目里随仓库走）。
HOSTS = {
    "workbuddy": {"label": "WorkBuddy", "user": (".workbuddy", "skills", "lab-report"),
                  "project": None},
    "codex": {"label": "Codex", "user": (".codex", "skills", "lab-report"),
              "project": None},
    "dsh": {"label": "dsh", "user": (".dsh", "skills", "lab-report"),
            "project": (".dsh", "skills", "lab-report")},
    "agents": {"label": "通用 agents", "user": (".agents", "skills", "lab-report"),
               "project": (".agents", "skills", "lab-report")},
}


def host_info(host, project_dir=None):
    """返回宿主技能目录、字体目录、安装命令；宿主名不合法返回 None。"""
    meta = HOSTS.get(host or "")
    if not meta:
        return None
    if project_dir and meta.get("project"):
        skill_dir = os.path.join(os.path.abspath(project_dir), *meta["project"])
        scope = "project"
    else:
        skill_dir = os.path.join(os.path.expanduser("~"), *meta["user"])
        scope = "user"
    cmd = "powershell -ExecutionPolicy Bypass -File .\\install.ps1 -Target %s" % host
    if scope == "project":
        cmd += ' -ProjectDir "%s"' % os.path.abspath(project_dir)
    return {
        "host": host, "label": meta["label"], "scope": scope,
        "skill_dir": skill_dir, "skill_md": os.path.join(skill_dir, "SKILL.md"),
        "font_dir": os.path.join(skill_dir, "engine", "字体"),
        "running_copy": ROOT, "install_cmd": cmd,
    }


# ---------------------------------------------------------------- 检查

def _font_dir():
    env = os.environ.get("ZG_FONT_DIR")
    if env and os.path.isdir(env) and any(
            f.lower().endswith(".ttf") for f in os.listdir(env)):
        return env, "环境变量 ZG_FONT_DIR"
    for c in (os.path.join(ENGINE, "字体"), os.path.join(ROOT, "字体")):
        if os.path.isdir(c) and any(f.lower().endswith(".ttf") for f in os.listdir(c)):
            return c, "技能自带 engine/字体"
    return FONT_DIR_DEFAULT, "默认位置（目录不存在）"


def check_python():
    ok = sys.version_info >= (3, 9)
    return {
        "ok": ok,
        "version": "%d.%d.%d" % sys.version_info[:3],
        "platform": sys.platform,
        "exe": sys.executable,
        "note": "" if ok else "需要 Python 3.9 以上",
    }


def check_deps():
    items = []
    for mod, why, required, pkg in DEPS:
        try:
            m = __import__(mod)
            ver = getattr(m, "__version__", "")
            if mod == "win32com.client":
                ver = ""
            items.append({"mod": mod, "why": why, "required": required,
                          "pkg": pkg, "ok": True, "version": str(ver)})
        except Exception as e:
            items.append({"mod": mod, "why": why, "required": required,
                          "pkg": pkg, "ok": False, "error": type(e).__name__})
    missing_required = [i for i in items if not i["ok"] and i["required"]]
    missing_optional = [i for i in items if not i["ok"] and not i["required"]]
    return {"ok": not missing_required, "items": items,
            "missing_required": missing_required,
            "missing_optional": missing_optional}


def check_fonts():
    d, src = _font_dir()
    items = []
    for fn, why, required in FONTS:
        p = os.path.join(d, fn)
        exists = os.path.isfile(p)
        items.append({"file": fn, "why": why, "required": required,
                      "ok": exists, "path": p,
                      "size_mb": round(os.path.getsize(p) / 1048576.0, 1) if exists else 0})
    missing = [i for i in items if not i["ok"] and i["required"]]
    return {"ok": not missing, "dir": d, "dir_source": src,
            "items": items, "missing": missing}


def check_office():
    """办公引擎：导 PDF 和转 .doc 都要用。"""
    word = False
    progid = ""
    if sys.platform == "win32":
        try:
            import winreg
            for pid, label in (("Word.Application", "Microsoft Word"),
                               ("KWPS.Application", "WPS Office")):
                try:
                    with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, pid + r"\CLSID"):
                        word = True
                        progid = label
                        break
                except OSError:
                    continue
        except ImportError:
            pass
    soffice = ""
    try:
        sys.path.insert(0, HERE)
        import office
        soffice = office.find_soffice() or ""
    except Exception:
        soffice = shutil.which("soffice") or ""
    return {"ok": bool(word or soffice), "word": word, "progid": progid,
            "soffice": soffice}


def check_config():
    if not os.path.exists(CONFIG_PATH):
        return {"ok": True, "exists": False, "path": CONFIG_PATH,
                "note": "没有 config.json；对话式写作不需要它，"
                        "只有用引擎自带 AI 生成/识图时才需要"}
    try:
        with open(CONFIG_PATH, encoding="utf-8") as f:
            cfg = json.load(f)
    except Exception as e:
        return {"ok": False, "exists": True, "path": CONFIG_PATH,
                "note": "config.json 解析失败：%s" % e}
    keys = {}
    for k in ("deepseek_api_key", "qwen_api_key"):
        v = (cfg.get(k) or "").strip()
        keys[k] = ("已配置(…%s)" % v[-4:]) if len(v) >= 8 else ("空" if not v else "过短")
    return {"ok": True, "exists": True, "path": CONFIG_PATH, "keys": keys,
            "model": cfg.get("deepseek_model", ""), "note": ""}


def check_corpus():
    ok = os.path.isfile(CORPUS_PROFILE)
    size = round(os.path.getsize(CORPUS_PROFILE) / 1024.0, 1) if ok else 0
    return {"ok": ok, "path": CORPUS_PROFILE, "size_kb": size,
            "note": "" if ok else "缺少语料基线；style_check 会退化为粗略体检"}


def run_all(host=None, project_dir=None):
    py = check_python()
    deps = check_deps()
    fonts = check_fonts()
    office = check_office()
    cfg = check_config()
    corpus = check_corpus()
    hard = []
    if not py["ok"]:
        hard.append("Python 版本")
    if not deps["ok"]:
        hard.append("必需依赖")
    if not fonts["ok"]:
        hard.append("手写字体")
    if not office["ok"]:
        hard.append("办公引擎")
    return {"python": py, "deps": deps, "fonts": fonts, "office": office,
            "config": cfg, "corpus": corpus,
            "host": host_info(host, project_dir),
            "ready": not hard, "blocking": hard}


# ---------------------------------------------------------------- 输出

def _mark(ok, required=True):
    if ok:
        return "[ok]  "
    return "[缺]  " if required else "[可选]"


def render(res):
    L = []
    h = res.get("host")
    if h:
        L.append("== 宿主：%s（%s级） ==" % (h["label"], "用户" if h["scope"] == "user" else "项目"))
        L.append("  技能目录：%s" % h["skill_dir"])
        L.append("  字体目录：%s" % h["font_dir"])
        L.append("  引导文件：%s%s" % (h["skill_md"],
                                      "" if os.path.exists(h["skill_md"]) else "（还没安装）"))
        if os.path.abspath(h["running_copy"]) != os.path.abspath(h["skill_dir"]):
            L.append("  当前运行副本：%s" % h["running_copy"])
        L.append("  安装命令：%s" % h["install_cmd"])
        L.append("  调用规则：在技能目录下执行 python scripts\\...（详见 references/host-adapters.md）")
        L.append("")

    py = res["python"]
    L.append("== 运行环境 ==")
    L.append("  %s Python %s  (%s)" % (_mark(py["ok"]), py["version"], py["platform"]))
    L.append("        解释器：%s" % py["exe"])
    if py.get("note"):
        L.append("        ! %s" % py["note"])

    deps = res["deps"]
    L.append("\n== 依赖 ==")
    for i in deps["items"]:
        ver = (" v" + i["version"]) if i.get("version") else ""
        L.append("  %s%-16s %s%s" % (_mark(i["ok"], i["required"]), i["mod"], i["why"], ver))

    f = res["fonts"]
    L.append("\n== 手写字体 ==")
    L.append("        目录：%s（%s）" % (f["dir"], f["dir_source"]))
    for i in f["items"]:
        extra = (" %.1f MB" % i["size_mb"]) if i["ok"] else ""
        L.append("  %s%-22s %s%s" % (_mark(i["ok"], i["required"]), i["file"], i["why"], extra))

    o = res["office"]
    L.append("\n== 办公引擎（导 PDF / 转 .doc 用） ==")
    L.append("  %sMicrosoft Word / WPS：%s" % (_mark(o["word"]), o["progid"] or "未安装"))
    L.append("  %sLibreOffice：%s" % (_mark(bool(o["soffice"]), False),
                                      o["soffice"] or "未安装（可选，Word 缺位时兜底）"))

    c = res["config"]
    L.append("\n== 配置 ==")
    if c["exists"] and c.get("keys"):
        L.append("  [ok]  %s" % c["path"])
        for k, v in c["keys"].items():
            L.append("        %s：%s" % (k, v))
        if c.get("model"):
            L.append("        模型：%s" % c["model"])
    else:
        L.append("  [可选] %s" % c.get("note"))

    cp = res["corpus"]
    L.append("\n== 语料基线 ==")
    L.append("  %s%s%s" % (_mark(cp["ok"], False), cp["path"],
                           (" (%.1f KB)" % cp["size_kb"]) if cp["ok"] else ""))

    # 结论
    L.append("\n== 结论 ==")
    if res["ready"]:
        L.append("  可以出活。")
    else:
        L.append("  还缺：%s —— 下面这些命令请交给用户执行，不要自己装。" % "、".join(res["blocking"]))
    L.extend(render_plan(res))
    return "\n".join(L)


def render_plan(res):
    """要用户执行的命令清单。doctor 只输出，不执行。"""
    L = []
    miss = [i["pkg"] for i in res["deps"]["missing_required"]]
    opt = [i["pkg"] for i in res["deps"]["missing_optional"]]
    if miss or opt:
        L.append("\n  # 依赖（必需）")
        if miss:
            L.append("  %s -m pip install %s" % (sys.executable, " ".join(miss)))
        else:
            L.append("  已齐全。")
        if opt:
            L.append("  # 可选增强：%s" % "、".join(opt))
            L.append("  %s -m pip install %s" % (sys.executable, " ".join(opt)))
    f = res["fonts"]
    if f["missing"]:
        L.append("\n  # 手写字体：把下列文件放到 %s" % f["dir"])
        for i in f["missing"]:
            L.append("  #   %s   （%s）" % (i["file"], i["why"]))
        L.append("  # 也可放任意目录后设环境变量：setx ZG_FONT_DIR \"D:\\fonts\"")
    if not res["office"]["ok"]:
        L.append("\n  # 办公引擎：装 Microsoft Word 或 WPS，或 LibreOffice（免费）")
        L.append("  #   https://www.libreoffice.org/download/")
    return L


def main(argv=None):
    ap = argparse.ArgumentParser(description="环境自检（只诊断，不安装）")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--fix-plan", action="store_true", help="只打印给用户的安装清单")
    ap.add_argument("--host", choices=sorted(HOSTS), default=None,
                    help="按指定 agent 宿主输出技能/字体目录与安装命令")
    ap.add_argument("--project-dir", default=None,
                    help="配合 --host dsh|agents：输出项目级技能目录")
    args = ap.parse_args(argv)

    res = run_all(host=args.host, project_dir=args.project_dir)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=1))
    elif args.fix_plan:
        print("\n".join(render_plan(res)).strip())
    else:
        print(render(res))
    return 0 if res["ready"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
