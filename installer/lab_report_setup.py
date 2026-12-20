# -*- coding: utf-8 -*-
"""lab-report 一键安装向导（Windows）

图形界面（双击 exe）：
    lab-report-setup.exe

命令行 / 自动化（源码运行时等价）：
    lab-report-setup.exe --check [--json]            # 只检查环境
    lab-report-setup.exe --silent --targets workbuddy,agents
    lab-report-setup.exe --silent --dir D:\\tools\\lab-report
    lab-report-setup.exe --silent --targets workbuddy --install-deps
    lab-report-setup.exe --selftest                   # 只构建界面再销毁

设计要点：
    - 纯标准库（tkinter 只在 GUI 路径用）；skill 文件打包在 exe 里（PyInstaller
      --add-data），安装全程离线。
    - 升级只覆盖代码文件：保留目标里已有的 engine\\字体、config.json、语料、作业包。
    - 不自动装依赖：缺的列出来，由用户点「一键安装缺失依赖」确认后才 pip install。
"""

import argparse
import json
import os
import queue
import shutil
import subprocess
import sys
import threading

VERSION = "0.6.0"
APP = "lab-report 安装向导"

# (key, 显示名, 相对用户目录的技能目录)
HOSTS = [
    ("workbuddy", "WorkBuddy", (".workbuddy", "skills", "lab-report")),
    ("codex", "Codex", (".codex", "skills", "lab-report")),
    ("dsh", "dsh", (".dsh", "skills", "lab-report")),
    ("agents", "通用 agents", (".agents", "skills", "lab-report")),
]
HOST_KEYS = [h[0] for h in HOSTS]

EXCLUDE_DIRS = {
    "__pycache__", ".git", "_work", "corpus", "_t", "_t2", "_tp", "_figures",
    "dist", "build", ".venv", "installer",
}
EXCLUDE_FILE_SUFFIX = (".pyc", ".bak", ".zip", ".log")

# 模块名 -> (pip 包名, 是否必需)
DEP_MODULES = [
    ("docx", "python-docx", True),
    ("matplotlib", "matplotlib", True),
    ("reportlab", "reportlab", True),
    ("fitz", "PyMuPDF", True),
    ("PIL", "pillow", True),
    ("numpy", "numpy", True),
    ("openpyxl", "openpyxl", True),
    ("win32com", "pywin32", True),
    ("openai", "openai", False),
    ("duckduckgo_search", "duckduckgo-search", False),
]

NO_WINDOW = 0x08000000 if os.name == "nt" else 0


# ---------------------------------------------------------------- 路径 / 复制

def home_dir():
    return os.path.expanduser("~")


def host_dir(key, home=None):
    home = home or home_dir()
    for k, _label, rel in HOSTS:
        if k == key:
            return os.path.join(home, *rel)
    raise KeyError(key)


def host_detected(key, home=None):
    home = home or home_dir()
    for k, _label, rel in HOSTS:
        if k == key:
            return os.path.isdir(os.path.join(home, rel[0]))
    return False


def host_skill_exists(key, home=None):
    return os.path.isfile(os.path.join(host_dir(key, home), "SKILL.md"))


def resource_dir():
    """内置 skill 文件的位置：PyInstaller 解包目录，或源码仓库根目录。"""
    base = getattr(sys, "_MEIPASS", None)
    if base:
        cand = os.path.join(base, "lab-report")
        if os.path.isfile(os.path.join(cand, "SKILL.md")):
            return cand
    here = os.path.dirname(os.path.abspath(__file__))
    cand = os.path.dirname(here)
    if os.path.isfile(os.path.join(cand, "SKILL.md")):
        return cand
    raise RuntimeError("找不到内置的 skill 文件（SKILL.md）")


def _skip_dir(rel_posix, name):
    if name in EXCLUDE_DIRS:
        return True
    if rel_posix == "" and name == "installer":
        return True
    if rel_posix == "engine" and name == "字体":
        return True
    return False


def copy_skill(src, dst, log=None):
    """把 skill 复制到目标目录（只增改不删）。返回 (文件数, 目标已有字体数)。"""
    src = os.path.abspath(src)
    dst = os.path.abspath(dst)
    if src.lower() == dst.lower():
        raise RuntimeError("源目录与目标相同：%s" % dst)
    os.makedirs(dst, exist_ok=True)
    n = 0
    for dp, dn, fn in os.walk(src):
        rel = os.path.relpath(dp, src)
        rel_posix = "" if rel == "." else rel.replace("\\", "/")
        dn[:] = sorted(d for d in dn if not _skip_dir(rel_posix, d))
        target_dir = dst if rel == "." else os.path.join(dst, rel)
        os.makedirs(target_dir, exist_ok=True)
        for f in fn:
            if f.lower().endswith(EXCLUDE_FILE_SUFFIX):
                continue
            shutil.copy2(os.path.join(dp, f), os.path.join(target_dir, f))
            n += 1
    font_dir = os.path.join(dst, "engine", "字体")
    os.makedirs(font_dir, exist_ok=True)
    fonts = [f for f in os.listdir(font_dir)
             if f.lower().endswith((".ttf", ".otf", ".ttc"))]
    if log:
        log("已复制 %d 个文件 → %s" % (n, dst))
        log("  字体目录：%s（现有 %d 个字体文件，不会被覆盖）" % (font_dir, len(fonts)))
    return n, len(fonts)


def install_to(src, targets, log=None):
    results = []
    for key, dst in targets:
        try:
            n, nf = copy_skill(src, dst, log=log)
            results.append({"target": key, "dir": dst, "ok": True, "files": n, "fonts": nf})
        except Exception as ex:
            results.append({"target": key, "dir": dst, "ok": False, "error": str(ex)})
            if log:
                log("FAILED [%s] %s：%s" % (key, dst, ex))
    return results


# ---------------------------------------------------------------- 环境检查

def _run(cmd, timeout=30):
    return subprocess.run(
        cmd, capture_output=True, text=True, encoding="utf-8", errors="replace",
        timeout=timeout, creationflags=NO_WINDOW,
    )


def find_python():
    """找一个 >=3.10 的 Python，返回 {cmd, version, exe} 或 None。"""
    candidates = []
    seen = set()

    def add(args):
        key = tuple(args)
        if key not in seen:
            seen.add(key)
            candidates.append(args)

    for name in ("python", "python3"):
        p = shutil.which(name)
        if p:
            add([p])
    p = shutil.which("py")
    if p:
        add([p, "-3"])
    import glob
    pats = [
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Python", "Python3*", "python.exe"),
        r"C:\Python3*\python.exe",
        r"D:\Python3*\python.exe",
    ]
    for pat in pats:
        try:
            for x in sorted(glob.glob(pat), reverse=True):
                add([x])
        except Exception:
            pass

    for args in candidates:
        try:
            r = _run(args + ["-c", "import sys;print('%d.%d.%d' % sys.version_info[:3]);print(sys.executable)"], timeout=15)
        except Exception:
            continue
        if r.returncode != 0:
            continue
        lines = [x.strip() for x in r.stdout.splitlines() if x.strip()]
        if len(lines) < 2:
            continue
        ver = lines[0]
        try:
            major, minor = [int(x) for x in ver.split(".")[:2]]
        except Exception:
            continue
        if (major, minor) >= (3, 10):
            return {"cmd": args, "version": ver, "exe": lines[-1]}
    return None


def check_deps(py):
    """返回 ({"missing_required": [...], "missing_optional": [...]}, err)。"""
    mods = [m for m, _p, _r in DEP_MODULES]
    code = (
        "import importlib.util, json, sys\n"
        "miss = []\n"
        "for m in sys.argv[1:]:\n"
        "    try:\n"
        "        if importlib.util.find_spec(m) is None:\n"
        "            miss.append(m)\n"
        "    except Exception:\n"
        "        miss.append(m)\n"
        "print(json.dumps(miss))\n"
    )
    try:
        r = _run(py["cmd"] + ["-c", code] + mods, timeout=90)
    except Exception as ex:
        return None, str(ex)
    if r.returncode != 0:
        return None, (r.stderr or r.stdout or "").strip()[:300]
    try:
        missing = json.loads(r.stdout.strip().splitlines()[-1])
    except Exception:
        return None, r.stdout[:300]
    pkg = {m: p for m, p, _r in DEP_MODULES}
    req_flag = {m: r0 for m, _p, r0 in DEP_MODULES}
    req = [pkg[m] for m in missing if req_flag.get(m)]
    opt = [pkg[m] for m in missing if not req_flag.get(m)]
    return {"missing_required": req, "missing_optional": opt}, ""


def has_progid(name):
    try:
        import winreg
    except Exception:
        return False
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, name):
            return True
    except OSError:
        return False


def check_environment(target_dirs=None, src_dir=None):
    src_dir = src_dir or resource_dir()
    res = {
        "version": VERSION,
        "python": None,
        "deps": None,
        "word": False,
        "wps": False,
        "libreoffice": False,
        "fonts": {},
        "ocr_key": False,
        "errors": [],
    }
    py = find_python()
    if py is None:
        res["errors"].append("没找到 Python 3.10+：请先安装 Python，并勾选 Add python.exe to PATH")
    else:
        res["python"] = {"version": py["version"], "exe": py["exe"], "cmd": py["cmd"]}
        deps, err = check_deps(py)
        if deps is None:
            res["errors"].append("依赖检查失败：" + err)
        else:
            res["deps"] = deps

    res["word"] = has_progid("Word.Application")
    res["wps"] = any(has_progid(x) for x in ("KWPS.Application", "kwps.Application", "wps.Application"))
    res["libreoffice"] = bool(shutil.which("soffice"))

    font_dirs = []
    env_font = os.environ.get("ZG_FONT_DIR")
    if env_font:
        font_dirs.append(env_font)
    for d in (target_dirs or []):
        font_dirs.append(os.path.join(d, "engine", "字体"))
    font_dirs.append(os.path.join(src_dir, "engine", "字体"))
    for d in font_dirs:
        try:
            files = os.listdir(d) if os.path.isdir(d) else []
        except OSError:
            files = []
        res["fonts"][d] = {
            "cn": any("李国夫" in f for f in files),
            "latin": any("拉丁" in f for f in files),
        }

    for d in [src_dir] + list(target_dirs or []):
        p = os.path.join(d, "engine", "config.json")
        if os.path.isfile(p):
            try:
                with open(p, encoding="utf-8") as f:
                    cfg = json.load(f)
            except Exception:
                cfg = {}
            if cfg.get("deepseek_api_key") or cfg.get("qwen_api_key"):
                res["ocr_key"] = True
                break
    return res


def format_env_text(env):
    """把检查结果排成多行文本（前缀用 ASCII 兼容写法，GBK 控制台也不会炸）。"""
    lines = []
    py = env.get("python")
    if py:
        lines.append("[ok] Python %s  (%s)" % (py["version"], py["exe"]))
    else:
        lines.append("[缺] 没找到 Python 3.10+：先安装 Python（勾选 Add python.exe to PATH），再点「重新检查」")

    deps = env.get("deps")
    if deps is None:
        lines.append("[!] 依赖检查未完成" + ("：" + "；".join(env.get("errors") or []) if env.get("errors") else ""))
    else:
        miss_req = deps.get("missing_required") or []
        miss_opt = deps.get("missing_optional") or []
        if not miss_req and not miss_opt:
            lines.append("[ok] Python 依赖齐全（python-docx / matplotlib / reportlab / PyMuPDF / pillow / numpy / openpyxl / pywin32 等）")
        else:
            if miss_req:
                lines.append("[缺] 必需依赖：%s" % "、".join(miss_req))
            if miss_opt:
                lines.append("· 可选依赖未装：%s（不影响出印刷稿；联网核规范或引擎自带 AI 才用）" % "、".join(miss_opt))
            if miss_req:
                lines.append("   可点「一键安装缺失依赖（pip）」，或自己执行：")
                lines.append("   python -m pip install %s" % " ".join(miss_req))

    if env.get("word"):
        lines.append("[ok] 检测到 Microsoft Word（导 PDF / 更新目录可用）")
    elif env.get("wps"):
        lines.append("[ok] 检测到 WPS（同名接口可导 PDF；不成功再装 Word）")
    elif env.get("libreoffice"):
        lines.append("· 检测到 LibreOffice（可转 .doc；导 PDF / 更新目录建议装 Word 或 WPS）")
    else:
        lines.append("[!] 没检测到 Word / WPS：导 PDF 与更新目录需要 Word（或 WPS）；DOCX 本身不受影响")

    fonts = env.get("fonts") or {}
    cn = any(v.get("cn") for v in fonts.values())
    latin = any(v.get("latin") for v in fonts.values())
    if cn and latin:
        lines.append("[ok] 手写字体已就位")
    else:
        lines.append("· 手写字体未齐（中文：%s，拉丁：%s）——只影响手写体 PDF，可选"
                     % ("有" if cn else "缺", "有" if latin else "缺"))
        for d, v in fonts.items():
            if not (v.get("cn") or v.get("latin")):
                lines.append("   字体放到：%s  （李国夫手写体.ttf / 手写_拉丁.ttf）" % d)
                break

    if env.get("ocr_key"):
        lines.append("[ok] 识图 API Key 已配置（可选）")
    else:
        lines.append("· 未配置识图 API Key（可选；只有脚本自带 OCR 才要 engine\\config.json 填 deepseek_api_key / qwen_api_key）")

    for e in env.get("errors") or []:
        if e.startswith("没找到 Python") or e.startswith("依赖检查失败"):
            continue
        lines.append("[!] " + e)
    return "\n".join(lines)


def pip_install(py_cmd, packages, log=None):
    if not packages:
        return 0
    cmd = py_cmd + ["-m", "pip", "install", "--disable-pip-version-check", "--no-input"] + list(packages)
    p = subprocess.Popen(
        cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
        encoding="utf-8", errors="replace", creationflags=NO_WINDOW,
    )
    for line in p.stdout:
        line = line.rstrip()
        if line and log:
            log(line)
    return p.wait()


# ---------------------------------------------------------------- GUI

def run_gui(src, selftest=False):
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    if os.name == "nt":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass

    root = tk.Tk()
    root.title("%s v%s" % (APP, VERSION))
    root.geometry("820x680")
    root.minsize(740, 600)
    FONT = ("Microsoft YaHei UI", 10)
    FONT_TITLE = ("Microsoft YaHei UI", 16, "bold")
    FONT_H = ("Microsoft YaHei UI", 11, "bold")
    root.option_add("*Font", FONT)
    try:
        style = ttk.Style(root)
        style.theme_use("vista")
    except Exception:
        pass

    class Wizard:
        def __init__(self, root):
            self.root = root
            self.src = src
            self.q = queue.Queue()
            self.step = 0
            self.env = None
            self.env_running = False
            self.installing = False
            self.installed = False
            self.results = None
            self.target_vars = {}
            self.custom_dir = tk.StringVar(value="")
            self.frames = {}

            self._build_header()
            self.body = ttk.Frame(root, padding=(20, 14, 20, 6))
            self._build_footer()
            self.body.pack(fill="both", expand=True)

            self._build_step_target()
            self._build_step_env()
            self._build_step_install()
            self.show(0)
            self.root.protocol("WM_DELETE_WINDOW", self.close)
            self.root.after(80, self._poll)

        # --- 消息队列（worker 线程只往队列里放回调）
        def post(self, fn):
            self.q.put(fn)

        def _poll(self):
            try:
                while True:
                    fn = self.q.get_nowait()
                    try:
                        fn()
                    except Exception:
                        pass
            except queue.Empty:
                pass
            if self.root.winfo_exists():
                self.root.after(80, self._poll)

        # --- 头部 / 底部
        def _build_header(self):
            h = ttk.Frame(self.root, padding=(20, 16, 20, 10))
            h.pack(fill="x")
            ttk.Label(h, text="lab-report 作业技能 · 安装向导", font=FONT_TITLE).pack(anchor="w")
            ttk.Label(h, text="指导书 + 实验数据 + 封面模板 → 可直接交的报告 ｜ 选宿主 → 装文件 → 查环境",
                      foreground="#555").pack(anchor="w", pady=(4, 0))
            ttk.Separator(self.root).pack(fill="x")

        def _build_footer(self):
            self.footer = ttk.Frame(self.root, padding=(20, 10, 20, 16))
            self.footer.pack(fill="x", side="bottom")
            ttk.Separator(self.root).pack(fill="x", side="bottom")
            self.btn_back = ttk.Button(self.footer, text="上一步", command=self.go_back)
            self.btn_back.pack(side="left")
            self.btn_next = ttk.Button(self.footer, text="下一步 →", command=self.go_next)
            self.btn_next.pack(side="right")
            self.btn_cancel = ttk.Button(self.footer, text="退出", command=self.close)
            self.btn_cancel.pack(side="right", padx=(0, 8))
            self.foot_hint = ttk.Label(self.footer, text="", foreground="#777")
            self.foot_hint.pack(side="left", padx=(14, 0))

        # --- 第 0 步：选宿主
        def _build_step_target(self):
            f = ttk.Frame(self.body)
            self.frames[0] = f
            ttk.Label(f, text="① 装到哪个 agent？", font=FONT_H).pack(anchor="w")
            ttk.Label(f, text="勾选后重启 agent，在对话里发「作业」就会触发。已装过旧版的会原地升级，字体/配置保留。",
                      foreground="#555").pack(anchor="w", pady=(2, 10))

            box = ttk.Frame(f)
            box.pack(fill="x")
            home = home_dir()
            for key, label, _rel in HOSTS:
                d = host_dir(key, home)
                detected = host_detected(key, home)
                exists = host_skill_exists(key, home)
                var = tk.BooleanVar(value=detected or key == "workbuddy")
                self.target_vars[key] = var
                row = ttk.Frame(box)
                row.pack(fill="x", pady=4)
                ttk.Checkbutton(row, text=label, variable=var).pack(side="left")
                ttk.Label(row, text=d, foreground="#777").pack(side="left", padx=(14, 12))
                if exists:
                    state, color = "已安装，将覆盖升级", "#2e7d32"
                elif detected:
                    state, color = "检测到宿主，将新建", "#555"
                else:
                    state, color = "未检测到，仍可安装", "#999"
                ttk.Label(row, text=state, foreground=color).pack(side="left")

            ttk.Separator(f).pack(fill="x", pady=14)
            ttk.Label(f, text="自定义目录（可选；装到任意位置，如项目里的 .dsh\\skills\\lab-report）：").pack(anchor="w")
            row2 = ttk.Frame(f)
            row2.pack(fill="x", pady=(6, 0))
            ttk.Entry(row2, textvariable=self.custom_dir).pack(side="left", fill="x", expand=True)
            ttk.Button(row2, text="浏览…", command=self._browse_custom).pack(side="left", padx=(8, 0))
            ttk.Label(f, text="留空则忽略。自定义目录会与上面勾选的宿主一起安装。",
                      foreground="#777").pack(anchor="w", pady=(6, 0))

        def _browse_custom(self):
            d = filedialog.askdirectory(title="选择自定义安装目录")
            if d:
                self.custom_dir.set(d)

        # --- 第 1 步：环境检查
        def _build_step_env(self):
            f = ttk.Frame(self.body)
            self.frames[1] = f
            ttk.Label(f, text="② 环境检查", font=FONT_H).pack(anchor="w")
            ttk.Label(f, text="只诊断，不装东西；缺依赖可以点下面的按钮，由你确认后才安装。装完仍可「重新检查」。",
                      foreground="#555").pack(anchor="w", pady=(2, 8))
            self.env_text = tk.Text(f, height=15, wrap="word", relief="solid", borderwidth=1,
                                    font=FONT, padx=10, pady=8, state="disabled", background="#fafafa")
            self.env_text.pack(fill="both", expand=True)
            btns = ttk.Frame(f)
            btns.pack(fill="x", pady=(10, 0))
            self.btn_recheck = ttk.Button(btns, text="重新检查", command=self.start_env_check)
            self.btn_recheck.pack(side="left")
            self.btn_pip = ttk.Button(btns, text="一键安装缺失依赖（pip）", command=self.run_pip)
            self.btn_pip.pack(side="left", padx=(8, 0))
            self.btn_pip.state(["disabled"])
            self.env_hint = ttk.Label(btns, text="", foreground="#777")
            self.env_hint.pack(side="left", padx=(12, 0))

        # --- 第 2 步：安装
        def _build_step_install(self):
            f = ttk.Frame(self.body)
            self.frames[2] = f
            ttk.Label(f, text="③ 安装", font=FONT_H).pack(anchor="w")
            self.install_sub = ttk.Label(f, text="确认目标后点「开始安装」。只复制文件，不改系统设置，不自动装依赖。",
                                         foreground="#555")
            self.install_sub.pack(anchor="w", pady=(2, 8))
            self.target_list = tk.Text(f, height=4, wrap="word", font=FONT, relief="solid", borderwidth=1,
                                       padx=10, pady=6, state="disabled", background="#fafafa")
            self.target_list.pack(fill="x")
            self.install_log = tk.Text(f, height=13, wrap="word", font=FONT, relief="solid", borderwidth=1,
                                       padx=10, pady=8, state="disabled", background="#fafafa")
            self.install_log.pack(fill="both", expand=True, pady=(10, 0))
            row = ttk.Frame(f)
            row.pack(fill="x", pady=(8, 0))
            self.btn_fonts = ttk.Button(row, text="打开字体文件夹", command=self.open_font_dir)
            self.btn_fonts.pack(side="left")
            self.btn_fonts.state(["disabled"])
            self.btn_open = ttk.Button(row, text="打开技能目录", command=self.open_skill_dir)
            self.btn_open.pack(side="left", padx=(8, 0))
            self.btn_open.state(["disabled"])

        # --- 小工具
        def _set_text(self, widget, s):
            widget.configure(state="normal")
            widget.delete("1.0", "end")
            widget.insert("1.0", s)
            widget.configure(state="disabled")

        def _append_text(self, widget, s):
            widget.configure(state="normal")
            widget.insert("end", s + "\n")
            widget.see("end")
            widget.configure(state="disabled")

        def collect_targets(self):
            home = home_dir()
            out = []
            for key, _label, _rel in HOSTS:
                if self.target_vars[key].get():
                    out.append((key, host_dir(key, home)))
            cust = self.custom_dir.get().strip().strip('"')
            if cust:
                out.append(("custom", os.path.abspath(cust)))
            return out

        # --- 步骤切换
        def show(self, i):
            self.step = i
            for k, f in self.frames.items():
                if k == i:
                    f.pack(fill="both", expand=True)
                else:
                    f.pack_forget()
            if i == 0:
                self.btn_next.configure(text="下一步 →")
                self.btn_next.state(["!disabled"])
                self.btn_back.state(["disabled"])
            elif i == 1:
                self.btn_next.configure(text="下一步 →")
                self.btn_next.state(["!disabled"])
                self.btn_back.state(["!disabled"])
            else:
                self.btn_next.configure(text="开始安装")
                self.btn_next.state(["!disabled"])
                self.btn_back.state(["!disabled"])
            self.foot_hint.configure(text="第 %d / 3 步" % (i + 1))

        def go_back(self):
            if self.installing:
                return
            if self.step == 1:
                self.show(0)
            elif self.step == 2 and not self.installed:
                self.show(1)

        def go_next(self):
            if self.step == 0:
                targets = self.collect_targets()
                if not targets:
                    messagebox.showinfo("还没选目标", "至少勾选一个宿主，或填写一个自定义目录。")
                    return
                self.show(1)
                self.start_env_check()
            elif self.step == 1:
                targets = self.collect_targets()
                self._set_text(self.target_list, "\n".join("  %s  →  %s" % (k, d) for k, d in targets))
                self.show(2)
                self._set_text(self.install_log, "点右下角「开始安装」。\n")
            else:
                if not self.installed:
                    self.do_install()
                else:
                    self.root.destroy()

        # --- 环境检查（后台线程）
        def start_env_check(self):
            if self.env_running or self.installing:
                return
            self.env_running = True
            self.btn_recheck.state(["disabled"])
            self.btn_pip.state(["disabled"])
            self.env_hint.configure(text="正在检查…")
            self._set_text(self.env_text, "正在检查环境，请稍候…\n")
            targets = [d for _k, d in self.collect_targets()]

            def work():
                try:
                    res = check_environment(targets, self.src)
                except Exception as ex:
                    res = {"version": VERSION, "python": None, "deps": None, "word": False, "wps": False,
                           "libreoffice": False, "fonts": {}, "ocr_key": False,
                           "errors": ["检查出错：%s" % ex]}
                self.post(lambda: self._env_done(res))

            threading.Thread(target=work, daemon=True).start()

        def _env_done(self, res):
            self.env_running = False
            self.env = res
            self.btn_recheck.state(["!disabled"])
            self._set_text(self.env_text, format_env_text(res))
            deps = res.get("deps") or {}
            miss = deps.get("missing_required") or []
            if res.get("python") and miss:
                self.btn_pip.state(["!disabled"])
                self.env_hint.configure(text="缺 %d 个必需依赖，可点左侧按钮安装" % len(miss))
            elif res.get("python"):
                self.btn_pip.state(["disabled"])
                self.env_hint.configure(text="依赖齐全")
            else:
                self.btn_pip.state(["disabled"])
                self.env_hint.configure(text="需要先装 Python 3.10+")

        # --- pip 装依赖（用户确认后）
        def run_pip(self):
            if not self.env or not self.env.get("python"):
                return
            deps = self.env.get("deps") or {}
            miss = list(deps.get("missing_required") or [])
            if not miss:
                return
            if not messagebox.askokcancel(
                "安装依赖",
                "将用这个 Python 安装：\n\n%s\n\npip install %s\n\n继续？"
                % (self.env["python"]["exe"], " ".join(miss)),
            ):
                return
            py_cmd = self.env["python"]["cmd"]
            self.btn_pip.state(["disabled"])
            self.btn_recheck.state(["disabled"])
            self.env_hint.configure(text="正在安装依赖，请稍候…（输出见下）")
            self._append_text(self.env_text, "")
            self._append_text(self.env_text, "> python -m pip install " + " ".join(miss))

            def logline(s):
                self.post(lambda s=s: self._append_env_line(s))

            def work():
                try:
                    rc = pip_install(py_cmd, miss, log=logline)
                except Exception as ex:
                    rc = -1
                    self.post(lambda: self._append_env_line("pip 出错：%s" % ex))
                self.post(lambda: self._pip_done(rc))

            threading.Thread(target=work, daemon=True).start()

        def _append_env_line(self, s):
            self._append_text(self.env_text, s)

        def _pip_done(self, rc):
            self.env_hint.configure(text="pip 退出码 %d，重新检查中…" % rc)
            self.env_running = False
            self.start_env_check()

        # --- 安装
        def do_install(self):
            targets = self.collect_targets()
            if not targets:
                messagebox.showinfo("没有目标", "没有可安装的目标目录。")
                return
            self.installing = True
            self.btn_next.state(["disabled"])
            self.btn_back.state(["disabled"])
            self.btn_cancel.configure(text="退出")
            self._set_text(self.install_log, "")
            self.install_sub.configure(text="正在安装，请稍候…")

            def log(s):
                self.post(lambda s=s: self._append_install_line(s))

            def work():
                try:
                    results = install_to(self.src, targets, log=log)
                except Exception as ex:
                    results = [{"target": "?", "dir": "?", "ok": False, "error": str(ex)}]
                self.post(lambda: self._install_done(results))

            threading.Thread(target=work, daemon=True).start()

        def _append_install_line(self, s):
            self._append_text(self.install_log, s)

        def _install_done(self, results):
            self.installing = False
            self.installed = True
            self.results = results
            ok_all = all(r.get("ok") for r in results)
            for r in results:
                if r.get("ok"):
                    self._append_text(self.install_log, "[ok] %s → %s（%d 个文件，已有字体 %d 个）"
                                      % (r["target"], r["dir"], r["files"], r["fonts"]))
                else:
                    self._append_text(self.install_log, "[失败] %s → %s：%s"
                                      % (r["target"], r["dir"], r.get("error", "")))
            if ok_all:
                self.install_sub.configure(text="安装完成。按下面提示做最后两件事即可开始用。")
                good = [r for r in results if r.get("ok")][0]
                font_dir = os.path.join(good["dir"], "engine", "字体")
                self._append_text(self.install_log, "")
                self._append_text(self.install_log, "— 下一步 —")
                self._append_text(self.install_log, "1) 手写体 PDF（可选）：把下面两个字体放进字体目录，缺字体只影响手写体，印刷稿照出。")
                self._append_text(self.install_log, "   李国夫手写体.ttf   （中文手写主字体）")
                self._append_text(self.install_log, "   手写_拉丁.ttf      （拉丁字母 F / V / mV）")
                self._append_text(self.install_log, "   目录：%s" % font_dir)
                self._append_text(self.install_log, "2) 重启对应 agent，在对话里发「作业」，按提示选类型/联网/交付，再发材料。")
                self.btn_fonts.state(["!disabled"])
                self.btn_open.state(["!disabled"])
                self.btn_next.configure(text="完成")
                self.btn_next.state(["!disabled"])
                self.btn_back.state(["disabled"])
                self.btn_cancel.configure(text="关闭")
                self.foot_hint.configure(text="安装完成")
            else:
                self.install_sub.configure(text="有目标安装失败，看日志；修正后点「完成」退出，或重试。")
                self.btn_next.configure(text="完成")
                self.btn_next.state(["!disabled"])
                self.btn_back.state(["disabled"])
                self.btn_cancel.configure(text="关闭")
                self.foot_hint.configure(text="部分失败")

        def _first_ok_dir(self):
            for r in (self.results or []):
                if r.get("ok"):
                    return r["dir"]
            return None

        def open_font_dir(self):
            d = self._first_ok_dir()
            if not d:
                return
            p = os.path.join(d, "engine", "字体")
            os.makedirs(p, exist_ok=True)
            try:
                os.startfile(p)
            except Exception as ex:
                messagebox.showinfo("打不开", "%s\n%s" % (p, ex))

        def open_skill_dir(self):
            d = self._first_ok_dir()
            if d:
                try:
                    os.startfile(d)
                except Exception as ex:
                    messagebox.showinfo("打不开", "%s\n%s" % (d, ex))

        def close(self):
            if self.installing:
                return
            if not self.installed:
                if not messagebox.askokcancel("退出", "还没安装，确定退出？"):
                    return
            self.root.destroy()

    w = Wizard(root)
    if selftest:
        root.update_idletasks()
        root.update()
        root.destroy()
        return 0
    root.mainloop()
    return 0


# ---------------------------------------------------------------- CLI

def _setup_stdio():
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


def _parse_targets(spec, home):
    out = []
    for t in (spec or "").split(","):
        t = t.strip().lower()
        if not t:
            continue
        if t == "all":
            for key in HOST_KEYS:
                out.append((key, host_dir(key, home)))
        elif t in HOST_KEYS:
            out.append((t, host_dir(t, home)))
        else:
            raise SystemExit("未知宿主：%s（可选 workbuddy / codex / dsh / agents / all / custom）" % t)
    return out


def main(argv=None):
    _setup_stdio()
    ap = argparse.ArgumentParser(prog="lab-report-setup", description="lab-report 一键安装向导 v%s" % VERSION)
    ap.add_argument("--version", action="version", version=VERSION)
    ap.add_argument("--check", action="store_true", help="只检查环境，不安装")
    ap.add_argument("--json", action="store_true", help="检查结果/静默安装结果输出 JSON")
    ap.add_argument("--silent", action="store_true", help="不开界面，直接安装")
    ap.add_argument("--targets", default="", help="逗号分隔：workbuddy,codex,dsh,agents,all")
    ap.add_argument("--dir", default="", help="自定义安装目录（可与 --targets 同用）")
    ap.add_argument("--install-deps", action="store_true", help="静默模式里顺便 pip install 缺失的必需依赖")
    ap.add_argument("--selftest", action="store_true", help="构建界面后立即关闭，自检用")
    args = ap.parse_args(argv)

    src = resource_dir()
    home = home_dir()

    if args.selftest:
        return run_gui(src, selftest=True)

    targets = []
    if args.dir:
        targets.append(("custom", os.path.abspath(args.dir)))
    if args.targets:
        targets += _parse_targets(args.targets, home)

    if args.check:
        env = check_environment([d for _k, d in targets] or None, src)
        if args.json:
            sys.stdout.write(json.dumps(env, ensure_ascii=False, indent=1) + "\n")
        else:
            print("%s v%s · 环境检查" % (APP, VERSION))
            print(format_env_text(env))
        return 0

    if args.silent:
        if not targets:
            sys.stderr.write("--silent 需要 --targets 或 --dir\n")
            return 2
        print("%s v%s（静默模式）" % (APP, VERSION))
        print("内置技能：%s" % src)
        results = install_to(src, targets, log=print)
        if args.install_deps:
            env = check_environment([d for _k, d in targets], src)
            deps = env.get("deps") or {}
            miss = deps.get("missing_required") or []
            if env.get("python") and miss:
                print("> python -m pip install " + " ".join(miss))
                rc = pip_install(env["python"]["cmd"], miss, log=print)
                print("pip 退出码 %d" % rc)
        ok = all(r.get("ok") for r in results)
        if args.json:
            print(json.dumps({"ok": ok, "results": results}, ensure_ascii=False))
        return 0 if ok else 1

    return run_gui(src)


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except Exception as exc:  # noqa: BLE001
        try:
            import tkinter as tk
            from tkinter import messagebox
            _r = tk.Tk()
            _r.withdraw()
            messagebox.showerror(APP, "安装向导出错：\n%s" % exc)
            _r.destroy()
        except Exception:
            pass
        sys.stderr.write("ERROR: %s\n" % exc)
        sys.exit(1)
