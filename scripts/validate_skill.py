# -*- coding: utf-8 -*-
"""发布前自检：这个 skill 打包出去别人拿到能不能直接用。

用法：
    python scripts/validate_skill.py
    python scripts/validate_skill.py --json
    python scripts/validate_skill.py --strict      # WARN 也当失败

查什么：
    1) SKILL.md 存在、frontmatter 有 name/description，description 含触发词
    2) 关键文件齐全（scripts / engine / references / assets）
    3) 所有脚本能编译（py_compile），没有语法错误、没有硬编码本机绝对路径
    4) SKILL.md 里提到的脚本、参考文档都真实存在
    5) 字体不入库：检查 references 里是否说明字体要用户自备
    6) 依赖清单一致：脚本 import 的第三方包都在 requirements.txt 里
"""

import argparse
import ast
import io
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)

REQUIRED = [
    "SKILL.md",
    "scripts/pipeline.py",
    "scripts/doctor.py",
    "scripts/intake.py",
    "scripts/outline.py",
    "scripts/office.py",
    "scripts/slx.py",
    "scripts/datasheet.py",
    "scripts/image_prep.py",
    "scripts/build.py",
    "scripts/reexport.py",
    "scripts/audit.py",
    "scripts/analyze.py",
    "scripts/style_check.py",
    "scripts/apply_style.py",
    "scripts/template_contract.py",
    "engine/core/report_builder.py",
    "engine/core/word_generator.py",
    "engine/core/omml.py",
    "engine/core/handwrite_reportlab.py",
    "references/agent-panel.md",
    "references/host-adapters.md",
    "references/dsl.md",
    "references/format-spec.md",
    "assets/cover-template.json",
]

STDLIB = set(getattr(sys, "stdlib_module_names", ())) | {
    "core", "engine", "office", "analyze", "audit", "build", "apply_style",
    "template_contract", "intake", "outline", "datasheet", "slx", "image_prep",
    "style_check", "sync_engine", "learn_corpus", "collect_corpus", "doctor",
    "web_search", "pipeline",
}

# 第三方 import 名 → pip 包名
PKG_ALIAS = {
    "PIL": "pillow", "docx": "python-docx", "fitz": "pymupdf",
    "cv2": "opencv-python", "win32com": "pywin32", "pythoncom": "pywin32",
    "duckduckgo_search": "duckduckgo-search", "yaml": "pyyaml",
}


def read(p):
    with open(p, encoding="utf-8", errors="replace") as f:
        return f.read()


def check_manifest():
    issues, ok = [], []
    p = os.path.join(ROOT, "SKILL.md")
    if not os.path.isfile(p):
        return {"fail": ["缺 SKILL.md"], "pass": [], "warn": []}
    text = read(p)
    m = re.match(r"^---\n(.+?)\n---\n", text, re.S)
    if not m:
        issues.append("SKILL.md 没有 YAML frontmatter（--- 包起来那段）")
        fm = ""
    else:
        fm = m.group(1)
    if not re.search(r"^name:\s*\S", fm, re.M):
        issues.append("frontmatter 缺 name")
    desc = ""
    md = re.search(r"^description:\s*(.+)$", fm, re.M)
    if not md:
        issues.append("frontmatter 缺 description")
    else:
        desc = md.group(1)
        for kw in ("作业", "实验报告"):
            if kw not in desc:
                issues.append("description 里没有触发词「%s」" % kw)
    if "agent_created" not in fm:
        issues.append("frontmatter 缺 agent_created（技能自建标记）")
    if not issues:
        ok.append("SKILL.md frontmatter 完整（%d 字 description）" % len(desc))
    return {"fail": issues, "pass": ok, "warn": []}


def check_files():
    missing = [r for r in REQUIRED if not os.path.exists(os.path.join(ROOT, r))]
    return {"fail": ["缺文件：%s" % m for m in missing],
            "pass": [] if missing else ["%d 个关键文件齐全" % len(REQUIRED)],
            "warn": []}


def _iter_scripts():
    for d in ("scripts", os.path.join("engine", "core")):
        base = os.path.join(ROOT, d)
        if not os.path.isdir(base):
            continue
        for f in sorted(os.listdir(base)):
            if f.endswith(".py"):
                yield os.path.join(base, f)


def check_compile():
    fail, ok = [], []
    n = 0
    for p in _iter_scripts():
        n += 1
        try:
            # 用 compile() 而不是 py_compile：Windows 上 os.devnull 是 "nul"，
            # py_compile 会报「nul is a non-regular file」，不能再往它写 pyc。
            compile(read(p), p, "exec")
        except SyntaxError as e:
            fail.append("%s 语法错误：第 %s 行 %s"
                        % (os.path.relpath(p, ROOT), e.lineno, e.msg))
        except Exception as e:
            fail.append("%s 编译失败：%s" % (os.path.relpath(p, ROOT), e))
    if not fail:
        ok.append("%d 个脚本语法检查通过" % n)
    return {"fail": fail, "pass": ok, "warn": []}


ABS_PATH_RE = re.compile(r"[\"']([A-Za-z]:[\\/]{1,2}Users[\\/][^\"']+)[\"']")


def check_hardcoded_paths():
    """硬编码 C:\\Users\\xxx 的路径，换台机器就崩。"""
    hits = []
    for p in _iter_scripts():
        try:
            src = read(p)
        except Exception:
            continue
        for m in ABS_PATH_RE.finditer(src):
            hits.append("%s：%s" % (os.path.relpath(p, ROOT), m.group(1)[:60]))
    return {"fail": [], "pass": [] if hits else ["没有硬编码本机用户路径"],
            "warn": ["硬编码路径（换机失效）：%s" % h for h in hits[:8]]}


def check_links():
    """SKILL.md 里提到的 scripts/x.py 与 references/x.md 必须存在。"""
    text = read(os.path.join(ROOT, "SKILL.md"))
    bad = []
    for m in re.finditer(r"`?(scripts/[\w\-]+\.py)`?", text):
        rel = m.group(1)
        if not os.path.exists(os.path.join(ROOT, rel)):
            bad.append(rel)
    for m in re.finditer(r"`?references/([\w\-]+\.md)`?", text):
        rel = "references/" + m.group(1)
        if not os.path.exists(os.path.join(ROOT, rel)):
            bad.append(rel)
    bad = sorted(set(bad))
    return {"fail": ["SKILL.md 提到但不存在的文件：%s" % "、".join(bad)] if bad else [],
            "pass": [] if bad else ["SKILL.md 里的脚本/文档引用全部存在"],
            "warn": []}


def check_font_note():
    """用户决定：字体不入库，文档里必须写清楚要自己装。"""
    texts = []
    for rel in ("SKILL.md", "scripts/doctor.py"):
        p = os.path.join(ROOT, rel)
        if os.path.isfile(p):
            texts.append(read(p))
    blob = "\n".join(texts)
    has = ("ZG_FONT_DIR" in blob) and ("字体" in blob)
    return {"fail": [] if has else ["文档没写清「字体要用户自备」（提到 ZG_FONT_DIR 与 字体）"],
            "pass": ["字体自备说明已在 SKILL.md / doctor.py 中"] if has else [],
            "warn": []}


def check_requirements():
    """脚本 import 的第三方包要出现在 requirements.txt。"""
    p = os.path.join(ROOT, "requirements.txt")
    if not os.path.isfile(p):
        return {"fail": [], "pass": [], "warn": ["没有 requirements.txt（打包前补上）"]}
    declared = set()
    for line in read(p).splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        name = re.split(r"[<>=!~\[]", line)[0].strip().lower()
        if name:
            declared.add(name)
    need = set()
    for f in _iter_scripts():
        try:
            tree = ast.parse(read(f))
        except SyntaxError:
            continue
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                mods = [a.name.split(".")[0] for a in node.names]
            elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
                mods = [node.module.split(".")[0]]
            else:
                continue
            for mod in mods:
                if mod in STDLIB or mod.startswith("_"):
                    continue
                need.add(PKG_ALIAS.get(mod, mod).lower())
    missing = sorted(need - declared)
    return {"fail": ["requirements.txt 缺：%s" % "、".join(missing)] if missing else [],
            "pass": [] if missing else ["requirements.txt 覆盖全部第三方依赖（%d 个）"
                                        % len(declared)],
            "warn": []}


def run_all():
    checks = {
        "manifest": check_manifest(),
        "files": check_files(),
        "compile": check_compile(),
        "paths": check_hardcoded_paths(),
        "links": check_links(),
        "font_note": check_font_note(),
        "requirements": check_requirements(),
    }
    fail = [x for c in checks.values() for x in c["fail"]]
    warn = [x for c in checks.values() for x in c["warn"]]
    ok = [x for c in checks.values() for x in c["pass"]]
    return {"root": ROOT, "ok": not fail, "fail": fail, "warn": warn,
            "pass": ok, "checks": checks}


def main(argv=None):
    ap = argparse.ArgumentParser(description="skill 发布前自检")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--strict", action="store_true", help="WARN 也当失败")
    args = ap.parse_args(argv)

    res = run_all()
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=1))
    else:
        print("== skill 自检：%s ==" % res["root"])
        for x in res["pass"]:
            print("  PASS  %s" % x)
        for x in res["warn"]:
            print("  WARN  %s" % x)
        for x in res["fail"]:
            print("  FAIL  %s" % x)
        print("结论：%s" % ("可以发布" if res["ok"] else "还不能发布"))
    if args.strict and res["warn"]:
        return 2
    return 0 if res["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
