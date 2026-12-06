# -*- coding: utf-8 -*-
"""文档统一转文本：.doc / .docx / .pdf / .txt / .md 一个入口。

用法：
    python scripts/office.py 指导书.doc --out 作业包
    python scripts/office.py 材料目录 --out 作业包
    python scripts/office.py 指导书.doc --out 作业包 --json

产出：
    作业包/_work/text/<原名>.txt     纯文本（有缓存，源文件改过才重转）

为什么要有这一步：老的 .doc 是二进制格式，python-docx 读不了。
以前没人管，agent 就自己写正则从字节流里抠 UTF-16 字符串——抠得出来是运气，
抠不出来就变成「材料读不了」，然后开始怀疑用户。
这里固定走 Word COM（没有 Word 就退 LibreOffice），产物做完整性校验，
缺引擎时给一句能照着做的提示，而不是让 agent 自己想办法。
"""

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

TEXT_EXT = (".txt", ".md", ".markdown")
DOCX_EXT = (".docx", ".docm")
DOC_EXT = (".doc",)
PDF_EXT = (".pdf",)
SUPPORTED = TEXT_EXT + DOCX_EXT + DOC_EXT + PDF_EXT

CACHE_DIRNAME = os.path.join("_work", "text")

# 同一进程里重复读同一份 .doc（intake 会读两次）不该启动两次 Word
_MEM = {}


def clear_memory_cache():
    _MEM.clear()


# ---------------------------------------------------------------- 转换引擎

def word_available():
    """注册表里有 Word.Application 才算有 Word。WPS 也会注册同名 ProgID。"""
    if sys.platform != "win32":
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID"):
            return True
    except OSError:
        return False


def find_soffice(explicit=None):
    if explicit:
        if not os.path.isfile(explicit):
            raise ValueError("指定的 LibreOffice 不存在：%s" % explicit)
        return os.path.abspath(explicit)
    for name in ("soffice.exe", "soffice"):
        p = shutil.which(name)
        if p:
            return p
    cands = []
    if sys.platform == "win32":
        for base in (os.environ.get("ProgramFiles", r"C:\Program Files"),
                     os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")):
            cands.append(os.path.join(base, "LibreOffice", "program", "soffice.exe"))
    else:
        cands.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")
        cands.append("/usr/bin/soffice")
    for c in cands:
        if os.path.isfile(c):
            return c
    return None


def which_engine():
    if word_available():
        return "word"
    if find_soffice():
        return "libreoffice"
    return None


# ---------------------------------------------------------------- 产物校验

def validate_docx(path):
    if not os.path.isfile(path) or os.path.getsize(path) == 0:
        raise ValueError("转换没有产出非空 docx")
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        if "word/document.xml" not in names:
            raise ValueError("产出的 docx 里没有 word/document.xml，是坏包")
        if z.testzip():
            raise ValueError("产出的 docx 压缩包校验失败")


def validate_pdf(path):
    if not os.path.isfile(path) or not open(path, "rb").read(5).startswith(b"%PDF-"):
        raise ValueError("产出的文件不是 PDF")


# ---------------------------------------------------------------- .doc → .docx

def _convert_with_word(src, dst, timeout=120):
    import win32com.client as win32
    import pythoncom
    pythoncom.CoInitialize()
    app = None
    try:
        app = win32.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        doc = app.Documents.Open(os.path.abspath(src), ReadOnly=True,
                                 AddToRecentFiles=False)
        try:
            doc.SaveAs2(os.path.abspath(dst), FileFormat=16)  # 16 = docx
        finally:
            doc.Close(False)
    finally:
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def _convert_with_soffice(src, dst, timeout=180):
    exe = find_soffice()
    if not exe:
        raise RuntimeError("找不到 LibreOffice")
    outdir = os.path.dirname(os.path.abspath(dst))
    cmd = [exe, "--headless", "--norestore", "--convert-to", "docx",
           "--outdir", outdir, os.path.abspath(src)]
    p = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    produced = os.path.join(outdir, os.path.splitext(os.path.basename(src))[0] + ".docx")
    if not os.path.isfile(produced):
        raise RuntimeError("LibreOffice 转换失败：%s" % (p.stderr or p.stdout)[-300:])
    if os.path.abspath(produced) != os.path.abspath(dst):
        shutil.move(produced, dst)


def doc_to_docx(src, dst=None, engine="auto", timeout=120):
    """把 .doc 转成 .docx。绝不覆盖输入；产物做完整性校验。"""
    src = os.path.abspath(src)
    if not os.path.isfile(src):
        raise ValueError("找不到源文件：%s" % src)
    if not src.lower().endswith(DOC_EXT):
        raise ValueError("只接受 .doc，收到：%s" % os.path.splitext(src)[1])
    if dst is None:
        dst = tempfile.mktemp(suffix=".docx")
    dst = os.path.abspath(dst)
    if dst == src:
        raise ValueError("输出不能覆盖输入")
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    if os.path.exists(dst):
        os.remove(dst)

    if engine == "auto":
        engine = which_engine()
    if engine == "word":
        _convert_with_word(src, dst, timeout)
    elif engine == "libreoffice":
        _convert_with_soffice(src, dst, timeout)
    else:
        raise RuntimeError(
            "本机没有可用的 .doc 转换引擎。\n"
            "二选一：① 安装 Microsoft Word 或 WPS；② 安装 LibreOffice。\n"
            "临时办法：用 WPS/Word 打开该文件，另存为 .docx 再放回材料目录。")

    validate_docx(dst)
    return dst


# ---------------------------------------------------------------- 读文本

def _docx_text(path):
    from docx import Document
    d = Document(path)
    parts = [p.text for p in d.paragraphs]
    # 表格里的内容也是正文（指导书的「实验仪器」常是表格），必须收
    for t in d.tables:
        for row in t.rows:
            cells = [c.text.strip().replace("\n", " ") for c in row.cells]
            if any(cells):
                parts.append(" | ".join(cells))
    return "\n".join(parts)


def _pdf_text(path):
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz
    doc = fitz.open(path)
    try:
        return "\n".join(p.get_text() for p in doc)
    finally:
        doc.close()


def to_text(path, cache_root=None, engine="auto", use_cache=True):
    """任意支持的文档 → 纯文本。.doc 会先转 docx；结果按 mtime 缓存。"""
    path = os.path.abspath(path)
    if not os.path.isfile(path):
        raise ValueError("找不到文件：%s" % path)
    ext = os.path.splitext(path)[1].lower()
    if ext not in SUPPORTED:
        raise ValueError("不支持的文档类型：%s" % ext)

    if ext in TEXT_EXT:
        with open(path, encoding="utf-8", errors="ignore") as f:
            return f.read()

    base = os.path.splitext(os.path.basename(path))[0]
    key = (path, os.path.getmtime(path), os.path.getsize(path))
    if use_cache and key in _MEM:
        return _MEM[key]

    cache = None
    if cache_root and use_cache:
        os.makedirs(os.path.join(cache_root, CACHE_DIRNAME), exist_ok=True)
        cache = os.path.join(cache_root, CACHE_DIRNAME, base + ".txt")
        if os.path.isfile(cache) and os.path.getmtime(cache) >= os.path.getmtime(path):
            with open(cache, encoding="utf-8") as f:
                return f.read()

    if ext in PDF_EXT:
        text = _pdf_text(path)
    elif ext in DOCX_EXT:
        text = _docx_text(path)
    else:  # .doc
        tmp = None
        try:
            tmp = doc_to_docx(path, engine=engine)
            text = _docx_text(tmp)
        finally:
            if tmp and os.path.isfile(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass

    if cache:
        with open(cache, "w", encoding="utf-8") as f:
            f.write(text)
    if use_cache:
        _MEM[key] = text
    return text


# ---------------------------------------------------------------- CLI

def _collect(paths):
    out = []
    for p in paths:
        if not os.path.exists(p):
            print("跳过不存在的路径：%s" % p, file=sys.stderr)
            continue
        if os.path.isdir(p):
            for root, dirs, files in os.walk(p):
                dirs[:] = [d for d in dirs if d not in ("_work", "__pycache__")]
                for f in files:
                    if f.lower().endswith(SUPPORTED) and not f.startswith("~$"):
                        out.append(os.path.join(root, f))
        else:
            out.append(p)
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description="文档 → 纯文本（含 .doc 转换）")
    ap.add_argument("paths", nargs="+", help="文件或目录，可多个")
    ap.add_argument("--out", required=True, help="输出根目录（文本落到 _work/text/）")
    ap.add_argument("--engine", choices=("auto", "word", "libreoffice"), default="auto")
    ap.add_argument("--no-cache", action="store_true", help="忽略已有缓存重转")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args(argv)

    files = _collect(args.paths)
    if not files:
        print("没有可读文档。", file=sys.stderr)
        return 1

    results = []
    for p in files:
        try:
            t = to_text(p, cache_root=args.out, engine=args.engine,
                        use_cache=not args.no_cache)
            cp = os.path.join(args.out, CACHE_DIRNAME,
                              os.path.splitext(os.path.basename(p))[0] + ".txt")
            results.append({"src": p, "text": cp, "chars": len(t),
                            "ok": True, "converted": p.lower().endswith(DOC_EXT)})
        except Exception as e:
            results.append({"src": p, "ok": False, "error": str(e)})

    if args.json:
        print(json.dumps({"engine": which_engine(), "files": results},
                         ensure_ascii=False, indent=1))
        return 0 if all(r["ok"] for r in results) else 2

    eng = which_engine() or "无（.doc 会失败）"
    print("转换引擎：%s" % eng)
    for r in results:
        if r["ok"]:
            print("  %-40s %6d 字 → %s" % (os.path.basename(r["src"])[:40],
                                           r["chars"], r["text"]))
        else:
            print("  %-40s 失败：%s" % (os.path.basename(r["src"])[:40], r["error"]))
    bad = [r for r in results if not r["ok"]]
    if bad:
        print("\n%d 份没转成，先解决上面的错误再往下走。" % len(bad), file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
