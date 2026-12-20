# -*- coding: utf-8 -*-
"""改完 docx 之后的一键重导出：重套模板/样式 → 更新目录域 → 重导 PDF → 可选自检。

什么时候用：
    在 Word 里改了正文/封面/表格，或者换了老师模板，不想重跑整条 pipeline
    （重跑会覆盖手工修改），只想把现有 docx 重新排版并导出 PDF。

用法：
    python scripts/reexport.py 作业包/交付/报告.docx
    python scripts/reexport.py 作业包/交付/报告.docx --template 老师的模板.docx
    python scripts/reexport.py 作业包/交付/报告.docx --style style.json --pdf 新报告.pdf
    python scripts/reexport.py 报告.docx --markdown 正文.md --render   # 重导后顺手自检

默认行为：
    · 不改正文、不重画图，只对现有 docx 操作
    · 套样式前把原 docx 备份到 `<work>/备份/`（默认 work 为 作业包/_work）
    · 目录域用 Word 更新两遍，更新后的 docx 回写，再导 PDF
    · 目标 PDF 被占用时自动另存成带时间戳的新文件名（warnings 里说明）
"""

import argparse
import json
import os
import re
import sys
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import engine  # noqa: E402

ROOT = engine.bootstrap()

import apply_style as sty  # noqa: E402
from core.word_pdf_export import update_toc_and_export  # noqa: E402


def default_work_dir(docx_path):
    """交付目录的兄弟 `_work/`；其它位置就在 docx 旁边建 `_work/`。"""
    d = os.path.dirname(os.path.abspath(docx_path))
    if os.path.basename(d) in ("交付", "交付物"):
        return os.path.join(os.path.dirname(d), "_work")
    return os.path.join(d, "_work")


def docx_has_toc(docx_path):
    """看 docx 的 document.xml 里有没有 TOC 域。"""
    try:
        with zipfile.ZipFile(docx_path) as z:
            xml = z.read("word/document.xml").decode("utf-8", "replace")
        return bool(re.search(r"TOC\s+\\o", xml))
    except Exception:
        return False


def reexport(docx_path, template=None, style=None, pdf_path=None,
             no_pdf=False, work_dir=None, markdown=None, render=False,
             datasheet=None, do_audit=True):
    """对已有 docx 重套样式并重导 PDF，返回结果 dict。"""
    docx_path = os.path.abspath(docx_path)
    if not os.path.isfile(docx_path):
        raise FileNotFoundError(docx_path)
    work_dir = os.path.abspath(work_dir or default_work_dir(docx_path))
    os.makedirs(work_dir, exist_ok=True)

    report = {
        "docx": docx_path,
        "pdf": None,
        "style_applied": None,
        "backup": None,
        "toc_entries": 0,
        "pages": None,
        "warnings": [],
        "errors": [],
    }
    body_pt = 12.0

    # ── 1) 重套模板/样式（只改格式，不动内容） ──
    if template or style:
        try:
            ns = argparse.Namespace(template=template, style=style)
            contract = sty.load_contract(ns)
            st = sty.apply_contract(
                docx_path, contract, backup_dir=os.path.join(work_dir, "备份"))
            report["style_applied"] = {
                k: st.get(k) for k in
                ("body", "h1", "h2", "h3", "caption", "tables", "omml_runs")
            }
            report["backup"] = st.get("backup")
            role = (contract.get("roles") or {}).get("body") or {}
            if role.get("size_pt"):
                body_pt = float(role["size_pt"])
            if not st.get("body"):
                report["warnings"].append("样式套用后没识别到正文段落，检查模板契约")
            if st.get("page_guard"):
                report["warnings"].append(st["page_guard"])
        except Exception as e:
            report["errors"].append("样式套用失败：%s" % e)

    # ── 2) 更新目录域并重导 PDF ──
    if not no_pdf and not report["errors"]:
        try:
            has_toc = docx_has_toc(docx_path)
            out_pdf = os.path.abspath(pdf_path) if pdf_path else os.path.splitext(docx_path)[0] + ".pdf"
            exp = update_toc_and_export(
                docx_path, out_pdf, update_toc=has_toc)
            report["pdf"] = exp["pdf"]
            report["toc_entries"] = exp["toc_entries"]
            report["warnings"].extend(exp.get("warnings") or [])
            if report["pdf"] != out_pdf:
                report["warnings"].append(
                    "目标 PDF 被占用，实际输出：%s" % report["pdf"])
            try:
                import fitz
                with fitz.open(report["pdf"]) as d:
                    report["pages"] = d.page_count
            except Exception:
                pass
        except Exception as e:
            report["errors"].append("PDF 重导出失败：%s" % e)

    # ── 3) 可选：重导后重新自检（给了正文 md 才做） ──
    if (do_audit and markdown and report["pdf"] and not report["errors"]):
        try:
            import audit as audit_mod
            md_abs = os.path.abspath(markdown)
            if not os.path.isfile(md_abs):
                report["warnings"].append("自检跳过：找不到正文 %s" % md_abs)
            else:
                a = audit_mod.audit(
                    report["pdf"], docx=docx_path, markdown=md_abs,
                    render=render,
                    render_dir=os.path.join(work_dir, "_review"),
                    expect_body_pt=body_pt, datasheet=datasheet,
                )
                report["verdict"] = a["verdict"]
                report["gate"] = a["gate"]
                report["audit"] = {
                    "pass": a["pass"], "warn": a["warn"],
                    "fail": a["fail"], "stats": a["stats"],
                }
                if a["stats"].get("contact_sheet"):
                    report["contact_sheet"] = a["stats"]["contact_sheet"]
        except Exception as e:
            report["warnings"].append("自检没跑起来：%s" % e)

    return report


def main(argv=None):
    ap = argparse.ArgumentParser(description="已有 docx 一键重套样式并重导 PDF")
    ap.add_argument("docx", help="已有报告 docx")
    g = ap.add_mutually_exclusive_group()
    g.add_argument("--template", help="老师的 .docx 模板")
    g.add_argument("--style", help="样式契约 json")
    ap.add_argument("--pdf", help="输出 PDF 路径（默认 docx 同名 .pdf）")
    ap.add_argument("--no-pdf", action="store_true", help="只套样式，不导 PDF")
    ap.add_argument("--work-dir", help="中间产物/备份目录（默认 作业包/_work）")
    ap.add_argument("--markdown", help="正文 md：提供则重导后重跑 audit 自检")
    ap.add_argument("--datasheet", help="datasheet.json（自检 P15 用，可选）")
    ap.add_argument("--render", action="store_true", help="自检时逐页出图")
    ap.add_argument("--no-audit", action="store_true", help="不跑自检")
    args = ap.parse_args(argv)

    if args.template and not os.path.isfile(args.template):
        raise SystemExit("找不到模板：%s" % args.template)
    if args.style and not os.path.isfile(args.style):
        raise SystemExit("找不到样式契约：%s" % args.style)

    try:
        report = reexport(
            args.docx, template=args.template, style=args.style,
            pdf_path=args.pdf, no_pdf=args.no_pdf, work_dir=args.work_dir,
            markdown=args.markdown, render=args.render, datasheet=args.datasheet,
            do_audit=not args.no_audit,
        )
    except FileNotFoundError as e:
        raise SystemExit("找不到 docx：%s" % e)

    print(json.dumps(report, ensure_ascii=False, indent=2))
    blocked = report.get("gate") == "BLOCKED" or report.get("verdict") == "FAIL"
    ok = not report["errors"] and not blocked
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
