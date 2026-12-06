# -*- coding: utf-8 -*-
"""正文 Markdown → docx → PDF（含封面、目录、分节页码）。

用法：
    python build.py 正文.md                      # 出 docx + 打印稿 PDF
    python build.py 正文.md --cover cover.json   # 带封面
    python build.py 正文.md --handwrite          # 额外出手写体 PDF
    python build.py --init-cover cover.json      # 生成封面模板再填

正文语法见 references/dsl.md。脚本只负责排版，不负责编内容：
标题、段落、表格、图表、公式、图片、分页、分节、目录都用标签写。
"""

import argparse
import json
import os
import re
import sys
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import engine  # noqa: E402

ROOT = engine.bootstrap()

from core.report_builder import build_report            # noqa: E402
from core.word_pdf_export import update_toc_and_export  # noqa: E402

COVER_TEMPLATE = {
    "title": "实 验 报 告",
    "course": "",
    "subject": [],
    "major": "",
    "cls": "",
    "name": "",
    "sid": "",
    "group": "",
    "partner": "",
    "date": datetime.now().strftime("%Y年%m月%d日"),
    "place": "",
    "teacher": "",
}


def _load_cover(path):
    if not path:
        return None
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    # 学生信息常单独存一份，没显式填的字段从那里补。
    # 查找顺序：环境变量 ZG_CONFIG → 用户目录 .lab-report.json → 引擎目录 config.json
    cands = []
    env = os.environ.get("ZG_CONFIG")
    if env:
        cands.append(env)
    cands.append(os.path.join(os.path.expanduser("~"), ".lab-report.json"))
    cands.append(os.path.join(ROOT, "config.json"))
    for cfg_path in cands:
        try:
            if not os.path.exists(cfg_path):
                continue
            with open(cfg_path, encoding="utf-8") as f:
                cfg = json.load(f)
            for k, ck in (
                ("name", "student_name"), ("sid", "student_id"), ("cls", "student_class"),
                ("course", "course_name"), ("teacher", "teacher_name"),
                ("major", "student_major"), ("place", "lab_place"),
            ):
                if not str(data.get(k, "")).strip() and cfg.get(ck):
                    data[k] = cfg[ck]
            break                      # 找到一份就够，别让多份配置互相打架
        except Exception:
            continue
    return data


def main(argv=None):
    ap = argparse.ArgumentParser(description="实验报告排版：md → docx → pdf")
    ap.add_argument("md", nargs="?", help="正文 Markdown 路径")
    ap.add_argument("--out", help="输出目录（默认：md 同级的 交付/）")
    ap.add_argument("--name", help="文件名主干（默认取 md 文件名）")
    ap.add_argument("--title", default="实验报告", help="报告标题（无封面时作为正文大标题）")
    ap.add_argument("--cover", help="封面 JSON")
    ap.add_argument("--figure-width", type=float, default=14.5, help="插图宽度 cm")
    ap.add_argument("--auto-chart", action="store_true", help="数值表自动补图（默认关）")
    ap.add_argument("--handwrite", action="store_true", help="额外生成手写体 PDF")
    ap.add_argument("--no-pdf", action="store_true", help="只出 docx")
    ap.add_argument("--template", help="老师的 .docx 模板：出稿后按它的字号/页边距套一遍")
    ap.add_argument("--style", help="样式契约 json（template_contract.py --write 产出）")
    ap.add_argument("--no-audit", action="store_true",
                    help="跳过交付自检（默认出完 PDF 就自检，P0 不过会明确报错）")
    ap.add_argument("--render", action="store_true", help="自检时逐页出图")
    ap.add_argument("--work", help="中间产物目录（默认 成品目录同级 _work/）")
    ap.add_argument("--init-cover", help="写出封面模板 JSON 后退出")
    args = ap.parse_args(argv)

    if args.init_cover:
        with open(args.init_cover, "w", encoding="utf-8") as f:
            json.dump(COVER_TEMPLATE, f, ensure_ascii=False, indent=2)
        print("封面模板已写入：%s" % args.init_cover)
        return 0

    if not args.md:
        ap.error("缺少正文 md 路径")

    md = os.path.abspath(args.md)
    if not os.path.exists(md):
        raise SystemExit("找不到正文：%s" % md)

    with open(md, encoding="utf-8") as f:
        content = f.read()

    name = args.name or os.path.splitext(os.path.basename(md))[0]
    name = name.replace("正文_", "") or "实验报告"
    out_dir = args.out or os.path.join(os.path.dirname(md), "交付")
    os.makedirs(out_dir, exist_ok=True)

    # 中间产物统一进 _work/：交付目录只留要交的 docx/pdf
    work_dir = args.work or os.path.join(os.path.dirname(os.path.abspath(out_dir)), "_work")
    os.makedirs(work_dir, exist_ok=True)

    res = build_report(
        content=content,
        out_dir=out_dir,
        base_name=name,
        title=args.title,
        cover=_load_cover(args.cover),
        auto_chart=args.auto_chart,
        make_docx=True,
        make_handwrite_pdf=args.handwrite,
        page_numbers=True,
        figure_width_cm=args.figure_width,
        asset_dir=os.path.join(work_dir, "图表"),
    )

    report = {
        "docx": res["docx"],
        "pdf": None,
        "handwrite_pdf": res["pdf"],
        "figures": len(res["figures"]),
        "toc_entries": 0,
        "pages": None,
        "warnings": list(res["warnings"]),
        "errors": list(res["errors"]),
    }

    # 有模板/样式契约就先套格式，再导 PDF——否则 PDF 还是内置字号
    body_pt = 12.0
    if res["docx"] and (args.template or args.style):
        try:
            import apply_style as sty
            contract = sty.load_contract(args)
            st = sty.apply_contract(res["docx"], contract,
                                    backup_dir=os.path.join(work_dir, "备份"))
            report["style_applied"] = {k: st.get(k) for k in
                                       ("body", "h1", "h2", "h3", "caption", "tables")}
            role = (contract.get("roles") or {}).get("body") or {}
            if role.get("size_pt"):
                body_pt = float(role["size_pt"])
            if not st.get("body"):
                report["warnings"].append("样式套用后没识别到正文段落，检查模板契约")
        except Exception as e:
            report["errors"].append("样式套用失败：%s" % e)

    if res["docx"] and not args.no_pdf:
        try:
            has_toc = bool(re.search(r"^\[(TOC|目录)\]", content, re.M | re.I))
            exp = update_toc_and_export(
                res["docx"], os.path.join(out_dir, name + ".pdf"), update_toc=has_toc)
            report["pdf"] = exp["pdf"]
            report["toc_entries"] = exp["toc_entries"]
            report["warnings"].extend(exp["warnings"])
            try:
                import fitz
                report["pages"] = fitz.open(exp["pdf"]).page_count
            except Exception:
                pass
        except Exception as e:
            report["errors"].append("PDF 导出失败：%s（docx 已生成，可手动另存 PDF）" % e)

    # 出完就自检：P0 硬闸门没过时把 fail 摆到 JSON 里，别等用户自己发现
    if report["pdf"] and not args.no_audit:
        try:
            import audit as audit_mod
            a = audit_mod.audit(report["pdf"], markdown=md, render=args.render,
                                render_dir=os.path.join(work_dir, "_review"),
                                expect_body_pt=body_pt)
            report["verdict"] = a["verdict"]
            report["gate"] = a["gate"]
            report["audit"] = {"pass": a["pass"], "warn": a["warn"],
                               "fail": a["fail"], "stats": a["stats"]}
            if a["stats"].get("contact_sheet"):
                report["contact_sheet"] = a["stats"]["contact_sheet"]
        except Exception as e:
            report["warnings"].append("自检没跑起来：%s" % e)

    print(json.dumps(report, ensure_ascii=False, indent=2))
    blocked = report.get("gate") == "BLOCKED" or report.get("verdict") == "FAIL"
    return 0 if report["docx"] and not report["errors"] and not blocked else 1


if __name__ == "__main__":
    raise SystemExit(main())
