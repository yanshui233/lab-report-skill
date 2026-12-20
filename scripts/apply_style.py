# -*- coding: utf-8 -*-
"""把老师模板的格式套到已生成的 docx 上（样式外置的第二步）。

用法：
    python scripts/apply_style.py 报告.docx --template 老师的模板.docx
    python scripts/apply_style.py 报告.docx --style contract.json
    python scripts/apply_style.py 报告.docx --template 模板.docx --dry-run

做的事（只改格式，不动结构、不增删段落）：
    · 页面尺寸与页边距
    · 正文/一级/二级/三级标题/图题表题 的字体、字号、加粗、行距、首行缩进
    · 表格内文字统一成正文字体（不加首行缩进）

为什么不在生成时直接改：`word_generator.py` 里字号是写死的，改成参数要动十几处调用，
回归风险高。生成后统一覆盖一层，改坏了还能从 .bak 还原。
"""

import argparse
import json
import os
import shutil
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

CAP_RE = None  # 延迟编译，避免 import 顺序问题


def _cap_re():
    global CAP_RE
    if CAP_RE is None:
        import re
        CAP_RE = re.compile(r"^\s*(图|表)\s*\d+(?:[-－.．]\d+)?")
    return CAP_RE


def _outline_level(p):
    pPr = p._p.find(qn('w:pPr'))
    if pPr is None:
        return None
    lvl = pPr.find(qn('w:outlineLvl'))
    if lvl is None:
        return None
    try:
        return int(lvl.get(qn('w:val')))
    except Exception:
        return None


def classify(p):
    """正文段落角色：h1/h2/h3 / caption / body / None。"""
    txt = (p.text or "").strip()
    if not txt:
        return None
    style = (p.style.name or "")
    if style in ("Heading 1", "标题 1"):
        return "h1"
    if style in ("Heading 2", "标题 2"):
        return "h2"
    if style in ("Heading 3", "标题 3"):
        return "h3"
    if style in ("Caption", "题注"):
        return "caption"
    import re
    if _cap_re().match(txt) and "。" not in txt:
        return "caption"
    lvl = _outline_level(p)
    if lvl is not None:
        return "h%d" % min(lvl + 1, 3)
    if len(txt) >= 15:
        return "body"
    return None


def set_run(run, cn, en, size_pt, bold=None):
    """同时设中文与西文字体——只设 run.font.name 中文会不生效。"""
    if en:
        run.font.name = en
    rPr = run._element.get_or_add_rPr()
    rf = rPr.find(qn('w:rFonts'))
    if rf is None:
        rf = rPr.makeelement(qn('w:rFonts'), {})
        rPr.append(rf)
    if cn:
        rf.set(qn('w:eastAsia'), cn)
    if en:
        rf.set(qn('w:ascii'), en)
        rf.set(qn('w:hAnsi'), en)
    if size_pt:
        run.font.size = Pt(float(size_pt))
    if bold is not None:
        run.font.bold = bool(bold)


def _sync_omml_size(doc, size_pt):
    """把原生 Word 公式（OMML）的字号同步成正文磅值。

    OMML 里的每个数学 run 是 `m:r`，不是普通 `w:r`，上面的正文循环碰不到；
    不额外同步的话，套了模板后公式还是 12 磅、正文却是模板要求的大小。
    """
    half = str(max(2, int(round(float(size_pt) * 2))))
    n = 0
    for r in doc.element.body.iter(qn("m:r")):
        rPr = r.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            mrPr = r.find(qn("m:rPr"))
            if mrPr is not None:
                mrPr.addnext(rPr)
            else:
                r.insert(0, rPr)
        for tag in ("w:sz", "w:szCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            el.set(qn("w:val"), half)
        n += 1
    return n


def apply_contract(docx_path, contract, dry_run=False, backup_dir=None):
    doc = Document(docx_path)
    roles = contract.get("roles") or {}
    styles = contract.get("styles") or {}
    page = contract.get("page") or {}
    stats = {"body": 0, "h1": 0, "h2": 0, "h3": 0, "caption": 0,
             "tables": 0, "skipped": 0, "page": False}

    def spec(role):
        return roles.get(role) or styles.get(role) or {}

    # 页面
    # 中文课程报告一律 A4。模板若解析出 Letter / B5 / 异形页，几乎一定是把
    # 指导书或别的文档误当成了模板，照抄它的纸张会毁掉整份排版，所以只认 A4。
    w_cm, h_cm = page.get("width_cm"), page.get("height_cm")
    if w_cm and h_cm:
        is_a4 = (abs(float(w_cm) - 21.0) <= 0.8 and abs(float(h_cm) - 29.7) <= 0.8)
        if not is_a4:
            stats["page_guard"] = ("模板纸张 %s×%s cm 不是 A4，已按 A4 输出"
                                   % (w_cm, h_cm))
        elif not dry_run:
            for s in doc.sections:
                s.page_width = Cm(float(w_cm))
                s.page_height = Cm(float(h_cm))
                m = page.get("margin_cm") or {}
                if m.get("top"):
                    s.top_margin = Cm(float(m["top"]))
                if m.get("bottom"):
                    s.bottom_margin = Cm(float(m["bottom"]))
                if m.get("left"):
                    s.left_margin = Cm(float(m["left"]))
                if m.get("right"):
                    s.right_margin = Cm(float(m["right"]))
            stats["page"] = True

    body_spec = spec("body")
    for p in doc.paragraphs:
        role = classify(p)
        if not role:
            stats["skipped"] += 1
            continue
        sp = spec(role)
        if not sp:
            continue
        size = sp.get("size_pt")
        cn, en, bold = sp.get("cn"), sp.get("en"), sp.get("bold")
        if dry_run:
            stats[role] = stats.get(role, 0) + 1
            continue
        for r in p.runs:
            if not (r.text or "").strip():
                continue
            set_run(r, cn, en, size, bold)
        pf = p.paragraph_format
        if sp.get("line_exact_pt"):
            # 固定值行距（如“20 磅”）：必须用 Pt，不能当倍数
            pf.line_spacing = Pt(float(sp["line_exact_pt"]))
        elif sp.get("line_spacing"):
            v = float(sp["line_spacing"])
            # 倍数行距的合理区间；超出去的多半是被误读成倍数的磅值
            if 0.8 <= v <= 3.5:
                pf.line_spacing = v
            else:
                stats["spacing_guard"] = "模板行距 %s 不合理，已保留默认" % v
        if role == "body":
            ind = body_spec.get("first_line_indent_pt")
            if ind is None and body_spec.get("first_line_indent_chars"):
                ind = float(body_spec["first_line_indent_chars"]) * float(
                    size or 12) * 1.0
            if ind:
                pf.first_line_indent = Pt(float(ind))
        elif role.startswith("h") or role == "caption":
            pf.first_line_indent = Pt(0)
            if role == "caption":
                pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        stats[role] = stats.get(role, 0) + 1

    # 表格：正文格式，但不设首行缩进
    if body_spec and not dry_run:
        for t in doc.tables:
            for row in t.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        for r in p.runs:
                            if (r.text or "").strip():
                                set_run(r, body_spec.get("cn"), body_spec.get("en"),
                                        body_spec.get("size_pt"), None)
                        p.paragraph_format.first_line_indent = Pt(0)
            stats["tables"] += 1
        if body_spec.get("size_pt"):
            stats["omml_runs"] = _sync_omml_size(doc, body_spec["size_pt"])

    if not dry_run:
        # 备份默认放 docx 旁边；pipeline/build 会把 backup_dir 指到 _work/，
        # 免得提交目录里躺着一个 .bak_style
        if backup_dir:
            os.makedirs(backup_dir, exist_ok=True)
            bak = os.path.join(backup_dir, os.path.basename(docx_path) + ".bak_style")
        else:
            bak = docx_path + ".bak_style"
        shutil.copy2(docx_path, bak)
        doc.save(docx_path)
        stats["backup"] = bak
    return stats


def load_contract(args):
    if args.style:
        with open(args.style, encoding="utf-8") as f:
            data = json.load(f)
        return data.get("contract") or data
    import template_contract as tc
    return tc.build_contract(args.template)


def main(argv=None):
    ap = argparse.ArgumentParser(description="把模板格式套到 docx 上")
    ap.add_argument("docx")
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument("--template", help="老师的 .docx 模板")
    g.add_argument("--style", help="template_contract.py --write 产出的契约 json")
    ap.add_argument("--dry-run", action="store_true", help="只统计会改哪些段落")
    args = ap.parse_args(argv)

    if not os.path.exists(args.docx):
        print("找不到 docx：%s" % args.docx, file=sys.stderr)
        return 1
    if args.template and not os.path.exists(args.template):
        print("找不到模板：%s" % args.template, file=sys.stderr)
        return 1

    contract = load_contract(args)
    st = apply_contract(args.docx, contract, dry_run=args.dry_run)

    print(("（预演，未写入）" if args.dry_run else "已应用") +
          "：正文 %d 段、一级 %d、二级 %d、三级 %d、图题表题 %d、表格 %d"
          % (st.get("body", 0), st.get("h1", 0), st.get("h2", 0), st.get("h3", 0),
             st.get("caption", 0), st.get("tables", 0)))
    if st.get("page"):
        print("页面与页边距已按模板设置")
    if st.get("page_guard"):
        print("注意：%s" % st["page_guard"], file=sys.stderr)
    if st.get("spacing_guard"):
        print("注意：%s" % st["spacing_guard"], file=sys.stderr)
    if st.get("backup"):
        print("原文件备份：%s" % st["backup"])
    if not st.get("body"):
        print("警告：没有识别到正文段落，检查 docx 是不是空的", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
