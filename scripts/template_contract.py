# -*- coding: utf-8 -*-
"""把老师/学院给的 docx 模板解析成「样式契约」，再和我们内置的默认值对比。

用法：
    python scripts/template_contract.py 模板.docx
    python scripts/template_contract.py 模板.docx --write contract.json
    python scripts/template_contract.py 模板.docx --json

为什么要做这一步：字号、行距、页边距写死在代码里，换一个学校就得改代码。
把模板里的真实格式抽出来存成契约，换学校只换契约文件。

抽两套东西：
  1. 样式定义（styles.xml）—— Normal / Heading 1-3 / Caption 的字体字号
  2. 实测画像（正文里实际用的）—— 按角色统计最常见的字号/字体/加粗，
     因为很多模板根本不用内置样式，全是手工设的

只读模板，不改文件。
"""

import argparse
import json
import os
import re
import sys
from collections import Counter

from docx import Document
from docx.oxml.ns import qn

# 我们生成器的默认值，用来做差异对比（与 engine/core/word_generator.py 对齐）
DEFAULTS = {
    "body": {"size_pt": 12.0, "cn": "宋体", "en": "Times New Roman",
             "bold": False, "line_spacing": 1.5, "first_line_indent_chars": 2},
    "h1": {"size_pt": 14.0, "cn": "黑体", "en": "Times New Roman", "bold": True},
    "h2": {"size_pt": 12.0, "cn": "黑体", "en": "Times New Roman", "bold": True},
    "caption": {"size_pt": 10.5, "cn": "宋体", "en": "Times New Roman",
                "bold": False},
    "page": {"a4": True, "margin_cm": {"top": 2.54, "bottom": 2.54,
                                       "left": 3.17, "right": 3.17}},
}

CAP_RE = re.compile(r"^\s*(图|表)\s*\d+(?:[-－.．]\d+)?")
TOC_LINE_RE = re.compile(r"(?:…{2,}|\.{3,}|·{3,})\s*\d+\s*$|\t\s*\d+\s*$|^\s*\d+\s*$")
CN_HEAD_RE = re.compile(r"^\s*(实验[一二三四五六七八九十\d]+|[一二三四五六七八九十]+[、.．]|"
                        r"\d+(?:\.\d+)*\s*[、.．]?|（[一二三四五六七八九十]+）)")


def _run_font(run):
    """取一个 run 的中文字体、西文字体、字号、加粗。"""
    rPr = run._element.find(qn('w:rPr'))
    cn = None
    if rPr is not None:
        rf = rPr.find(qn('w:rFonts'))
        if rf is not None:
            cn = rf.get(qn('w:eastAsia'))
    en = run.font.name
    sz = run.font.size.pt if run.font.size else None
    return {"cn": cn, "en": en, "size_pt": sz, "bold": bool(run.bold)}


def _para_fmt(p):
    pf = p.paragraph_format
    ls = pf.line_spacing
    out = {
        "line_spacing": None,
        "line_exact_pt": None,
        "space_before_pt": pf.space_before.pt if pf.space_before else None,
        "space_after_pt": pf.space_after.pt if pf.space_after else None,
        "first_line_indent_pt": (pf.first_line_indent.pt
                                 if pf.first_line_indent else None),
        "align": str(pf.alignment) if pf.alignment is not None else None,
    }
    if hasattr(ls, "pt"):
        # 「固定值 20 磅」在 python-docx 里是 Length（int 子类，单位 EMU）。
        # 必须先判 .pt：直接 isinstance(int) 会把 EMU 当倍数，一页膨胀成五页。
        out["line_exact_pt"] = round(ls.pt, 2)
    elif isinstance(ls, (int, float)):
        out["line_spacing"] = round(float(ls), 2)
    return out


def _style_role_map(doc):
    """word 中文版样式名是「标题 1」，这里做双向映射。"""
    names = {s.name for s in doc.styles}
    out = {}
    for role, cands in (("h1", ("Heading 1", "标题 1")),
                        ("h2", ("Heading 2", "标题 2")),
                        ("h3", ("Heading 3", "标题 3")),
                        ("caption", ("Caption", "题注")),
                        ("body", ("Normal", "正文"))):
        for c in cands:
            if c in names:
                out[role] = c
                break
    return out


def _style_info(doc, name):
    if not name:
        return None
    try:
        s = doc.styles[name]
    except Exception:
        return None
    f = s.font
    info = {
        "style_name": name,
        "size_pt": f.size.pt if f.size else None,
        "bold": bool(f.bold) if f.bold is not None else None,
        "en": f.name,
    }
    try:
        rPr = s.element.find(qn('w:rPr'))
        if rPr is not None:
            rf = rPr.find(qn('w:rFonts'))
            if rf is not None:
                info["cn"] = rf.get(qn('w:eastAsia'))
    except Exception:
        pass
    pf = s.paragraph_format
    if pf.line_spacing is not None:
        ls = pf.line_spacing
        if hasattr(ls, "pt"):
            info["line_exact_pt"] = round(ls.pt, 2)
        elif isinstance(ls, (int, float)):
            info["line_spacing"] = round(float(ls), 2)
    return info


def _classify(p):
    """按文本形态判断段落角色（很多模板不用内置样式，只能靠形态）。"""
    txt = p.text.strip()
    if not txt:
        return None
    # 目录条目（「标题………12」）不是正文段落，且页码域会让格式统计失真
    if TOC_LINE_RE.search(txt) or txt.replace(" ", "") in ("目录", "目　录", "目 录"):
        return None
    style = (p.style.name or "")
    if style in ("Heading 1", "标题 1"):
        return "h1"
    if style in ("Heading 2", "标题 2"):
        return "h2"
    if style in ("Caption", "题注"):
        return "caption"
    if CAP_RE.match(txt) and len(txt) < 40:
        return "caption"
    outline = p._p.find(qn('w:pPr'))
    if outline is not None:
        lvl = outline.find(qn('w:outlineLvl'))
        if lvl is not None:
            v = int(lvl.get(qn('w:val')) or 0)
            return "h%d" % min(v + 1, 3)
    # 标题行不会有句读；带逗号句号的短段大概率是正文首句（「1. 先接好电路，再……」）
    if (len(txt) <= 24 and CN_HEAD_RE.match(txt) and not txt.endswith("。")
            and not re.search(r"[，。；,;]", txt)):
        return "h2"
    if len(txt) >= 20:
        return "body"
    return None


def build_contract(path):
    doc = Document(path)
    contract = {"source": os.path.abspath(path), "roles": {}, "styles": {}}

    # 页面与页边距
    try:
        s = doc.sections[0]
        contract["page"] = {
            "width_cm": round(s.page_width.cm, 2),
            "height_cm": round(s.page_height.cm, 2),
            "margin_cm": {
                "top": round(s.top_margin.cm, 2),
                "bottom": round(s.bottom_margin.cm, 2),
                "left": round(s.left_margin.cm, 2),
                "right": round(s.right_margin.cm, 2),
            },
            "header_cm": round(s.header_distance.cm, 2) if s.header_distance else None,
            "footer_cm": round(s.footer_distance.cm, 2) if s.footer_distance else None,
        }
    except Exception as e:
        contract["page"] = {"error": str(e)}

    smap = _style_role_map(doc)
    for role, name in smap.items():
        info = _style_info(doc, name)
        if info:
            contract["styles"][role] = info

    # 实测画像：按角色统计出现最多的「字号+中文字体+加粗」
    buckets = {r: Counter() for r in ("body", "h1", "h2", "h3", "caption")}
    fmts = {r: Counter() for r in ("body", "h1", "h2", "h3", "caption")}

    # 封面段落（课程名称、实验名称…）不是正文，会把统计带偏；
    # 有「目录」就先跳到目录之后，没有就保守地跳过前 25 段。
    paras = list(doc.paragraphs)
    cut = 0
    for i, p in enumerate(paras):
        if p.text.strip().replace(" ", "").replace("\u3000", "") in ("目录", "目次"):
            cut = i + 1
            break
    else:
        cut = min(25, len(paras))

    n = 0
    for p in paras[cut:]:
        role = _classify(p)
        if not role or role not in buckets:
            continue
        runs = [r for r in p.runs if r.text.strip()]
        if not runs:
            continue
        r0 = runs[0]
        f = _run_font(r0)
        # 模板里字号常见「没显式设 → 继承样式」，退到段落样式
        if not f["size_pt"]:
            try:
                f["size_pt"] = p.style.font.size.pt if p.style.font.size else None
            except Exception:
                pass
        key = (f["size_pt"], f["cn"], f["en"], f["bold"])
        buckets[role][key] += 1
        pf = _para_fmt(p)
        fmts[role][(pf["line_spacing"], pf["line_exact_pt"],
                    pf["first_line_indent_pt"])] += 1
        n += 1

    for role, cnt in buckets.items():
        if not cnt:
            continue
        (sz, cn, en, bold), k = cnt.most_common(1)[0]
        total = sum(cnt.values())
        role_info = {"size_pt": sz, "cn": cn, "en": en, "bold": bold,
                     "samples": total, "dominance_pct": round(k / total * 100, 1)}
        if fmts[role]:
            (ls, ls_exact, ind), _ = fmts[role].most_common(1)[0]
            if ls is not None:
                role_info["line_spacing"] = ls
            if ls_exact is not None:
                role_info["line_exact_pt"] = ls_exact
            role_info["first_line_indent_pt"] = ind
        contract["roles"][role] = role_info

    contract["paragraphs_scanned"] = n
    return contract


def diff_against_defaults(contract):
    """返回差异列表：[(角色, 项, 模板值, 默认值)]"""
    out = []
    for role, dflt in DEFAULTS.items():
        if role == "page":
            continue
        got = contract["roles"].get(role) or contract["styles"].get(role)
        if not got:
            out.append((role, "whole", "模板未体现", "有默认值"))
            continue
        for k, dv in dflt.items():
            if k == "line_spacing" and got.get("line_exact_pt"):
                out.append((role, "line_exact_pt", got["line_exact_pt"], dv))
                continue
            gv = got.get(k)
            if gv is None:
                continue
            if isinstance(dv, (int, float)) and isinstance(gv, (int, float)):
                if abs(float(dv) - float(gv)) > 0.15:
                    out.append((role, k, gv, dv))
            elif dv != gv:
                out.append((role, k, gv, dv))
    pg = contract.get("page") or {}
    if "margin_cm" in pg:
        for k, dv in DEFAULTS["page"]["margin_cm"].items():
            gv = pg["margin_cm"].get(k)
            if gv is not None and abs(gv - dv) > 0.1:
                out.append(("page", "margin_" + k, gv, dv))
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description="解析 docx 模板成样式契约")
    ap.add_argument("template")
    ap.add_argument("--write", help="把契约写到指定 JSON")
    ap.add_argument("--json", action="store_true", help="只输出 JSON")
    args = ap.parse_args(argv)

    if not os.path.exists(args.template):
        print("找不到模板：%s" % args.template, file=sys.stderr)
        return 1

    c = build_contract(args.template)
    d = diff_against_defaults(c)

    if args.json:
        print(json.dumps({"contract": c, "diff": d}, ensure_ascii=False, indent=1))
    else:
        print("模板：%s（扫了 %d 段）" % (os.path.basename(args.template),
                                       c["paragraphs_scanned"]))
        pg = c.get("page") or {}
        if "margin_cm" in pg:
            m = pg["margin_cm"]
            print("页面：%.1f × %.1f cm，页边距 上%.2f 下%.2f 左%.2f 右%.2f"
                  % (pg["width_cm"], pg["height_cm"], m["top"], m["bottom"],
                     m["left"], m["right"]))
        print("\n实测画像（按角色取最常见格式）：")
        print("| 角色 | 字号 | 中文 | 西文 | 加粗 | 行距 | 首行缩进 | 样本 |")
        print("|---|---|---|---|---|---|---|---|")
        for role in ("body", "h1", "h2", "h3", "caption"):
            r = c["roles"].get(role)
            if not r:
                continue
            ls_txt = r.get("line_spacing")
            if ls_txt is None and r.get("line_exact_pt"):
                ls_txt = "%spt固定" % r["line_exact_pt"]
            print("| %s | %s | %s | %s | %s | %s | %s | %d |" % (
                role, r.get("size_pt"), r.get("cn"), r.get("en"),
                r.get("bold"), ls_txt,
                r.get("first_line_indent_pt"), r.get("samples")))
        if d:
            print("\n与内置默认值的差异（要跟模板走就按这张表改）：")
            for role, k, gv, dv in d:
                print("  %-8s %-22s 模板=%-18s 默认=%s" % (role, k, gv, dv))
        else:
            print("\n与内置默认值一致，可以直接用现有排版。")

    if args.write:
        with open(args.write, "w", encoding="utf-8") as f:
            json.dump({"contract": c, "diff": d}, f, ensure_ascii=False, indent=1)
        print("\n契约已写入：%s" % args.write)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
