# -*- coding: utf-8 -*-
"""
Word 文档生成器 —— 把 AI 生成的正文转成正式排版 docx

能力：
1. 章节标题识别（第1章 / 一、/ （一）/ 1.1）
2. 表格（[TABLE_xxx] 标签 + 竖线分隔，含表题、表注）
3. 图表（[CHART_LINE] / [FIGURE_FLOW] 等 DSL → matplotlib 渲染 → 嵌入 Word）
4. 表格无图兜底：数值表格自动补画折线/柱状图（AI 忘写图表也能出图）
5. 封面页 + 页码页脚（可选）
6. 图注/表注自动编号，居中五号宋体
"""

import os
import re
from datetime import datetime

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement, parse_xml

from core.chart_generator import (
    parse_chart_block, render_chart, render_from_table, ChartError,
)
from core.formula_renderer import (
    render_formula, replace_inline_math, latex_to_unicode,
)
from core.omml import build_omml_para


# ============================================================================
# 排版选项
# ============================================================================
class RenderOptions:
    """一次渲染的配置。"""

    def __init__(
        self,
        cover=None,             # dict: title/subtitle/name/sid/cls/course/teacher/date/school
        auto_chart=True,        # 数值表格自动补图
        chart_dir=None,         # 图片输出目录
        figure_width_cm=14.5,
        max_auto_charts=6,
        page_numbers=True,
        report_title=None,
    ):
        self.cover = cover
        self.auto_chart = auto_chart
        self.chart_dir = chart_dir
        self.figure_width_cm = figure_width_cm
        self.max_auto_charts = max_auto_charts
        self.page_numbers = page_numbers
        self.report_title = report_title


# ============================================================================
# 基础排版工具
# ============================================================================
def set_run_font(run, name_cn='宋体', name_en='Times New Roman', size=Pt(12), bold=False):
    run.font.size = size
    run.font.bold = bold
    run.font.name = name_en
    r = run._element
    rPr = r.rPr
    if rPr is None:
        from docx.oxml import OxmlElement as _OE
        rPr = _OE('w:rPr')
        r.insert(0, rPr)
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), name_cn)
    rFonts.set(qn('w:ascii'), name_en)
    rFonts.set(qn('w:hAnsi'), name_en)


def _set_style_font(doc, style_name='Normal', cn='宋体', en='Times New Roman', size=Pt(12)):
    try:
        style = doc.styles[style_name]
    except KeyError:
        return
    style.font.name = en
    style.font.size = size
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), cn)
    rFonts.set(qn('w:ascii'), en)
    rFonts.set(qn('w:hAnsi'), en)


def add_title(doc, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(24)
    p.paragraph_format.space_after = Pt(18)
    p.paragraph_format.line_spacing = 1.5
    run = p.add_run(text)
    set_run_font(run, '黑体', 'Times New Roman', Pt(22), True)
    return p


_LAB_TITLE_RE = re.compile(r'^实验\s*[一二三四五六七八九十\d]+')


def _is_lab_title(text: str) -> bool:
    """判断是不是「实验一…」这类实验级标题（要独占一页）。"""
    t = (text or '').strip()
    return bool(_LAB_TITLE_RE.match(t)) and len(t) <= 40 and '…' not in t


def add_heading(doc, text: str, level: int = 1, centered: bool = False):
    """一级标题 14pt 黑体；二级 12pt 黑体。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if centered else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(14 if level == 1 else 10)
    p.paragraph_format.space_after = Pt(8 if level == 1 else 6)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.keep_with_next = True
    # 设置大纲级别，Word 的 TOC 域才能自动收集目录条目（不依赖 Heading 样式，
    # 这样字体字号完全按学校格式要求走）。「目录」本身不能进大纲，
    # 否则 TOC 会把自己列成第一条。
    if not re.fullmatch(r'目\s*录', text or ''):
        pPr = p._p.get_or_add_pPr()
        lvl = OxmlElement('w:outlineLvl')
        lvl.set(qn('w:val'), str(level - 1))
        pPr.append(lvl)
    # 实验标题独占一页：用 Word 的「段前分页」而不是插分页符空段落，
    # 后者会在页首留一行空白，手写稿上一眼就能看出来
    if level == 1 and _is_lab_title(text):
        p.paragraph_format.page_break_before = True
    run = p.add_run(text)
    if level == 1:
        set_run_font(run, '黑体', 'Times New Roman', Pt(14), True)
    else:
        set_run_font(run, '黑体', 'Times New Roman', Pt(12), True)
    return p


def add_toc(doc, levels="1-2"):
    """插入 Word 目录域。条目按大纲级别收集，页码由 Word 更新域时生成。

    在 Word/LibreOffice 里打开后按 F9（或「更新整个目录」）即可填出页码；
    直接导出 PDF 前我们会在 COM 里调一次 Fields.Update()。
    """
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.first_line_indent = Pt(0)
    pf.space_before = Pt(6)
    run = p.add_run()
    begin = OxmlElement('w:fldChar')
    begin.set(qn('w:fldCharType'), 'begin')
    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = 'TOC \\o "%s" \\h \\z \\u' % levels
    sep = OxmlElement('w:fldChar')
    sep.set(qn('w:fldCharType'), 'separate')
    holder = OxmlElement('w:t')
    holder.text = '（目录将在导出 PDF 时自动更新）'
    end = OxmlElement('w:fldChar')
    end.set(qn('w:fldCharType'), 'end')
    for el in (begin, instr, sep, holder, end):
        run._r.append(el)
    return p


def add_chapter_heading(doc, text: str):
    return add_heading(doc, text, level=1, centered=True)


def add_body_text(doc, text: str, indent: bool = True):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after = Pt(0)
    if indent:
        pf.first_line_indent = Cm(0.74)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    # 行内 $...$ 公式降级成 Unicode（R_x → Rₓ），避免行内图片对齐问题
    run = p.add_run(replace_inline_math(text))
    set_run_font(run, '宋体', 'Times New Roman', Pt(12))
    return p


def add_caption(doc, text: str):
    """图注 / 表注：居中，五号宋体，不加粗。"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(text)
    set_run_font(run, '宋体', 'Times New Roman', Pt(10.5))
    return p


def add_picture_centered(doc, image_path, width_cm=14.5):
    doc.add_picture(image_path, width=Cm(width_cm))
    p = doc.paragraphs[-1]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.0
    # 图和图注必须同页：图片段落「与下段同页」，否则分页后图在上一页、
    # 图注孤零零留在下一页开头
    p.paragraph_format.keep_with_next = True
    return p


def add_formula(doc, latex: str, chart_dir: str, img_prefix: str,
                width_limit_cm=14.5, font_pt=12.0, prefer_omml=True):
    """插入一条独立公式：优先原生 OMML（Word 可编辑），失败回退图片再回退 Unicode。

    OMML 原生公式在 Word 里双击即可改，字号随正文；只有 OMML 转换子集
    不认识的复杂结构才退回 matplotlib 图片，保证老公式不丢。
    """
    if prefer_omml:
        xml = build_omml_para(latex, font_pt=font_pt)
        if xml:
            try:
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_before = Pt(4)
                p.paragraph_format.space_after = Pt(4)
                p.paragraph_format.line_spacing = 1.5
                p._p.append(parse_xml(xml))
                return True
            except Exception:
                pass

    try:
        # 打印稿用真正的数学字体（STIX）：分式/根号/上下标排版才正确，
        # 手写体只留给简单公式，复杂结构套手写字形会错位。
        path, w_cm, _h = render_formula(latex, img_prefix, font_pt=18,
                                        prefer_handwrite=False)
    except Exception:
        path, w_cm = None, 0.0

    if path:
        p = add_picture_centered(doc, path, min(w_cm, width_limit_cm))
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(8)
        return True

    txt = latex_to_unicode(latex)
    if txt:
        q = doc.add_paragraph()
        q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        q.paragraph_format.space_before = Pt(4)
        q.paragraph_format.space_after = Pt(4)
        run = q.add_run(txt)
        set_run_font(run, '宋体', 'Times New Roman', Pt(12))
        return True
    return False


def add_table(doc, headers: list, rows: list, caption: str = "", note: str = ""):
    if caption:
        add_caption(doc, caption)

    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.style = 'Table Grid'
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for i, h in enumerate(headers):
        cell = t.rows[0].cells[i]
        cell.text = ''
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        run = p.add_run(str(h))
        set_run_font(run, '黑体', 'Times New Roman', Pt(10.5), True)
        shading = OxmlElement('w:shd')
        shading.set(qn('w:fill'), 'D9E2F3')
        shading.set(qn('w:val'), 'clear')
        cell._tc.get_or_add_tcPr().append(shading)

    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            if ci >= len(headers):
                break
            cell = t.rows[ri + 1].cells[ci]
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.0
            run = p.add_run(replace_inline_math(str(val)))
            set_run_font(run, '宋体', 'Times New Roman', Pt(10.5))

    # 表注：表下小字说明（数据来源、组数等），不是表题
    if note:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.line_spacing = 1.0
        run = p.add_run(note)
        set_run_font(run, '宋体', 'Times New Roman', Pt(9))

    # 表后留白
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.0
    return t


# ============================================================================
# 页脚页码
# ============================================================================
def add_page_number_footer(doc, sections=None):
    """给指定节加页码（默认全部节）。返回加过页码的节数。"""
    targets = list(doc.sections if sections is None else sections)
    for section in targets:
        # 必须断开「链接到前一节」，否则封面也会跟着出现页码
        try:
            section.footer.is_linked_to_previous = False
        except Exception:
            pass
        footer = section.footer
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run()
        fld_begin = OxmlElement('w:fldChar')
        fld_begin.set(qn('w:fldCharType'), 'begin')
        instr_el = OxmlElement('w:instrText')
        instr_el.set(qn('xml:space'), 'preserve')
        instr_el.text = ' PAGE '
        fld_sep = OxmlElement('w:fldChar')
        fld_sep.set(qn('w:fldCharType'), 'separate')
        txt = OxmlElement('w:t')
        txt.text = '1'
        fld_end = OxmlElement('w:fldChar')
        fld_end.set(qn('w:fldCharType'), 'end')
        for el in (fld_begin, instr_el, fld_sep, txt, fld_end):
            run._r.append(el)
        set_run_font(run, '宋体', 'Times New Roman', Pt(10.5))
    return len(targets)


def set_page_numbering(section, fmt=None, start=None):
    """设置某一节的页码格式/起始值（w:pgNumType）。"""
    if section is None:
        return
    sectPr = section._sectPr
    el = sectPr.find(qn('w:pgNumType'))
    if el is None:
        el = OxmlElement('w:pgNumType')
        cols = sectPr.find(qn('w:cols'))
        if cols is not None:
            cols.addprevious(el)
        else:
            sectPr.append(el)
    if fmt:
        el.set(qn('w:fmt'), fmt)
    if start is not None:
        el.set(qn('w:start'), str(start))


# ============================================================================
# 封面
# ============================================================================
# 学院封面模板的字段顺序（四字标签用全角空格撑开，冒号才对得齐）
_COVER_FIELDS = [
    ("课程名称", "course"),
    ("实验名称", "subject"),
    ("专　　业", "major"),
    ("班　　级", "cls"),
    ("姓　　名", "name"),
    ("学　　号", "sid"),
    ("实验组别", "group"),
    ("同实验者", "partner"),
    ("实验日期", "date"),
    ("实验地点", "place"),
    ("指导教师", "teacher"),
]

_BLANK_VALUE = '\u3000' * 8


def add_cover(doc, cover: dict, report_title: str = ""):
    """学院统一封面：大标题 + 「课程名称／实验名称／专业…」填空式信息区。

    字段顺序照抄学校模板；没填的字段留一条下划线，方便手写补全。
    """
    cover = dict(cover or {})

    school = str(cover.get("school") or "").strip()
    if school:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(50)
        p.paragraph_format.space_after = Pt(4)
        set_run_font(p.add_run(school), '黑体', 'Times New Roman', Pt(20), True)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(24 if school else 76)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    set_run_font(
        p.add_run(str(cover.get("title") or report_title or "实验报告")),
        '宋体', 'Times New Roman', Pt(42), True,
    )

    subtitle = str(cover.get("subtitle") or "").strip()
    if subtitle:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(0)
        set_run_font(p.add_run(subtitle), '黑体', 'Times New Roman', Pt(16), True)

    rows = []
    for label, key in _COVER_FIELDS:
        val = cover.get(key, "")
        if isinstance(val, (list, tuple)):
            items = [str(v).strip() for v in val if str(v).strip()]
        else:
            items = [str(val).strip()] if str(val).strip() else []
        rows.append((label, items))

    # 行多了就压缩行距，否则封面会溢出到第二页
    lines = sum(max(1, len(v)) for _, v in rows)
    tight = lines > 12
    spacing = 1.5 if tight else 2.0

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(10 if tight else 26)
    spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.line_spacing = 1.0

    for label, items in rows:
        for k, item in enumerate(items or [""]):
            line = doc.add_paragraph()
            line.alignment = WD_ALIGN_PARAGRAPH.LEFT
            line.paragraph_format.line_spacing = spacing
            line.paragraph_format.space_after = Pt(0)
            # 第一行放标签，续行缩进到冒号右侧（标签 5 个全角字符 ≈ 70 pt），
            # 四行实验名才对得整齐
            line.paragraph_format.left_indent = Pt(158 if k else 88)
            if k == 0:
                set_run_font(line.add_run(f"{label}："), '宋体', 'Times New Roman', Pt(14), True)
            r = line.add_run(item if item else _BLANK_VALUE)
            set_run_font(r, '宋体', 'Times New Roman', Pt(14))
            r.font.underline = True

    # 封面单独成节：正文另起一页，页码也从正文重新起算
    doc.add_section(WD_SECTION.NEW_PAGE)


# ============================================================================
# 文本清洗
# ============================================================================
def clean_inline(text: str) -> str:
    """去掉 markdown 残留符号。"""
    text = text.replace('**', '').replace('__', '')
    text = re.sub(r'^\s*#{1,6}\s*', '', text)
    text = re.sub(r'^[\-\*•·]\s+', '', text)
    text = text.replace('`', '')
    text = _fix_math_words(text)
    return text.strip()


def _fix_math_words(text: str) -> str:
    """正文里漏出来的 LaTeX 命令就地转成符号。

    模型偶尔把「Σp=1.50」写成「\\sum p=1.50」甚至「sum p=1.50」，
    印在报告里就是硬伤。只在含中文的句子里替换，避免误伤英文原文。
    """
    if not text or not re.search(r'[\u4e00-\u9fa5]', text):
        return text
    text = re.sub(r'\\[sS]igma|\\[sS]um', 'Σ', text)
    text = re.sub(r'(?<![A-Za-z\\])sum\s*', 'Σ', text)
    text = text.replace('\\times', '×')
    text = text.replace('\\div', '÷')
    text = text.replace('\\pm', '±')
    # Σ 后面紧跟的变量不留空格：Σp、ΣI
    text = re.sub(r'Σ\s+', 'Σ', text)
    return text


# ============================================================================
# 块解析
# ============================================================================
_TAG_RE = re.compile(r'^\s*\[(TABLE|FIGURE|CHART|FLOW|FIG)[_ ]?([A-Za-z0-9\u4e00-\u9fa5_\-－.．]*)\]\s*(.*)$')
_FORMULA_TAG_RE = re.compile(r'^\s*\[(FORMULA|EQUATION|MATH|公式)\]\s*(.*)$', re.I)
_DISPLAY_MATH_RE = re.compile(r'^\s*\$\$(.+?)\$\$\s*$')

_HEADING_RULES = [
    # 「实验一 xxx」这种实验标题：指导书体例里它就是一级标题（四号黑体）
    (re.compile(r'^实验[一二三四五六七八九十\d]+'), 1, True),
    (re.compile(r'^第[一二三四五六七八九十百\d]+[章节篇部分]'), 1, True),
    # 目录标题居中，别被当成普通段落缩进两格
    (re.compile(r'^目\s*录$'), 1, True),
    # 「一、实验目的」是二级标题（小四黑体）。原来按一级处理，
    # 排出来和「实验一」一样大，层级看不出来，目录里也会跟实验标题平级。
    (re.compile(r'^[一二三四五六七八九十]+[、．.]\s*\S'), 2, False),
    (re.compile(r'^（[一二三四五六七八九十]+）'), 3, False),
    (re.compile(r'^\d+\.\d+(\.\d+)?[、．\s]\s*\S'), 3, False),
]

_SKIP_HEADERS = ('型号', '名称', '规格', '设备', '器件', '元件', '器材')

# 解析阶段发现的可恢复问题（图表被跳过等），由上层取走展示给用户
_WARNINGS = []


def pop_warnings():
    """取走并清空解析警告。"""
    global _WARNINGS
    out = list(_WARNINGS)
    _WARNINGS = []
    return out


def _cap_from_tag(sub: str, prefix: str) -> str:
    """从 [TABLE_5-2] / [FIG_5-1] 这种标签里取编号，保证和正文引用一致。

    只认纯编号（5-2 / 5.2 / 1），CHART_SCATTER 这类类型名不算。
    """
    sub = (sub or "").strip()
    if not re.fullmatch(r'\d+(?:[-－.．]\d+)*', sub):
        return ""
    return f"{prefix}{sub.replace('－', '-').replace('．', '.')}"


def _looks_like_caption(v: str) -> bool:
    """编号打头的短句才当表题；带句号或太长的是说明文字。"""
    v = (v or "").strip()
    return bool(re.match(r'^(图|表)\s*\d', v)) and len(v) <= 40 and '。' not in v


def _split_tag(sub: str):
    """把标签后的串拆成 (类型, 编号)。

    CHART_SCATTER      -> ('SCATTER', '')
    CHART_SCATTER_5-1  -> ('SCATTER', '5-1')
    TABLE_5-2          -> ('', '5-2')
    """
    sub = (sub or "").strip()
    if not sub:
        return "", ""
    if re.fullmatch(r'\d+(?:[-－.．]\d+)*', sub):
        return "", sub
    m = re.match(r'^([A-Z]+)[_\-－.．]?(\d[\d\-－.．]*)$', sub)
    if m:
        return m.group(1), m.group(2)
    return sub, ''


class _Numberer:
    def __init__(self):
        self.fig = 0
        self.tab = 0

    def next_fig(self, caption=""):
        # 计数器必须无条件递增，否则 AI 自带编号时后续编号会错乱
        self.fig += 1
        caption = (caption or "").strip()
        if re.search(r'图\s*\d', caption[:6]):
            return caption
        return f"图{self.fig}　{caption}" if caption else f"图{self.fig}"

    def next_tab(self, caption=""):
        self.tab += 1
        caption = (caption or "").strip()
        if re.search(r'表\s*\d', caption[:6]):
            return caption
        return f"表{self.tab}　{caption}" if caption else f"表{self.tab}"


def _match_heading(line: str):
    stripped = clean_inline(line)
    # 目录里的「实验一 …… 3」也以「实验一」开头，不能当标题居中
    if len(stripped) > 40 or '…' in stripped:
        return None
    for pat, level, centered in _HEADING_RULES:
        if pat.match(stripped):
            return stripped, level, centered
    return None


def _split_table_lines(lines, start):
    """从 start 开始收集表格行（含 | 的行），返回 (rows_lines, next_index)"""
    out = []
    j = start
    while j < len(lines):
        lj = lines[j].strip()
        if not lj:
            break
        if _TAG_RE.match(lj) or _FORMULA_TAG_RE.match(lj):
            break
        if '|' in lj or '｜' in lj:
            out.append(lj)
            j += 1
        else:
            break
    return out, j


def parse_blocks(text: str):
    """
    把正文解析为块列表：
      ('heading', text, level, centered)
      ('para', text)
      ('table', headers, rows, caption)
      ('chart', spec_dict, caption)
    """
    lines = text.replace('\r\n', '\n').replace('\r', '\n').split('\n')
    blocks = []
    i = 0

    while i < len(lines):
        raw = lines[i]
        line = raw.strip()
        if not line:
            i += 1
            continue

        # ── 0) 强制分页 ──
        if line in ('[PAGEBREAK]', '[PAGE_BREAK]', '<!-- pagebreak -->'):
            blocks.append(('pagebreak',))
            i += 1
            continue

        # ── 0.1) 分节符（新的一节从新页开始，页码可以重新编号）──
        if line.upper().replace('_', '') in ('[SECTIONBREAK]', '[SECTION]'):
            blocks.append(('section',))
            i += 1
            continue

        # ── 0.2) 目录域：Word 自己收集大纲标题并生成页码 ──
        if line.upper() in ('[TOC]', '[目录]', '[CONTENTS]'):
            blocks.append(('toc',))
            i += 1
            continue

        # ── 0.5) 插入本地图片：标签行写路径，下一行写图注 ──
        mi = re.match(r'^\[IMAGE(?:[_\s]([^\]]*))?\]\s*(.+)$', line, re.I)
        if mi:
            tag = (mi.group(1) or '').strip()
            img_path = mi.group(2).strip().strip('"').strip("'")
            cap = ''
            j = i + 1
            while j < len(lines) and not lines[j].strip():
                j += 1
            if j < len(lines):
                nb = lines[j].strip()
                mc = re.match(r'^(图注|caption)\s*[:|｜]\s*(.*)$', nb, re.I)
                if mc:
                    cap = mc.group(2).strip()
                    j += 1
                elif re.match(r'^(图|Fig)', nb, re.I) and len(nb) <= 120:
                    cap = nb
                    j += 1
            blocks.append(('image', img_path, cap, tag))
            i = j
            continue

        # ── 1) 公式块 ──
        mf = _FORMULA_TAG_RE.match(line)
        if mf:
            latex = mf.group(2).strip()
            j = i + 1
            extra = []
            # 标签行已带公式时不再吞并后续行，避免把正文吸进公式
            if not latex:
                while j < len(lines):
                    lj = lines[j].strip()
                    if not lj or _TAG_RE.match(lj) or _FORMULA_TAG_RE.match(lj):
                        break
                    extra.append(lj)
                    j += 1
            latex = " ".join(extra).strip() if extra else latex
            if latex:
                blocks.append(('formula', latex))
            i = j
            continue

        md = _DISPLAY_MATH_RE.match(line)
        if md:
            blocks.append(('formula', md.group(1).strip()))
            i += 1
            continue

        # ── 2) 标签块 ──
        m = _TAG_RE.match(line)
        if m:
            tag, sub, inline_cap = m.group(1).upper(), m.group(2).upper(), m.group(3).strip()
            kind_sub, tag_no = _split_tag(sub)
            j = i + 1
            body = []
            is_table_tag = (tag == 'TABLE')
            while j < len(lines):
                lj = lines[j].strip()
                if not lj:
                    break
                if _TAG_RE.match(lj) or _FORMULA_TAG_RE.match(lj):
                    break
                if is_table_tag and not ('|' in lj or '｜' in lj):
                    # 表格体只吃竖线行；碰到普通正文说明表已经结束，
                    # 不能吞掉（原来会把这段正文静默丢弃）
                    if not re.match(r'^(表注|表题|caption)\s*[:|｜]', lj):
                        break
                body.append(lj)
                j += 1

            if tag == 'TABLE':
                cap = inline_cap
                note = ""
                rows_lines = []
                # 表注行本身也带竖线（"表注 | 表1-1　xxx"），必须先认成表题，
                # 否则会被当成一行数据画进表格里。
                # 注意「表注」和「表题」是两回事：表注是表下的小字说明，
                # 早先把两者混为一谈，表注会把真正的表题顶掉。
                for b in body:
                    bm = re.match(r'^(表注|表题|caption)\s*[:|｜]\s*(.*)$', b)
                    if bm:
                        v = bm.group(2).strip()
                        # 两种历史写法都要吃：
                        #   「表注 | 表1-1　标题」——编号打头的其实是表题
                        #   「表注 | 数据来源：xxx」——才是真的表下小字
                        if bm.group(1) == '表注' and not _looks_like_caption(v):
                            note = v
                        else:
                            cap = v or cap
                        continue
                    if '|' in b or '｜' in b:
                        rows_lines.append(b)
                # 标签里带了编号（[TABLE_2-1]）就以它为准，正文引用才对得上；
                # 但表题自己已经写了编号就不能再拼一次（会变成「表1-1　表1-1　…」）。
                if not _looks_like_caption(cap):
                    if tag_no:
                        cap = ("%s　%s" % (_cap_from_tag(tag_no, '表'), cap)
                               if cap else _cap_from_tag(tag_no, '表'))
                if len(rows_lines) >= 1:
                    blocks.append(('table_raw', rows_lines, cap, note))
            else:
                # CHART_xxx / FIG_xxx
                cap = inline_cap
                body2 = []
                for b in body:
                    bm = re.match(r'^(图注|caption)\s*[:|｜]\s*(.*)$', b)
                    if bm:
                        cap = bm.group(2).strip()
                    else:
                        body2.append(b)
                try:
                    spec = parse_chart_block(kind_sub or 'LINE', body2)
                except Exception as e:
                    # 图表块数据不全：跳过这张图，但不能连累整份报告。
                    # 不要把报错写进正文——那是学生要交的稿子。
                    _WARNINGS.append(f"有图表因数据不全被跳过（{e}）")
                    i = j
                    continue
                if not cap:
                    cap = _cap_from_tag(tag_no, '图')
                if cap and not spec.get('caption'):
                    spec['caption'] = cap
                blocks.append(('chart', spec, cap or spec.get('caption', '')))
            i = j
            continue

        # ── 2) 标题 ──
        h = _match_heading(line)
        if h:
            blocks.append(('heading', h[0], h[1], h[2]))
            i += 1
            continue

        # ── 3) 无标签的管道表格 ──
        if '|' in line or '｜' in line:
            table_lines, j = _split_table_lines(lines, i)
            if len(table_lines) >= 2:
                blocks.append(('table_raw', table_lines, ''))
                i = j
                continue

        # ── 4) 普通段落 ──
        blocks.append(('para', clean_inline(line)))
        i += 1

    return blocks


def _parse_table_lines(table_lines):
    norm = [t.replace('｜', '|') for t in table_lines]
    headers = [h.strip() for h in norm[0].split('|') if h.strip() != '']
    rows = []
    for ln in norm[1:]:
        cells = [c.strip() for c in ln.split('|')]
        # 去掉首尾空列（AI 常写成 | a | b |）
        while cells and cells[0] == '':
            cells.pop(0)
        while cells and cells[-1] == '':
            cells.pop()
        if not cells:
            continue
        # 跳过 markdown 分隔线 |---|---|
        if all(re.fullmatch(r':?-{2,}:?', c) for c in cells if c):
            continue
        if len(cells) < len(headers):
            cells += [''] * (len(headers) - len(cells))
        elif len(cells) > len(headers):
            cells = cells[:len(headers)]
        rows.append(cells)
    return headers, rows


def _clean_axis(name):
    """'电压 U0 / V' → '电压 U0'，让图注读起来不像公式。"""
    s = re.sub(r'\s*/\s*[^/]*$', '', str(name)).strip()
    return s or str(name).strip()


def _auto_caption(headers, spec):
    """给自动补出来的图起一个人话标题。"""
    series = spec.get("series") or []
    label = _clean_axis(headers[0]) if headers else ""
    if spec.get("xlabel"):
        label = _clean_axis(spec["xlabel"])
    if series and label:
        tail = "拟合曲线" if spec.get("fit") else "变化曲线"
        return f"{_clean_axis(series[0]['name'])}随{label}{tail}"
    if series:
        return f"{_clean_axis(series[0]['name'])}对比图"
    return ""


def _merge_paragraphs(blocks):
    """把被硬换行拆碎的正文合并回整段，避免每行一个缩进段落。"""
    merged = []
    for blk in blocks:
        if blk[0] != 'para':
            merged.append(blk)
            continue
        text = blk[1]
        if not merged:
            merged.append(blk)
            continue
        prev = merged[-1]
        if prev[0] == 'para':
            prev_text = prev[1]
            ends_open = not re.search(r'[。！？；：…"”』」\)）]$', prev_text)
            starts_list = bool(re.match(r'^(\d+[、.．)]|[①-⑳]|[（(]\d+[)）])', text))
            # 「实验名称：xxx」「指导教师：xxx」这类标签行是独立条目，
            # 合并会把几条信息糊成一句话（"实验报告实验名称：…"），必须排除
            label_line = bool(re.match(r'^[^：:]{1,10}[：:]', text)) or \
                bool(re.match(r'^[^：:]{1,10}[：:]', prev_text))
            # 目录条目（「实验一 ……… 3」）必须一条一行，合成一段会糊成一片
            toc_line = ('…' in text) or ('…' in prev_text)
            # 「1. 阻尼比 ζ 对动态性能的影响」这种小标题行后面紧跟正文时，
            # 合并会把标题和正文糊成一句（"…的影响图 2-1 中，…"），必须排除
            head_item = bool(re.match(
                r'^(?:\d+[、.．]|[（(]\d+[)）]|[①-⑳])\s*[^，。；：！？]{2,24}$',
                prev_text))
            if ends_open and not starts_list and not label_line and not toc_line \
                    and not head_item and len(prev_text) < 260:
                merged[-1] = ('para', prev_text + text)
                continue
        merged.append(blk)
    return merged


# ============================================================================
# 主渲染
# ============================================================================
def render_content(doc, content: str, options: RenderOptions = None):
    """把一段文本内容渲染进 doc（供 generate_docx / report_builder 复用）。"""
    if options is None:
        options = RenderOptions()

    blocks = _merge_paragraphs(parse_blocks(content))
    num = _Numberer()
    auto_charts = 0

    # 跳过与标题重复的首行
    if blocks:
        first = blocks[0]
        head = first[1] if first[0] in ('para', 'heading') else ''
        if head and len(head) < 20 and ("实验报告" in head or "报告" in head and len(head) < 8
                                        or head == (options.report_title or "")):
            blocks = blocks[1:]

    chart_dir = options.chart_dir
    if chart_dir is None:
        chart_dir = os.path.join(os.getcwd(), "_figures")
    os.makedirs(chart_dir, exist_ok=True)

    fig_seq = 0  # 图片文件序号（唯一化用）

    def _next_img_path(prefix):
        nonlocal fig_seq
        fig_seq += 1
        return os.path.join(chart_dir, f"{prefix}_{fig_seq:02d}.png")

    def _chart_follows(idx):
        """该表格后面紧跟手绘图 → 不再自动补图，避免重复。

        中间常隔着说明文字或公式，所以往后看到 5 个块；
        一旦碰到新标题/新表格就停（说明那段已经结束了）。
        """
        for blk2 in blocks[idx + 1: idx + 6]:
            if blk2[0] == 'chart':
                return True
            if blk2[0] in ('table_raw', 'heading'):
                break
        return False

    for idx, blk in enumerate(blocks):
        kind = blk[0]

        if kind == 'heading':
            _, text, level, centered = blk
            add_heading(doc, text, level=level, centered=centered)

        elif kind == 'pagebreak':
            # 下一个块就是实验标题时，这一页由标题的「段前分页」自己翻，
            # 再加一个分页符会多出一张白纸
            nxt = blocks[idx + 1] if idx + 1 < len(blocks) else None
            if nxt and nxt[0] == 'heading' and nxt[2] == 1 and _is_lab_title(nxt[1]):
                continue
            if nxt and nxt[0] == 'section':
                continue          # 分节符本身就是新页，别再插一张空页
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

        elif kind == 'section':
            doc.add_section(WD_SECTION.NEW_PAGE)

        elif kind == 'toc':
            add_toc(doc)
            try:
                doc._zg_has_toc = True
            except Exception:
                pass

        elif kind == 'image':
            _, img_path, cap, tag = blk
            if os.path.exists(img_path):
                add_picture_centered(doc, img_path, options.figure_width_cm)
                add_caption(doc, num.next_fig(cap))
            else:
                _WARNINGS.append("图片不存在，已跳过：%s" % img_path)

        elif kind == 'para':
            add_body_text(doc, blk[1])

        elif kind == 'formula':
            add_formula(
                doc, blk[1], chart_dir, _next_img_path("formula"),
                width_limit_cm=options.figure_width_cm,
            )

        elif kind == 'table_raw':
            table_lines, cap = blk[1], blk[2]
            note = blk[3] if len(blk) > 3 else ""
            headers, rows = _parse_table_lines(table_lines)
            if not headers or not rows:
                continue
            add_table(doc, headers, rows, caption=num.next_tab(cap), note=note)

            # 数值表自动补图（AI 忘写图表时的兜底）
            if not options.auto_chart or auto_charts >= options.max_auto_charts:
                continue
            if _chart_follows(idx):
                continue
            if any(any(k in h for k in _SKIP_HEADERS) for h in headers):
                continue
            try:
                path, spec = render_from_table(headers, rows, _next_img_path("auto_table"))
                if path:
                    add_picture_centered(doc, path, options.figure_width_cm)
                    add_caption(doc, num.next_fig(_auto_caption(headers, spec)))
                    auto_charts += 1
            except ChartError:
                pass
            except Exception:
                pass

        elif kind == 'chart':
            _, spec, cap = blk
            cap = cap or spec.get("caption", "")
            if not cap:
                # 没写图注时别只留个「图1」：优先用图表标题，其次按数据自动起名
                cap = (spec.get("title") or "").strip()
            if not cap:
                cap = {"flow": "实验流程图", "block": "系统组成框图"}.get(spec.get("kind"), "")
            if not cap:
                cap = "数据图表"
            try:
                img = _next_img_path("chart")
                # 图上自带图名（像 Excel 截图那样），图注写在图下方补充编号和曲线信息；
                # 只有「图注就是图名」的老数据才会关掉图内标题，避免同一句话出现两遍
                spec_title = (spec.get("title") or "").strip()
                same = spec_title and cap.strip().startswith(spec_title) and len(cap.strip()) <= len(spec_title) + 4
                render_chart(spec, img, draw_title=bool(spec_title) and not same)
                add_picture_centered(doc, img, options.figure_width_cm)
                add_caption(doc, num.next_fig(cap))
                auto_charts += 1
            except Exception as e:
                add_body_text(doc, f"[图表生成失败：{e}]", indent=False)

    return doc


def generate_docx(conversation: list, title: str = "课程设计报告", options: RenderOptions = None):
    """把对话历史（取最后一条 AI 回复）渲染为 Word 文档。"""
    if options is None:
        options = RenderOptions()
    if not options.report_title:
        options.report_title = title

    doc = Document()
    _set_style_font(doc, 'Normal')

    # python-docx 的默认模板是 US Letter（21.59×27.94 cm），
    # 中文课程报告一律要求 A4（21.0×29.7 cm）。不显式设就会导出成 Letter，
    # 打印时缩边、页数也不对——这是踩过的坑。
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(3.17)
        section.right_margin = Cm(3.17)

    if options.cover:
        add_cover(doc, options.cover, title)
    else:
        # 有封面时正文不再重复一遍标题（封面已经写了报告名）
        add_title(doc, title)

    content = ""
    for msg in reversed(conversation):
        if msg.get("role") == "assistant":
            content = msg.get("content", "")
            break

    if not content.strip():
        add_body_text(doc, "（暂无内容）")
        return doc

    render_content(doc, content, options)

    if options.page_numbers:
        _apply_page_numbering(doc, bool(options.cover), bool(getattr(doc, '_zg_has_toc', False)))

    return doc


def _apply_page_numbering(doc, has_cover: bool, has_toc: bool):
    """封面不编页码；有目录时目录用罗马数字、正文用阿拉伯数字从 1 起算。

    目录里的页码是 Word 更新域时按「显示出来的页码」填的，
    所以节里必须显式设 w:pgNumType w:start=1，页码才不会从封面连续数下来。
    """
    sections = list(doc.sections)
    if not sections:
        return

    # 后面 add_section() 新增的节会继承上一节的 sectPr，但保险起见统一钉成 A4
    for s in sections:
        s.page_width = Cm(21.0)
        s.page_height = Cm(29.7)

    start = 1 if (has_cover and len(sections) > 1) else 0
    if has_cover and len(sections) == 1:
        # 只有一节（没有分节符），页码只能从封面算起，保持旧行为
        add_page_number_footer(doc)
        return

    if has_toc and len(sections) > start + 1:
        toc_sec = sections[start]
        body_secs = sections[start + 1:]
        set_page_numbering(toc_sec, 'lowerRoman', 1)
        add_page_number_footer(doc, [toc_sec])
        set_page_numbering(body_secs[0], 'decimal', 1)
        add_page_number_footer(doc, body_secs)
    else:
        body_secs = sections[start:]
        if body_secs:
            set_page_numbering(body_secs[0], 'decimal', 1)
            add_page_number_footer(doc, body_secs)

    return doc


def save_docx(doc, filepath: str):
    os.makedirs(os.path.dirname(os.path.abspath(filepath)) or ".", exist_ok=True)
    doc.save(filepath)
    return filepath
