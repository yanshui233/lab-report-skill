# -*- coding: utf-8 -*-
"""
手写体转换器 — 融合 PDF_HandWrite 扰动算法 + 多字体随机切换 + 划掉 + 黄色纸张
"""

import os
import sys
import random
import math
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from datetime import datetime


# =========== 扰动参数（来自 PDF_HandWrite 算法） ===========
class HandWriteParams:
    """模拟 PDF_HandWrite 的扰动参数体系"""
    def __init__(self):
        self.font_size = 15
        self.line_spacing = 1.0
        self.char_spacing = 0.0
        # 行级扰动
        self.line_jitter_x = 8.0    # 行左右平移量 (pt)
        self.line_jitter_y = 2.0    # 行上下平移量 (pt)
        self.line_tilt = 1.5         # 行整行倾斜量 (度)
        # 字级扰动
        self.jitter_pos = 0.5       # 字位置抖动 (pt)
        self.jitter_size = 0.5      # 字大小抖动 (pt)
        self.jitter_rot = 1.5       # 字旋转抖动 (度)

    def apply_jitter(self):
        """返回新的随机扰动参数"""
        p = HandWriteParams()
        p.font_size = self.font_size
        p.line_spacing = self.line_spacing + random.uniform(-0.1, 0.1)
        p.char_spacing = self.char_spacing + random.uniform(-1, 1)
        p.line_jitter_x = self.line_jitter_x * random.uniform(0.5, 1.5)
        p.line_jitter_y = self.line_jitter_y * random.uniform(0.5, 1.5)
        p.line_tilt = self.line_tilt * random.uniform(0.5, 1.5)
        p.jitter_pos = self.jitter_pos * random.uniform(0.5, 1.5)
        p.jitter_size = self.jitter_size * random.uniform(0.5, 1.5)
        p.jitter_rot = self.jitter_rot * random.uniform(0.5, 1.5)
        return p


# =========== 字体池（现有5种手写字体 + PDF_HandWrite 的2种） ===========
# ── 字体路径解析 ──
# 字体目录只走 core.paths.font_dir()（支持 ZG_FONT_DIR / engine/字体），
# 不再硬编码某个人的桌面路径——换台机器就找不到字体的坑踩过太多次。
from core.paths import font_dir as _resolve_font_dir
_FONT_DIR = _resolve_font_dir()

# ── 李国夫字体家族（统一手写风格）──
FONT_POOL = [("李国夫手写体", os.path.join(_FONT_DIR, '李国夫手写体.ttf'), 40)]
extra_fonts = [
    ("李国夫变体1", os.path.join(_FONT_DIR, '李国夫_变体_v2_1.ttf'), 20),
    ("李国夫变体2", os.path.join(_FONT_DIR, '李国夫_变体_v2_2.ttf'), 20),
    ("李国夫变体3", os.path.join(_FONT_DIR, '李国夫_变体_v2_3.ttf'), 20),
]
for name, fp, w in extra_fonts:
    if os.path.exists(fp):
        FONT_POOL.append((name, fp, w))


def pick_font():
    """按权重随机选字体"""
    weights = [f[2] for f in FONT_POOL]
    chosen = random.choices(FONT_POOL, weights=weights, k=1)[0]
    return chosen[0], chosen[1]


# =========== 渲染工具 ===========
INK_COLOR = RGBColor(0x1A, 0x1A, 0x1A)


def set_font(run, font_name, size, bold=False, color=None):
    run.font.name = font_name
    r = run._element
    rPr = r.find(qn('w:rPr'))
    if rPr is None:
        rPr = OxmlElement('w:rPr')
        r.insert(0, rPr)
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)
    rFonts.set(qn('w:ascii'), font_name)
    rFonts.set(qn('w:hAnsi'), font_name)
    run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = color


def set_page_background(doc):
    background = doc.element.find(qn('w:background'))
    if background is None:
        background = OxmlElement('w:background')
        doc.element.insert(0, background)
    background.set(qn('w:color'), 'FDFAF3')


def add_title(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(24)
    p.paragraph_format.space_after = Pt(12)
    fn, _ = pick_font()
    run = p.add_run(text)
    set_font(run, fn, 16, False, INK_COLOR)
    return p


def add_subtitle(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    fn, _ = pick_font()
    run = p.add_run(text)
    set_font(run, fn, 15, False, INK_COLOR)
    return p


def add_body_text(doc, text, params=None):
    """正文段落 - 每3~6个字切换字体 + 扰动参数"""
    if params is None:
        params = HandWriteParams()

    p = doc.add_paragraph()
    # 行级扰动：倾斜角度 + 左右偏移
    line_angle = random.uniform(-params.line_tilt, params.line_tilt)
    line_dx = random.uniform(-params.line_jitter_x, params.line_jitter_x)
    line_dy = random.uniform(-params.line_jitter_y, params.line_jitter_y)

    # 行间距
    ls = params.line_spacing * random.uniform(0.95, 1.05)
    p.paragraph_format.line_spacing = ls

    # 使用缩进模拟左右偏移
    if abs(line_dx) > 2:
        p.paragraph_format.first_line_indent = Cm(0.74 + line_dx / 40)

    # 按3~6个字切块
    chunks = []
    i = 0
    while i < len(text):
        size = random.randint(3, 6)
        chunks.append(text[i:i+size])
        i += size

    # 随机挑一块「写错划掉再重写」——用真正的删除线，不复制字符
    strike_idx = -1
    if len(chunks) >= 4 and random.random() < 0.25:
        strike_idx = random.randint(1, len(chunks) - 2)

    for idx, chunk in enumerate(chunks):
        fn, _ = pick_font()
        size = params.font_size + random.uniform(-params.jitter_size, params.jitter_size)
        if idx == strike_idx:
            wrong = p.add_run(chunk)
            set_font(wrong, fn, size, False, INK_COLOR)
            wrong.font.strike = True

            fn2, _ = pick_font()
            fixed = p.add_run(chunk)
            set_font(fixed, fn2, size, False, INK_COLOR)
            continue

        run = p.add_run(chunk)
        set_font(run, fn, size, False, INK_COLOR)
        # 字符间距扰动
        spacing = int(params.char_spacing + random.uniform(-params.jitter_pos, params.jitter_pos))
        if spacing != 0:
            rPr = run._element.find(qn('w:rPr'))
            if rPr is not None:
                sp = OxmlElement('w:spacing')
                sp.set(qn('w:val'), str(spacing))
                rPr.append(sp)

    return p


def add_strikethrough(text, count=2):
    """已废弃：旧实现会把错字原样复制一遍，正文会被污染。
    现在「划掉改错」在 add_body_text 里用真正的删除线实现。"""
    return text


def add_table(doc, headers, rows):
    """手写体表格"""
    if not headers or not rows:
        return
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.style = 'Table Grid'

    fn_h, _ = pick_font()
    for j, h in enumerate(headers):
        cell = t.rows[0].cells[j]
        cell.text = ''
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(h)
        set_font(run, fn_h, 14, False, INK_COLOR)

    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            if j >= len(headers):
                break
            cell = t.rows[i + 1].cells[j]
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            fn, _ = pick_font()
            run = p.add_run(str(val))
            set_font(run, fn, 14, False, INK_COLOR)

    p = doc.add_paragraph('')
    p.paragraph_format.line_spacing = Pt(12)


# =========== 主入口 ===========
def convert_docx_to_handwrite(input_path, output_path=None, title="课程设计报告"):
    """
    读取正式排版的 docx，生成手写体版本。
    """
    if output_path is None:
        base = os.path.splitext(input_path)[0]
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = f"{base}_手写体_{ts}.docx"

    random.seed()

    # 读取源文档
    src = Document(input_path)

    # 创建手写体文档
    doc = Document()
    set_page_background(doc)

    # 页面设置
    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.0)

    # 标题
    add_title(doc, title)

    base_params = HandWriteParams()

    # 按 docx body 原始元素顺序处理，保证表格穿插在段落之间
    from docx.oxml.ns import qn as _qn
    for child in src.element.body:
        if child.tag == _qn('w:p'):
            # 段落
            text = ''
            for run in child.findall(_qn('w:r')):
                t = run.find(_qn('w:t'))
                if t is not None and t.text:
                    text += t.text
            text = text.strip()
            if not text:
                continue

            params = base_params.apply_jitter()

            is_title = False
            if len(text) < 30 and (text.startswith('第') or text.startswith('一') or text.startswith('二')):
                is_title = True

            if is_title:
                add_subtitle(doc, text)
            else:
                add_body_text(doc, text, params)

        elif child.tag == _qn('w:tbl'):
            # 表格
            headers = []
            rows = []
            rows_nodes = child.findall(_qn('w:tr'))
            for ri, tr in enumerate(rows_nodes):
                cells = []
                for tc in tr.findall(_qn('w:tc')):
                    cell_text = ''
                    for p in tc.findall(_qn('w:p')):
                        for r in p.findall(_qn('w:r')):
                            t = r.find(_qn('w:t'))
                            if t is not None and t.text:
                                cell_text += t.text
                    cells.append(cell_text.strip())
                if ri == 0:
                    headers = cells
                else:
                    rows.append(cells)
            if headers and rows:
                add_table(doc, headers, rows)

    doc.save(output_path)
    print(f"手写体文档已保存: {output_path}")
    return output_path