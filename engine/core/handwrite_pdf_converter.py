# -*- coding: utf-8 -*-
"""
手写体转换器 — PDF 版
使用 PyMuPDF + 李国夫字体家族，先注册字体再渲染，彻底解决乱码
"""

import os
import random
import fitz
from datetime import datetime
from docx import Document


# =========== 扰动参数 ===========
class HandWriteParams:
    def __init__(self):
        self.font_size = 22
        self.line_spacing = 1.3
        self.char_spacing = 2.0
        self.line_jitter_x = 12.0
        self.line_jitter_y = 3.0
        self.jitter_pos = 0.8
        self.jitter_size = 1.0

    def apply_jitter(self):
        p = HandWriteParams()
        p.font_size = self.font_size
        p.line_spacing = self.line_spacing + random.uniform(-0.1, 0.1)
        p.char_spacing = self.char_spacing + random.uniform(-1, 1)
        p.line_jitter_x = self.line_jitter_x * random.uniform(0.5, 1.5)
        p.line_jitter_y = self.line_jitter_y * random.uniform(0.5, 1.5)
        p.jitter_pos = self.jitter_pos * random.uniform(0.5, 1.5)
        p.jitter_size = self.jitter_size * random.uniform(0.5, 1.5)
        return p


# =========== 字体(名称, 路径, 权重) ===========
from core.paths import font_dir as _resolve_font_dir

_FONT_DIR = _resolve_font_dir()

FONT_POOL = [
    ("F0", os.path.join(_FONT_DIR, "李国夫手写体.ttf"), 40),
]
extra = [
    ("F1", os.path.join(_FONT_DIR, "李国夫_变体_v2_1.ttf"), 20),
    ("F2", os.path.join(_FONT_DIR, "李国夫_变体_v2_2.ttf"), 20),
    ("F3", os.path.join(_FONT_DIR, "李国夫_变体_v2_3.ttf"), 20),
]
for name, fp, w in extra:
    if os.path.exists(fp):
        FONT_POOL.append((name, fp, w))

if not os.path.exists(FONT_POOL[0][1]):
    FONT_POOL = [f for f in FONT_POOL if os.path.exists(f[1])]


def pick_font():
    weights = [f[2] for f in FONT_POOL]
    return random.choices(FONT_POOL, weights=weights, k=1)[0]


# =========== 工具 ===========
FONT_CACHE = {}

def get_font_object(fp):
    if fp not in FONT_CACHE:
        FONT_CACHE[fp] = fitz.Font(fontfile=fp)
    return FONT_CACHE[fp]

def measure(text, fp, fs):
    return get_font_object(fp).text_length(text, fontsize=fs)


# =========== 渲染 ===========
def convert_docx_to_handwrite_pdf(input_path, output_path=None, title="课程设计报告"):
    if output_path is None:
        base = os.path.splitext(input_path)[0]
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = f"{base}_手写体_{ts}.pdf"

    random.seed()

    src = Document(input_path)
    all_text = []
    for para in src.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        is_title = len(text) < 30 and (text.startswith('第') or text.startswith('一') or text.startswith('二'))
        all_text.append(('title' if is_title else 'body', text))

    doc = fitz.open()
    page_w, page_h = 595, 842
    margin_left, margin_right = 60, page_w - 60
    margin_top, margin_bottom = 60, page_h - 60

    page = doc.new_page(width=page_w, height=page_h)

    # ── 注册全部字体到 PDF ──
    for fname, fpath, _ in FONT_POOL:
        page.insert_font(fontname=fname, fontfile=fpath)

    base_params = HandWriteParams()
    current_page = page
    y = margin_top + 20

    # 标题
    fn0, fp0, _ = FONT_POOL[0]
    tw = measure(title, fp0, 24)
    title_x = (page_w - tw) / 2
    current_page.insert_text(fitz.Point(title_x, y), title, fontname=fn0, fontsize=24, color=(0,0,0))
    y += 40

    for tag, text in all_text:
        params = base_params.apply_jitter()

        if tag == 'title':
            fn, fp, _ = pick_font()
            tw = measure(text, fp, 22)
            tx = (page_w - tw) / 2 + random.uniform(-3, 3)
            current_page.insert_text(fitz.Point(tx, y), text, fontname=fn, fontsize=22, color=(0,0,0))
            y += 30
            continue

        text = text.strip()
        line_dx = random.uniform(-params.line_jitter_x, params.line_jitter_x)
        line_dy = random.uniform(-params.line_jitter_y, params.line_jitter_y)
        line_height = params.font_size * params.line_spacing

        if y + line_height > margin_bottom:
            current_page = doc.new_page(width=page_w, height=page_h)
            for fname, fpath, _ in FONT_POOL:
                current_page.insert_font(fontname=fname, fontfile=fpath)
            y = margin_top

        x = margin_left + line_dx

        # 按 3~6 字切块
        chunks = []
        i = 0
        while i < len(text):
            size = random.randint(3, 6)
            chunks.append(text[i:i+size])
            i += size

        for chunk in chunks:
            fn, fp, _ = pick_font()
            fs = params.font_size + random.uniform(-params.jitter_size, params.jitter_size)
            if x + measure(chunk, fp, fs) > margin_right:
                x = margin_left + line_dx
                y += line_height
            # 原先是先画再判断，文字会一路画到纸外；
            # 这里改成先判断换行/换页，保证不越界
            if y > margin_bottom:
                current_page = doc.new_page(width=page_w, height=page_h)
                for fname, fpath, _ in FONT_POOL:
                    current_page.insert_font(fontname=fname, fontfile=fpath)
                y = margin_top
            current_page.insert_text(fitz.Point(x, y + line_dy), chunk,
                                      fontname=fn, fontsize=fs, color=(0, 0, 0))
            x += measure(chunk, fp, fs) + params.char_spacing + random.uniform(-1, 1)
        y += line_height

    doc.save(output_path)
    print(f"手写体PDF已保存: {output_path}")
    return output_path