# -*- coding: utf-8 -*-
"""
手写体 PDF 转换器 — 基于 ReportLab

渲染能力（按 docx body 原始顺序，保证图文位置一致）：
- 段落：逐字换字体 + 字旋转 + 行倾斜 + 位置/字号抖动
- 表格：按原表结构重绘网格（表头加粗居中）
- 图片：从 docx 内嵌关系里取出原图，等比缩放后插入，图表不会丢
- 自动换行 / 分页 / 编号标题居中

依赖：reportlab、python-docx、Pillow
"""

import io
import math
import os
import random
import re
import sys
import tempfile
from datetime import datetime

from docx import Document
from docx.oxml.ns import qn as _qn

from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.utils import ImageReader


# =========== 字体路径 ===========
from core.paths import font_dir as _resolve_font_dir


def _font_dir():
    return _resolve_font_dir()


_FONT_DIR = _font_dir()

FONT_POOL = []
_font_files = [
    ("李国夫手写体", "李国夫手写体.ttf", 40),
    ("李国夫变体1", "李国夫_变体_v2_1.ttf", 20),
    ("李国夫变体2", "李国夫_变体_v2_2.ttf", 20),
    ("李国夫变体3", "李国夫_变体_v2_3.ttf", 20),
]
for _name, _fname, _w in _font_files:
    _fp = os.path.join(_FONT_DIR, _fname)
    if os.path.exists(_fp):
        FONT_POOL.append((_name, _fp, _w))

_REGISTERED = False

# 纸张样式：False = 普通 A4 白纸（无边框、无横线）；True = 红框横线稿纸
RULED_PAPER = False

# 从第几页开始标页码：默认 2（封面不标）。合并报告设 ZG_HW_NUMBER_FROM=3，
# 封面和目录都不标号，正文第一页正好对应目录里写的页码。
_NUMBER_FROM = int(os.environ.get('ZG_HW_NUMBER_FROM', '2') or 2)


class HandWriteParams:
    def __init__(self):
        self.font_size = 16
        self.line_spacing = 1.55
        self.line_jitter_x = 10.0
        self.line_jitter_y = 2.5
        self.line_tilt = 0.5
        self.jitter_pos = 0.7
        self.jitter_size = 0.7
        self.jitter_rot = 1.8

    def apply_jitter(self):
        p = HandWriteParams()
        p.font_size = self.font_size
        p.line_spacing = self.line_spacing + random.uniform(-0.05, 0.05)
        p.line_jitter_x = self.line_jitter_x * random.uniform(0.5, 1.5)
        p.line_jitter_y = self.line_jitter_y * random.uniform(0.5, 1.5)
        p.line_tilt = self.line_tilt * random.uniform(0.5, 1.5)
        p.jitter_pos = self.jitter_pos * random.uniform(0.5, 1.5)
        p.jitter_size = self.jitter_size * random.uniform(0.5, 1.5)
        p.jitter_rot = self.jitter_rot * random.uniform(0.5, 1.5)
        return p


def pick_font():
    weights = [f[2] for f in FONT_POOL]
    chosen = random.choices(FONT_POOL, weights=weights, k=1)[0]
    return chosen[0], chosen[1]


# 拉丁字母单独用一支拉丁手写体：李国夫写的中文很好，但它的 F 画得像「千」、
# V 画得像「√」，F/V 表、mV/mm 这类单位满篇都是，混排之后可读性明显更好。
LATIN_FONT_NAME = "HW-LATIN"
LATIN_FONT_FILE = os.path.join(_FONT_DIR, "手写_拉丁.ttf")


def latin_font():
    """返回拉丁手写体名字；没有该字体文件时返回 None（退回中文字体）。"""
    if os.path.exists(LATIN_FONT_FILE):
        return LATIN_FONT_NAME
    return None


def font_for_char(ch):
    """按字符选字体：ASCII 字母走拉丁手写体，其余走中文手写体。"""
    lat = latin_font()
    if lat and ch.isascii() and ch.isalpha():
        return lat
    return pick_font()[0]


def register_fonts():
    global _REGISTERED
    if _REGISTERED:
        return
    for name, fpath, _w in FONT_POOL:
        pdfmetrics.registerFont(TTFont(name, fpath))
    if os.path.exists(LATIN_FONT_FILE):
        try:
            pdfmetrics.registerFont(TTFont(LATIN_FONT_NAME, LATIN_FONT_FILE))
        except Exception:
            pass
    _REGISTERED = True


# ---- 缺字降级：手写字体没有 Unicode 上下标字形 ----
_GLYPH_SUB = {
    '₀': '0', '₁': '1', '₂': '2', '₃': '3', '₄': '4',
    '₅': '5', '₆': '6', '₇': '7', '₈': '8', '₉': '9',
    '₊': '+', '₋': '-', '₌': '=', '₍': '(', '₎': ')',
    'ₐ': 'a', 'ₑ': 'e', 'ₒ': 'o', 'ₓ': 'x', 'ₕ': 'h', 'ₖ': 'k',
    'ₗ': 'l', 'ₘ': 'm', 'ₙ': 'n', 'ₚ': 'p', 'ₛ': 's', 'ₜ': 't',
    '⁰': '0', '¹': '1', '²': '2', '³': '3', '⁴': '4',
    '⁵': '5', '⁶': '6', '⁷': '7', '⁸': '8', '⁹': '9',
    '⁺': '+', '⁻': '-', '⁼': '=', '⁽': '(', '⁾': ')', 'ⁿ': 'n',
}
_GLYPH_OK = {}

# 不能出现在行首的标点（避头尾）。手写排版按字排，句号很容易被挤到下一行行首，
# 真写的时候没人这么写，所以允许它悬在右边界外一点点。
_NO_LINE_START = set("，。、；：？！）】》」』”’%‰℃…·,.;:?!)]}")

# 拉丁词/数字内部的字符：换行时不要把它们从中间切开
# （Eab(tn) 曾经被排成上一行结尾 "Eab(t"、下一行开头 "n)"）
_WORD_CH = set("0123456789"
               "abcdefghijklmnopqrstuvwxyz"
               "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
               ".-+")


def _is_word_char(ch):
    return bool(ch) and ch in _WORD_CH


def _has_glyph(font_name, ch):
    key = (font_name, ch)
    cached = _GLYPH_OK.get(key)
    if cached is not None:
        return cached
    try:
        face = pdfmetrics.getFont(font_name).face
        gid = face.charToGlyph.get(ord(ch), 0)
        # 手写字体把缺失字符映射到末尾的空白占位字形（gid 8000+，宽度 1000），
        # 这种字形画出来是空的，必须当成缺字处理
        ok = 0 < gid < 8000
    except Exception:
        ok = True
    _GLYPH_OK[key] = ok
    return ok


def _fix_char(font_name, ch):
    """字体缺字形时做降级替换，避免正文出现空洞或错字。

    1) 全角 ASCII（Ｆ／Ｖ／（／）：手写字体里这些码位的 cmap 常常错乱，
       Ｆ 会画成「千」、Ｖ 会画成「√」，统一折成半角；
    2) 上下标：这套字体自带的 ¹²³、⁻ 要么是空白字形、要么画成一根竖线，
       所以不再判断字形是否存在，一律降级成普通字符（R² → R2）。
    """
    if '\uff01' <= ch <= '\uff5e':
        return chr(ord(ch) - 0xFEE0)
    if ch in _GLYPH_SUB:
        return _GLYPH_SUB[ch]
    return ch


def _fix_text(font_name, text):
    if not any((c in _GLYPH_SUB) or ('\uff01' <= c <= '\uff5e') for c in text):
        return text
    return "".join(_fix_char(font_name, c) for c in text)


# ---- 中英混排：整串绘制时按字符切字体 ----
def _mixed_width(c, text, size, cn=None):
    cn = cn or FONT_POOL[0][0]
    lat = latin_font()
    if not lat:
        return c.stringWidth(text, cn, size)
    w = 0.0
    for ch in text:
        f = lat if (ch.isascii() and ch.isalpha()) else cn
        w += c.stringWidth(ch, f, size)
    return w


def _draw_mixed(c, x, y, text, size, cn=None):
    cn = cn or FONT_POOL[0][0]
    lat = latin_font()
    if not lat:
        c.setFont(cn, size)
        c.drawString(x, y, text)
        return c.stringWidth(text, cn, size)
    cx = x
    for ch in text:
        f = lat if (ch.isascii() and ch.isalpha()) else cn
        c.setFont(f, size)
        c.drawString(cx, y, ch)
        cx += c.stringWidth(ch, f, size)
    return cx - x


# =========== 版面 ===========
class _Layout:
    def __init__(self, c, page_w, page_h):
        self.c = c
        self.page_w = page_w
        self.page_h = page_h
        self.margin_left = 62
        self.margin_right = page_w - 62
        self.margin_top = page_h - 66
        self.margin_bottom = 66
        self.y = self.margin_top
        self.text_width = self.margin_right - self.margin_left

        # 稿纸参数
        self.frame = 40.0        # 红框距页边（pt）
        self.line_gap = 25.0     # 稿纸横线间距（pt）

        # 已占用区域，画横线/排版时避让
        self.image_boxes = []    # (y0, y1, x0, x1)
        self.table_boxes = []
        self.page_no = 0
        # 行距压缩系数：1.0 = 正常；< 1 时只压行距、不缩字号，
        # 用来把「只剩一两行的尾页」收回到上一页
        self.compact = 1.0

    # ---- 纸张背景 ----
    # 现在按普通 A4 白纸输出：不画任何边框、不画横线。
    # 想恢复「红框稿纸」效果，把 RULED_PAPER 改回 True 即可。
    def paper(self):
        c = self.c
        c.setFillColorRGB(1, 1, 1)
        c.rect(0, 0, self.page_w, self.page_h, fill=1, stroke=0)

        f = self.frame
        if RULED_PAPER:
            # 稿纸横线：非常淡，只做纸张质感，不抢正文
            c.saveState()
            c.setStrokeColorRGB(0.90, 0.90, 0.90)
            c.setLineWidth(0.45)
            y = f + self.line_gap
            while y < self.page_h - f - 6:
                c.line(f + 16, y, self.page_w - f - 16, y)
                y += self.line_gap
            c.restoreState()

            # 红框（外粗内细，经典稿纸边）
            c.saveState()
            c.setStrokeColorRGB(0.78, 0.20, 0.22)
            c.setLineWidth(1.15)
            c.rect(f, f, self.page_w - 2 * f, self.page_h - 2 * f, fill=0, stroke=1)
            c.setLineWidth(0.45)
            c.rect(f + 4, f + 4, self.page_w - 2 * f - 8, self.page_h - 2 * f - 8,
                   fill=0, stroke=1)
            c.restoreState()

        # 页码（封面不标；合并报告可以从第 3 页起才标，让封面+目录保持干净）
        if self.page_no >= _NUMBER_FROM:
            fn, _ = pick_font()
            txt = f"- {self.page_no} -"
            tw = c.stringWidth(txt, fn, 10)
            c.setFillColorRGB(0.35, 0.35, 0.35)
            c.setFont(fn, 10)
            c.drawString((self.page_w - tw) / 2, f - 6, txt)

        c.setFillColorRGB(0, 0, 0)

    def first_page(self):
        self.page_no = 1
        self.paper()
        self.y = self.margin_top

    def new_page(self):
        self.c.showPage()
        self.page_no += 1
        self.image_boxes = []
        self.table_boxes = []
        self.paper()
        self.y = self.margin_top

    def ensure(self, height):
        if self.y - height < self.margin_bottom:
            self.new_page()
            return True
        return False


# =========== 手绘线条工具 ===========
def _clear_box(lay, y0, y1, x0, x1, pad=2.5):
    """在指定区域铺白，避免纸张横线穿过表格/图片。"""
    lay.c.saveState()
    lay.c.setFillColorRGB(1, 1, 1)
    lay.c.rect(x0 - pad, y0 - pad, (x1 - x0) + 2 * pad, (y1 - y0) + 2 * pad,
               fill=1, stroke=0)
    lay.c.restoreState()


def _jline(c, x0, y0, x1, y1, jitter=0.65):
    """略带抖动的手绘直线（折成两段，端点也有偏移）。"""
    mx = (x0 + x1) / 2 + random.uniform(-jitter, jitter)
    my = (y0 + y1) / 2 + random.uniform(-jitter, jitter)
    c.line(x0 + random.uniform(-jitter, jitter), y0 + random.uniform(-jitter, jitter),
           mx, my)
    c.line(mx, my,
           x1 + random.uniform(-jitter, jitter), y1 + random.uniform(-jitter, jitter))


def _snap_y(lay, y, offset=3.0):
    """把基线吸附到稿纸横线上（偏移几磅，让字压在线上而不是穿过线）。

    普通 A4 白纸没有横线，吸附会造成行距忽大忽小，所以直接不处理。
    """
    if not RULED_PAPER:
        return y
    gap = getattr(lay, "line_gap", 0) or 0
    if gap <= 1:
        return y
    base = lay.frame + offset
    k = round((y - base) / gap)
    snapped = base + k * gap
    return snapped if abs(snapped - y) <= gap * 0.5 else y


# =========== 文本渲染 ===========
def _draw_title(lay, text, size=19):
    text = _fix_text(FONT_POOL[0][0], text)
    tw = _mixed_width(lay.c, text, size)
    lay.ensure(size + 18)
    _draw_mixed(lay.c, (lay.page_w - tw) / 2 + random.uniform(-4, 4),
                lay.y - size, text, size)
    lay.y -= size + 22


def _draw_heading(lay, text, size=16, center=False):
    """标题：默认左对齐顶格（与 Word 里的对齐方式保持一致）。"""
    text = _fix_text(FONT_POOL[0][0], text)
    tw = _mixed_width(lay.c, text, size)
    lay.ensure(size + 16)
    if center:
        x = (lay.page_w - tw) / 2 + random.uniform(-4, 4)
    else:
        # 左对齐：贴着左边距，只留一点点手写抖动
        x = lay.margin_left + random.uniform(-1.2, 1.2)
    _draw_mixed(lay.c, x, lay.y - size, text, size)
    lay.y -= size + 16 * getattr(lay, "compact", 1.0)


def _draw_para(lay, text, base: HandWriteParams, indent=True, x_off=0.0):
    """逐字绘制，带行倾斜与抖动。"""
    params = base.apply_jitter()
    line_h = params.font_size * params.line_spacing * getattr(lay, "compact", 1.0)

    lay.ensure(line_h * 2)

    x = lay.margin_left + x_off
    if indent:
        x += params.font_size * 2

    line_start_x = x
    line_angle = random.uniform(-params.line_tilt, params.line_tilt)
    angle_rad = math.radians(line_angle)
    curr_y = lay.y - params.font_size + random.uniform(-params.line_jitter_y, params.line_jitter_y)
    curr_y = _snap_y(lay, curr_y)
    first_line = True
    prev_char = ''
    word_hang = 0

    c = lay.c

    for char in text:
        if char == ' ':
            x += params.font_size * 0.35
            prev_char = ' '
            continue

        fn = font_for_char(char)
        char = _fix_char(fn, char)
        fs = params.font_size + random.uniform(-params.jitter_size, params.jitter_size)
        cw = c.stringWidth(char, fn, fs)

        # 换行判断（留一点右边界容差）
        if x + cw > lay.margin_right - 2:
            # 避头尾：句号逗号这类标点不能掉到下一行行首，
            # 宁可让它悬在右边界外一点点（最多一个字宽）
            hang = (char in _NO_LINE_START
                    and x > line_start_x + 1
                    and x + cw <= lay.margin_right + params.font_size * 1.15)
            # 拉丁词/数字也不从中间断开：允许末尾几个字符挤出去，
            # 像真人写到行尾那样把单词压缩在边界附近
            if not hang and _is_word_char(char) and _is_word_char(prev_char) \
                    and word_hang < 4:
                hang = True
                word_hang += 1
            if not hang:
                curr_y -= line_h
                if curr_y - params.font_size < lay.margin_bottom:
                    lay.new_page()
                    curr_y = lay.margin_top - params.font_size
                curr_y = _snap_y(lay, curr_y)
                x = lay.margin_left + random.uniform(-params.line_jitter_x, params.line_jitter_x) * 0.4
                line_start_x = x
                word_hang = 0
                # 每行独立倾斜，更像真人
                line_angle = random.uniform(-params.line_tilt, params.line_tilt)
                angle_rad = math.radians(line_angle)
                first_line = False

        jx = random.uniform(-params.jitter_pos, params.jitter_pos)
        jy = random.uniform(-params.jitter_pos, params.jitter_pos)
        rot = random.uniform(-params.jitter_rot, params.jitter_rot) + line_angle
        tilt_y = (x - line_start_x) * math.tan(angle_rad)

        c.setFont(fn, fs)
        if abs(rot) > 0.05:
            c.saveState()
            c.translate(x + jx, curr_y + jy + tilt_y)
            c.rotate(rot)
            c.drawString(0, 0, char)
            c.restoreState()
        else:
            c.drawString(x + jx, curr_y + jy + tilt_y, char)

        x += (cw + random.uniform(-0.4, 0.9)) / max(0.3, math.cos(angle_rad))
        prev_char = char

    lay.y = curr_y - line_h * 0.75


# =========== 表格 ===========
def _draw_table(lay, rows, base: HandWriteParams, font_size=11.5):
    if not rows:
        return
    ncol = max(len(r) for r in rows)
    if ncol == 0:
        return
    rows = [r + [''] * (ncol - len(r)) for r in rows]

    col_w = lay.text_width / ncol
    row_h = font_size * 2.0 * getattr(lay, "compact", 1.0)

    header = rows[0]
    rest = rows[1:] if len(rows) > 1 else []

    def draw_segment(seg, with_header):
        """画一段表格（seg 不含表头），返回占用后的 y。"""
        block = ([header] + seg) if with_header else seg
        if not block:
            return lay.y
        top = lay.y
        total_h = row_h * len(block)
        c = lay.c

        # 先用白底盖掉稿纸横线，再手绘网格
        _clear_box(lay, top - total_h, top, lay.margin_left, lay.margin_right, pad=3.0)

        c.saveState()
        c.setStrokeColorRGB(0, 0, 0)
        c.setLineWidth(0.75)
        for ri in range(len(block) + 1):
            yy = top - ri * row_h
            _jline(c, lay.margin_left, yy, lay.margin_left + lay.text_width, yy)
        for ci in range(ncol + 1):
            xx = lay.margin_left + ci * col_w
            _jline(c, xx, top, xx, top - total_h)
        c.restoreState()

        # 外框加粗一点，像手绘时描过边
        c.saveState()
        c.setLineWidth(1.1)
        c.rect(lay.margin_left, top - total_h, lay.text_width, total_h,
               fill=0, stroke=1)
        c.restoreState()

        for ri, row in enumerate(block):
            for ci, cell in enumerate(row):
                txt = str(cell).strip()
                if not txt:
                    continue
                txt = _fix_text(FONT_POOL[0][0], txt)
                # 单元格过长则缩小字号
                fs = font_size
                cn0 = FONT_POOL[0][0]
                while _mixed_width(c, txt, fs, cn0) > col_w - 6 and fs > 6.5:
                    fs -= 0.5
                tw = _mixed_width(c, txt, fs, cn0)
                _draw_mixed(
                    c,
                    lay.margin_left + ci * col_w + (col_w - tw) / 2 + random.uniform(-0.8, 0.8),
                    top - (ri + 1) * row_h + (row_h - fs) / 2 + 1.5 + random.uniform(-0.9, 0.9),
                    txt, fs, cn0,
                )

        lay.table_boxes.append((top - total_h, top, lay.margin_left, lay.margin_right))
        lay.y = top - total_h - 10

    # 本页能放几行（留一行给表头）
    fit = int((lay.y - lay.margin_bottom) // row_h) - 1
    if fit >= len(rest) and fit > 0:
        draw_segment(rest, True)
        return

    # 放不下 → 换页后分段续画，每页重复表头，避免长表丢行
    if fit < 3:
        lay.new_page()
        fit = int((lay.y - lay.margin_bottom) // row_h) - 1

    chunk, rest = rest[:max(fit, 1)], rest[max(fit, 1):]
    draw_segment(chunk, True)

    guard = 0
    while rest and guard < 40:
        guard += 1
        lay.new_page()
        fit2 = int((lay.y - lay.margin_bottom) // row_h) - 1
        chunk, rest = rest[:max(fit2, 1)], rest[max(fit2, 1):]
        draw_segment(chunk, True)


# =========== 图片 ===========
def _draw_images(lay, doc, para_el, _tmpdir):
    """
    从段落 XML 里取出内嵌图片并绘制。
    尺寸优先用 docx 里记录的实际显示尺寸（wp:extent），
    这样公式不会被拉伸到整行、图表保持 14.5cm 的设定宽度。
    """
    from PIL import Image

    drawn = 0
    for drawing in para_el.iter(_qn('w:drawing')):
        blips = list(drawing.iter(_qn('a:blip')))
        if not blips:
            continue
        rid = blips[0].get(_qn('r:embed'))
        if not rid:
            continue
        try:
            part = doc.part.related_parts[rid]
            blob = part.blob
            im = Image.open(io.BytesIO(blob))
            w_px, h_px = im.size
        except Exception:
            continue

        if w_px <= 0 or h_px <= 0:
            continue

        # docx 里声明的显示尺寸（EMU → pt）
        disp_w = disp_h = 0.0
        ext = next(iter(drawing.iter(_qn('wp:extent'))), None)
        if ext is not None:
            try:
                disp_w = int(ext.get('cx')) / 12700.0
                disp_h = int(ext.get('cy')) / 12700.0
            except (TypeError, ValueError):
                disp_w = disp_h = 0.0

        if disp_w > 1 and disp_h > 1:
            target_w, target_h = disp_w, disp_h
            # 超出版心的等比缩小
            if target_w > lay.text_width:
                scale = lay.text_width / target_w
                target_w, target_h = target_w * scale, target_h * scale
        else:
            target_w = lay.text_width
            target_h = target_w * h_px / w_px

        usable_h = lay.margin_top - lay.margin_bottom
        max_h = usable_h * 0.58
        if target_h > max_h:
            target_h = max_h
            target_w = target_h * w_px / h_px
        if target_w <= 1 or target_h <= 1:
            continue

        # 图片是否"小图"（公式级别）—— 小图不占用整行高度，与文字同行更自然
        is_small = target_h < 34

        # 剩余空间不够时：先尝试等比缩小塞进去，缩得太多才换页
        if not is_small:
            avail = lay.y - lay.margin_bottom - 48
            if target_h > avail:
                if avail >= target_h * 0.55:
                    scale = avail / target_h
                    target_h = avail
                    target_w *= scale
                else:
                    lay.new_page()
        else:
            lay.ensure(target_h + 6)

        save_path = os.path.join(_tmpdir, f"img_{drawn}_{random.randint(0, 99999)}.png")
        try:
            if im.mode in ("RGBA", "LA", "P"):
                im = im.convert("RGBA")
                bg = Image.new("RGBA", im.size, (255, 255, 255, 255))
                bg.alpha_composite(im)
                bg = bg.convert("RGB")
                bg.save(save_path, "PNG")
            else:
                im.convert("RGB").save(save_path, "PNG")
        except Exception:
            continue

        x = lay.margin_left + (lay.text_width - target_w) / 2
        top_y = lay.y
        # 图片底下铺白，避免稿纸横线穿透
        _clear_box(lay, top_y - target_h, top_y, x, x + target_w,
                   pad=(1.0 if is_small else 3.0))
        lay.c.drawImage(ImageReader(save_path), x, top_y - target_h,
                        width=target_w, height=target_h,
                        preserveAspectRatio=True)
        # 记录占位，画横线时避开
        lay.image_boxes.append((top_y - target_h, top_y, x, x + target_w))
        # 公式图也要留一点缝，否则下一行文字会顶在公式的下标/括号上
        lay.y = top_y - target_h - (6 if is_small else 12)
        drawn += 1
    return drawn


# =========== 段落文本提取 ===========
def _para_text(p_el):
    parts = []
    for t in p_el.iter(_qn('w:t')):
        if t.text:
            parts.append(t.text)
    return "".join(parts).strip()


def _para_props(p_el):
    """读取段落对齐方式、段前/段后间距（pt）与左缩进（pt）。"""
    align, before, after, ind_left = None, 0.0, 0.0, 0.0
    pPr = p_el.find(_qn('w:pPr'))
    if pPr is None:
        return align, before, after, ind_left
    jc = pPr.find(_qn('w:jc'))
    if jc is not None:
        align = jc.get(_qn('w:val'))
    ind = pPr.find(_qn('w:ind'))
    if ind is not None:
        v = ind.get(_qn('w:left'))
        if v and v.lstrip('-').isdigit():
            ind_left = int(v) / 20.0
    sp = pPr.find(_qn('w:spacing'))
    if sp is not None:
        for attr, key in ((_qn('w:before'), 'b'), (_qn('w:after'), 'a')):
            v = sp.get(attr)
            if v and v.lstrip('-').isdigit():
                if key == 'b':
                    before = int(v) / 20.0
                else:
                    after = int(v) / 20.0
    return align, before, after, ind_left


def _has_page_break(p_el):
    for br in p_el.iter(_qn('w:br')):
        if br.get(_qn('w:type')) == 'page':
            return True
    return False


def _has_section_break(p_el):
    """段落内嵌的「分节符(下一页)」（w:pPr/w:sectPr）。

    封面、目录、正文各自成节时，Word 会把分节符挂在节末段落里，
    docx 里看不到 w:br type="page"；手写稿转换若不认这个符号，
    封面下面就会直接接上第 1 章标题。
    """
    pPr = p_el.find(_qn('w:pPr'))
    if pPr is None:
        return False
    return pPr.find(_qn('w:sectPr')) is not None


def _has_page_break_before(p_el):
    """Word 的「段前分页」属性（w:pageBreakBefore）。

    目录、实验标题这类段落靠这个属性独占一页，而不是插一个分页符空段落——
    空段落会在页首留一行空白，手写稿上很显眼。
    """
    pPr = p_el.find(_qn('w:pPr'))
    if pPr is None:
        return False
    el = pPr.find(_qn('w:pageBreakBefore'))
    if el is None:
        return False
    return el.get(_qn('w:val')) not in ('0', 'false', 'off')


def _max_run_size(p_el, default=12.5):
    """取段落里最大的字号（pt），用于还原封面的字号层次。"""
    best = 0
    for rPr in p_el.iter(_qn('w:rPr')):
        sz = rPr.find(_qn('w:sz'))
        if sz is not None:
            v = sz.get(_qn('w:val'))
            if v and v.isdigit():
                best = max(best, int(v) / 2.0)
    return best or default


def _wrap_width(c, text, fn, size, max_w, measure=None):
    """按实际字宽折行（中文没有空格可断，只能逐字量）。"""
    measure = measure or (lambda t, s: c.stringWidth(t, fn, s))
    lines, cur = [], ""
    for ch in text:
        trial = cur + ch
        if cur and measure(trial, size) > max_w:
            lines.append(cur)
            cur = ch
        else:
            cur = trial
    if cur:
        lines.append(cur)
    return lines


def _draw_centered(lay, text, size=15, before=0.0, after=0.0):
    """居中一段（封面信息、标题、图注等）。超宽自动折行，不会顶出页边。"""
    if before:
        lay.y -= before
    text = _fix_text(FONT_POOL[0][0], text)
    cn = FONT_POOL[0][0]
    measure = lambda t, s: _mixed_width(lay.c, t, s, cn)
    lines = _wrap_width(lay.c, text, cn, size, lay.text_width - 6, measure)

    # 标题类长文本：折成 3 行以上说明字号偏大，压一档更协调
    if len(lines) > 2 and size > 14:
        size = size * 0.86
        lines = _wrap_width(lay.c, text, cn, size, lay.text_width - 6, measure)

    lay.ensure(size * 1.55 * len(lines) + 4)
    for ln in lines:
        tw = measure(ln, size)
        _draw_mixed(lay.c, (lay.page_w - tw) / 2 + random.uniform(-3.5, 3.5),
                    lay.y - size, ln, size, cn)
        lay.y -= size * 1.55 * getattr(lay, "compact", 1.0)
    if after:
        lay.y -= after


def _next_image_height(children, idx, default_pt=0.0):
    """看下一个可绘制元素是不是图片段落，返回它在 docx 里声明的高度（pt）。"""
    for c2 in children[idx + 1: idx + 4]:
        if c2.tag == _qn('w:p'):
            if _para_text(c2):
                return default_pt
            blip = next(iter(c2.iter(_qn('a:blip'))), None)
            if blip is None:
                continue
            ext = next(iter(c2.iter(_qn('wp:extent'))), None)
            if ext is not None:
                try:
                    return int(ext.get('cy')) / 12700.0
                except (TypeError, ValueError):
                    return default_pt
            return default_pt
        break
    return default_pt


def _table_rows(tbl_el):
    rows = []
    for tr in tbl_el.findall(_qn('w:tr')):
        cells = []
        for tc in tr.findall(_qn('w:tc')):
            txt = ""
            for p in tc.findall(_qn('w:p')):
                txt += _para_text(p)
            cells.append(txt.strip())
        if any(cells):
            rows.append(cells)
    return rows


# =========== 主入口 ===========
TAIL_MIN_RATIO = 0.22   # 尾页正文不足整页 22% 视为「孤行页」，尝试压缩重排


def _render_attempt(src_path, out_path, title, compact=1.0):
    """跑一遍完整排版，返回 (页数, 尾页占用比例)。"""
    random.seed()
    c = canvas.Canvas(out_path, pagesize=A4)
    c.setTitle(title)

    page_w, page_h = A4
    lay = _Layout(c, page_w, page_h)
    lay.compact = compact
    lay.first_page()

    base_params = HandWriteParams()
    tmpdir = tempfile.mkdtemp(prefix="hwpdf_")

    src = Document(src_path)
    # 不再重复画标题：docx 里已经有居中标题段落，会按真实字号还原，
    # 否则有封面时标题会被画到封面顶上。
    children = list(src.element.body)
    for idx, child in enumerate(children):
        if child.tag == _qn('w:p'):
            align, before, after, ind_left = _para_props(child)

            # 显式分页符 / 段前分页 / 分节符(下一页)：只有本页已经写过东西才翻页，
            # 否则会在页首白插一张纸
            if _has_page_break(child) or _has_page_break_before(child) \
                    or _has_section_break(child):
                if lay.y < lay.margin_top - 6:
                    lay.new_page()

            text = _para_text(child)

            # 目录不进入手写稿：docx 里的 TOC 是域，未更新时只剩一句提示语，
            # 印上去是硬伤；真正的目录交给印刷版 PDF。
            _flat = text.replace('\u3000', ' ').strip()
            if re.fullmatch(r'目\s*录', _flat) or '将在导出 PDF 时自动更新' in text \
                    or '目录将在' in text or 'HYPERLINK' in text or 'TOC \\o' in text \
                    or any('HYPERLINK' in (i.text or '') or 'TOC' in (i.text or '')
                           for i in child.iter(_qn('w:instrText'))):
                continue

            # 图片（图表/公式）优先处理
            if any(True for _ in child.iter(_qn('a:blip'))):
                _draw_images(lay, src, child, tmpdir)

            if not text:
                # 纯图片段落也要吃掉段后距，否则下一段会贴着图片
                if after:
                    lay.y -= min(after, 16)
                continue

            # 一级标题：除文字特征外，还要求「不缩进」或「居中 / 段前分页」。
            # 封面上的「实验二、……」是缩进条目（ind_left>0），
            # 不加这条会被当成正文一级标题，每行强制翻页，整份稿子只剩标题。
            is_l1 = bool(re.match(
                r'^(实验[一二三四五六七八九十\d]+|第[一二三四五六七八九十\d]+[章节]|[一二三四五六七八九十]+、|目\s*录)',
                text)) and len(text) <= 40 and '…' not in text and (
                ind_left <= 0 or align == 'center' or _has_page_break_before(child))
            is_l2 = bool(re.match(r'^（[一二三四五六七八九十]+）|\d+\.\d+(\.\d+)?\s', text)) and len(text) <= 50
            is_caption = bool(re.match(r'^(图|表)\s*\d', text)) and len(text) <= 60

            # 章标题（实验X / 第X章）独占页首：上一节写到一半也必须翻页，
            # 标题不许贴着别人的尾巴
            if is_l1 and re.match(r'^(实验\s*[一二三四五六七八九十\d]|第[一二三四五六七八九十\d]+[章节])', text):
                if lay.y < lay.margin_top - 6:
                    lay.new_page()

            # 表题不能孤立在页底：先量一下后面那张表还放不放得下
            if is_caption and re.match(r'^表\s*\d', text):
                nxt_tbl = None
                for c2 in children[idx + 1: idx + 4]:
                    if c2.tag == _qn('w:tbl'):
                        nxt_tbl = c2
                        break
                    if c2.tag == _qn('w:p') and _para_text(c2):
                        break
                if nxt_tbl is not None:
                    row_h = 11.5 * 2.0 * compact
                    n_rows = max(len(_table_rows(nxt_tbl)), 1)
                    if n_rows <= 14:
                        # 短表整表搬家：9 行的表被切成 5+4 行、后面再补一遍表头，
                        # 手写报告里没人这么画，宁可留白换页
                        need = row_h * n_rows + 34
                    else:
                        # 长表只保证「表题 + 前几行」能同页，其余跨页续画
                        need = min(row_h * n_rows + 34, row_h * 6)
                    if lay.y - need < lay.margin_bottom:
                        lay.new_page()

            if align == 'center' or is_caption:
                if is_l1:
                    size = 17
                elif is_l2:
                    size = 15
                else:
                    # 用 docx 里的真实字号，还原封面层次；正文图注固定在 12.5
                    size = min(max(_max_run_size(child, 12.5), 11), 30) if not is_caption else 12.5
                _draw_centered(lay, text, size=size,
                               before=before * compact, after=after * compact)
                continue

            # 标题后面紧跟一张放不下的图时，标题跟着图一起换页，不留孤儿标题
            if is_l1 or is_l2:
                img_h = _next_image_height(children, idx)
                if img_h and (lay.y - lay.margin_bottom) < img_h + 30:
                    lay.new_page()

            if is_l1:
                lay.y -= max(before, 10) * compact
                _draw_heading(lay, text, size=17)
                lay.y -= max(after, 2)
            elif is_l2:
                lay.y -= max(before, 6) * compact
                _draw_heading(lay, text, size=15)
                lay.y -= max(after, 2)
            else:
                lay.y -= min(before, 12) * compact
                # 有左缩进的段落（封面信息栏）按缩进量平移，首行不再额外缩两格
                _draw_para(lay, text, base_params,
                           indent=ind_left <= 0, x_off=ind_left)
                if after:
                    lay.y -= min(after, 12) * compact

        elif child.tag == _qn('w:tbl'):
            rows = _table_rows(child)
            _draw_table(lay, rows, base_params)

    c.save()

    usable = lay.margin_top - lay.margin_bottom
    ratio = max(0.0, min(1.0, (lay.margin_top - lay.y) / usable)) if usable else 0.0
    return lay.page_no, ratio


def convert_docx_to_handwrite_pdf(input_path, output_path=None, title="课程设计报告"):
    if not FONT_POOL:
        raise RuntimeError(f"未找到手写字体，请确认 字体/ 目录存在：{_FONT_DIR}")

    if output_path is None:
        base = os.path.splitext(input_path)[0]
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = f"{base}_手写体_{ts}.pdf"

    register_fonts()

    # 尾页只有一两行时（常见于「三、结论」被挤到新页），
    # 依次压一点行距重排，把它收回上一页；都不行就用最紧的一版。
    attempts = [1.0, 0.95, 0.90, 0.85]
    tmps = []
    chosen = None
    best = None
    try:
        for i, k in enumerate(attempts):
            tmp = f"{output_path}.part{i}"
            pages, ratio = _render_attempt(input_path, tmp, title, compact=k)
            tmps.append(tmp)
            best = (tmp, pages, ratio, k)
            if pages <= 1 or ratio >= TAIL_MIN_RATIO:
                chosen = best
                break
        chosen = chosen or best
        if not chosen:
            raise RuntimeError("手写体 PDF 渲染失败：没有产生任何页面")
        os.replace(chosen[0], output_path)
    finally:
        keep = chosen[0] if chosen else None
        for t in tmps:
            if t == keep:
                continue
            try:
                if os.path.exists(t):
                    os.remove(t)
            except OSError:
                pass
    return output_path

    # 清理临时图片
    try:
        for f in os.listdir(tmpdir):
            os.remove(os.path.join(tmpdir, f))
        os.rmdir(tmpdir)
    except OSError:
        pass

    return output_path
