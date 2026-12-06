# -*- coding: utf-8 -*-
r"""
公式渲染器 —— 把 LaTeX 公式渲染成图片，供 Word / 手写 PDF 嵌入

为什么用图片：python-docx 没法写 OMML 公式，而"优秀实验报告"里的公式
必然是分式、下标、根号的排版。mathtext 能画出来，并且可以套用手写字体，
效果接近真人手写公式。

关键取舍（都是实测踩出来的）：
1. mathtext 的 custom 字体集缺 \cdot、\left| 的大号字形（会渲染成黑块），
   所以渲染前统一做命令降级；
2. 公式里若含中文（如 R_{x测}），mathtext 无法排版，返回 None 由上层降级；
3. 不缩放：按「原生物理尺寸」输出，字形大小就等于设定的磅值，
   插入文档时不拉伸，字号自然与正文协调。
"""

import os
import re
import sys

_CJK_RE = re.compile(r'[\u4e00-\u9fff\u3000-\u303f]')

# 渲染前的命令降级表（只做 mathtext 不认识的命令，不再为了手写字体砍结构）
_SANITIZE = [
    (r'\\dfrac', r'\\frac'),
    (r'\\tfrac', r'\\frac'),
    (r'\\text\{([^{}]*)\}', r'\\mathrm{\1}'),
    (r'\\rm\b', r'\\mathrm'),
    (r'\\displaystyle', ''),
    (r'\\limits', ''),
    (r'\\nonumber', ''),
    (r'\\\\', ' '),
]

# 含这些命令的公式结构复杂，必须用真正的数学字体排版；
# custom（手写）字体集缺分式/根号的度量，硬套会错位。
_COMPLEX_RE = re.compile(
    r'\\(frac|dfrac|tfrac|sqrt|sum|int|prod|oint|lim|exp|log|ln|left|right|'
    r'overline|underline|hat|bar|vec|begin|end|matrix|cases|binom|pm|mp)'
)

_MPL_STATE = {"ready": False, "font_name": None, "has_hand": False}


def _init_matplotlib(prefer_handwrite=True):
    """注册字体，返回 (plt, 字体名, 是否手写体)。字体集由 _apply_mathfont 按公式切换。"""
    if _MPL_STATE["ready"]:
        return _MPL_STATE["plt"], _MPL_STATE["font_name"], _MPL_STATE["has_hand"]

    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager

    name, has_hand = None, False
    if prefer_handwrite:
        try:
            from core.paths import font_dir
            for fname in ("李国夫手写体.ttf", "李国夫_变体_v2_1.ttf"):
                fp = os.path.join(font_dir(), fname)
                if os.path.exists(fp):
                    font_manager.fontManager.addfont(fp)
                    name = font_manager.FontProperties(fname=fp).get_name()
                    has_hand = True
                    break
        except Exception:
            name, has_hand = None, False

    plt.rcParams["mathtext.fontset"] = "stix"
    _MPL_STATE.update({"ready": True, "plt": plt, "font_name": name, "has_hand": has_hand})
    return plt, name, has_hand


def _apply_mathfont(hand: bool):
    """按公式复杂度切换数学字体：简单公式用手写体，复杂公式用 STIX。"""
    import matplotlib.pyplot as plt

    if hand and _MPL_STATE.get("has_hand"):
        plt.rcParams["mathtext.fontset"] = "custom"
        for key in ("mathtext.rm", "mathtext.it", "mathtext.bf",
                    "mathtext.cal", "mathtext.sf", "mathtext.tt"):
            plt.rcParams[key] = _MPL_STATE["font_name"]
    else:
        plt.rcParams["mathtext.fontset"] = "stix"


def clean_latex(latex: str) -> str:
    """去掉包裹符号并做命令降级。"""
    s = latex.strip()
    s = re.sub(r'^\$\$(.*)\$\$$', r'\1', s, flags=re.S)
    s = re.sub(r'^\$(.*)\$$', r'\1', s, flags=re.S)
    s = re.sub(r'^\\\[(.*)\\\]$', r'\1', s, flags=re.S)
    s = re.sub(r'^\\\((.*)\\\)$', r'\1', s, flags=re.S)
    s = s.replace('　', ' ')
    for pat, rep in _SANITIZE:
        s = re.sub(pat, rep, s)
    return s.strip()


def is_renderable(latex: str) -> bool:
    """含中文或为空则不适合用 mathtext 渲染。"""
    s = clean_latex(latex)
    return bool(s) and not _CJK_RE.search(s)


def render_formula(latex, out_path, font_pt=18, dpi=300, color="#111111", prefer_handwrite=True):
    """
    渲染单个公式为 PNG。

    返回 (path, width_cm, height_cm)；不适合渲染返回 (None, 0, 0)。
    width_cm/height_cm 是「原生尺寸」——按它插入，字形大小正好等于 font_pt。
    """
    if not is_renderable(latex):
        return None, 0.0, 0.0

    plt, name, has_hand = _init_matplotlib(prefer_handwrite)
    body = clean_latex(latex)

    # 复杂结构用 STIX 保证排版正确；简单公式才用手写体，兼顾"手写感"
    hand = bool(prefer_handwrite) and not _COMPLEX_RE.search(body)
    _apply_mathfont(hand)

    try:
        fig = plt.figure(figsize=(0.01, 0.01), dpi=dpi)
        text = fig.text(0, 0, f"${body}$", fontsize=font_pt, color=color)
        fig.canvas.draw()
        bbox = text.get_window_extent(renderer=fig.canvas.get_renderer())
        width_in = bbox.width / dpi
        height_in = bbox.height / dpi
        fig.set_size_inches(width_in + 0.04, height_in + 0.04)
        text.set_position((0.02 / (width_in + 0.04), 0.02 / (height_in + 0.04)))
        text.set_va("bottom")
        text.set_ha("left")

        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        fig.savefig(out_path, dpi=dpi, transparent=True,
                    facecolor="none", edgecolor="none", pad_inches=0.01)
        plt.close(fig)
    except Exception:
        try:
            plt.close("all")
        except Exception:
            pass
        return None, 0.0, 0.0

    w_cm = (width_in + 0.04) * 2.54
    h_cm = (height_in + 0.04) * 2.54
    return out_path, w_cm, h_cm


# ---------------------------------------------------------------------------
# 行内公式降级：把简单 LaTeX 变成 Unicode 文本，塞进正文行里
# ---------------------------------------------------------------------------
_SUB = str.maketrans("0123456789+-=()aeoxhklmnpst", "₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₐₑₒₓₕₖₗₘₙₚₛₜ")
_SUP = str.maketrans("0123456789+-=()n", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿ")


def latex_to_unicode(latex: str) -> str:
    """把 $R_x$、$U_0$、$10^{-3}$ 这类简单公式转成可读文本。"""
    s = clean_latex(latex)

    # 去掉字体/文本包裹命令，别把 \mathrm 这几个字母漏进正文
    for _ in range(3):
        s = re.sub(r'\\(?:mathrm|mathbf|mathit|text|operatorname)\{([^{}]*)\}', r'\1', s)
    s = re.sub(r'\\sqrt\{([^{}]*)\}', r'√(\1)', s)
    # \bar{I} / \overline{AB} 这类装饰：手写字体没有组合上划线字形，
    # 直接保留内容，至少不会把 "bar" 三个字母漏进正文
    s = re.sub(r'\\(?:bar|overline|hat|tilde|vec|dot)\{([^{}]*)\}', r'\1', s)
    s = s.replace(r'\left', '').replace(r'\right', '')
    s = s.replace(r'\quad', ' ').replace(r'\qquad', ' ')

    # \frac{a}{b} → a/b
    for _ in range(3):
        s = re.sub(r'\\frac\{([^{}]*)\}\{([^{}]*)\}', r'\1/\2', s)

    greek = {
        r'\alpha': 'α', r'\beta': 'β', r'\gamma': 'γ', r'\delta': 'δ',
        r'\Delta': 'Δ', r'\theta': 'θ', r'\lambda': 'λ', r'\mu': 'μ',
        r'\pi': 'π', r'\rho': 'ρ', r'\sigma': 'σ', r'\omega': 'ω',
        r'\Omega': 'Ω', r'\varphi': 'φ', r'\phi': 'φ', r'\eta': 'η',
        r'\varepsilon': 'ε', r'\epsilon': 'ε', r'\tau': 'τ',
    }
    for k, v in greek.items():
        s = s.replace(k, v)
    symbols = [
        (r'\sum', 'Σ'), (r'\prod', '∏'), (r'\int', '∫'), (r'\partial', '∂'),
        (r'\nabla', '∇'), (r'\circ', '°'), (r'\infty', '∞'),
        (r'\gg', '≫'), (r'\ll', '≪'), (r'\ge', '≥'), (r'\le', '≤'),
        (r'\lll', '⋘'), (r'\approx', '≈'), (r'\equiv', '≡'),
        (r'\propto', '∝'), (r'\sim', '∼'), (r'\perp', '⊥'),
        (r'\angle', '∠'), (r'\degree', '°'), (r'\prime', '′'),
        (r'\because', '∵'), (r'\therefore', '∴'),
        (r'\leftrightarrow', '↔'), (r'\rightarrow', '→'), (r'\to', '→'),
        (r'\times', '×'), (r'\div', '÷'), (r'\pm', '±'), (r'\mp', '∓'),
        (r'\leq', '≤'), (r'\geq', '≥'), (r'\neq', '≠'),
        (r'\infty', '∞'), (r'\%', '%'), (r'\cdot', '·'),
    ]
    # 长命令先替换；用 (?!字母) 兜住 \le / \left、\to / \times 这类前缀冲突
    for k, v in sorted(symbols, key=lambda kv: -len(kv[0])):
        s = re.sub(re.escape(k) + r'(?![A-Za-z])', v, s)
    s = s.replace(r'\{', '').replace(r'\}', '').replace('\\', '')

    # 上标/下标
    def sub_repl(m):
        return m.group(1).translate(_SUB) or m.group(1)

    def sup_repl(m):
        return m.group(1).translate(_SUP) or m.group(1)

    s = re.sub(r'_\{([^{}]*)\}', sub_repl, s)
    s = re.sub(r'_([A-Za-z0-9])', lambda m: sub_repl(m), s)
    s = re.sub(r'\^\{([^{}]*)\}', sup_repl, s)
    s = re.sub(r'\^([A-Za-z0-9])', lambda m: sup_repl(m), s)
    return s.strip()


_INLINE_RE = re.compile(r'\$([^$\n]{1,120})\$')


def replace_inline_math(text: str) -> str:
    """正文里的 $...$ 就地替换成 Unicode，避免行内图片对齐的麻烦。"""
    def repl(m):
        u = latex_to_unicode(m.group(1))
        return u if u else m.group(0)

    return _INLINE_RE.sub(repl, text)
