# -*- coding: utf-8 -*-
r"""LaTeX → OMML（Office Math Markup Language）原生 Word 公式。

为什么不用图片：图片公式在 Word 里不能双击编辑、字号不随正文、放大会糊。
OMML 是 Word 自带的公式格式（`m:oMathPara`），生成后就是可编辑的原生公式，
字号在套模板时由 `apply_style.py` 同步成正文磅值。

实现范围是实验报告/课程设计里真正会出现的 LaTeX 子集：
    分式、根号、上下标、求和/积分、希腊字母与常用运算符、
    `\left...\right` 定界符、重音/上划线、`\text/\mathrm/\mathbf`、
    `cases` / 矩阵 / `aligned`。
不认识的命令一律抛 OmmlError，由上层回退到图片/Unicode，绝不静默丢符号。
"""

from xml.sax.saxutils import escape as _xml_escape

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_XML_NS = "http://www.w3.org/XML/1998/namespace"

# LaTeX 命令 → Unicode 符号。对齐/关系符让 Word 自己排间距。
SYMBOLS = {
    # 希腊字母
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ε",
    "varepsilon": "ε", "zeta": "ζ", "eta": "η", "theta": "θ", "vartheta": "ϑ",
    "iota": "ι", "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ",
    "pi": "π", "varpi": "ϖ", "rho": "ρ", "varrho": "ϱ", "sigma": "σ",
    "varsigma": "ς", "tau": "τ", "upsilon": "υ", "phi": "ϕ", "varphi": "φ",
    "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ",
    "Pi": "Π", "Sigma": "Σ", "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ",
    "Omega": "Ω",
    # 二元运算
    "pm": "±", "mp": "∓", "times": "×", "div": "÷", "cdot": "⋅", "ast": "∗",
    "star": "⋆", "circ": "∘", "bullet": "∙", "oplus": "⊕", "ominus": "⊖",
    "otimes": "⊗", "odot": "⊙", "cup": "∪", "cap": "∩", "wedge": "∧",
    "vee": "∨", "setminus": "∖", "dagger": "†", "ddagger": "‡",
    # 关系
    "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥", "ne": "≠", "neq": "≠",
    "approx": "≈", "equiv": "≡", "sim": "∼", "simeq": "≃", "cong": "≅",
    "propto": "∝", "ll": "≪", "gg": "≫", "lll": "⋘", "ggg": "⋙",
    "in": "∈", "notin": "∉", "subset": "⊂", "subseteq": "⊆",
    "supset": "⊃", "supseteq": "⊇", "perp": "⊥", "parallel": "∥",
    "mid": "|", "models": "⊨", "vdash": "⊢", "doteq": "≐",
    # 箭头
    "to": "→", "rightarrow": "→", "leftarrow": "←", "leftrightarrow": "↔",
    "Rightarrow": "⇒", "Leftarrow": "⇐", "Leftrightarrow": "⇔",
    "implies": "⇒", "iff": "⇔", "mapsto": "↦", "uparrow": "↑",
    "downarrow": "↓", "nearrow": "↗", "searrow": "↘",
    # 其他
    "infty": "∞", "angle": "∠", "degree": "°", "prime": "′",
    "because": "∵", "therefore": "∴", "forall": "∀", "exists": "∃",
    "neg": "¬", "lnot": "¬", "hbar": "ℏ", "ell": "ℓ", "Re": "ℜ",
    "Im": "ℑ", "aleph": "ℵ", "emptyset": "∅", "varnothing": "∅",
    "dots": "…", "ldots": "…", "cdots": "⋯", "vdots": "⋮", "ddots": "⋱",
    "checkmark": "✓", "square": "□", "triangle": "△", "bigcirc": "○",
    "langle": "⟨", "rangle": "⟩", "lfloor": "⌊", "rfloor": "⌋",
    "lceil": "⌈", "rceil": "⌉", "lvert": "|", "rvert": "|",
    "lVert": "‖", "rVert": "‖", "vert": "|", "Vert": "‖",
    "lbrace": "{", "rbrace": "}", "lbrack": "[", "rbrack": "]",
    "%": "%", "$": "$", "&": "&", "#": "#", "_": "_",
}

# 函数名：直立排版
FUNCTIONS = {
    "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
    "sinh", "cosh", "tanh", "coth", "log", "ln", "lg", "exp", "lim", "max",
    "min", "sup", "inf", "det", "dim", "ker", "deg", "gcd", "arg", "Pr",
    "sgn", "tr", "rank",
}

NARY = {"sum": "∑", "prod": "∏", "coprod": "∐", "int": "∫", "iint": "∬",
        "iiint": "∭", "oint": "∮", "bigcup": "⋃", "bigcap": "⋂"}

SPACES = {",": "\u2009", ":": "\u2005", ";": "\u2005", "!": "",
          " ": " ", "quad": "\u2003", "qquad": "\u2003\u2003", "enspace": "\u2002"}

ACCENTS = {"hat": "\u0302", "widehat": "\u0302", "tilde": "\u0303",
           "widetilde": "\u0303", "vec": "\u20d7", "dot": "\u0307",
           "ddot": "\u0308", "check": "\u030c", "breve": "\u0306",
           "acute": "\u0301", "grave": "\u0300"}

DELIMS = {"{": "{", "}": "}", "|": "‖", "langle": "⟨", "rangle": "⟩",
          "lvert": "|", "rvert": "|", "lVert": "‖", "rVert": "‖",
          "lfloor": "⌊", "rfloor": "⌋", "lceil": "⌈", "rceil": "⌉",
          "lbrace": "{", "rbrace": "}", "lbrack": "[", "rbrack": "]",
          "uparrow": "↑", "downarrow": "↓", "vert": "|", "Vert": "‖"}

MATRIX_DELIMS = {
    "matrix": ("", ""), "pmatrix": ("(", ")"), "bmatrix": ("[", "]"),
    "Bmatrix": ("{", "}"), "vmatrix": ("|", "|"), "Vmatrix": ("‖", "‖"),
    "smallmatrix": ("", ""),
}

CASES_ENVS = {"cases", "dcases", "rcases"}
ALIGN_ENVS = {"aligned", "align", "align*", "gathered", "gather", "gather*",
              "split", "eqnarray", "eqnarray*", "array", "subarray"}


class OmmlError(ValueError):
    """当前公式超出确定性转换子集，调用方应回退图片/Unicode。"""


def _esc(text):
    return _xml_escape(str(text))


def _attr(value):
    return _xml_escape(str(value), {'"': "&quot;", "'": "&apos;"})


def _strip_wrappers(latex):
    s = (latex or "").strip()
    for _ in range(2):
        s = s.strip()
        if s.startswith("$$") and s.endswith("$$") and len(s) >= 4:
            s = s[2:-2]
        elif s.startswith("$") and s.endswith("$") and len(s) >= 2:
            s = s[1:-1]
        elif s.startswith(r"\[") and s.endswith(r"\]"):
            s = s[2:-2]
        elif s.startswith(r"\(") and s.endswith(r"\)"):
            s = s[2:-2]
        else:
            break
    s = s.replace("\u3000", " ")
    # 只做不改变结构的常见别名替换；不能动 \\（cases/矩阵的行分隔）
    for a, b in (("\\dfrac", "\\frac"), ("\\tfrac", "\\frac"),
                 ("\\displaystyle", ""), ("\\textstyle", ""),
                 ("\\scriptstyle", ""), ("\\limits", ""),
                 ("\\nonumber", ""), ("\\notag", "")):
        s = s.replace(a, b)
    return s.strip()


class _Builder:
    def __init__(self, font_pt=12.0):
        try:
            self.font_pt = float(font_pt or 12.0)
        except (TypeError, ValueError):
            self.font_pt = 12.0
        self.half_pt = max(2, int(round(self.font_pt * 2)))

    def run(self, text, style=""):
        if not text:
            return ""
        if not style and any("\u4e00" <= ch <= "\u9fff" for ch in text):
            style = "p"            # 公式里的中文按直立文字排，别变斜体
        mrpr = ""
        if style == "p":
            mrpr = '<m:rPr><m:sty m:val="p"/></m:rPr>'
        elif style == "b":
            mrpr = '<m:rPr><m:sty m:val="b"/></m:rPr>'
        elif style == "bi":
            mrpr = '<m:rPr><m:sty m:val="bi"/></m:rPr>'
        wrpr = (
            '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" '
            'w:eastAsia="宋体"/><w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr>'
            % (self.half_pt, self.half_pt)
        )
        return ('<m:r>%s%s<m:t xml:space="preserve">%s</m:t></m:r>'
                % (mrpr, wrpr, _esc(text)))


def _split_top(raw, sep):
    """按顶层分隔符切分（不切进 {} 与 \\命令 里）。sep 为 '&' 或 '\\\\'。"""
    out, depth, start, i, n = [], 0, 0, 0, len(raw)
    two_bs = "\\\\"
    while i < n:
        c = raw[i]
        if c == "\\":
            if sep == two_bs and depth == 0 and raw.startswith(two_bs, i):
                out.append(raw[start:i])
                i += 2
                start = i
                continue
            i += 2                 # 跳过转义字符（\{、\}、\&），不影响层数
            continue
        if c == "{":
            depth += 1
        elif c == "}":
            depth = max(0, depth - 1)
        elif c == "&" and sep == "&" and depth == 0:
            out.append(raw[start:i])
            i += 1
            start = i
            continue
        i += 1
    out.append(raw[start:])
    return out


class _Parser:
    def __init__(self, text, font_pt=12.0, style=""):
        self.s = text
        self.i = 0
        self.n = len(text)
        self.b = _Builder(font_pt)
        self.style = style

    # ------------------------------------------------------------ 基础扫描
    def peek(self):
        return self.s[self.i] if self.i < self.n else ""

    def skip_ws(self):
        while self.i < self.n and self.s[self.i] in " \t\r\n":
            self.i += 1

    def starts(self, tok):
        return self.s.startswith(tok, self.i)

    def _is_right_stop(self):
        if not self.starts("\\right"):
            return False
        j = self.i + 6
        return j >= self.n or not self.s[j].isalpha()

    def parse(self):
        out = self.seq()
        self.skip_ws()
        if self.i < self.n:
            raise OmmlError("多余字符：%r" % self.s[self.i:self.i + 12])
        if not out.strip():
            raise OmmlError("公式为空")
        return out

    # ------------------------------------------------------------ 序列/原子
    def seq(self, stop_chars="", stop_right=False):
        parts = []
        while True:
            self.skip_ws()
            if self.i >= self.n:
                break
            c = self.s[self.i]
            if c in stop_chars:
                break
            if stop_right and self._is_right_stop():
                break
            if c == "}":
                raise OmmlError("多余的 }")
            if c == "&":
                raise OmmlError("环境外的 &")
            x = self.scripted()
            if x:
                parts.append(x)
        return "".join(parts)

    def scripted(self):
        base = self.atom()
        sub = sup = None
        while True:
            self.skip_ws()
            c = self.peek()
            if c == "_" and sub is None:
                self.i += 1
                sub = self.arg()
            elif c == "^" and sup is None:
                self.i += 1
                sup = self.arg()
            elif c == "'":
                self.i += 1
                primes = "′"
                while self.peek() == "'":
                    primes += "′"
                    self.i += 1
                sup = (sup or "") + self.b.run(primes)
            else:
                break
        return self._attach(base, sub, sup)

    def _attach(self, base, sub, sup):
        e = "<m:e>%s</m:e>" % base
        if sub is None and sup is None:
            return base
        if sub is None:
            return "<m:sSup>%s<m:sup>%s</m:sup></m:sSup>" % (e, sup or "")
        if sup is None:
            return "<m:sSub>%s<m:sub>%s</m:sub></m:sSub>" % (e, sub or "")
        return ("<m:sSubSup>%s<m:sub>%s</m:sub><m:sup>%s</m:sup></m:sSubSup>"
                % (e, sub or "", sup or ""))

    def arg(self):
        self.skip_ws()
        if self.i >= self.n:
            raise OmmlError("命令缺少参数")
        c = self.s[self.i]
        if c == "{":
            return self.group()
        if c == "\\":
            return self.atom()
        if c in "}_^&":
            raise OmmlError("命令参数非法：%r" % c)
        self.i += 1
        return self.b.run(c, self.style)

    def group(self, style=None):
        """读取 {...}；style 不为 None 时在组内切换排版风格。"""
        self.skip_ws()
        if self.peek() != "{":
            # TeX 允许省略花括号，取单个参数
            old = self.style
            if style is not None:
                self.style = style
            try:
                return self.arg()
            finally:
                self.style = old
        self.i += 1
        old = self.style
        if style is not None:
            self.style = style
        try:
            x = self.seq(stop_chars="}")
        finally:
            self.style = old
        if self.peek() != "}":
            raise OmmlError("缺少 }")
        self.i += 1
        return x

    def _read_raw_group(self):
        """原样读取 {...} 内容（用于 \\text 与 \\begin{env}）。"""
        self.skip_ws()
        if self.peek() != "{":
            raise OmmlError("缺少 {")
        self.i += 1
        depth, start = 1, self.i
        while self.i < self.n:
            c = self.s[self.i]
            if c == "\\":
                self.i += 2
                continue
            if c == "{":
                depth += 1
            elif c == "}":
                depth -= 1
                if depth == 0:
                    raw = self.s[start:self.i]
                    self.i += 1
                    return raw
            self.i += 1
        raise OmmlError("缺少 }")

    def atom(self):
        self.skip_ws()
        if self.i >= self.n:
            return ""
        c = self.s[self.i]
        if c == "{":
            return self.group()
        if c == "\\":
            return self.command()
        if c in "_^":
            return ""              # 让 scripted() 把脚本挂到空底上
        if c == "~":
            self.i += 1
            return self.b.run("\u00a0", "p")
        if c.isalnum() or c == ".":
            j = self.i
            while j < self.n and (self.s[j].isalnum() or self.s[j] == "."):
                j += 1
            text = self.s[self.i:j]
            self.i = j
            return self.b.run(text, self.style)
        self.i += 1
        return self.b.run(c, self.style)

    # ------------------------------------------------------------ 命令
    def command(self):
        self.i += 1                    # 吃掉反斜杠
        if self.i >= self.n:
            raise OmmlError("孤立的反斜杠")
        c = self.s[self.i]
        if c.isalpha():
            j = self.i
            while j < self.n and self.s[j].isalpha():
                j += 1
            name = self.s[self.i:j]
            self.i = j
        else:
            name = c
            self.i += 1
        return self._cmd(name)

    def _cmd(self, name):
        if name in ("frac", "dfrac", "tfrac"):
            num, den = self.arg(), self.arg()
            return ("<m:f><m:fPr><m:type m:val=\"bar\"/></m:fPr>"
                    "<m:num>%s</m:num><m:den>%s</m:den></m:f>" % (num, den))
        if name == "binom":
            a, b = self.arg(), self.arg()
            frac = ("<m:f><m:fPr><m:type m:val=\"noBar\"/></m:fPr>"
                    "<m:num>%s</m:num><m:den>%s</m:den></m:f>" % (a, b))
            return ("<m:d><m:dPr><m:begChr m:val=\"(\"/>"
                    "<m:endChr m:val=\")\"/></m:dPr><m:e>%s</m:e></m:d>"
                    % frac)
        if name == "sqrt":
            self.skip_ws()
            deg = ""
            if self.peek() == "[":
                self.i += 1
                deg = self.seq(stop_chars="]")
                if self.peek() != "]":
                    raise OmmlError("\\sqrt 的 [] 没闭合")
                self.i += 1
            e = self.arg()
            hide = "<m:degHide m:val=\"1\"/>" if not deg else ""
            return ("<m:rad><m:radPr>%s</m:radPr><m:deg>%s</m:deg>"
                    "<m:e>%s</m:e></m:rad>" % (hide, deg, e))
        if name in ("overline", "underline", "bar"):
            e = self.arg()
            if name == "bar":
                return ("<m:acc><m:accPr><m:chr m:val=\"¯\"/></m:accPr>"
                        "<m:e>%s</m:e></m:acc>" % e)
            pos = "top" if name == "overline" else "bot"
            return ("<m:bar><m:barPr><m:pos m:val=\"%s\"/></m:barPr>"
                    "<m:e>%s</m:e></m:bar>" % (pos, e))
        if name in ACCENTS:
            e = self.arg()
            return ("<m:acc><m:accPr><m:chr m:val=\"%s\"/></m:accPr>"
                    "<m:e>%s</m:e></m:acc>" % (_attr(ACCENTS[name]), e))
        if name == "left":
            beg = self.delim()
            inner = self.seq(stop_right=True)
            if not self.starts("\\right"):
                raise OmmlError("\\left 缺少 \\right")
            self.i += 6
            end = self.delim()
            return ("<m:d><m:dPr><m:begChr m:val=\"%s\"/>"
                    "<m:endChr m:val=\"%s\"/></m:dPr><m:e>%s</m:e></m:d>"
                    % (_attr(beg), _attr(end), inner))
        if name == "right":
            raise OmmlError("多余的 \\right")
        if name in NARY:
            return self._nary(name)
        if name in ("text", "textrm", "textnormal", "mbox"):
            raw = self._read_raw_group()
            return self.b.run(raw, "p")
        if name in ("mathrm", "operatorname", "mathup"):
            return self.group("p")
        if name in ("mathbf", "boldsymbol", "bm"):
            return self.group("b")
        if name in ("mathit", "textit"):
            return self.group("")
        if name in ("mathsf", "mathtt", "mathcal", "mathbb", "mathfrak"):
            # 字体族差异不强行仿造，保留内容与正体
            return self.group("p")
        if name in ("begin",):
            env = self._read_raw_group().strip()
            return self._environment(env)
        if name == "end":
            raise OmmlError("多余的 \\end")
        if name in SPACES:
            return self.b.run(SPACES[name], "p") if SPACES[name] else ""
        if name in ("big", "Big", "bigg", "Bigg", "bigl", "bigr", "Bigl", "Bigr",
                    "biggl", "biggr", "Biggl", "Biggr"):
            # 只取定界符本身，不改变大小（Word 里可接受）
            d = self.delim(optional=True)
            return self.b.run(d, "p") if d else ""
        if name in ("label", "tag"):
            self._read_raw_group()
            return ""
        if name == "\\":
            raise OmmlError("环境外的换行 \\\\")
        if name in FUNCTIONS:
            return self.b.run(name, "p")
        if name in SYMBOLS:
            return self.b.run(SYMBOLS[name], "p" if name in (
                "%", "$", "&", "#", "_", "langle", "rangle", "lfloor",
                "rfloor", "lceil", "rceil", "lvert", "rvert", "lVert",
                "rVert", "lbrace", "rbrace", "lbrack", "rbrack") else "")
        if name in ("lim", "sup", "inf"):
            return self.b.run(name, "p")
        raise OmmlError("不支持的 LaTeX 命令：\\%s" % name)

    def _nary(self, name):
        sub = sup = None
        while True:
            self.skip_ws()
            c = self.peek()
            if c == "_" and sub is None:
                self.i += 1
                sub = self.arg()
            elif c == "^" and sup is None:
                self.i += 1
                sup = self.arg()
            else:
                break
        self.skip_ws()
        # 运算符后面紧跟的原子/组作为被积/被求和项；到边界就留空
        if (self.i < self.n and self.peek() not in "}&"
                and not self._is_right_stop()):
            body = self.scripted()
        else:
            body = ""
        chr_ = NARY[name]
        lim = "subSup" if name in ("int", "iint", "iiint", "oint") else "undOvr"
        hide = ""
        if sub is None:
            hide += "<m:subHide m:val=\"1\"/>"
        if sup is None:
            hide += "<m:supHide m:val=\"1\"/>"
        return ("<m:nary><m:naryPr><m:chr m:val=\"%s\"/>"
                "<m:limLoc m:val=\"%s\"/>%s</m:naryPr>"
                "<m:sub>%s</m:sub><m:sup>%s</m:sup><m:e>%s</m:e></m:nary>"
                % (_attr(chr_), lim, hide, sub or "", sup or "", body))

    def delim(self, optional=False):
        self.skip_ws()
        if self.i >= self.n:
            if optional:
                return ""
            raise OmmlError("缺少定界符")
        if self.s[self.i] == "\\":
            self.i += 1
            if self.i >= self.n:
                raise OmmlError("定界符不完整")
            if self.s[self.i].isalpha():
                j = self.i
                while j < self.n and self.s[j].isalpha():
                    j += 1
                name = self.s[self.i:j]
                self.i = j
            else:
                name = self.s[self.i]
                self.i += 1
            if name in DELIMS:
                return DELIMS[name]
            if name in ("{", "}"):
                return name
            raise OmmlError("不支持的定界符：\\%s" % name)
        c = self.s[self.i]
        if c == ".":
            self.i += 1
            return ""
        if c in "()[]|<>/":
            self.i += 1
            return c
        if optional:
            return ""
        raise OmmlError("不支持的定界符：%r" % c)

    # ------------------------------------------------------------ 环境
    def _subparse(self, raw, style=None):
        p = _Parser(raw, self.b.font_pt, self.style if style is None else style)
        return p.parse()

    def _environment(self, env):
        end_tok = "\\end{%s}" % env
        # 嵌套同名环境超出范围，直接回退图片
        end = self.s.find(end_tok, self.i)
        if end < 0:
            raise OmmlError("\\begin{%s} 没找到 \\end{%s}" % (env, env))
        if self.s.find("\\begin{%s}" % env, self.i, end) >= 0:
            raise OmmlError("嵌套环境不支持：%s" % env)
        raw = self.s[self.i:end]
        self.i = end + len(end_tok)

        if env in ("array", "tabular"):
            # 列格式参数 {cc} 跳过
            raw2 = raw.lstrip()
            if raw2.startswith("{"):
                depth, k = 0, 0
                while k < len(raw2):
                    if raw2[k] == "{":
                        depth += 1
                    elif raw2[k] == "}":
                        depth -= 1
                        if depth == 0:
                            k += 1
                            break
                    k += 1
                raw = raw2[k:]

        if env in CASES_ENVS:
            return self._cases(raw, brace=not env.startswith("r"))
        if env in MATRIX_DELIMS:
            return self._matrix(raw, *MATRIX_DELIMS[env])
        if env in ALIGN_ENVS:
            return self._eqarr(raw)
        raise OmmlError("不支持的环境：%s" % env)

    def _rows(self, raw):
        rows = _split_top(raw, "\\\\")
        # 去掉行尾空行（\\ 结尾）
        return [r for r in rows if r.strip()]

    def _cases(self, raw, brace=True):
        items = []
        for row in self._rows(raw):
            cells = _split_top(row, "&")
            cell_xml = []
            for c in cells:
                c = c.strip()
                if c:
                    cell_xml.append(self._subparse(c))
            items.append("<m:e>%s</m:e>" % (
                self.b.run("\u2003\u2003", "p").join(cell_xml)))
        if not items:
            raise OmmlError("cases 没有内容")
        eq = "<m:eqArr><m:eqArrPr><m:maxDist m:val=\"0\"/></m:eqArrPr>%s</m:eqArr>" % "".join(items)
        if not brace:
            return eq
        return ("<m:d><m:dPr><m:begChr m:val=\"{\"/>"
                "<m:endChr m:val=\"\"/></m:dPr><m:e>%s</m:e></m:d>"
                % eq)

    def _matrix(self, raw, beg="", end=""):
        rows = []
        for row in self._rows(raw):
            cells = _split_top(row, "&")
            cells_xml = []
            for c in cells:
                c = c.strip()
                cells_xml.append("<m:e>%s</m:e>" % (self._subparse(c) if c else ""))
            rows.append("<m:mr>%s</m:mr>" % "".join(cells_xml))
        if not rows:
            raise OmmlError("矩阵没有内容")
        m = "<m:m>%s</m:m>" % "".join(rows)
        if not beg and not end:
            return m
        return ("<m:d><m:dPr><m:begChr m:val=\"%s\"/>"
                "<m:endChr m:val=\"%s\"/></m:dPr><m:e>%s</m:e></m:d>"
                % (_attr(beg), _attr(end), m))

    def _eqarr(self, raw):
        items = []
        for row in self._rows(raw):
            cells = [_split_top(row, "&")]
            parts = []
            for seg in cells:
                for c in seg:
                    c = c.strip()
                    if c:
                        parts.append(self._subparse(c))
            items.append("<m:e>%s</m:e>" % (
                self.b.run("\u2003", "p").join(parts)))
        if not items:
            raise OmmlError("对齐环境没有内容")
        return "<m:eqArr>%s</m:eqArr>" % "".join(items)


def latex_to_omml(latex, font_pt=12.0):
    """返回 `<m:oMath>...</m:oMath>` 内部 XML；失败抛 OmmlError。"""
    s = _strip_wrappers(latex)
    if not s:
        raise OmmlError("公式为空")
    body = _Parser(s, font_pt).parse()
    return body


def build_omml_para(latex, font_pt=12.0, jc="center"):
    """生成可插进 `w:p` 的 `<m:oMathPara>` XML 字符串；失败返回 None。

    `jc` 为 center/left/right；默认居中，和独立公式的版式一致。
    """
    try:
        body = latex_to_omml(latex, font_pt=font_pt)
    except Exception:
        return None
    return (
        '<m:oMathPara xmlns:m="%s" xmlns:w="%s">'
        '<m:oMathParaPr><m:jc m:val="%s"/></m:oMathParaPr>'
        '<m:oMath>%s</m:oMath></m:oMathPara>'
        % (M_NS, W_NS, _attr(jc), body)
    )
