# -*- coding: utf-8 -*-
"""
图表引擎 —— 把 AI 输出的图表 DSL / 表格数据渲染成学术风格 PNG，供 Word/PDF 嵌入。

支持类型：
  line    折线图（多系列、可带拟合）
  scatter 散点图（可选线性拟合，自动标注拟合方程与 R²）
  bar     柱状图（带数值标签）
  pie     饼图
  errorbar 误差棒图
  flow    流程图（实验步骤 / 算法流程）
  block   系统框图 / 装置示意图（横向方框链路）

设计要点：
1. matplotlib 延迟导入 —— 未安装时返回可读错误，不炸掉整个导出流程；
2. 中文字体自动探测（宋体优先，微软雅黑兜底），负号不乱码；
3. 统一学术样式：白底、细边框、向内刻度、浅色虚线网格、图例带白底。
"""

import os
import re
import sys

# ----------------------------------------------------------------------------
# 常量
# ----------------------------------------------------------------------------
DEFAULT_WIDTH_IN = 6.2
DEFAULT_DPI = 200

# 学术配色（深蓝 / 砖红 / 中蓝 / 橄榄 / 墨绿 / 紫）
COLOR_CYCLE = ["#1F4E79", "#C00000", "#2E75B6", "#7F6000", "#375623", "#7030A0"]
MARKER_CYCLE = ["o", "s", "^", "D", "v", "P"]

_CN_FONT_CANDIDATES = [
    ("simsun.ttc", "宋体"),
    ("SimSun.ttf", "宋体"),
    ("msyh.ttc", "微软雅黑"),
    ("msyh.ttf", "微软雅黑"),
    ("simhei.ttf", "黑体"),
]
_LATIN_FONT_CANDIDATES = ["times.ttf", "Times New Roman.ttf", "DejaVuSerif.ttf"]

_FONTS_DIR_NAMES = ["字体", "fonts", "Fonts"]


class ChartError(RuntimeError):
    """图表渲染失败（数据不足 / 依赖缺失等）"""


# ----------------------------------------------------------------------------
# 字体 / matplotlib 初始化
# ----------------------------------------------------------------------------
def _font_search_dirs():
    dirs = [os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")]
    try:
        from core.paths import font_dir
        dirs.append(font_dir())
    except Exception:
        pass
    return dirs


def _pick_font_file(candidates):
    for d in _font_search_dirs():
        for fname, _label in candidates:
            fp = os.path.join(d, fname)
            if os.path.exists(fp):
                return fp
    return None


_MPL_READY = False
CN_FONT = None
LATIN_FONT = None


def _ensure_matplotlib():
    """导入 matplotlib 并完成中文字体注册，只做一次。"""
    global _MPL_READY, CN_FONT, LATIN_FONT
    if _MPL_READY:
        return True
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        from matplotlib import font_manager
    except ImportError as e:
        raise ChartError(
            "缺少 matplotlib 绘图库，无法生成图表。请执行：\n"
            "    pip install matplotlib\n"
            f"（原始错误：{e}）"
        )

    cn_path = _pick_font_file(_CN_FONT_CANDIDATES)
    if cn_path:
        try:
            font_manager.fontManager.addfont(cn_path)
            CN_FONT = font_manager.FontProperties(fname=cn_path)
        except Exception:
            CN_FONT = None

    latin_path = _pick_font_file([(f, f) for f in _LATIN_FONT_CANDIDATES])
    if latin_path:
        try:
            font_manager.fontManager.addfont(latin_path)
            LATIN_FONT = font_manager.FontProperties(fname=latin_path)
        except Exception:
            LATIN_FONT = None

    # 全局兜底，保证任何漏网的 text 也能出中文
    family = []
    if CN_FONT is not None:
        family.append(CN_FONT.get_name())
    family += ["SimSun", "Microsoft YaHei", "DejaVu Sans"]
    plt.rcParams["font.sans-serif"] = family
    plt.rcParams["font.family"] = "sans-serif"
    plt.rcParams["axes.unicode_minus"] = False
    plt.rcParams["savefig.facecolor"] = "white"

    _MPL_READY = True
    return True


def _plt():
    _ensure_matplotlib()
    import matplotlib.pyplot as plt
    return plt


def _fp():
    """统一文字字体属性（中文 + 拉丁混排由同一字体承担）。"""
    return CN_FONT


def _style_axes(ax, xlabel="", ylabel="", title="", show_grid=True):
    ax.set_xlabel(xlabel or "", fontproperties=_fp(), fontsize=10.5)
    ax.set_ylabel(ylabel or "", fontproperties=_fp(), fontsize=10.5)
    if title:
        ax.set_title(title, fontproperties=_fp(), fontsize=12, pad=8)
    if show_grid:
        ax.grid(True, which="major", linestyle="--", linewidth=0.6, alpha=0.65, color="#BFBFBF")
        ax.set_axisbelow(True)
    for spine in ax.spines.values():
        spine.set_linewidth(0.9)
        spine.set_color("#333333")
    ax.tick_params(direction="in", width=0.9, labelsize=9.5, colors="#333333")
    for lab in ax.get_xticklabels() + ax.get_yticklabels():
        lab.set_fontproperties(_fp())


# ----------------------------------------------------------------------------
# 数值清洗
# ----------------------------------------------------------------------------
_NUM_RE = re.compile(r"[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?")

# 只有「以数字开头」才算数值 —— 避免 '测点1'、'G1'、'第2组' 被误当作 1/2 号数据
_LEAD_NUM_RE = re.compile(r"^[-+]?\d")


def looks_numeric(v):
    """判断单元格是不是真的数值（允许 '12.3 V' / '±1.5' / '12.3%' 这类带单位的写法）。"""
    if v is None:
        return False
    if isinstance(v, (int, float)):
        return True
    s = str(v).strip().replace("−", "-").replace("－", "-").lstrip("±")
    return bool(_LEAD_NUM_RE.match(s))


def to_float(v):
    """把 '12.3' / '12.3 V' / '1.2e3' 解析为 float；非数值开头返回 None。"""
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if not looks_numeric(v):
        return None
    s = str(v).replace("−", "-").replace("－", "-")
    m = _NUM_RE.search(s)
    if not m:
        return None
    try:
        return float(m.group())
    except ValueError:
        return None


def _is_numeric_col(values):
    vals = [v for v in values if str(v).strip() != ""]
    if not vals:
        return False
    hits = sum(1 for v in vals if looks_numeric(v))
    return hits >= max(2, int(len(vals) * 0.6))


def _wrap_cjk(text, max_chars):
    """按字符数折行（中文按字宽，英文按词）。"""
    text = str(text).strip()
    if len(text) <= max_chars:
        return text
    # 优先在空格/标点处断
    chunks, cur = [], ""
    for ch in text:
        cur += ch
        if len(cur) >= max_chars and ch in " ，,、；;）)":
            chunks.append(cur.strip())
            cur = ""
    if cur.strip():
        chunks.append(cur.strip())
    return "\n".join(chunks)


# ----------------------------------------------------------------------------
# DSL 解析
# ----------------------------------------------------------------------------
_KV_KEYS = {
    "标题": "title", "title": "title",
    "x轴": "xlabel", "横轴": "xlabel", "xlabel": "xlabel",
    "y轴": "ylabel", "纵轴": "ylabel", "ylabel": "ylabel",
    "系列": "series", "legend": "series", "图例": "series",
    "图注": "caption", "caption": "caption",
    "拟合": "fit", "fit": "fit",
    "说明": "note", "note": "note",
}

KIND_MAP = {
    "LINE": "line", "CURVE": "line", "折线": "line",
    "SCATTER": "scatter", "散点": "scatter",
    "BAR": "bar", "柱状": "bar", "COLUMN": "bar",
    "PIE": "pie", "饼图": "pie",
    "ERROR": "errorbar", "ERRORBAR": "errorbar", "误差": "errorbar",
    "FLOW": "flow", "FLOWCHART": "flow", "流程": "flow",
    "BLOCK": "block", "BLOCKDIAGRAM": "block", "框图": "block",
}


def parse_chart_block(tag_kind, lines):
    """
    解析 [CHART_LINE] / [FIGURE_FLOW] 等标签下的内容块。

    tag_kind: 标签里的类型串，如 'LINE'、'BAR'、'FLOW'
    lines:    标签之后的原始文本行

    返回 spec dict：{kind, title, xlabel, ylabel, series:[{name,x,y,yerr}], caption, ...}
    """
    kind = KIND_MAP.get(tag_kind.upper(), None)
    if kind is None:
        kind = KIND_MAP.get(tag_kind, "line")

    spec = {
        "kind": kind,
        "title": "",
        "xlabel": "",
        "ylabel": "",
        "series": [],
        "caption": "",
        "fit": False,
        "note": "",
        "raw_lines": [],
    }

    header_names = None
    data_rows = []
    inline_series = []

    for raw in lines:
        line = raw.strip()
        if not line:
            continue
        norm = line.replace("｜", "|").replace("：", ":")
        # 键值行
        m = re.match(r"^([^|:]{1,8})[:|](.*)$", norm)
        key_hit = None
        if m:
            k = m.group(1).strip().lower()
            key_hit = _KV_KEYS.get(k)
        if key_hit:
            val = m.group(2).strip()
            if key_hit == "series":
                # 两种写法都收：
                #   系列 | 实测值, 理论值          （后面接数据网格）
                #   系列 | 实测值:0.5:0.12,1.0:0.25 （AI 偶尔直接把点写在系列行里）
                pairs = re.findall(r"(-?\d+(?:\.\d+)?)\s*:\s*(-?\d+(?:\.\d+)?)", val)
                mm = re.match(r"^([^:|]+):\s*(.+)$", val)
                if mm and len(pairs) >= 2 and "|" not in val:
                    name = mm.group(1).strip() or "实测值"
                    inline_series.append({
                        "name": name,
                        "x": [p[0] for p in pairs],
                        "y": [p[1] for p in pairs],
                        "yerr": [0.0] * len(pairs),
                    })
                    header_names = [s["name"] for s in inline_series]
                else:
                    header_names = [s.strip() for s in re.split(r"[,，、/]", val) if s.strip()]
            elif key_hit == "fit":
                spec["fit"] = val.strip() not in ("否", "false", "False", "0", "不拟合")
            else:
                spec[key_hit] = val
            continue

        if "|" in norm:
            cells = [c.strip() for c in norm.split("|")]
            data_rows.append(cells)
        else:
            spec["raw_lines"].append(line)

    if kind in ("flow", "block"):
        spec["rows"] = data_rows
        return spec

    # 数据行 → 系列
    if not data_rows:
        if spec["raw_lines"]:
            # 纯文本兜底：一行一个类别
            data_rows = [[ln] for ln in spec["raw_lines"]]

    if not data_rows:
        if inline_series:
            # 数据全写在「系列」行里，直接用
            spec["series"] = inline_series
            spec["labels"] = None
            return spec
        # 没有数据就不能硬画：抛出去，让上层降级为普通文字，
        # 绝不能像以前那样 max(空) 直接把整份报告打挂
        raise ChartError(
            "图表块没有可解析的数据行（需要在「系列」行后面按行写数值，竖线分隔）"
        )

    if kind == "pie":
        labels, vals = [], []
        for cells in data_rows:
            if len(cells) >= 2:
                labels.append(cells[0])
                v = to_float(cells[1])
                vals.append(v if v is not None else 0.0)
        spec["labels"] = labels
        spec["values"] = vals
        return spec

    # 第一列是否数值 → 决定 x 轴取值还是类别标签
    first_col = [c[0] for c in data_rows]
    first_numeric = _is_numeric_col(first_col)

    n_series = max(len(c) for c in data_rows) - 1
    if n_series < 1:
        n_series = 0
    if header_names is None:
        header_names = [f"系列{i + 1}" for i in range(n_series)]
    while len(header_names) < n_series:
        header_names.append(f"系列{len(header_names) + 1}")

    series = [{"name": header_names[i], "x": [], "y": [], "yerr": []} for i in range(n_series)]
    labels = [] if not first_numeric else None

    for ri, cells in enumerate(data_rows):
        xv = to_float(cells[0]) if first_numeric else ri
        if labels is not None:
            labels.append(cells[0])
        for si in range(n_series):
            cell = cells[si + 1] if si + 1 < len(cells) else ""
            yv = to_float(cell)
            series[si]["x"].append(xv)
            series[si]["y"].append(yv)
            # 误差列：'12.3±0.2' / '(12.3,0.2)'
            em = re.search(r"[±]\s*([\d.]+)", str(cell))
            series[si]["yerr"].append(float(em.group(1)) if em else 0.0)

    spec["series"] = [s for s in series if any(v is not None for v in s["y"])]
    spec["labels"] = labels
    if not first_numeric and spec["labels"]:
        # 类别型 x：用 0..n-1，并记录标签
        spec["xtick_labels"] = spec["labels"]
    return spec


# ----------------------------------------------------------------------------
# 各类型渲染
# ----------------------------------------------------------------------------
def _new_fig(n_items=0, kind="line"):
    plt = _plt()
    if kind == "flow":
        h = max(3.6, 0.72 * max(n_items, 3) + 0.9)
        fig, ax = plt.subplots(figsize=(5.4, h), dpi=DEFAULT_DPI)
    elif kind == "block":
        h = max(2.4, 0.55 * max(n_items, 2) + 1.2)
        fig, ax = plt.subplots(figsize=(DEFAULT_WIDTH_IN, h), dpi=DEFAULT_DPI)
    else:
        fig, ax = plt.subplots(figsize=(DEFAULT_WIDTH_IN, DEFAULT_WIDTH_IN * 0.64), dpi=DEFAULT_DPI)
    return fig, ax


def _apply_xtick_labels(ax, labels):
    """设置类别型刻度标签，过长时自动旋转避免重叠。"""
    if not labels:
        return
    n = len(labels)
    ax.set_xticks(range(n))
    longest = max(len(str(x)) for x in labels)
    if longest > 6 or n > 8:
        ax.set_xticklabels([str(x) for x in labels], rotation=30, ha="right")
    else:
        ax.set_xticklabels([str(x) for x in labels])


def _render_line(ax, spec):
    series = spec["series"]
    for i, s in enumerate(series):
        ax.plot(s["x"], s["y"], marker=MARKER_CYCLE[i % len(MARKER_CYCLE)],
                color=COLOR_CYCLE[i % len(COLOR_CYCLE)], linewidth=1.7,
                markersize=5.2, markerfacecolor="white", markeredgewidth=1.4,
                label=s["name"])
    if spec.get("xtick_labels"):
        _apply_xtick_labels(ax, spec["xtick_labels"])
    if len(series) >= 1:
        ax.legend(prop=_fp(), fontsize=9, frameon=True, edgecolor="#CCCCCC",
                  facecolor="white", framealpha=0.95, loc="best")


def _fmt_coef(v):
    """把拟合系数写成报告里能看的样子：不要 3e-16，不要「+ -」。"""
    import math
    if v == 0:
        return "0"
    a = abs(v)
    s = f"{v:.4g}"
    if ("e" in s) or ("E" in s):
        # 小量转定点，避免出现 2.255e-16 这种印刷体灾难
        dec = 5 - int(math.floor(math.log10(a))) - 1
        dec = max(0, min(10, dec))
        s = f"{v:.{dec}f}"
        if "." in s:
            s = s.rstrip("0").rstrip(".")
    return s


def _fit_equation(k, b):
    """y = kx + b 的规范化写法；截距在数值上为 0 时直接省略。"""
    scale = max(abs(k), 1.0)
    if abs(b) <= 1e-9 * scale:
        return f"y = {_fmt_coef(k)}x"
    sign = "+" if b > 0 else "-"
    return f"y = {_fmt_coef(k)}x {sign} {_fmt_coef(abs(b))}"


def _render_scatter(ax, spec):
    import numpy as np
    fit_drawn = False
    for i, s in enumerate(spec["series"]):
        # AI 常自己多给一列「拟合值」，我们会按实测点重新拟合，
        # 再画它就重复了，而且会让 R² 取自拟合值（假的 1.0000），必须跳过
        if spec.get("fit") and i > 0 and re.search(r"拟合|趋势|fit", str(s["name"]), re.I):
            continue

        xs = np.array([v for v in s["x"] if v is not None], dtype=float)
        ys = np.array([v for v, xx in zip(s["y"], s["x"]) if v is not None and xx is not None], dtype=float)
        ax.scatter(xs, ys, s=34, color=COLOR_CYCLE[i % len(COLOR_CYCLE)],
                   marker=MARKER_CYCLE[i % len(MARKER_CYCLE)], label=s["name"],
                   edgecolors="white", linewidths=0.7, zorder=3)
        # 只对第一组（实测）数据拟合
        if spec.get("fit") and i == 0 and len(xs) >= 3 and len(xs) == len(ys):
            try:
                k, b = np.polyfit(xs, ys, 1)
                xr = np.linspace(xs.min(), xs.max(), 100)
                # 实线粗一点、颜色压深：这就是「优秀报告」里那条拟合直线
                ax.plot(xr, k * xr + b, "-", color="#C0392B", linewidth=1.5,
                        alpha=0.9, zorder=2,
                        label=("拟合直线" if i == 0 else None))
                yhat = k * xs + b
                ss_res = float(((ys - yhat) ** 2).sum())
                ss_tot = float(((ys - ys.mean()) ** 2).sum()) or 1e-12
                r2 = 1 - ss_res / ss_tot
                # 方程标注避开数据趋势：上升放左上，下降放右上
                xpos, ha = (0.03, "left") if k >= 0 else (0.97, "right")
                ax.text(xpos, 0.96,
                        f"{_fit_equation(k, b)}\n$R^2$ = {r2:.4f}",
                        transform=ax.transAxes, va="top", ha=ha,
                        fontproperties=_fp(), fontsize=9,
                        bbox=dict(boxstyle="round,pad=0.38", facecolor="white",
                                  edgecolor="#BBBBBB", alpha=0.96, linewidth=0.7))
                fit_drawn = True
            except Exception:
                pass
    if spec.get("xtick_labels"):
        _apply_xtick_labels(ax, spec["xtick_labels"])
    if spec["series"]:
        ax.legend(prop=_fp(), fontsize=9, frameon=True, edgecolor="#CCCCCC",
                  facecolor="white", loc=("lower right" if fit_drawn else "best"))


def _render_bar(ax, spec):
    import numpy as np
    series = spec["series"]
    n = len(series)
    total_w = 0.68
    w = total_w / max(n, 1)
    x0 = np.arange(len(series[0]["y"])) if series else np.array([])
    for i, s in enumerate(series):
        vals = [v if v is not None else 0 for v in s["y"]]
        pos = x0 - total_w / 2 + w * (i + 0.5)
        bars = ax.bar(pos, vals, width=w * 0.92,
                      color=COLOR_CYCLE[i % len(COLOR_CYCLE)],
                      edgecolor="#333333", linewidth=0.7, label=s["name"])
        for b, v in zip(bars, vals):
            ax.annotate(f"{v:g}", (b.get_x() + b.get_width() / 2, v),
                        textcoords="offset points", xytext=(0, 3),
                        ha="center", fontsize=8, fontproperties=_fp())
    labels = spec.get("xtick_labels") or [str(i + 1) for i in range(len(x0))]
    _apply_xtick_labels(ax, labels)
    if n:
        ax.legend(prop=_fp(), fontsize=9, frameon=True, edgecolor="#CCCCCC", facecolor="white")
    # 留点顶部空间给标签
    ymax = max([v for s in series for v in s["y"] if v is not None] or [1])
    ymin = min([v for s in series for v in s["y"] if v is not None] or [0])
    ax.set_ylim(min(0, ymin) * 1.05, ymax * 1.14 if ymax > 0 else 1)


def _render_pie(ax, spec):
    labels = spec.get("labels") or []
    values = spec.get("values") or []
    if not labels:
        raise ChartError("饼图缺少数据")
    total = sum(values) or 1
    ax.pie(values, labels=labels, autopct=lambda p: f"{p:.1f}%",
           startangle=90, counterclock=False,
           colors=COLOR_CYCLE[:len(values)] if len(values) <= len(COLOR_CYCLE)
           else None,
           textprops={"fontproperties": _fp(), "fontsize": 9.5},
           wedgeprops={"edgecolor": "white", "linewidth": 1.2})
    ax.axis("equal")


def _render_errorbar(ax, spec):
    for i, s in enumerate(spec["series"]):
        yerr = [e if e else 0 for e in s["yerr"]]
        ys = [v for v in s["y"]]
        yv = [v if v is not None else 0 for v in ys]
        if any(yerr):
            ax.errorbar(s["x"], yv, yerr=yerr, fmt=MARKER_CYCLE[i % len(MARKER_CYCLE)] + "-",
                        color=COLOR_CYCLE[i % len(COLOR_CYCLE)], linewidth=1.6,
                        markersize=5, capsize=3.2, elinewidth=1.1, label=s["name"])
        else:
            ax.plot(s["x"], yv, marker=MARKER_CYCLE[i % len(MARKER_CYCLE)],
                    color=COLOR_CYCLE[i % len(COLOR_CYCLE)], linewidth=1.6,
                    markersize=5, label=s["name"])
    if spec.get("xtick_labels"):
        _apply_xtick_labels(ax, spec["xtick_labels"])
    if len(spec["series"]) >= 1:
        ax.legend(prop=_fp(), fontsize=9, frameon=True, edgecolor="#CCCCCC", facecolor="white")


def _flow_chain(edges):
    """把「上一步 | 下一步」的边表串成一条有序链，避免节点重复。"""
    nxt, indeg = {}, {}
    for a, b in edges:
        nxt.setdefault(a, []).append(b)
        indeg.setdefault(a, 0)
        indeg[b] = indeg.get(b, 0) + 1

    starts = [a for a in nxt if indeg.get(a, 0) == 0]
    order, seen = [], set()

    def walk(node):
        if node in seen:
            return
        seen.add(node)
        order.append(node)
        for b in nxt.get(node, []):
            walk(b)

    if starts:
        walk(starts[0])
    for a, _b in edges:      # 分支/环兜底
        if a not in seen:
            walk(a)
    return order


def _flow_items(spec):
    rows = [r for r in spec.get("rows", []) if any(r)]
    if not rows:
        return [x for x in spec.get("raw_lines", []) if x]

    cells_per_row = [[c for c in r if c] for r in rows]
    # 写法 B：每行两列，表示「上一步 → 下一步」
    if cells_per_row and all(len(c) == 2 for c in cells_per_row):
        return _flow_chain([(c[0], c[1]) for c in cells_per_row])

    items = []
    for c in cells_per_row:
        items.extend(c)
    # 连续重复去掉（同一节点被前后两行各写一次）
    out = []
    for it in items:
        if not out or out[-1] != it:
            out.append(it)
    return out


def _render_flow(ax, spec):
    from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
    ax.set_xlim(0, 10)
    items = _flow_items(spec)
    if not items:
        raise ChartError("流程图缺少节点")
    n = len(items)
    ax.set_ylim(0, n * 1.0 + 0.4)
    ax.axis("off")

    box_w, box_h = 6.2, 0.52
    cx = 5.0
    for i, txt in enumerate(items):
        # 从上往下排
        cy = (n - i) * 1.0 - 0.4
        is_judge = txt.startswith("判断") or txt.startswith("?") or "？" in txt[:4]
        is_term = i == 0 or i == n - 1 or txt in ("开始", "结束", "Start", "End")
        if is_judge:
            shape = FancyBboxPatch((cx - box_w / 2, cy - box_h * 0.75), box_w, box_h * 1.5,
                                   boxstyle="round,pad=0.02,rounding_size=0.35",
                                   linewidth=1.1, edgecolor="#1F4E79",
                                   facecolor="#EAF1F8")
        else:
            shape = FancyBboxPatch((cx - box_w / 2, cy - box_h / 2), box_w, box_h,
                                   boxstyle=("round,pad=0.02,rounding_size=0.16" if is_term
                                             else "square,pad=0.02"),
                                   linewidth=1.1, edgecolor="#333333",
                                   facecolor=("#F2F2F2" if is_term else "white"))
        ax.add_patch(shape)
        ax.text(cx, cy, _wrap_cjk(txt, 22), ha="center", va="center",
                fontproperties=_fp(), fontsize=9.8, linespacing=1.35)
        if i < n - 1:
            y_from = cy - (box_h * 0.78 if is_judge else box_h / 2)
            y_to = (n - i - 1) * 1.0 - 0.4 + box_h / 2
            ax.add_patch(FancyArrowPatch((cx, y_from), (cx, y_to),
                                         arrowstyle="-|>", mutation_scale=11,
                                         linewidth=1.0, color="#333333"))


def _render_block(ax, spec):
    from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
    rows = [r for r in spec.get("rows", []) if any(r)]
    if not rows:
        rows = [[x] for x in spec.get("raw_lines", [])]
    max_cols = max(len(r) for r in rows)
    ax.set_xlim(0, max_cols * 2.0)
    ax.set_ylim(0, len(rows) * 1.0 + 0.3)
    ax.axis("off")
    bw, bh = 1.45, 0.6
    for ri, row in enumerate(rows):
        cy = (len(rows) - ri) * 1.0 - 0.35
        for ci, txt in enumerate(row):
            if not txt:
                continue
            cx = ci * 2.0 + 1.0
            ax.add_patch(FancyBboxPatch((cx - bw / 2, cy - bh / 2), bw, bh,
                                        boxstyle="round,pad=0.02,rounding_size=0.10",
                                        linewidth=1.1, edgecolor="#333333", facecolor="#F7F9FC"))
            ax.text(cx, cy, _wrap_cjk(txt, 8), ha="center", va="center",
                    fontproperties=_fp(), fontsize=9.2, linespacing=1.3)
            if ci < len(row) - 1 and row[ci + 1]:
                # 箭头从当前框右边沿 → 下一个框左边沿（下一个框中心固定为 cx+2.0）
                ax.add_patch(FancyArrowPatch((cx + bw / 2 + 0.04, cy),
                                             (cx + 2.0 - bw / 2 - 0.04, cy),
                                             arrowstyle="-|>", mutation_scale=10,
                                             linewidth=1.0, color="#333333",
                                             shrinkA=0, shrinkB=0))


_RENDERERS = {
    "line": _render_line,
    "scatter": _render_scatter,
    "bar": _render_bar,
    "pie": _render_pie,
    "errorbar": _render_errorbar,
    "flow": _render_flow,
    "block": _render_block,
}


# ----------------------------------------------------------------------------
# 对外接口
# ----------------------------------------------------------------------------
def render_chart(spec, out_path, width_in=DEFAULT_WIDTH_IN, draw_title=True):
    """渲染 spec 为 PNG，返回文件路径。失败抛 ChartError。

    draw_title=False 时不画图内标题（文档里已有图注时避免重复）。
    """
    plt = _plt()
    kind = spec.get("kind", "line")
    renderer = _RENDERERS.get(kind)
    if renderer is None:
        raise ChartError(f"不支持的图表类型: {kind}")

    if not draw_title and spec.get("title"):
        spec = dict(spec)
        spec["title"] = ""

    n = 0
    if spec.get("series"):
        n = max(len(s["y"]) for s in spec["series"])
    elif spec.get("rows"):
        n = len(spec["rows"])
    elif spec.get("raw_lines"):
        n = len(spec["raw_lines"])
    elif spec.get("values"):
        n = len(spec["values"])

    fig, ax = _new_fig(n, kind)
    try:
        renderer(ax, spec)
        if kind not in ("flow", "block", "pie"):
            _style_axes(ax, spec.get("xlabel", ""), spec.get("ylabel", ""), spec.get("title", ""))
        elif kind == "pie" and spec.get("title"):
            ax.set_title(spec["title"], fontproperties=_fp(), fontsize=12, pad=10)

        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        fig.tight_layout(pad=0.6)
        fig.savefig(out_path, dpi=DEFAULT_DPI, bbox_inches="tight",
                    facecolor="white", edgecolor="none")
    finally:
        plt.close(fig)
    return out_path


def _pearson(xs, ys):
    """皮尔逊相关系数；数据不足或方差为 0 返回 None。"""
    n = min(len(xs), len(ys))
    if n < 3:
        return None
    mx = sum(xs[:n]) / n
    my = sum(ys[:n]) / n
    sxy = sum((xs[i] - mx) * (ys[i] - my) for i in range(n))
    sxx = sum((xs[i] - mx) ** 2 for i in range(n))
    syy = sum((ys[i] - my) ** 2 for i in range(n))
    if sxx <= 1e-12 or syy <= 1e-12:
        return None
    return sxy / (sxx * syy) ** 0.5


def render_from_table(headers, rows, out_path, kind=None, caption=""):
    """
    从普通表格数据自动推断并绘制图表 —— 这是「AI 忘写图表」时的兜底。
    返回 (path, spec) 或 (None, None)（数据不适合画图时）。
    """
    if not headers or len(rows) < 2:
        return None, None

    ncol = len(headers)
    # 逐列判断是否数值列
    numeric_cols = []
    for ci in range(ncol):
        col = [r[ci] if ci < len(r) else "" for r in rows]
        if _is_numeric_col(col):
            numeric_cols.append(ci)

    if not numeric_cols:
        return None, None

    # 「序号 / 编号 / 次数」这类列只是行标签，拿它当自变量画出来的图没有信息量
    def _is_index_header(h):
        h = str(h).strip()
        return any(h.startswith(k) for k in ("序号", "编号", "序", "次数", "No", "NO", "no"))

    idx_cols = [c for c in numeric_cols if _is_index_header(headers[c])]
    if idx_cols:
        cand = [c for c in numeric_cols if c not in idx_cols]
        if len(cand) >= 2:
            numeric_cols = cand                 # 用第一个真实量作自变量
        elif len(cand) == 1:
            numeric_cols = cand
        else:
            return None, None

    # 判定 X 轴：
    #   首列是文字 → 作类别标签；
    #   首列是数值 → 作自变量（实验表里第一列几乎总是自变量），不再当曲线画；
    #   首列是唯一的数值列 → 只能按行号画。
    x_col = None
    label_col = None
    if 0 in numeric_cols:
        if len(numeric_cols) >= 2:
            x_col = 0
            value_cols = [c for c in numeric_cols if c != 0]
        else:
            value_cols = [0]
    else:
        label_col = 0
        value_cols = list(numeric_cols)

    if not value_cols:
        return None, None

    # 一张图塞三四个量纲不同的物理量只会变成一团乱线，
    # 这种「多量记录表」不发散自动图，交给 AI 自己指定图表
    if len(value_cols) > 2:
        return None, None

    series = []
    for ci in value_cols:
        name = str(headers[ci]).strip() or f"列{ci + 1}"
        ys = [to_float(r[ci]) if ci < len(r) else None for r in rows]
        if x_col is not None:
            xs = [to_float(r[x_col]) if x_col < len(r) else None for r in rows]
            if all(x is None for x in xs):
                xs = list(range(len(rows)))
        else:
            xs = list(range(len(rows)))
        series.append({"name": name, "x": xs, "y": ys, "yerr": [0.0] * len(ys)})

    # 强线性相关的两列数据 → 直接出「散点 + 拟合直线 + 方程」，这是优秀报告的标准呈现
    auto_fit = False
    if len(value_cols) == 1 and x_col is not None and len(rows) >= 4:
        pairs = [(x, y) for x, y in zip(series[0]["x"], series[0]["y"])
                 if x is not None and y is not None]
        if len(pairs) >= 4:
            r = _pearson([p[0] for p in pairs], [p[1] for p in pairs])
            if r is not None and abs(r) >= 0.98:
                auto_fit = True
                series[0]["x"] = [p[0] for p in pairs]
                series[0]["y"] = [p[1] for p in pairs]

    # 先判线性关系，再决定图形类型：线性 → 散点拟合；单数值列 → 柱状；其余折线
    if kind is None:
        if auto_fit:
            kind = "scatter"
        else:
            kind = "bar" if (len(value_cols) == 1 and len(rows) <= 8) else "line"

    spec = {
        "kind": kind,
        "title": caption.split(" ", 1)[-1] if caption else "",
        "xlabel": "",
        "ylabel": "",
        "series": series,
        "caption": caption,
        "fit": auto_fit,
        "xtick_labels": ([str(r[label_col]) for r in rows] if label_col is not None else None),
    }
    if x_col is not None:
        spec["xlabel"] = str(headers[x_col]).strip()
    elif label_col is not None:
        spec["xlabel"] = str(headers[label_col]).strip()
    path = render_chart(spec, out_path)
    return path, spec
