# -*- coding: utf-8 -*-
"""数据接入：把 CSV / Excel / 手写记录照片，变成报告里能直接用的表格与曲线块。

用法：
    python scripts/datasheet.py --csv 单臂电桥.csv --out 作业包 --tag 2-1 --title 单臂电桥测量数据
    python scripts/datasheet.py --dir 数据 --out 作业包
    python scripts/datasheet.py --images 记录/*.jpg --out 作业包 --tag 1-1 --ocr
    python scripts/datasheet.py --csv a.csv --out 作业包 --chart --json

    # 用户没给数据时：按公式拟合/模拟一组，出来自带【拟合数据｜非实测】标注
    python scripts/datasheet.py --simulate "0.2*x" --x-values 0,10,20,30 \
        --x-label 位移/mm --y-label 电压/mV --out 作业包 --tag 2-1 --chart

    # 用户对照照片确认了某格：改值并重算拟合
    python scripts/datasheet.py --confirm 作业包/数据/1-1.json --set 3,2=2.06

产出：
    数据/<tag>.md          可直接粘进 正文.md 的 [TABLE] / [CHART_*] 块
    数据/<tag>.json        这份数据的表头/行/来源/待核对格（--confirm 用）
    数据/<tag>.review.png  OCR 复核图：原照片 + 两遍读数不一致的格标黄
    datasheet.json         每份数据的表头、行数、问题清单、拟合结果、来源(provenance)
                           + 顶层 provenance 计数与 notice（有拟合数据时必填交付说明）

OCR 默认两遍（--ocr-passes 2，两遍独立提示词）：逐格比对，不一致的格进 issues 并标黄到
数据/<tag>.review.png；用户对照照片确认后用 --confirm 数据/<tag>.json --set 行,列=值 改值重算。

数据来源只有两种：user（用户给的实测）/ fitted（用户同意后按公式拟合，非实测）。
fitted 的表注固定带【拟合数据｜非实测】，图例写「拟合数据」，audit P15 会卡「把拟合写成实测」。
"""

import argparse
import csv
import json
import math
import os
import random
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
SKILL_DIR = os.path.dirname(HERE)

TEXT_EXT = (".txt", ".md")
IMG_EXT = (".jpg", ".jpeg", ".png", ".bmp", ".webp", ".heic")

NUM_RE = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$")
# 单位两种常见写法：括号「电压(mV)」和斜杠「电压/mV」
UNIT_RE = re.compile(r"(?:[（(]\s*[^（）()]{1,12}\s*[）)]|/\s*[^\s/（）()]{1,12})\s*$")
# 表头里这些词说明是序号/备注列，不参与拟合
SKIP_HINT = ("序号", "编号", "次数", "备注", "说明", "No", "no")


# ---------------------------------------------------------------- 读表

def _cell(v):
    if v is None:
        return ""
    s = str(v).strip()
    s = s.replace("\u3000", " ").replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s)
    return s


def read_csv(path):
    for enc in ("utf-8-sig", "utf-8", "gbk", "gb18030"):
        try:
            with open(path, encoding=enc, newline="") as f:
                rows = [[_cell(c) for c in r] for r in csv.reader(f)]
            return [r for r in rows if any(r)]
        except UnicodeDecodeError:
            continue
    with open(path, encoding="utf-8", errors="replace", newline="") as f:
        rows = [[_cell(c) for c in r] for r in csv.reader(f)]
    return [r for r in rows if any(r)]


def read_xlsx(path):
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise SystemExit("读 xlsx 需要 openpyxl：D:\\python\\python.exe -m pip install openpyxl")
    wb = load_workbook(path, data_only=True)
    try:
        # 一份工作簿里可能有多张表；取第一张非空表，够用了
        for ws in wb.worksheets:
            rows = [[_cell(c) for c in r] for r in ws.iter_rows(values_only=True)]
            rows = [r for r in rows if any(r)]
            if rows:
                return rows
    finally:
        wb.close()
    return []


def read_table(path):
    ext = os.path.splitext(path.lower())[1]
    if ext == ".csv":
        return read_csv(path)
    if ext in (".xlsx", ".xlsm"):
        return read_xlsx(path)
    if ext == ".xls":
        raise SystemExit("老式 .xls 读不了，用 Excel 另存为 .xlsx 或 .csv 再试")
    if ext in TEXT_EXT:
        return [[_cell(c) for c in ln.replace("\t", "|").split("|")] for ln in
                open(path, encoding="utf-8", errors="ignore").read().splitlines()
                if ln.strip()]
    raise SystemExit("不认识的数据文件类型：%s" % path)


# ---------------------------------------------------------------- 规整与校验

def trim_cols(rows):
    """去掉整列全空的尾巴，避免表格右侧多出空白列。"""
    if not rows:
        return rows
    n = max(len(r) for r in rows)
    keep = n
    while keep > 1:
        if any((r[keep - 1].strip() if keep - 1 < len(r) else "") for r in rows):
            break
        keep -= 1
    return [r[:keep] for r in rows]


def is_num(s):
    s = (s or "").strip().replace(",", "")
    return bool(NUM_RE.match(s))


def to_f(s):
    try:
        return float((s or "").strip().replace(",", ""))
    except Exception:
        return None


def split_header(rows):
    """返回 (header, body)。第一行有非数值单元格就当表头。"""
    if not rows:
        return [], []
    first = rows[0]
    if any(c and not is_num(c) for c in first):
        return first, rows[1:]
    return [], rows


def pad_rows(body, ncol):
    out, bad = [], []
    for i, r in enumerate(body):
        if len(r) < ncol:
            bad.append("第 %d 行少 %d 列（补齐为空）" % (i + 1, ncol - len(r)))
            r = r + [""] * (ncol - len(r))
        elif len(r) > ncol:
            bad.append("第 %d 行多 %d 列（已截断）" % (i + 1, len(r) - ncol))
            r = r[:ncol]
        out.append(r)
    return out, bad


def validate(header, body):
    """返回 (issues, numeric_col_idx)。issues 里 P0 级别的会让 agent 先修再写。"""
    issues = []
    ncol = max([len(header)] + [len(r) for r in body]) if (header or body) else 0
    if ncol < 2:
        issues.append("只有 %d 列，至少要有「自变量 + 测量值」两列" % ncol)
    if len(body) < 3:
        issues.append("只有 %d 行数据，少于 3 行算不出拟合，也不像一组实测" % len(body))

    numeric = []
    for ci in range(ncol):
        vals = [r[ci] for r in body if ci < len(r)]
        nums = sum(1 for v in vals if is_num(v))
        if vals and nums >= max(2, int(len(vals) * 0.8)):
            numeric.append(ci)

    # 全空列
    for ci in range(ncol):
        if not any((r[ci].strip() if ci < len(r) else "") for r in body):
            name = header[ci] if ci < len(header) else "第%d列" % (ci + 1)
            issues.append("「%s」整列没有数据" % name)

    # 重复行
    seen = {}
    for i, r in enumerate(body):
        k = "|".join(r)
        if k in seen:
            issues.append("第 %d 行与第 %d 行完全相同" % (i + 1, seen[k] + 1))
        else:
            seen[k] = i

    # 表头缺单位：数值列建议带单位，否则正文里没法写量纲
    no_unit = []
    for ci in numeric:
        name = header[ci] if ci < len(header) else ""
        if name and not UNIT_RE.search(name):
            no_unit.append(name)
    if no_unit:
        issues.append("这些列的表头没写单位：%s（报告里要交代量纲）" % "、".join(no_unit))

    return issues, numeric


def pick_xy(numeric, header):
    """挑一对做拟合的列：跳过序号列，取前两个数值列。"""
    cand = []
    for ci in numeric:
        name = header[ci] if ci < len(header) else ""
        if any(h in name for h in SKIP_HINT):
            continue
        cand.append(ci)
    if len(cand) < 2:
        cand = numeric[:]
    if len(cand) < 2:
        return None, None
    return cand[0], cand[1]


def linfit(xs, ys):
    n = len(xs)
    if n < 2:
        return None
    mx = sum(xs) / n
    my = sum(ys) / n
    sxx = sum((x - mx) ** 2 for x in xs)
    if abs(sxx) < 1e-12:
        return None
    sxy = sum((x - mx) * (y - my) for x, y in zip(xs, ys))
    k = sxy / sxx
    b = my - k * mx
    ss_tot = sum((y - my) ** 2 for y in ys)
    ss_res = sum((y - (k * x + b)) ** 2 for x, y in zip(xs, ys))
    r2 = 1 - ss_res / ss_tot if ss_tot > 1e-12 else 1.0
    return {"k": k, "b": b, "r2": r2, "n": n}


# ---------------------------------------------------------------- 块输出

def table_block(header, body, tag, title, note=""):
    L = ["[TABLE_%s] %s" % (tag, title)]
    if header:
        L.append("| " + " | ".join(header) + " |")
    for r in body:
        L.append("| " + " | ".join(r) + " |")
    if note:
        L.append("表注 | %s" % note)
    return "\n".join(L)


def chart_block(header, body, tag, title, xi, yi, fit=False, kind="SCATTER",
                series="实测值"):
    xname = header[xi] if xi < len(header) else "X"
    yname = header[yi] if yi < len(header) else "Y"
    pts = [(to_f(r[xi]), to_f(r[yi])) for r in body]
    pts = [(x, y) for x, y in pts if x is not None and y is not None]
    if len(pts) < 2:
        return ""
    L = ["[CHART_%s] 图%s　%s" % (kind, tag, title),
         "x轴 | %s" % xname,
         "y轴 | %s" % yname,
         "系列 | %s" % series]
    if fit:
        L.append("拟合 | 是")
    for x, y in pts:
        L.append("%s | %s" % (_fmt(x), _fmt(y)))
    return "\n".join(L)


def _fmt(v):
    if v is None:
        return ""
    if abs(v - round(v)) < 1e-9:
        return str(int(round(v)))
    return ("%.6g" % v)


# ---------------------------------------------------------------- OCR

OCR_PROMPT = """这是一张手写或打印的实验数据记录表照片。请严格按下面格式输出，不要任何解释文字：

表题: <这张表的标题，没有就写 实测数据>
| <列名1（带单位）> | <列名2（带单位）> | ...
| <数值> | <数值> | ...
...

要求：
1. 只输出表格，不要总结、不要寒暄、不要 markdown 代码块。
2. 列名照抄表头原文；表头没写单位就不要自己编。
3. 数字逐位照抄；某格看不清写 ?，不要猜。
4. 空格子留空，不要补 0。
5. 如果这张图不是数据表，只回复一行：NOT_A_TABLE"""

# 第二遍用的独立提示：措辞刻意不同，要求逐格复核后再输出，用来交叉比对。
# 两遍一致的格才算可信；不一致的格列进 issues 并标黄回显，让人对着照片定。
OCR_VERIFY_PROMPT = """请逐格核对这张实验数据记录表照片，重新完整抄录一遍。
不要凭记忆或推测，只看图。输出格式固定：

VERIFY_TITLE: <表题>
| <列名1> | <列名2> | ...
| <数值> | <数值> | ...
...

规则：
* 只输出上面这种内容，不要解释、不要 markdown 代码围栏。
* 每个数字一位一位确认；两位数字容易看混的（如 5 和 6、0 和 8），宁写 ? 也不要猜。
* 看不清的格子写 ?；空白的格子保持空白。
* 不是数据表就只回复：NOT_A_TABLE"""


def _client():
    import engine
    engine.bootstrap()
    from core.ai_client import AIClient
    from core.config_manager import load_config
    cfg = load_config()
    c = AIClient()
    c.set_deepseek_key(cfg.get("deepseek_api_key", ""))
    c.set_deepseek_model(cfg.get("deepseek_model", "deepseek-flash"))
    c.set_qwen_key(cfg.get("qwen_api_key", ""))
    try:
        c.set_vision_via_deepseek(bool(cfg.get("vision_via_deepseek", True)))
    except Exception:
        pass
    if not c.can_describe_image():
        raise SystemExit("没有可用的识图模型：config.json 里填 deepseek_api_key"
                         "（或 qwen_api_key）后再跑 --ocr")
    return c


def parse_pipe(text):
    """从模型回复里抠出竖线表。表题单独返回。"""
    title = ""
    rows = []
    for raw in (text or "").splitlines():
        ln = raw.strip().strip("`").strip()
        if not ln:
            continue
        m = re.match(r"^(?:表题|VERIFY_TITLE)\s*[:：]\s*(.+)$", ln)
        if m:
            title = m.group(1).strip()
            continue
        if ln.startswith("|") and ln.endswith("|"):
            cells = [_cell(c) for c in ln.strip("|").split("|")]
            if all(re.fullmatch(r":?-{2,}:?", c.replace(" ", "")) for c in cells):
                continue  # markdown 分隔行
            rows.append(cells)
    return title, rows


def compare_tables(rows_a, rows_b):
    """两遍读数逐格比对。返回 conflicts 列表（r/c 是含表头的 0 基下标）。

    两遍一致 → 信用；任一为空/? 或数值不同 → 低置信，必须由人对照照片定。
    """
    nrow = max(len(rows_a), len(rows_b))
    ncol = max([len(r) for r in list(rows_a) + list(rows_b)] + [0])
    conflicts = []
    for r in range(nrow):
        ra = rows_a[r] if r < len(rows_a) else []
        rb = rows_b[r] if r < len(rows_b) else []
        for c in range(ncol):
            a = _cell(ra[c]) if c < len(ra) else ""
            b = _cell(rb[c]) if c < len(rb) else ""
            if a == b:
                continue
            conflicts.append({"r": r, "c": c, "a": a, "b": b})
    return conflicts


def conflicts_to_issues(rows, conflicts):
    """把比对差异翻成人话 + 机器可用的低置信格清单。

    行号/列号都从 1 开始数数据行（不含表头），与 --set 行,列=值 的编号一致，
    用户照着 issues 里的改法抄就能改对。
    """
    has_head = bool(rows) and any(c and not is_num(c) for c in rows[0])
    issues, lows = [], []
    for x in conflicts:
        r, c = x["r"], x["c"]
        a, b = x["a"], x["b"]
        if has_head and r == 0:
            issues.append("表头第 %d 列两遍读数不一致：「%s」/「%s」，对照照片确认表头"
                          % (c + 1, a or "空", b or "空"))
            continue
        row1 = r if has_head else r + 1
        colname = (rows[0][c] if has_head and c < len(rows[0]) and rows[0][c]
                   else "第%d列" % (c + 1))
        issues.append(
            "第 %d 行「%s」两遍读数不一致：读到 %s / 另读 %s，请对照原照片确认"
            "（确认后改：datasheet.py --confirm 数据/<编号>.json --set %d,%d=%s）"
            % (row1, colname, a or "空", b or "空", row1, c + 1,
               a if a and a != "?" else (b if b and b != "?" else "值")))
        lows.append({"row": row1, "col": c + 1, "name": colname,
                     "value": a, "alt": b, "confidence": "low"})
    return issues, lows


def _pick_font(size=18):
    from PIL import ImageFont
    for c in (r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\simhei.ttf",
              r"C:\Windows\Fonts\simsun.ttc"):
        if os.path.exists(c):
            try:
                return ImageFont.truetype(c, size)
            except Exception:
                continue
    try:
        return ImageFont.load_default()
    except Exception:
        return None


def render_review(img_path, header, body, lows, out_png, title=""):
    """OCR 复核图：左边原照片，右边转好的表，低置信格标黄，下面写确认命令。

    返回 out_png；失败返回 None（复核图只是辅助，不该拖垮主流程）。
    """
    try:
        from PIL import Image, ImageDraw
    except Exception:
        return None
    try:
        src = Image.open(img_path).convert("RGB")
    except Exception:
        return None
    try:
        grid = ([list(header)] if header else []) + [list(r) for r in body]
        ncol = max([len(r) for r in grid] + [1])
        nrow = len(grid)
        W, LH = 1260, 620
        rowh = 34
        font = _pick_font(17)
        small = _pick_font(15)
        # 左边照片按 600 宽缩
        sc = min(580.0 / src.width, 1.0)
        left = src.resize((max(1, int(src.width * sc)), max(1, int(src.height * sc)))) \
            if sc < 1 else src
        if left.height > 1400:
            sc2 = 1400.0 / left.height
            left = left.resize((int(left.width * sc2), 1400))
        cellw = max(78, min(150, 610 // ncol))
        grid_h = rowh * nrow
        total_h = max(left.height + 30, grid_h + 120)
        canvas = Image.new("RGB", (W, total_h), "white")
        dr = ImageDraw.Draw(canvas)
        canvas.paste(left, (8, 8))

        gx, gy = 630, 10
        drow = 1 if header else 0
        lowset = {(int(x["row"]), int(x["col"])) for x in lows if x.get("confidence") == "low"}
        for gi in range(nrow):
            for ci in range(len(grid[gi])):
                x0, y0 = gx + ci * cellw, gy + gi * rowh
                rr = grid[gi][ci] if ci < len(grid[gi]) else ""
                if header and gi == 0:
                    fill = (232, 232, 232)
                elif (gi - drow + 1, ci + 1) in lowset:
                    fill = (255, 226, 120)
                else:
                    fill = (255, 255, 255)
                dr.rectangle([x0, y0, x0 + cellw, y0 + rowh], fill=fill,
                             outline=(90, 90, 90), width=1)
                if lowset and (gi - drow + 1, ci + 1) in lowset:
                    dr.rectangle([x0, y0, x0 + cellw, y0 + rowh], outline=(200, 40, 40), width=2)
                # 截断画字
                s = str(rr)
                while s and dr.textlength(s, font=font) > cellw - 6:
                    s = s[:-1]
                dr.text((x0 + 3, y0 + 6), s, fill=(20, 20, 20), font=font)

        ty = gy + grid_h + 12
        lines = []
        if title:
            lines.append(title)
        if lows:
            for x in lows[:12]:
                lines.append("第%d行 第%d列「%s」：%s  另可能 %s"
                             % (x["row"], x["col"], x.get("name", ""),
                                x.get("value") or "?", x.get("alt") or "?"))
            lines.append("黄格=两遍读数不一致；对照原照片后用 "
                         "--confirm 数据/<编号>.json --set 行,列=正确值")
        else:
            lines.append("两遍读数逐格一致，未发现低置信格")
        for i, ln in enumerate(lines):
            while ln and dr.textlength(ln, font=small) > W - gx - 16:
                ln = ln[:-1]
            dr.text((gx, ty + i * 24), ln, fill=(150, 30, 30) if lows else (40, 40, 40),
                    font=small)
        os.makedirs(os.path.dirname(os.path.abspath(out_png)), exist_ok=True)
        canvas.save(out_png)
        return out_png
    except Exception:
        return None


def ocr_tables(paths, title="", passes=2):
    """识图取表。passes=2 时同一张图读两遍（独立提示词）逐格交叉比对。"""
    c = _client()
    out = []
    for p in paths:
        try:
            txt = c.describe_image(p, OCR_PROMPT)
        except Exception as e:
            out.append({"path": p, "error": str(e)})
            continue
        if "NOT_A_TABLE" in txt:
            out.append({"path": p, "skip": "不是数据表"})
            continue
        t, rows = parse_pipe(txt)
        conflicts, notes, done = [], [], 1
        if passes >= 2 and rows:
            try:
                txt2 = c.describe_image(p, OCR_VERIFY_PROMPT)
                done = 2
            except Exception as e:
                txt2 = ""
                notes.append("第二遍复核没跑成（%s），未交叉校验：请人工核对整张表" % e)
            if txt2 and "NOT_A_TABLE" in txt2:
                notes.append("第二遍判为不是数据表，与第一遍矛盾，请人工确认这张图")
            elif txt2:
                t2, rows2 = parse_pipe(txt2)
                if rows2:
                    conflicts = compare_tables(rows, rows2)
                else:
                    notes.append("第二遍没读到表格，未交叉校验：请人工核对整张表")
        elif passes < 2:
            notes.append("只识了 1 遍，未做逐格交叉核对（默认两遍，--ocr-passes 2）")
        out.append({"path": p, "title": t or title, "rows": rows,
                    "conflicts": conflicts, "issues": notes, "passes": done})
    return out


# ---------------------------------------------------------------- main

def build_one(path, tag, title, with_chart, rows=None, provenance="user"):
    if rows is None:
        rows = read_table(path)
    rows = trim_cols([r for r in rows if any(c.strip() for c in r)])
    header, body = split_header(rows)
    ncol = max([len(header)] + [len(r) for r in body]) if (header or body) else 0
    body, pad_issues = pad_rows(body, ncol)
    issues, numeric = validate(header, body)
    issues = pad_issues + issues
    fitted = provenance == "fitted"

    xi, yi = pick_xy(numeric, header)
    fit = None
    if xi is not None:
        xs = [to_f(r[xi]) for r in body]
        ys = [to_f(r[yi]) for r in body]
        pairs = [(x, y) for x, y in zip(xs, ys) if x is not None and y is not None]
        if len(pairs) >= 3:
            fit = linfit([p[0] for p in pairs], [p[1] for p in pairs])

    # 数值列里出现 ? 或文字的格子，是要人工复核的地方
    bad_cells = []
    for ri, r in enumerate(body):
        for ci in numeric:
            v = r[ci] if ci < len(r) else ""
            if v and not is_num(v):
                bad_cells.append("第 %d 行「%s」读到「%s」，不是数字"
                                 % (ri + 1, header[ci] if ci < len(header) else "?", v))
    issues += bad_cells

    if fitted:
        note = ("【拟合数据｜非实测】按公式生成　共 %d 组；"
                "正文、图例、结论均须注明「拟合」" % len(body))
    else:
        note = "%s　共 %d 组读数" % (os.path.basename(path), len(body))
    md = table_block(header, body, tag, title, note=note)
    chart_md = ""
    if with_chart and xi is not None:
        chart_md = chart_block(header, body, tag,
                               title.replace("测量数据", "关系曲线") or title,
                               xi, yi, fit=bool(fit),
                               series="拟合数据" if fitted else "实测值")

    return {
        "path": path, "tag": tag, "title": title,
        "header": header, "rows": body, "n": len(body), "cols": ncol,
        "numeric_cols": numeric, "issues": issues, "fit": fit,
        "provenance": provenance,
        "table_md": md, "chart_md": chart_md,
    }


# ---------------------------------------------------------------- 拟合数据（非实测）

SAFE_FUNCS = {
    "sin": math.sin, "cos": math.cos, "tan": math.tan, "exp": math.exp,
    "log": math.log, "sqrt": math.sqrt, "abs": abs,
    "pi": math.pi, "e": math.e,
}
SIM_NOTE = "【拟合数据｜非实测】"


def eval_expr(expr, x):
    """按公式算 y：只允许数字、x、四则/乘方和几个数学函数，别 eval 任意代码。"""
    import ast

    src = str(expr).strip().replace("^", "**")
    if not src:
        raise SystemExit("--simulate 的公式是空的")
    try:
        node = ast.parse(src, mode="eval").body
    except SyntaxError as e:
        raise SystemExit("拟合公式写法不对：%s（%s）" % (expr, e))

    def ev(n):
        if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)):
            return float(n.value)
        if isinstance(n, ast.Name):
            if n.id == "x":
                return float(x)
            if n.id in ("pi", "e"):
                return SAFE_FUNCS[n.id]
            raise SystemExit("拟合公式里不认识的变量：%s（只认 x 和数学函数）" % n.id)
        if isinstance(n, ast.UnaryOp) and isinstance(n.op, (ast.UAdd, ast.USub)):
            v = ev(n.operand)
            return v if isinstance(n.op, ast.UAdd) else -v
        if isinstance(n, ast.BinOp):
            a, b = ev(n.left), ev(n.right)
            if isinstance(n.op, ast.Add):
                return a + b
            if isinstance(n.op, ast.Sub):
                return a - b
            if isinstance(n.op, ast.Mult):
                return a * b
            if isinstance(n.op, ast.Div):
                return a / b
            if isinstance(n.op, ast.Pow):
                return a ** b
        if isinstance(n, ast.Call) and isinstance(n.func, ast.Name) \
                and n.func.id in SAFE_FUNCS and len(n.args) == 1:
            return SAFE_FUNCS[n.func.id](ev(n.args[0]))
        raise SystemExit("拟合公式里有不支持的写法：%s" % expr)

    try:
        return float(ev(node))
    except ZeroDivisionError:
        raise SystemExit("拟合公式在某个 x 上除零：x=%s" % x)


def parse_xs(spec):
    """x 取值：逗号列表 '0,10,20' 或整数范围 '0:30:10'（含两端）。"""
    s = str(spec or "").strip()
    if ":" in s:
        parts = [p.strip() for p in s.split(":")]
        if len(parts) != 3:
            raise SystemExit("--x-values 范围写法是 起:止:步长，例如 0:30:10")
        a, b, st = float(parts[0]), float(parts[1]), float(parts[2])
        if st == 0:
            raise SystemExit("--x-values 步长不能为 0")
        n = int(round((b - a) / st))
        if n < 0 or n > 200:
            raise SystemExit("--x-values 取点太多或方向不对：%s" % spec)
        return [a + i * st for i in range(n + 1)]
    xs = []
    for p in re.split(r"[,，\s]+", s):
        if not p:
            continue
        try:
            xs.append(float(p))
        except ValueError:
            raise SystemExit("--x-values 里有不是数字的值：%s" % p)
    if len(xs) < 3:
        raise SystemExit("--x-values 至少给 3 个点才能拟合")
    return xs


def summarize_rows(expr, xs, y_label, decimals=2):
    return [{"x": x, "y": eval_expr(expr, x)} for x in xs]


def simulate_rows(expr, xs, x_label="位移/mm", y_label="电压/mV",
                  decimals=2, noise=0.0, seed=0):
    """按 y=f(x) 生成 [表头, 行...]；noise>0 时加确定性伪随机扰动（固定 seed 可复现）。"""
    rng = random.Random(seed)
    header = [x_label, y_label]
    body = []

    def fmt(v, nd):
        s = ("%%.%df" % nd) % v
        return s

    for x in xs:
        y = eval_expr(expr, x)
        if noise:
            y += rng.uniform(-abs(noise), abs(noise))
        xd = decimals if abs(x - round(x)) > 1e-9 else 0
        body.append([fmt(x, xd), fmt(y, decimals)])
    return [header] + body


def _write_one(out_dir, r):
    """落盘一份数据的 md 与 json，返回 (md_path, json_path)。"""
    ddir = os.path.join(out_dir, "数据")
    os.makedirs(ddir, exist_ok=True)
    md = os.path.join(ddir, "%s.md" % r["tag"])
    with open(md, "w", encoding="utf-8") as f:
        f.write(r["table_md"])
        if r.get("chart_md"):
            f.write("\n\n" + r["chart_md"])
        f.write("\n")
    r["md"] = md

    jp = os.path.join(ddir, "%s.json" % r["tag"])
    payload = {
        "tag": r["tag"], "title": r.get("title") or "",
        "header": r.get("header") or [], "rows": r.get("rows") or [],
        "provenance": r.get("provenance") or "user",
        "path": r.get("path") or "", "with_chart": bool(r.get("with_chart")),
        "source_image": r.get("source_image") or "",
        "ocr_passes": r.get("passes"),
        "conflicts": r.get("conflicts") or [],
        "lows": r.get("lows") or [],
        "confirmed": r.get("confirmed") or [],
        "issues": r.get("issues") or [],
    }
    with open(jp, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=1)
    r["json"] = jp
    return md, jp


def _summary_of(r):
    return {
        "tag": r.get("tag"), "title": r.get("title"), "n": r.get("n"),
        "cols": r.get("cols"), "path": r.get("path"),
        "provenance": r.get("provenance") or "user",
        "fit": r.get("fit"),
        "issues": r.get("issues") or [],
        "lows": len(r.get("lows") or []),
        "ocr_cells": r.get("ocr_cells") or 0,
        "review_png": r.get("review_png") or "",
        "md": r.get("md"), "json": r.get("json"),
    }


def _tag_for(base, i, total):
    """多份数据时别互相覆盖：给了 --tag 且只有一份就原样用。"""
    if base:
        return base if total == 1 else "%s-%d" % (base, i + 1)
    return "1-%d" % (i + 1)


def run_confirm(args):
    """按用户对照照片确认的结果改值、重算拟合、刷新 md/json/复核图。"""
    jp = args.confirm
    if not os.path.isfile(jp):
        print("找不到数据文件：%s" % jp, file=sys.stderr)
        return 2
    with open(jp, encoding="utf-8") as f:
        d = json.load(f)
    out_dir = args.out or os.path.dirname(os.path.dirname(os.path.abspath(jp)))
    tag = d.get("tag") or os.path.splitext(os.path.basename(jp))[0]
    title = args.title or d.get("title") or ""
    header = list(d.get("header") or [])
    body = [list(r) for r in (d.get("rows") or [])]
    if not body:
        print("这份数据没有数据行：%s" % jp, file=sys.stderr)
        return 2

    confirmed = list(d.get("confirmed") or [])
    changed = set()                      # 含表头的 0 基坐标，和 conflicts 对齐
    for s in (args.set or []):
        m = re.match(r"^\s*(\d+)\s*[,，]\s*(\d+)\s*[=＝]\s*(.*?)\s*$", str(s))
        if not m:
            print("--set 写法是 行,列=值（如 3,2=2.06）：%s" % s, file=sys.stderr)
            return 2
        br, bc, val = int(m.group(1)) - 1, int(m.group(2)) - 1, m.group(3)
        if not (0 <= br < len(body)) or not (0 <= bc < len(header)):
            print("--set %s 越界：这份数据共 %d 行 %d 列（行/列从 1 数，不含表头）"
                  % (s, len(body), len(header)), file=sys.stderr)
            return 2
        if bc < len(body[br]):
            body[br][bc] = val
        # conflicts 坐标：行含表头（0 基）、列不含表头（0 基）
        changed.add((br + 1, bc))
        confirmed.append({"row": br + 1, "col": bc + 1, "value": val})

    provenance = d.get("provenance") or "user"
    with_chart = bool(args.chart or d.get("with_chart"))
    path = d.get("path") or jp
    one = build_one(path, tag, title, with_chart, rows=[header] + body,
                    provenance=provenance)
    one["with_chart"] = with_chart
    one["source_image"] = d.get("source_image") or ""
    one["passes"] = d.get("ocr_passes")
    one["confirmed"] = confirmed

    # 已人工确认的格不再算低置信；剩余冲突继续挂 issues
    conflicts = [x for x in (d.get("conflicts") or [])
                 if (x["r"], x["c"]) not in changed]
    one["conflicts"] = conflicts
    if conflicts:
        ci, lows = conflicts_to_issues([header] + body, conflicts)
        one["lows"] = lows
        one["issues"] = ci + one["issues"]
    else:
        one["lows"] = []

    src_img = one["source_image"]
    if src_img and os.path.isfile(src_img):
        rp = render_review(src_img, header, body, one["lows"],
                           os.path.join(out_dir, "数据", "%s.review.png" % tag),
                           title=title)
        one["review_png"] = rp or ""
        one["ocr_cells"] = sum(len(r) for r in [header] + body)

    _write_one(out_dir, one)
    sm = _summary_of(one)
    if args.json:
        print(json.dumps({"tables": [sm]}, ensure_ascii=False, indent=1))
        return 0
    print("已确认 %d 格，重写：%s" % (len(args.set or []), one["md"]))
    if one.get("fit"):
        print("    拟合 y = %.4g·x + %.4g，R² = %.5f（n=%d）"
              % (one["fit"]["k"], one["fit"]["b"], one["fit"]["r2"], one["fit"]["n"]))
    for it in one["issues"] or []:
        print("    ! %s" % it)
    if one.get("lows"):
        print("    还剩 %d 格待确认：%s" % (
            len(one["lows"]),
            "、".join("第%d行第%d列=%s/另读%s" % (x["row"], x["col"],
                                                x["value"] or "?", x["alt"] or "?")
                     for x in one["lows"][:6])))
    else:
        print("    没有待确认格了。")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description="数据 → 表格/曲线块")
    ap.add_argument("--csv", action="append", default=[], help="数据文件，可重复")
    ap.add_argument("--dir", help="数据目录：目录下 csv/xlsx 全收")
    ap.add_argument("--images", nargs="+", help="手写数据照片（需 --ocr）")
    ap.add_argument("--ocr", action="store_true", help="对 --images 走多模态识图")
    ap.add_argument("--ocr-passes", type=int, default=2,
                    help="识图遍数：2=两遍逐格交叉校验（默认），1=只读一遍")
    ap.add_argument("--simulate", help="没有用户数据时按公式 y=f(x) 拟合一组（非实测），如 '0.2*x+0.5'")
    ap.add_argument("--x-values", help="拟合取点：'0,10,20' 或整数范围 '0:30:10'")
    ap.add_argument("--x-label", default="位移/mm", help="拟合数据 x 列表头（带单位）")
    ap.add_argument("--y-label", default="电压/mV", help="拟合数据 y 列表头（带单位）")
    ap.add_argument("--decimals", type=int, default=2, help="拟合数据保留小数位")
    ap.add_argument("--noise", type=float, default=0.0, help="可选扰动幅度（±），默认不加")
    ap.add_argument("--seed", type=int, default=0, help="扰动随机种子，固定即可复现")
    ap.add_argument("--out", help="作业包目录（--confirm 时可省，默认按 json 位置推）")
    ap.add_argument("--tag", default="", help="表/图编号，如 2-1；多份数据自动递增")
    ap.add_argument("--title", default="", help="表题")
    ap.add_argument("--chart", action="store_true", help="同时出曲线块")
    ap.add_argument("--confirm", help="确认/修正已落盘的数据：数据/<tag>.json")
    ap.add_argument("--set", action="append", default=[],
                    help="配合 --confirm：行,列=值（行/列从 1 数，不含表头），可重复")
    ap.add_argument("--json", action="store_true", help="只输出 JSON")
    args = ap.parse_args(argv)

    if args.confirm:
        if not args.set and not args.title:
            print("--confirm 要给 --set 行,列=值；只重算不确认可以带 --set 同值",
                  file=sys.stderr)
        return run_confirm(args)

    if not args.out:
        print("缺少 --out 作业包目录", file=sys.stderr)
        return 2

    files = list(args.csv)
    if args.dir:
        for f in sorted(os.listdir(args.dir)):
            p = os.path.join(args.dir, f)
            if os.path.isfile(p) and p.lower().endswith((".csv", ".xlsx", ".xlsm")):
                files.append(p)
    has_sim = bool(args.simulate)
    if not files and not (args.images and args.ocr) and not has_sim:
        print("没给数据：用 --csv / --dir / --images --ocr / --simulate",
              file=sys.stderr)
        return 2

    os.makedirs(os.path.join(args.out, "数据"), exist_ok=True)
    results = []

    # 手写照片
    if args.images and args.ocr:
        imgs = [p for p in args.images if os.path.isfile(p)]
        if not imgs:
            print("--images 里没有可用文件", file=sys.stderr)
        ocr = ocr_tables(imgs, args.title, passes=args.ocr_passes)
        for i, r in enumerate(ocr):
            if r.get("skip") or r.get("error"):
                results.append({"path": r["path"], "tag": "", "title": "",
                                "provenance": "user",
                                "issues": [r.get("skip") or r.get("error")],
                                "table_md": "", "chart_md": "", "n": 0})
                continue
            tag = _tag_for(args.tag, i, len(ocr))
            title = args.title or r.get("title") or "实测数据"
            one = build_one(r["path"], tag, title, args.chart, rows=r["rows"])
            one["with_chart"] = bool(args.chart)
            one["source_image"] = r["path"]
            one["passes"] = r.get("passes")
            one["ocr_cells"] = sum(len(x) for x in r["rows"])
            if r.get("issues"):
                one["issues"] = list(r["issues"]) + one["issues"]
            if r.get("conflicts"):
                ci, lows = conflicts_to_issues(r["rows"], r["conflicts"])
                one["conflicts"] = r["conflicts"]
                one["lows"] = lows
                one["issues"] = ci + one["issues"]
                rp = render_review(r["path"], one["header"], one["rows"], lows,
                                   os.path.join(args.out, "数据",
                                                "%s.review.png" % tag),
                                   title=one.get("title") or "")
                one["review_png"] = rp or ""
            # OCR 出来的每个 ? 都要人看一眼
            if any("?" in c for row in one["rows"] for c in row):
                one["issues"].append("有格子识别成 ?，需要对照原照片补")
            results.append(one)

    # 按公式拟合的数据（用户没给数据、同意拟合时用）
    if has_sim:
        if not args.x_values:
            print("--simulate 需要同时给 --x-values（如 0,10,20 或 0:30:10）",
                  file=sys.stderr)
            return 2
        xs = parse_xs(args.x_values)
        rows = simulate_rows(args.simulate, xs, x_label=args.x_label,
                             y_label=args.y_label, decimals=args.decimals,
                             noise=args.noise, seed=args.seed)
        i = len(results)
        tag = args.tag or _tag_for("", i, 1)
        title = args.title or "拟合数据"
        one = build_one("simulate:%s" % args.simulate, tag, title, args.chart,
                        rows=rows, provenance="fitted")
        one["with_chart"] = bool(args.chart)
        results.append(one)

    # 表格文件
    for i, p in enumerate(files):
        tag = args.tag if (args.tag and len(files) == 1 and not results) \
            else _tag_for(args.tag, len(results), len(files) + 1)
        title = args.title or os.path.splitext(os.path.basename(p))[0]
        one = build_one(p, tag, title, args.chart)
        one["with_chart"] = bool(args.chart)
        results.append(one)

    # 落盘
    summary = []
    for r in results:
        if r.get("table_md"):
            _write_one(args.out, r)
        summary.append(_summary_of(r))

    prov = {"user": sum(1 for s in summary if s["provenance"] == "user"),
            "fitted": sum(1 for s in summary if s["provenance"] == "fitted")}
    notice = ""
    if prov["fitted"]:
        notice = ("有 %d 份为拟合数据（非实测），交付时必须注明「拟合数据｜非实测」"
                  % prov["fitted"])
    payload = {"tables": summary, "provenance": prov, "notice": notice}
    with open(os.path.join(args.out, "datasheet.json"), "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=1)

    if args.json:
        print(json.dumps(payload, ensure_ascii=False, indent=1))
        return 0

    for s in summary:
        print("表 %s　%s　%d 行 × %d 列" % (s["tag"] or "-", s["title"] or "-",
                                            s["n"] or 0, s["cols"] or 0))
        if s["provenance"] == "fitted":
            print("    来源：拟合数据（非实测）——表注/图例/正文都要写明「拟合」")
        if s["fit"]:
            print("    拟合 y = %.4g·x + %.4g，R² = %.5f（n=%d）"
                  % (s["fit"]["k"], s["fit"]["b"], s["fit"]["r2"], s["fit"]["n"]))
        for it in s["issues"] or []:
            print("    ! %s" % it)
        if s["review_png"]:
            print("    OCR 复核图：%s（黄格=两遍读数不一致）" % s["review_png"])
    if notice:
        print("注意：%s" % notice)
    print("\n写出：%s" % os.path.join(args.out, "datasheet.json"))
    print("把 数据/*.md 里的块粘进 正文.md 对应小节即可。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
