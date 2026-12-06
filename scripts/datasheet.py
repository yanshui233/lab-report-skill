# -*- coding: utf-8 -*-
"""数据接入：把 CSV / Excel / 手写记录照片，变成报告里能直接用的表格与曲线块。

用法：
    python scripts/datasheet.py --csv 单臂电桥.csv --out 作业包 --tag 2-1 --title 单臂电桥测量数据
    python scripts/datasheet.py --dir 数据 --out 作业包
    python scripts/datasheet.py --images 记录/*.jpg --out 作业包 --tag 1-1 --ocr
    python scripts/datasheet.py --csv a.csv --out 作业包 --chart --json

产出：
    数据/<tag>.md      可直接粘进 正文.md 的 [TABLE] / [CHART_*] 块
    datasheet.json    每份数据的表头、行数、问题清单、拟合结果

为什么要有这一步：报告里最容易出事的就是数据。照片抄错一位、表头少一列、
两列数值对不齐，正文写得再好也是废稿。这里先算一遍再给块，错了当场报出来。
"""

import argparse
import csv
import json
import os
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


def chart_block(header, body, tag, title, xi, yi, fit=False, kind="SCATTER"):
    xname = header[xi] if xi < len(header) else "X"
    yname = header[yi] if yi < len(header) else "Y"
    pts = [(to_f(r[xi]), to_f(r[yi])) for r in body]
    pts = [(x, y) for x, y in pts if x is not None and y is not None]
    if len(pts) < 2:
        return ""
    L = ["[CHART_%s] 图%s　%s" % (kind, tag, title),
         "x轴 | %s" % xname,
         "y轴 | %s" % yname,
         "系列 | 实测值"]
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
        m = re.match(r"^表题\s*[:：]\s*(.+)$", ln)
        if m:
            title = m.group(1).strip()
            continue
        if ln.startswith("|") and ln.endswith("|"):
            cells = [_cell(c) for c in ln.strip("|").split("|")]
            if all(re.fullmatch(r":?-{2,}:?", c.replace(" ", "")) for c in cells):
                continue  # markdown 分隔行
            rows.append(cells)
    return title, rows


def ocr_tables(paths, title=""):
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
        out.append({"path": p, "title": t or title, "rows": rows})
    return out


# ---------------------------------------------------------------- main

def build_one(path, tag, title, with_chart, rows=None):
    if rows is None:
        rows = read_table(path)
    rows = trim_cols([r for r in rows if any(c.strip() for c in r)])
    header, body = split_header(rows)
    ncol = max([len(header)] + [len(r) for r in body]) if (header or body) else 0
    body, pad_issues = pad_rows(body, ncol)
    issues, numeric = validate(header, body)
    issues = pad_issues + issues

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

    md = table_block(header, body, tag, title,
                     note="%s　共 %d 组读数" % (os.path.basename(path), len(body)))
    chart_md = ""
    if with_chart and xi is not None:
        chart_md = chart_block(header, body, tag,
                               title.replace("测量数据", "关系曲线") or title,
                               xi, yi, fit=bool(fit))

    return {
        "path": path, "tag": tag, "title": title,
        "header": header, "rows": body, "n": len(body), "cols": ncol,
        "numeric_cols": numeric, "issues": issues, "fit": fit,
        "table_md": md, "chart_md": chart_md,
    }


def main(argv=None):
    ap = argparse.ArgumentParser(description="数据 → 表格/曲线块")
    ap.add_argument("--csv", action="append", default=[], help="数据文件，可重复")
    ap.add_argument("--dir", help="数据目录：目录下 csv/xlsx 全收")
    ap.add_argument("--images", nargs="+", help="手写数据照片（需 --ocr）")
    ap.add_argument("--ocr", action="store_true", help="对 --images 走多模态识图")
    ap.add_argument("--out", required=True, help="作业包目录")
    ap.add_argument("--tag", default="", help="表/图编号，如 2-1；多份数据自动递增")
    ap.add_argument("--title", default="", help="表题")
    ap.add_argument("--chart", action="store_true", help="同时出曲线块")
    ap.add_argument("--json", action="store_true", help="只输出 JSON")
    args = ap.parse_args(argv)

    files = list(args.csv)
    if args.dir:
        for f in sorted(os.listdir(args.dir)):
            p = os.path.join(args.dir, f)
            if os.path.isfile(p) and p.lower().endswith((".csv", ".xlsx", ".xlsm")):
                files.append(p)
    if not files and not (args.images and args.ocr):
        print("没给数据：用 --csv / --dir / --images --ocr", file=sys.stderr)
        return 2

    os.makedirs(os.path.join(args.out, "数据"), exist_ok=True)
    results = []

    # 手写照片
    if args.images and args.ocr:
        imgs = [p for p in args.images if os.path.isfile(p)]
        if not imgs:
            print("--images 里没有可用文件", file=sys.stderr)
        ocr = ocr_tables(imgs, args.title)
        for i, r in enumerate(ocr):
            if r.get("skip") or r.get("error"):
                results.append({"path": r["path"], "tag": "", "title": "",
                                "issues": [r.get("skip") or r.get("error")],
                                "table_md": "", "chart_md": "", "n": 0})
                continue
            tag = args.tag or "1-1"
            one = build_one(r["path"], tag, r.get("title") or args.title or "实测数据",
                            args.chart, rows=r["rows"])
            # OCR 出来的每个 ? 都要人看一眼
            if any("?" in c for row in one["rows"] for c in row):
                one["issues"].append("有格子识别成 ?，需要对照原照片补")
            results.append(one)

    # 表格文件
    base_tag = args.tag
    for i, p in enumerate(files):
        tag = base_tag or ("1-%d" % (i + 1))
        title = args.title or os.path.splitext(os.path.basename(p))[0]
        one = build_one(p, tag, title, args.chart)
        results.append(one)

    # 落盘
    summary = []
    for r in results:
        if r.get("table_md"):
            fp = os.path.join(args.out, "数据", "%s.md" % r["tag"])
            with open(fp, "w", encoding="utf-8") as f:
                f.write(r["table_md"])
                if r.get("chart_md"):
                    f.write("\n\n" + r["chart_md"])
                f.write("\n")
            r["md"] = fp
        summary.append({
            "tag": r.get("tag"), "title": r.get("title"), "n": r.get("n"),
            "cols": r.get("cols"), "path": r.get("path"),
            "fit": r.get("fit"), "issues": r.get("issues"),
            "md": r.get("md"),
        })

    with open(os.path.join(args.out, "datasheet.json"), "w", encoding="utf-8") as f:
        json.dump({"tables": summary}, f, ensure_ascii=False, indent=1)

    if args.json:
        print(json.dumps({"tables": summary}, ensure_ascii=False, indent=1))
        return 0

    for s in summary:
        print("表 %s　%s　%d 行 × %d 列" % (s["tag"] or "-", s["title"] or "-",
                                            s["n"] or 0, s["cols"] or 0))
        if s["fit"]:
            print("    拟合 y = %.4g·x + %.4g，R² = %.5f（n=%d）"
                  % (s["fit"]["k"], s["fit"]["b"], s["fit"]["r2"], s["fit"]["n"]))
        for it in s["issues"] or []:
            print("    ! %s" % it)
    print("\n写出：%s" % os.path.join(args.out, "datasheet.json"))
    print("把 数据/*.md 里的块粘进 正文.md 对应小节即可。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
