# -*- coding: utf-8 -*-
"""实验数据处理：最小二乘拟合 / 灵敏度 / 线性度 / 回差 / 不确定度。

用法：
    python analyze.py data.csv --x 0 --y 1
    python analyze.py data.csv --x 位移 --y 电压 --reverse 电压2 --unit-x mm --unit-y mV
    python analyze.py --demo

输入可以是 CSV / TSV / 空格分隔 / Markdown 竖线表（直接从报告里粘）。
输出直接是能贴进报告的 Markdown：拟合方程、指标表、三句话结论。
"""

import argparse
import csv
import io
import math
import re
import sys


# ---------------------------------------------------------------- 解析
def _read_table(path):
    raw = open(path, encoding="utf-8-sig").read() if path else sys.stdin.read()
    lines = [l.strip() for l in raw.splitlines() if l.strip()]
    if not lines:
        raise SystemExit("输入是空的")

    # markdown 竖线表：去掉 |---| 分隔行
    if sum("|" in l for l in lines) >= max(2, len(lines) // 2):
        rows = []
        for l in lines:
            if re.fullmatch(r"\|?[\s:\-|]+\|?", l):
                continue
            cells = [c.strip() for c in l.strip("|").split("|")]
            rows.append(cells)
        return rows

    # 其余按分隔符猜
    sample = lines[0]
    delim = max([",", ";", "\t", " "], key=lambda d: sample.count(d))
    rows = []
    for l in lines:
        if delim == " ":
            rows.append(re.split(r"\s{1,}", l))
        else:
            rows.append(next(csv.reader(io.StringIO(l), delimiter=delim)))
    return rows


# 表头里单位/括号/空白的切分点：位移/mm → 位移，电压（mV） → 电压
_SPEC_SPLIT = re.compile(r"[/／（(\[【\s]")


def _bare(name):
    s = re.sub(r"[\s\u3000]+", "", str(name).strip())
    return _SPEC_SPLIT.split(s)[0]


def _col_index(header, spec, ncol, label):
    """按列序号或列名定位。

    文档里写的是 --x 位移，而表头常带单位（位移/mm），所以列名要能容错：
    先原样比，再剥掉单位比，最后做唯一包含匹配；对不上多列就报错让用户改序号，
    绝不能闷声挑一列算错指标。
    """
    if spec is None:
        return None
    spec = str(spec)
    if spec.lstrip("-").isdigit():
        i = int(spec)
        return i + ncol if i < 0 else i

    names = [str(h).strip() for h in header]
    for i, h in enumerate(names):
        if h == spec.strip():
            return i

    want = _bare(spec)
    hit = [i for i, h in enumerate(names) if want and _bare(h) == want]
    if not hit:
        hit = [i for i, h in enumerate(names)
               if want and want in re.sub(r"[\s\u3000]+", "", h)]
    if len(hit) == 1:
        return hit[0]
    if len(hit) > 1:
        raise SystemExit("列名「%s」对上多列 %s，请改用列序号（0…%d）"
                         % (spec, [names[i] for i in hit], len(names) - 1))
    raise SystemExit("找不到列「%s」，表头是：%s" % (spec, header))


def _num(s):
    s = str(s).strip().replace("−", "-").replace("－", "-")
    s = re.sub(r"[^\d.\-+eE]", "", s)
    try:
        return float(s)
    except ValueError:
        return None


# ---------------------------------------------------------------- 指标
def fit_linear(xs, ys):
    n = len(xs)
    if n < 3:
        raise SystemExit("至少 3 个点才能拟合")
    mx = sum(xs) / n
    my = sum(ys) / n
    sxx = sum((x - mx) ** 2 for x in xs)
    if sxx == 0:
        raise SystemExit("x 全相同，没法拟合")
    sxy = sum((x - mx) * (y - my) for x, y in zip(xs, ys))
    k = sxy / sxx
    b = my - k * mx
    ss_res = sum((y - (k * x + b)) ** 2 for x, y in zip(xs, ys))
    ss_tot = sum((y - my) ** 2 for y in ys)
    r2 = 1 - ss_res / ss_tot if ss_tot else 1.0
    resid = [y - (k * x + b) for x, y in zip(xs, ys)]
    return {"k": k, "b": b, "r2": r2, "resid": resid, "n": n,
            "sxx": sxx, "s_res": math.sqrt(ss_res / (n - 2)) if n > 2 else 0.0}


def sensitivity_endpoint(xs, ys):
    dx = xs[-1] - xs[0]
    return (ys[-1] - ys[0]) / dx if dx else float("nan")


def linearity(resid, yfs):
    return max(abs(r) for r in resid) / yfs * 100 if yfs else float("nan")


def hysteresis(xs, y_up, y_dn):
    """同一 x 上正/逆行程的最大偏差（按相对满量程）。"""
    pairs = []
    for i, x in enumerate(xs):
        if i < len(y_dn):
            pairs.append((x, abs(y_up[i] - y_dn[i])))
    if not pairs:
        return None, None
    x_worst, dmax = max(pairs, key=lambda p: p[1])
    return x_worst, dmax


def uncertainty_a(vals):
    n = len(vals)
    if n < 2:
        return None
    m = sum(vals) / n
    s = math.sqrt(sum((v - m) ** 2 for v in vals) / (n - 1))
    return {"mean": m, "s": s, "uA": s / math.sqrt(n), "n": n}


def uncertainty_b(delta_inst, dist="uniform"):
    if delta_inst is None:
        return None
    factor = {"uniform": math.sqrt(3), "triangular": math.sqrt(6), "normal": 3.0}
    return delta_inst / factor.get(dist, math.sqrt(3))


def combine(*us):
    return math.sqrt(sum(u * u for u in us if u is not None))


def sig_figs(u, keep=1):
    """不确定度只进不舍，保留 keep 位有效数字。"""
    if u <= 0:
        return 0.0
    exp = math.floor(math.log10(u))
    step = 10 ** (exp - keep + 1)
    return math.ceil(u / step) * step


# ---------------------------------------------------------------- 输出
def fmt(v, nd=4):
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return "—"
    return ("%%.%df" % nd) % v


def report(xs, ys, unit_x, unit_y, yfs=None, y_dn=None, x_name="x", y_name="y"):
    f = fit_linear(xs, ys)
    yfs = yfs if yfs else (max(ys) - min(ys))
    k_end = sensitivity_endpoint(xs, ys)
    out = []
    out.append("### 数据处理结果\n")
    out.append("拟合直线（最小二乘）：")
    sign = "+" if f["b"] >= 0 else "−"
    out.append("\n$$%s = %.4f\\,%s %s %.4f$$\n" % (y_name, f["k"], x_name, sign, abs(f["b"])))
    out.append("即灵敏度 $S = %.4f\\ \\mathrm{%s/%s}$，截距 $b = %.4f\\ \\mathrm{%s}$，"
               "相关系数平方 $R^2 = %.5f$（n = %d）。\n"
               % (f["k"], unit_y, unit_x, f["b"], unit_y, f["r2"], f["n"]))

    out.append("| 指标 | 数值 | 说明 |")
    out.append("|---|---|---|")
    out.append("| 最小二乘灵敏度 S | %.4f %s/%s | 拟合直线斜率 |" % (f["k"], unit_y, unit_x))
    out.append("| 端点法灵敏度 | %.4f %s/%s | (y末−y首)/(x末−x首)，用于对照理想线性 |"
               % (k_end, unit_y, unit_x))
    out.append("| 拟合截距 b | %.4f %s | 零点偏移 |" % (f["b"], unit_y))
    out.append("| 线性度 γL | %.2f %% | ΔLmax/YFS×100%% |" % linearity(f["resid"], yfs))
    out.append("| 满量程输出 YFS | %.4f %s | 用于线性度归一 |" % (yfs, unit_y))
    out.append("| 剩余标准差 | %.4f %s | 拟合残差的散布 |" % (f["s_res"], unit_y))
    if y_dn:
        x_w, dmax = hysteresis(xs, ys, y_dn)
        out.append("| 回差（迟滞） | %.2f %% | 最大偏差出现在 %s = %.3g %s |"
                   % (dmax / yfs * 100 if yfs else float("nan"), x_name, x_w, unit_x))

    out.append("\n逐点残差：\n")
    out.append("| %s / %s | %s / %s | 拟合值 | 残差 |" % (x_name, unit_x, y_name, unit_y))
    out.append("|---|---|---|---|")
    for x, y, r in zip(xs, ys, f["resid"]):
        out.append("| %.4g | %.4f | %.4f | %+.4f |" % (x, y, y - r, r))

    out.append("\n可直接用的结论句：\n")
    out.append("> 用最小二乘法对 %d 组数据作线性拟合，得 %s 与 %s 的关系为 "
               "%s = %.4f·%s %s %.4f，灵敏度 S = %.4f %s/%s，"
               "线性度 γL = %.2f%%，R² = %.5f，说明该传感器在实验量程内线性良好。"
               % (f["n"], y_name, x_name, y_name, f["k"], x_name,
                  "+" if f["b"] >= 0 else "−", abs(f["b"]),
                  f["k"], unit_y, unit_x, linearity(f["resid"], yfs), f["r2"]))
    return "\n".join(out), f


DEMO = """0,0.00
10,2.02
20,4.05
30,5.98
40,8.03
50,10.01
60,12.04"""


def main(argv=None):
    ap = argparse.ArgumentParser(description="实验数据处理与指标计算")
    ap.add_argument("csv", nargs="?", help="数据文件（CSV/TSV/竖线表）；缺省读 stdin")
    ap.add_argument("--x", default="0", help="自变量列（序号或表头名）")
    ap.add_argument("--y", default="1", help="因变量列")
    ap.add_argument("--reverse", help="逆行程列（算回差用）")
    ap.add_argument("--unit-x", default="mm")
    ap.add_argument("--unit-y", default="mV")
    ap.add_argument("--name-x", default="x")
    ap.add_argument("--name-y", default="y")
    ap.add_argument("--yfs", type=float, help="满量程输出（缺省用 y 的极差）")
    ap.add_argument("--header", action="store_true", help="第一行是表头")
    ap.add_argument("--u-b", type=float, help="仪器最大允许误差（算 B 类不确定度）")
    ap.add_argument("--demo", action="store_true", help="跑内置示例")
    args = ap.parse_args(argv)

    if args.demo:
        rows = [l.split(",") for l in DEMO.splitlines()]
        args.header = False
        args.x, args.y = "0", "1"
        args.name_x, args.name_y = "位移 x", "输出电压 U"
    else:
        rows = _read_table(args.csv)

    header = rows[0] if args.header else ["c%d" % i for i in range(len(rows[0]))]
    data = rows[1:] if args.header else rows
    ncol = len(header)

    ix = _col_index(header, args.x, ncol, "x")
    iy = _col_index(header, args.y, ncol, "y")
    ir = _col_index(header, args.reverse, ncol, "reverse") if args.reverse else None

    xs, ys, yd = [], [], []
    for r in data:
        x, y = _num(r[ix]) if ix < len(r) else None, _num(r[iy]) if iy < len(r) else None
        if x is None or y is None:
            continue
        xs.append(x)
        ys.append(y)
        if ir is not None and ir < len(r):
            v = _num(r[ir])
            yd.append(v if v is not None else float("nan"))

    order = sorted(range(len(xs)), key=lambda i: xs[i])
    xs = [xs[i] for i in order]
    ys = [ys[i] for i in order]
    yd = [yd[i] for i in order] if yd else None

    text, f = report(xs, ys, args.unit_x, args.unit_y, args.yfs, yd,
                     args.name_x, args.name_y)
    print(text)

    if args.u_b is not None:
        ub = uncertainty_b(args.u_b)
        u = combine(ub)
        U = 2 * u
        print("\n### 不确定度（单点，B 类为主）\n")
        print("- 仪器最大允许误差 Δ仪 = %s %s → B 类 uB = Δ/√3 = %.4f %s"
              % (args.u_b, args.unit_y, ub, args.unit_y))
        print("- 合成标准不确定度 uc = %.4f %s（只含 B 类）" % (u, args.unit_y))
        print("- 扩展不确定度 U = k·uc = %.4f %s（k = 2）" % (U, args.unit_y))
        print("- 结果表示：$y = (%.4f \\pm %.4f)\\ \\mathrm{%s}$，末位对齐后取 %.1f 位小数"
              % (ys[0], sig_figs(U), args.unit_y,
                 max(0, -math.floor(math.log10(sig_figs(U))))))
        print("\n> 注意：不确定度只进不舍；测量结果的末位必须与不确定度末位对齐。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
