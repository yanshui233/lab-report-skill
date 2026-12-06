# -*- coding: utf-8 -*-
"""Simulink 模型参数抽取：.slx → 传递函数 / 增益 / 阶跃 / 求和块清单。

用法：
    python scripts/slx.py 模型目录 --out 作业包
    python scripts/slx.py untitled2.slx --out 作业包 --json
    python scripts/slx.py 模型目录 --out 作业包 --text

产出：
    作业包/模型/<模型名>.json   每个模型的块清单与传递函数
    终端打印「模型 → 几条传递函数」的摘要

为什么要有这一步：.slx 就是个 zip，里面 simulink/blockdiagram.xml 明文写着
Numerator / Denominator / Gain。以前没人解析，agent 就把模型截图放大、用眼睛读参数，
读错了也没人复核；或者自己写解包脚本，每次都要重来。
这里固定成一条命令，参数直接来自文件，可对账。

边界：只做「参数抽取」，不做拓扑还原（连线关系不解析）。
需要框图结构时，用模型自带截图，不要凭空画。
"""

import argparse
import json
import os
import re
import sys
import xml.etree.ElementTree as ET
import zipfile

BLOCK_FILE = "simulink/blockdiagram.xml"
INTERESTING = ("TransferFcn", "Gain", "Sum", "Step", "Integrator", "Derivative",
               "ZeroPole", "StateSpace", "TransportDelay", "Saturate")

# 每种块真正要报的参数。实例里没写的，用 BlockParameterDefaults 补。
# 不把全部参数都报出来，否则一份 JSON 里全是 SampleTime/OutMin 这类噪声。
TYPE_KEYS = {
    "TransferFcn": ("Numerator", "Denominator"),
    "Gain": ("Gain",),
    "Sum": ("Inputs",),
    "Step": ("Time", "Before", "After"),
    "Integrator": ("InitialCondition",),
    "ZeroPole": ("Zeros", "Poles", "Gain"),
    "StateSpace": ("A", "B", "C", "D"),
    "TransportDelay": ("DelayTime",),
    "Saturate": ("UpperLimit", "LowerLimit"),
}


# ---------------------------------------------------------------- 解析

def _local(tag):
    return tag.rsplit("}", 1)[-1]


def _value_of(node):
    """参数节点的值。标量取原文；数组把子项拼成 '[a b c]'。

    新版 .slx 有两种写法：
        <P Name="Numerator">[1 10 100]</P>
        <P Name="Numerator"><Array><P Name="Value">1</P>…</Array></P>
    两种都要能读，否则就会出现满屏的 '?'。
    """
    text = (node.text or "").strip()
    if text:
        return text
    vals = []
    for sub in node.iter():
        if sub is node:
            continue
        if sub.get("Name") in ("Value", "values", "Item"):
            t = (sub.text or "").strip()
            if t:
                vals.append(t)
    if not vals:
        for sub in node.iter():
            if sub is node:
                continue
            t = (sub.text or "").strip()
            if t:
                vals.append(t)
    if not vals:
        return ""
    return vals[0] if len(vals) == 1 else "[" + " ".join(vals) + "]"


def _params(block):
    """块下直属的 <P Name="X">值</P>（只取显式写出来的）。"""
    out = {}
    for p in block:
        if _local(p.tag) != "P":
            continue
        name = p.get("Name")
        if not name:
            continue
        v = _value_of(p)
        if v != "":
            out[name] = v
    return out


def _block_defaults(root):
    """BlockParameterDefaults → {块类型: {参数: 默认值}}。

    .slx 不会把「等于默认值」的参数写进实例，例如 TransferFcn 的分子是 [1] 时
    整个 <P Name="Numerator"> 直接省略。只读实例就会得到 '?'，
    所以必须拿默认值补。
    """
    out = {}
    for nd in root.iter():
        if _local(nd.tag) != "BlockParameterDefaults":
            continue
        for blk in nd:
            if _local(blk.tag) != "Block":
                continue
            btype = blk.get("BlockType")
            if not btype:
                continue
            out.setdefault(btype, {}).update(_params(blk))
    return out


def _num_list(s):
    """'[1 10 100]' / '[1, 10, 100]' / '1' → [1.0, 10.0, 100.0]"""
    if s is None:
        return []
    nums = re.findall(r"[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?", s)
    vals = []
    for n in nums:
        try:
            vals.append(float(n))
        except ValueError:
            pass
    return vals


def poly(vals, var="s"):
    """系数向量 → 多项式字符串，从高次到低次。"""
    if not vals:
        return "?"
    deg = len(vals) - 1
    terms = []
    for i, c in enumerate(vals):
        e = deg - i
        if abs(c) < 1e-12:
            continue
        cs = ("%g" % c)
        if e == 0:
            terms.append(cs)
        elif e == 1:
            terms.append(cs + var if abs(c - 1) > 1e-12 else var)
        else:
            terms.append((cs if abs(c - 1) > 1e-12 else "") + "%s^%d" % (var, e))
    if not terms:
        return "0"
    out = terms[0]
    for t in terms[1:]:
        out += (" - " if t.startswith("-") else " + ") + t.lstrip("-")
    return out


def tf_string(num, den):
    n, d = poly(num), poly(den)
    if d == "1":
        return n
    # 分子不止一项时要加括号，否则 (0.055s+1)/(0.005s+1) 会被读成 0.055s + 1/(…)
    if "+" in n or " - " in n:
        n = "(%s)" % n
    return "%s / (%s)" % (n, d)


def parse_model(path):
    """返回 {name, path, blocks:[{type,name,params,tf}], counts, warnings}"""
    name = os.path.splitext(os.path.basename(path))[0]
    data = {"name": name, "path": os.path.abspath(path), "blocks": [],
            "transfer_functions": [], "counts": {}, "warnings": []}
    try:
        with zipfile.ZipFile(path) as z:
            xml = z.read(BLOCK_FILE)
    except KeyError:
        data["warnings"].append("不是 .slx 结构（缺少 %s）" % BLOCK_FILE)
        return data
    except zipfile.BadZipFile:
        data["warnings"].append("不是有效的 zip 包")
        return data

    try:
        root = ET.fromstring(xml)
    except ET.ParseError as e:
        data["warnings"].append("blockdiagram.xml 解析失败：%s" % e)
        return data

    defaults = _block_defaults(root)

    for blk in root.iter():
        if _local(blk.tag) != "Block":
            continue
        sid = blk.get("SID")
        if not sid:
            # BlockParameterDefaults 里的同名块是默认值，不是画布上的实例
            continue
        btype = blk.get("BlockType") or ""
        if btype not in INTERESTING:
            continue
        bname = blk.get("Name") or ""
        own = _params(blk)
        keys = TYPE_KEYS.get(btype, ())
        # 显式值优先，缺的用该类型的默认值补
        eff = {}
        defaulted = []
        for k in keys:
            if k in own:
                eff[k] = own[k]
            elif k in defaults.get(btype, {}):
                eff[k] = defaults[btype][k]
                defaulted.append(k)
        params = {k: own[k] for k in keys if k in own}
        item = {"type": btype, "name": bname, "params": params}
        if defaulted:
            item["defaulted"] = defaulted
            params.update({k: eff[k] for k in defaulted})

        if btype == "TransferFcn":
            num = _num_list(eff.get("Numerator"))
            den = _num_list(eff.get("Denominator"))
            item["numerator"] = num
            item["denominator"] = den
            item["tf"] = tf_string(num, den)
            data["transfer_functions"].append({
                "block": bname, "tf": item["tf"],
                "numerator": num, "denominator": den})
            if "Numerator" in defaulted:
                data.setdefault("_tf_num_defaulted", []).append(bname)
        elif btype == "Gain":
            item["gain"] = eff.get("Gain", "")
        elif btype == "Sum":
            item["inputs"] = eff.get("Inputs", "")
        elif btype == "Step":
            item["step"] = {k: eff.get(k) for k in ("Time", "Before", "After")
                            if eff.get(k) is not None}

        data["blocks"].append(item)

    counts = {}
    for b in data["blocks"]:
        counts[b["type"]] = counts.get(b["type"], 0) + 1
    data["counts"] = counts
    num_def = data.pop("_tf_num_defaulted", [])
    if num_def:
        data["warnings"].append(
            "%d 个传递函数的分子在文件里省略（等于默认值 [1]），已按默认补"
            % len(num_def))
    if not data["blocks"]:
        data["warnings"].append("没认出任何模块（模型可能是空的，或是新格式未覆盖）")
    return data


# ---------------------------------------------------------------- CLI

def _collect(paths):
    out = []
    for p in paths:
        if not os.path.exists(p):
            print("跳过不存在的路径：%s" % p, file=sys.stderr)
            continue
        if os.path.isdir(p):
            for root, dirs, files in os.walk(p):
                dirs[:] = [d for d in dirs if d not in ("_work", "__pycache__")]
                for f in files:
                    if f.lower().endswith(".slx") and not f.startswith("~$"):
                        out.append(os.path.join(root, f))
        elif p.lower().endswith(".slx"):
            out.append(p)
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description=".slx → 模型参数清单")
    ap.add_argument("paths", nargs="+", help=".slx 文件或目录")
    ap.add_argument("--out", required=True, help="输出目录（落到 模型/ 下）")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--text", action="store_true", help="额外打印传递函数清单")
    args = ap.parse_args(argv)

    files = _collect(args.paths)
    if not files:
        print("没有找到 .slx 文件。", file=sys.stderr)
        return 1

    outdir = os.path.join(args.out, "模型")
    os.makedirs(outdir, exist_ok=True)

    all_models = []
    for p in files:
        m = parse_model(p)
        with open(os.path.join(outdir, m["name"] + ".json"), "w", encoding="utf-8") as f:
            json.dump(m, f, ensure_ascii=False, indent=1)
        all_models.append(m)

    total_tf = sum(len(m["transfer_functions"]) for m in all_models)

    if args.json:
        print(json.dumps({"models": all_models, "transfer_functions": total_tf},
                         ensure_ascii=False, indent=1))
        return 0

    print("读到 %d 个模型，共 %d 条传递函数：\n" % (len(all_models), total_tf))
    for m in all_models:
        cs = "、".join("%s×%d" % (k, v) for k, v in sorted(m["counts"].items())) or "无模块"
        print("  %-22s %s" % (m["name"], cs))
        for tf in m["transfer_functions"]:
            print("      %-14s G(s) = %s" % (tf["block"], tf["tf"]))
        for w in m["warnings"]:
            print("      ! %s" % w)
    if args.text:
        print("\n（只抽参数，不还原连线拓扑；框图请用模型截图）")
    print("\n写出：%s" % outdir)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
