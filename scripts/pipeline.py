# -*- coding: utf-8 -*-
"""一条命令把「材料/指导书 + 数据 + 封面」推到「可交付的 PDF 包」。

用法：
    # 用户把材料一股脑丢进一个目录：自动认类型、选指导书、出确认单
    python scripts/pipeline.py --materials 材料目录 --out 作业包 --cover cover.json

    # 第二步：agent 按 骨架.md 写好 正文.md，带上材料再跑一次，出成品
    python scripts/pipeline.py --materials 材料目录 --out 作业包 --body 正文.md

    # 有老师模板就带上，排版按模板走
    python scripts/pipeline.py --guide 指导书.docx --out 作业包 --body 正文.md \
        --template 老师的模板.docx --render

    # 没有指导书（论文/课程设计）
    python scripts/pipeline.py --out 论文包 --mode paper --title 题目 --body 正文.md

    # 断点续跑：同一命令再跑会跳过未变阶段；只重跑指定阶段 / 强制全部重跑
    python scripts/pipeline.py ... --only build,style,pack
    python scripts/pipeline.py ... --force

产出（--out 目录）：
    intake.json                       材料判定与待确认问题
    骨架.md / 素材.md / outline.json   第一步的写作材料
    数据/<tag>.md .json .review.png   数据块、确认用元数据、OCR 复核图
    分析.md / 分析.json               拟合与指标
    pipeline_state.json               各阶段输入指纹（断点缓存）
    交付/<名字>.pdf / .docx / 手写体  成品
    audit.json                         自检明细
    写作体检.json                       语料基线体检
    作业包.zip                         打包（成品 + 正文 + 骨架 + 自检 + 数据）

断点规则：每阶段算「输入指纹」，指纹没变且产物齐全就跳过（stderr 打 ↷，JSON skipped 列出）；
--only 只重跑点名阶段（前置产物缺失会自动补跑），--force 忽略缓存全部重跑。

为什么要有这个脚本：单跑 intake/outline/build/audit 四个脚本要记四套参数和四处路径，
agent 很容易漏一步。这里把顺序和依赖钉死，漏正文就明确告诉你缺什么。
"""

import argparse
import hashlib
import json
import os
import re
import subprocess
import sys
import time
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable
sys.path.insert(0, HERE)

DATA_EXT = (".csv", ".tsv", ".xlsx", ".xlsm")
STATE_FILE = "pipeline_state.json"
STAGES = ("intake", "outline", "data", "analyze", "build", "style", "pack")


def _file_sig(path):
    """文件指纹：路径 + 大小 + 修改时间纳秒。文件不存在也给出稳定值。"""
    if not path:
        return ["", -1, 0]
    try:
        st = os.stat(path)
        return [os.path.abspath(path), int(st.st_size), int(st.st_mtime_ns)]
    except OSError:
        return [os.path.abspath(path), -1, 0]


def _fingerprint(obj):
    s = json.dumps(obj, ensure_ascii=False, sort_keys=True, default=str)
    return hashlib.sha1(s.encode("utf-8")).hexdigest()[:16]


def load_state(out_dir):
    try:
        with open(os.path.join(out_dir, STATE_FILE), encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_state(out_dir, state):
    p = os.path.join(out_dir, STATE_FILE)
    tmp = p + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=1)
    os.replace(tmp, p)


def run(script, args, quiet=False):
    """跑子脚本，返回 (returncode, stdout, stderr)。"""
    cmd = [PY, os.path.join(HERE, script)] + args
    p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                       errors="replace")
    if not quiet and p.returncode != 0:
        sys.stderr.write(p.stderr[-2000:])
    return p.returncode, p.stdout, p.stderr


def stage_intake(args):
    """认材料：把混装目录分成指导书/模板/数据/图片，产出 intake.json。"""
    margs = []
    for m in args.materials:
        margs += ["--materials", m]
    margs += ["--out", args.out]
    rc, out, err = run("intake.py", margs)
    path = os.path.join(args.out, "intake.json")
    if rc != 0 or not os.path.exists(path):
        return None
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def resolve_inputs(args, intake=None, run_intake=True):
    """把 --guide/--template/--mode 与 intake 的判定合成一套确定输入。

    显式参数永远优先：用户点名了指导书就不该被自动分类推翻。
    """
    if run_intake and args.materials and not args.no_intake and intake is None:
        intake = stage_intake(args)

    guide = args.guide
    if not guide and intake:
        cand = intake.get("guide") or []
        guide = cand[0] if cand else None
        if len(cand) > 1:
            print("      认出 %d 份指导书，先用 %s"
                  % (len(cand), os.path.basename(guide)), file=sys.stderr)

    template = args.template
    if not template and intake:
        cand = intake.get("template") or []
        template = cand[0] if cand else None

    mode = args.mode or ((intake or {}).get("mode") or "")
    return intake, guide, template, mode


def _scan_data(args):
    """规划步骤用：不跑 intake，先把材料里像数据的文件摸出来。"""
    files = [p for p in (args.data or []) if os.path.isfile(p)]
    if files:
        return files
    for m in args.materials:
        if os.path.isfile(m):
            if m.lower().endswith(DATA_EXT):
                files.append(m)
        elif os.path.isdir(m):
            for dp, dn, fn in os.walk(m):
                dn[:] = [d for d in dn if d not in ("_work", "__pycache__")]
                for f in sorted(fn):
                    if f.lower().endswith(DATA_EXT):
                        files.append(os.path.join(dp, f))
    seen, out = set(), []
    for p in files:
        a = os.path.abspath(p)
        if a not in seen:
            seen.add(a)
            out.append(p)
    return out


def stage_outline(args, guide, mode):
    oargs = []
    if guide:
        oargs.append(guide)
    else:
        oargs += ["--mode", mode or "experiment"]
    oargs += ["--out", args.out]
    if args.title:
        oargs += ["--title", args.title]
    rc, out, err = run("outline.py", oargs)
    if rc != 0:
        return None
    path = os.path.join(args.out, "outline.json")
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def stage_data(args, intake):
    """接数据：csv/xlsx → 数据/<编号>.md（[TABLE_x] 与 [CHART_x] 块）。

    以前这一步是孤儿脚本，agent 不知道要跑，于是自己拿 pandas 现写一遍。
    现在材料里认到数据表就自动跑，产物直接可被正文引用。
    """
    files = list(args.data or [])
    if not files and intake:
        files = [p for p in (intake.get("data") or [])
                 if p.lower().endswith(DATA_EXT)]
    files = [p for p in files if os.path.isfile(p)]
    if not files:
        return None, []

    dargs = ["--out", args.out, "--chart"]
    if args.data_tag:
        dargs += ["--tag", args.data_tag]
    for f in files:
        dargs += ["--csv", f]
    rc, out, err = run("datasheet.py", dargs)
    path = os.path.join(args.out, "datasheet.json")
    if rc != 0 or not os.path.exists(path):
        tail = (err or "").strip().splitlines()[-1:] or ["未知错误"]
        print("      数据接入失败：%s" % tail[0], file=sys.stderr)
        return None, files
    with open(path, encoding="utf-8") as f:
        ds = json.load(f)
    return ds, files


def _looks_numeric(s):
    import analyze
    return analyze._num(s) is not None


def _split_unit(h):
    """'温度 t/℃' → ('温度 t', '℃')；'U(mV)' → ('U', 'mV')。"""
    h = (h or "").strip()
    m = re.match(r"^(.+?)\s*[/／]\s*([A-Za-zμ°℃%\.]+)$", h)
    if m:
        return m.group(1).strip(), m.group(2).strip()
    m = re.match(r"^(.+?)\s*[（(]\s*([^)）]+?)\s*[)）]$", h)
    if m:
        return m.group(1).strip(), m.group(2).strip()
    return h, ""


def _pick_series(rows):
    """从表里挑两列数值做 x/y。挑不出就返回 None。"""
    if not rows or len(rows) < 4:
        return None
    head_raw = rows[0]
    has_head = any(not _looks_numeric(c) for c in head_raw)
    body = rows[1:] if has_head else rows
    if len(body) < 3:
        return None
    ncol = max(len(r) for r in body)
    good = []
    for j in range(ncol):
        hit = sum(1 for r in body if j < len(r) and _looks_numeric(r[j]))
        if hit >= max(3, int(0.8 * len(body))):
            good.append(j)
    if len(good) < 2:
        return None
    ix, iy = good[0], good[1]
    xs, ys, ix2, iy2 = [], [], ix, iy
    for r in body:
        if ix < len(r) and iy < len(r):
            x, y = r[ix], r[iy]
            import analyze
            vx, vy = analyze._num(x), analyze._num(y)
            if vx is not None and vy is not None:
                xs.append(vx)
                ys.append(vy)
    if len(xs) < 3:
        return None
    head = head_raw if has_head else [""] * ncol
    nx, ux = _split_unit(head[ix] if ix < len(head) else "")
    ny, uy = _split_unit(head[iy] if iy < len(head) else "")
    return {"xs": xs, "ys": ys, "name_x": nx or "x", "name_y": ny or "y",
            "unit_x": ux, "unit_y": uy, "cols": (ix, iy), "n": len(xs)}


def stage_analyze(args, files):
    """算指标：最小二乘 / 灵敏度 / 线性度 / R² → 分析.md。

    只吃文本表（csv/tsv）；xlsx 的解析在 datasheet 里，这里不重复造。
    """
    import analyze as A
    parts, brief = [], []
    for p in files:
        if not p.lower().endswith((".csv", ".tsv")):
            continue
        try:
            rows = A._read_table(p)
        except SystemExit:
            continue
        except Exception:
            continue
        ser = _pick_series(rows)
        name = os.path.basename(p)
        if not ser:
            brief.append({"file": name, "skip": "数值列不足两列，或有空行/单位行"})
            continue
        try:
            text, fit = A.report(ser["xs"], ser["ys"], ser["unit_x"], ser["unit_y"],
                                 None, None, ser["name_x"], ser["name_y"])
        except SystemExit as e:
            brief.append({"file": name, "skip": str(e)})
            continue
        # 没单位时 report() 会留下 "\ \mathrm{/}"，清掉免得公式里多个斜杠
        text = text.replace("\\ \\mathrm{/}", "")
        warn = []
        if fit["r2"] < 0.9:
            warn.append("R² = %.3f 偏低，检查列选择或数据本身" % fit["r2"])
        head = "## %s（%s → %s）\n" % (
            os.path.splitext(name)[0], ser["name_x"], ser["name_y"])
        if warn:
            head += "\n> 注意：%s\n" % "；".join(warn)
        parts.append(head + "\n" + text + "\n")
        brief.append({"file": name, "n": ser["n"], "k": round(fit["k"], 6),
                      "b": round(fit["b"], 6), "r2": round(fit["r2"], 6),
                      "cols": ser["cols"], "warn": warn})

    if not parts:
        return None, brief
    md = "\n".join(parts)
    with open(os.path.join(args.out, "分析.md"), "w", encoding="utf-8") as f:
        f.write("# 数据处理与分析\n\n" + md)
    with open(os.path.join(args.out, "分析.json"), "w", encoding="utf-8") as f:
        json.dump({"files": brief}, f, ensure_ascii=False, indent=1)
    return {"md": os.path.join(args.out, "分析.md"), "files": brief}, brief


def stage_style(args):
    """写作体检：草稿 vs 525 份语料基线。只报告，不改稿。"""
    if not args.body or not os.path.exists(args.body):
        return None
    rc, out, err = run("style_check.py", [args.body, "--json"], quiet=True)
    i = out.find("{")
    if i < 0:
        return None
    try:
        res = json.loads(out[i:])
    except Exception:
        return None
    with open(os.path.join(args.out, "写作体检.json"), "w", encoding="utf-8") as f:
        json.dump(res, f, ensure_ascii=False, indent=1)
    return res


def stage_build(args, template, title):
    if not args.body:
        return None
    # 文件名优先：显式 --name > --title > 正文文件名（去掉 正文_ 前缀）
    name = args.name or title or os.path.splitext(
        os.path.basename(args.body))[0]
    name = name.replace("正文_", "").strip() or "实验报告"
    bargs = [args.body, "--out", os.path.join(args.out, "交付"), "--name", name,
             "--title", title]
    if args.cover:
        bargs += ["--cover", args.cover]
    if template:
        bargs += ["--template", template]
    elif args.style:
        bargs += ["--style", args.style]
    if args.handwrite:
        bargs += ["--handwrite"]
    if args.render:
        bargs += ["--render"]
    rc, out, err = run("build.py", bargs)
    # build.py 把结果打成 JSON，即使 FAIL 也会打（但返回非零），所以照常解析
    i = out.find("{")
    if i < 0:
        sys.stderr.write(err[-1000:])
        return None
    try:
        rep = json.loads(out[i:])
    except Exception:
        return None
    rep["_rc"] = rc
    return rep


def _style_line(res):
    """一句话概括写作体检。"""
    m = res.get("metrics") or {}
    bits = []
    for k, label in (("chars", "字数"), ("sent_median", "句长中位"),
                     ("para_median", "段长中位"), ("n_fig", "图"),
                     ("n_tab", "表"), ("ai_per_1k", "AI味/千字")):
        v = m.get(k)
        if v is not None:
            bits.append("%s %s" % (label, v))
    return "，".join(bits) or "已体检"


def _style_brief(res):
    if not res:
        return None
    keep = ("profile_used",)
    out = {k: res[k] for k in keep if k in res}
    out.update(res.get("metrics") or {})
    rows = res.get("rows") or []
    out["not_pass"] = [{"item": r["item"], "value": r["value"], "target": r["target"]}
                       for r in rows if r.get("level") not in ("PASS", None)]
    return out


def stage_pack(args, outline, report):
    items = []
    out_dir = os.path.join(args.out, "交付")
    for key in ("pdf", "handwrite_pdf"):
        p = (report or {}).get(key)
        if p and os.path.exists(p):
            items.append((p, os.path.basename(p)))
    p = (report or {}).get("docx")
    if p and os.path.exists(p):
        items.append((p, os.path.basename(p)))
    for fn in ("正文.md", "骨架.md", "素材.md", "outline.json", "audit.json",
               "intake.json", "分析.md", "分析.json", "写作体检.json",
               "datasheet.json"):
        p = os.path.join(args.out, fn if fn != "正文.md" else "")
        if fn == "正文.md" and args.body and os.path.exists(args.body):
            items.append((args.body, "正文.md"))
            continue
        if os.path.exists(p):
            items.append((p, fn))
    ddir = os.path.join(args.out, "数据")
    if os.path.isdir(ddir):
        for f in sorted(os.listdir(ddir)):
            p = os.path.join(ddir, f)
            if os.path.isfile(p):
                items.append((p, "数据/" + f))

    zp = os.path.join(args.out, "作业包.zip")
    os.makedirs(out_dir, exist_ok=True)
    with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED) as z:
        for src, arc in items:
            z.write(src, arc)
    return zp, len(items)


MODE_TITLE = {
    "experiment": "实验报告",
    "course-design": "课程设计报告",
    "paper": "课程论文",
}


def main(argv=None):
    ap = argparse.ArgumentParser(description="材料/指导书 → 成品包（带断点缓存）")
    ap.add_argument("--guide", help="指导书 .docx/.pdf/.txt；不给就从 --materials 里自动找")
    ap.add_argument("--materials", action="append", default=[],
                    help="混装材料目录或文件，可重复；自动分类后再决定流程")
    ap.add_argument("--out", required=True, help="作业包目录")
    ap.add_argument("--body", help="正文 md；不给就只出写作骨架")
    ap.add_argument("--cover", help="封面 json")
    ap.add_argument("--template", help="老师的 docx 模板")
    ap.add_argument("--style", help="样式契约 json")
    ap.add_argument("--title", default="", help="报告标题")
    ap.add_argument("--mode", choices=("experiment", "course-design", "paper"),
                    default="", help="作业类型；没有指导书时按它出内置骨架")
    ap.add_argument("--name", help="成品文件名主干")
    ap.add_argument("--handwrite", action="store_true", help="同时出手写体 PDF")
    ap.add_argument("--render", action="store_true", help="自检时逐页出图")
    ap.add_argument("--no-intake", action="store_true", help="跳过材料分类")
    ap.add_argument("--data", action="append", default=[],
                    help="数据文件（csv/tsv/xlsx），可重复；不给就从材料里自动找")
    ap.add_argument("--data-tag", default="", help="数据表编号，如 2-1")
    ap.add_argument("--no-data", action="store_true", help="只出骨架，不接数据")
    ap.add_argument("--force", action="store_true",
                    help="忽略断点缓存，所有阶段全部重跑")
    ap.add_argument("--only", default="",
                    help="只重跑这些阶段（逗号分隔）：%s；其余阶段未变就跳过"
                         % ",".join(STAGES))
    args = ap.parse_args(argv)

    only = {x.strip() for x in re.split(r"[,，\s]+", args.only or "") if x.strip()}
    bad = sorted(only - set(STAGES))
    if bad:
        print("--only 不认识的阶段：%s（可选：%s）" % ("、".join(bad), ",".join(STAGES)),
              file=sys.stderr)
        return 2

    for m in args.materials:
        if not os.path.exists(m):
            print("找不到材料：%s" % m, file=sys.stderr)
            return 1
    os.makedirs(args.out, exist_ok=True)

    state = load_state(args.out)
    skipped = []

    def decide(key, fp, ready):
        """run = 要跑；skip = 指纹没变且产物齐全，直接复用。"""
        if only:
            if key in only:
                return "run"
            return "skip" if ready() else "run"   # 前置产物缺失就自动补跑
        if args.force:
            return "run"
        old = (state.get(key) or {}).get("fp")
        if old and old == fp and ready():
            return "skip"
        return "run"

    def mark(key, fp, **extra):
        rec = {"fp": fp, "at": time.strftime("%Y-%m-%d %H:%M:%S")}
        rec.update(extra)
        state[key] = rec
        save_state(args.out, state)

    def note_skip(key, detail=""):
        skipped.append(key)
        print("      ↷ %s 未变，跳过%s" % (key, ("：" + detail) if detail else ""),
              file=sys.stderr)

    # ── 先定步骤，再按步骤走：这样进度号是准的 ──
    with_intake = bool(args.materials) and not args.no_intake
    data_files = [] if args.no_data else _scan_data(args)
    steps = []
    if with_intake:
        steps.append("认材料")
    steps.append("定骨架")
    if data_files:
        steps += ["接数据", "算指标"]
    if args.body:
        steps += ["排版导出", "写作体检", "打包"]
    total = len(steps)
    used = set()

    def step(title):
        n = len(used) + 1
        used.add(title)
        print("[%d/%d] %s …" % (n, total, title), file=sys.stderr)

    # ── 阶段 0：认材料 ──
    intake = None
    fp_intake = _fingerprint({
        "materials": [[m, _file_sig(m)] for m in args.materials],
        "no_intake": bool(args.no_intake),
    })
    intake_path = os.path.join(args.out, "intake.json")
    if with_intake:
        step("认材料")
        if decide("intake", fp_intake, lambda: os.path.exists(intake_path)) == "skip":
            with open(intake_path, encoding="utf-8") as f:
                intake = json.load(f)
            intake, guide, template, mode = resolve_inputs(args, intake=intake,
                                                           run_intake=False)
            note_skip("intake", "沿用 intake.json")
        else:
            intake, guide, template, mode = resolve_inputs(args)
            if intake is not None:
                mark("intake", fp_intake)
        if intake and intake.get("summary"):
            print("      %s" % "、".join("%s×%d" % (k, v)
                                        for k, v in intake["summary"].items()),
                  file=sys.stderr)
    else:
        intake, guide, template, mode = resolve_inputs(args)
        guide, template = args.guide, args.template
        mode = args.mode

    mode = mode or "experiment"
    title = args.title or MODE_TITLE.get(mode, "实验报告")

    if guide and not os.path.exists(guide):
        print("找不到指导书：%s" % guide, file=sys.stderr)
        return 1

    # ── 阶段 1：拆指导书 / 出内置骨架 ──
    step("定骨架")
    outline_path = os.path.join(args.out, "outline.json")
    fp_outline = _fingerprint({
        "guide": _file_sig(guide) if guide else None,
        "mode": mode, "title": args.title, "out": os.path.abspath(args.out),
    })

    def outline_ready():
        return all(os.path.exists(os.path.join(args.out, f))
                   for f in ("outline.json", "骨架.md", "素材.md"))

    if decide("outline", fp_outline, outline_ready) == "skip":
        with open(outline_path, encoding="utf-8") as f:
            outline = json.load(f)
        note_skip("outline", "沿用 骨架.md / 素材.md")
    else:
        outline = stage_outline(args, guide, mode)
        if not outline:
            return 2
        mark("outline", fp_outline)
    if not outline:
        return 2
    nexp = len(outline.get("experiments") or [])
    print("      %d 个%s，骨架/素材已写到 %s"
          % (nexp, "实验" if guide else "部分", args.out), file=sys.stderr)
    if guide:
        print("      指导书：%s" % os.path.basename(guide), file=sys.stderr)

    # ── 阶段 1.5：接数据 + 算指标 ──
    data_res, data_brief, analyze_res = None, [], None
    if data_files:
        step("接数据")
        ds_path = os.path.join(args.out, "datasheet.json")
        used_files = list(data_files)
        fp_data = _fingerprint({
            "files": [_file_sig(p) for p in data_files],
            "tag": args.data_tag, "chart": True,
        })
        if decide("data", fp_data, lambda: os.path.exists(ds_path)) == "skip":
            with open(ds_path, encoding="utf-8") as f:
                data_res = json.load(f)
            used_files = (state.get("data") or {}).get("files") or used_files
            note_skip("data", "沿用 datasheet.json / 数据/*.md")
        else:
            data_res, used_files = stage_data(args, intake)
            if data_res:
                mark("data", fp_data, files=used_files)
        if data_res:
            blocks = [r for r in (data_res.get("tables") or []) if r.get("md")]
            print("      %d 份数据 → 数据/*.md（%s）"
                  % (len(blocks), "、".join(os.path.basename(p) for p in used_files)),
                  file=sys.stderr)
            bad = [r for r in (data_res.get("tables") or []) if r.get("issues")]
            for r in bad:
                print("      ! %s：%s" % (os.path.basename(r.get("path") or "?"),
                                          "；".join(r["issues"])), file=sys.stderr)

        step("算指标")
        an_md = os.path.join(args.out, "分析.md")
        an_json = os.path.join(args.out, "分析.json")
        fp_an = _fingerprint({
            "files": [_file_sig(p) for p in (used_files or data_files)],
            "tag": args.data_tag,
        })

        def analyze_ready():
            return os.path.exists(an_md) and os.path.exists(an_json)

        if decide("analyze", fp_an, analyze_ready) == "skip":
            with open(an_json, encoding="utf-8") as f:
                data_brief = (json.load(f) or {}).get("files") or []
            analyze_res = {"md": an_md, "files": data_brief}
            note_skip("analyze", "沿用 分析.md")
        else:
            analyze_res, data_brief = stage_analyze(args, used_files or data_files)
            if analyze_res:
                mark("analyze", fp_an)
        if analyze_res:
            for f in data_brief:
                if f.get("skip"):
                    print("      · %s 跳过：%s" % (f["file"], f["skip"]), file=sys.stderr)
                else:
                    print("      · %s  n=%d  k=%.4g  R²=%.5f%s"
                          % (f["file"], f["n"], f["k"], f["r2"],
                             "  ⚠" if f.get("warn") else ""), file=sys.stderr)
            print("      → %s" % analyze_res["md"], file=sys.stderr)
        else:
            print("      · 没有可算的数值表（需要至少两列数值）", file=sys.stderr)

    questions = (intake or {}).get("questions") or []
    if not args.body:
        payload = {
            "stage": "outline-ready",
            "mode": mode,
            "guide": guide,
            "template": template,
            "experiments": nexp,
            "骨架": os.path.join(args.out, "骨架.md"),
            "素材": os.path.join(args.out, "素材.md"),
            "questions": questions,
            "skipped": skipped,
            "next": "按 骨架.md 写 正文.md，然后 --body 正文.md 再跑一次",
        }
        if data_res:
            payload["数据"] = os.path.join(args.out, "数据")
            payload["datasheet"] = os.path.join(args.out, "datasheet.json")
            payload["data_provenance"] = data_res.get("provenance")
            payload["data_notice"] = data_res.get("notice") or ""
            payload["data_issues"] = [{"file": r.get("path"), "issues": r.get("issues")}
                                      for r in (data_res.get("tables") or [])
                                      if r.get("issues")]
            payload["ocr_targets"] = [r for r in (data_res.get("tables") or [])
                                      if r.get("lows") or r.get("review_png")]
        if analyze_res:
            payload["分析"] = analyze_res["md"]
            payload["分析指标"] = data_brief
        if intake:
            payload["ocr_targets"] = payload.get("ocr_targets") or \
                (intake.get("ocr_targets") or [])
            payload["intake"] = os.path.join(args.out, "intake.json")
        print(json.dumps(payload, ensure_ascii=False, indent=1))
        if questions:
            print("\n先问用户这几条：", file=sys.stderr)
            for i, q in enumerate(questions, 1):
                print("  %d. %s" % (i, q), file=sys.stderr)
        return 0

    # ── 阶段 2：出稿 ──
    if not os.path.exists(args.body):
        print("找不到正文：%s" % args.body, file=sys.stderr)
        return 2
    step("排版导出")
    report = None
    fp_build = _fingerprint({
        "body": _file_sig(args.body), "title": title, "name": args.name,
        "cover": _file_sig(args.cover) if args.cover else None,
        "template": _file_sig(template) if template else None,
        "style": _file_sig(args.style) if args.style else None,
        "handwrite": bool(args.handwrite), "render": bool(args.render),
        "out": os.path.abspath(args.out),
        "datasheet": _file_sig(os.path.join(args.out, "datasheet.json")),
        "analysis": _file_sig(os.path.join(args.out, "分析.md")),
    })

    def build_ready():
        old = (state.get("build") or {}).get("result") or {}
        pdf, docx, hw = old.get("pdf"), old.get("docx"), old.get("handwrite_pdf")
        if not (pdf and os.path.exists(pdf) and docx and os.path.exists(docx)):
            return False
        if args.handwrite and not (hw and os.path.exists(hw)):
            return False
        return True

    build_ran = False
    if decide("build", fp_build, build_ready) == "skip":
        report = state["build"]["result"]
        note_skip("build", "沿用上次成品 %s" % os.path.basename(report.get("pdf") or "?"))
    else:
        report = stage_build(args, template, title)
        if not report:
            print("排版失败，见上面的错误输出", file=sys.stderr)
            return 3
        build_ran = True
        mark("build", fp_build, result=report)

    # 自检明细单独落一份，方便回看
    if report.get("audit") and (build_ran or
                                not os.path.exists(os.path.join(args.out, "audit.json"))):
        with open(os.path.join(args.out, "audit.json"), "w", encoding="utf-8") as f:
            json.dump(report["audit"], f, ensure_ascii=False, indent=1)

    # ── 阶段 3：写作体检 + 打包 ──
    step("写作体检")
    st_path = os.path.join(args.out, "写作体检.json")
    fp_style = _fingerprint({"body": _file_sig(args.body)})
    style = None
    if decide("style", fp_style, lambda: os.path.exists(st_path)) == "skip":
        with open(st_path, encoding="utf-8") as f:
            style = json.load(f)
        note_skip("style", "沿用 写作体检.json")
    else:
        style = stage_style(args)
        if style:
            mark("style", fp_style)
    if style:
        print("      %s" % _style_line(style), file=sys.stderr)

    step("打包")
    zp = os.path.join(args.out, "作业包.zip")
    fp_pack = _fingerprint({
        "pdf": _file_sig(report.get("pdf")), "docx": _file_sig(report.get("docx")),
        "handwrite_pdf": _file_sig(report.get("handwrite_pdf")),
        "body": _file_sig(args.body),
        "datasheet": _file_sig(os.path.join(args.out, "datasheet.json")),
        "analysis": _file_sig(os.path.join(args.out, "分析.md")),
        "audit": _file_sig(os.path.join(args.out, "audit.json")),
        "style": _file_sig(st_path),
        "intake": _file_sig(intake_path),
        "outline": _file_sig(outline_path),
    })
    n = 0
    if decide("pack", fp_pack, lambda: os.path.exists(zp)) == "skip":
        n = (state.get("pack") or {}).get("items") or 0
        note_skip("pack", "沿用 作业包.zip")
    else:
        zp, n = stage_pack(args, outline, report)
        mark("pack", fp_pack, items=n)

    verdict = report.get("verdict")
    blocked = report.get("gate") == "BLOCKED"
    prov = (data_res or {}).get("provenance") or {}
    fitted_n = int(prov.get("fitted") or 0)
    if fitted_n:
        data_source = ("含 %d 份拟合数据（非实测）；正文、图注、交付说明必须写明「拟合」，"
                       "不得当作实测值" % fitted_n)
    elif data_res:
        data_source = "全部为用户提供的数据"
    else:
        data_source = None
    summary = {
        "pdf": report.get("pdf"),
        "docx": report.get("docx"),
        "handwrite_pdf": report.get("handwrite_pdf"),
        "pages": report.get("pages"),
        "toc_entries": report.get("toc_entries"),
        "figures": report.get("figures"),
        "verdict": verdict,
        "gate": report.get("gate"),
        "audit_fail": (report.get("audit") or {}).get("fail") or [],
        "audit_warn": (report.get("audit") or {}).get("warn") or [],
        "zip": zp,
        "zip_items": n,
        "style_applied": report.get("style_applied"),
        "mode": mode,
        "template": template,
        "数据": (analyze_res or {}).get("md") or (
            os.path.join(args.out, "数据") if data_res else None),
        "分析指标": data_brief or None,
        "数据来源": data_source,
        "data_provenance": prov or None,
        "写作体检": _style_brief(style),
        "skipped": skipped,
        "scripts_used": sorted({s for s in
                                ("intake.py" if with_intake else "",
                                 "outline.py", "datasheet.py" if data_res else "",
                                 "analyze.py" if analyze_res else "", "build.py",
                                 "audit.py", "style_check.py" if style else "") if s}),
    }
    print(json.dumps(summary, ensure_ascii=False, indent=1))

    if blocked:
        print("P0 硬闸门没过，别交；先按 audit_fail 改。", file=sys.stderr)
        return 4
    if verdict == "FAIL":
        print("自检有 FAIL 项，改完再交。", file=sys.stderr)
        return 4
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
