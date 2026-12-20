# -*- coding: utf-8 -*-
"""交付前自检：把「肉眼要翻一遍才能发现」的问题自动挑出来。

用法：
    python audit.py 报告.pdf
    python audit.py 报告.pdf --docx 报告.docx --markdown 正文.md
    python audit.py 报告.pdf --render          # 逐页出图复核 + 缩略图总览

检查项，按严重度分三级（P0 必须改，P1 该改，P2 建议看）：
  P1  文件与页数是否正常                                  P0
  P9  是否真有文本层（扫描件/字体未嵌入导出的 PDF 不能交付）  P0
  P6  正文残留标记（[TOC]、{{P1}}、begin{array}、待补充…）  P0
  P3  目录页码与实际标题页是否一致（不一致＝目录没更新域）    P0
  P2  页码：封面无码 / 目录罗马数字 / 正文阿拉伯数字连续      P1
  P10 封面字段是否齐全（课程/实验名称/姓名/学号/日期）        P1
  P4  图注是否与图分离（图注在页首、图在上一页）             P1
  P5  图表编号是否连续、正文引用是否有对应的图/表            P1
  P7  版式抽查：正文小四、图注五号、少字页/空白页            P2
  P8  插图分辨率（按放置尺寸折算 dpi）                      P2
  P11 逐页出图：墨量异常页（近空白 / 过密挤压）              P2
  P13 图文对账：图片路径是否存在、计划图表数 vs 实际图表数    P0 / P2
  P14 交付目录是否混进调试文件（dbg/test/tmp/.bak/_图表）      P1

只读 PDF，不改原文件；--render 只在旁边多写一个 _review/ 目录。
"""

import argparse
import json
import os
import re
import sys

BAD_MARKERS = [
    "[TOC]", "[PAGEBREAK]", "[SECTIONBREAK]", "{{", "}}",
    "begin{array}", "图表生成失败", "待补充", "TODO", "XXX",
    "占位", "（目录将在", "None", "nan",
]

CAP_RE = re.compile(r"^(图|表)\s*(\d+)(?:[-－.．](\d+))?")
REF_RE = re.compile(r"(图|表)\s*(\d+)(?:[-－.．](\d+))?")

# 检查项编号 → 严重度。P0 硬闸门：不过就别交。
SEVERITY = {
    "P1": "P0", "P9": "P0", "P6": "P0", "P3": "P0", "P13": "P0", "P15": "P0",
    "P2": "P1", "P10": "P1", "P4": "P1", "P5": "P1", "P14": "P1",
    "P7": "P2", "P8": "P2", "P11": "P2",
}

COVER_FIELDS = ("课程名称", "实验名称", "姓", "学号", "实验日期")


def _sev(line):
    m = re.match(r"^(P\d+)", line)
    return SEVERITY.get(m.group(1), "P1") if m else "P1"



def _lines(page):
    out = []
    for blk in page.get_text("dict")["blocks"]:
        for ln in blk.get("lines", []):
            txt = "".join(s["text"] for s in ln["spans"]).strip()
            if txt:
                out.append((ln["bbox"], txt, [round(s["size"], 1) for s in ln["spans"]]))
    return out


def _is_caption(txt):
    """图题/表题：以「图1-1 xxx」开头，且不是「图1-1中……」这种正文引用。"""
    m = CAP_RE.match(txt)
    if not m:
        return False
    rest = txt[m.end():].lstrip()          # 「图2-1 中，……」，空格要在判断前去掉
    if rest.startswith(("中", "的", "所示", "可见", "给出", "显示", "和", "与", "为")):
        return False
    if "。" in rest:                        # 图题不带句号，带句号的是正文
        return False
    return True


def render_pages(pdf, out_dir=None, zoom=1.5):
    """逐页出图，附带一张缩略图总览，顺便量每页墨量。

    「逐页出图」是验收排版唯一不会骗人的办法：文本层干净、目录页码对，
    但页面上可能就是图压着标题、最后一行掉到页外。这些只有看像素才知道。

    返回 {"dir":.., "contact":.., "blank":[..], "dense":[..], "pages":n}
    """
    import fitz
    from PIL import Image

    out_dir = out_dir or os.path.join(os.path.dirname(os.path.abspath(pdf)),
                                      "_review")
    os.makedirs(out_dir, exist_ok=True)

    doc = fitz.open(pdf)
    files, blank, dense = [], [], []
    for i, page in enumerate(doc):
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        p = os.path.join(out_dir, "p%02d.png" % (i + 1))
        pix.save(p)
        files.append(p)
        try:
            im = Image.open(p).convert("L")
            w, h = im.size
            # 只看版心附近，页边空白不算
            box = (int(w * .08), int(h * .06), int(w * .92), int(h * .94))
            crop = im.crop(box)
            try:
                import numpy as np
                arr = np.asarray(crop)
                ratio = float((arr < 200).mean())
            except Exception:
                px = crop.load()
                cw, ch = crop.size
                ink, total = 0, 0
                for y in range(0, ch, 4):
                    for x in range(0, cw, 4):
                        total += 1
                        if px[x, y] < 200:
                            ink += 1
                ratio = ink / max(total, 1)
            if ratio < 0.006:
                blank.append(i + 1)
            elif ratio > 0.45:
                dense.append(i + 1)
        except Exception:
            pass
    doc.close()

    contact = None
    try:
        cols, tw = 6, 300
        th = int(tw * 297 / 210)
        n = len(files)
        rows = (n + cols - 1) // cols
        sheet = Image.new("RGB", (cols * tw, rows * th), "white")
        for k, f in enumerate(files):
            im = Image.open(f).convert("RGB").resize((tw - 6, th - 6))
            sheet.paste(im, ((k % cols) * tw + 3, (k // cols) * th + 3))
        contact = os.path.join(out_dir, "contact_sheet.png")
        sheet.save(contact)
    except Exception:
        contact = None

    return {"dir": out_dir, "contact": contact, "blank": blank,
            "dense": dense, "pages": len(files)}


_PATH_RE = re.compile(
    r"([A-Za-z]:[\\/][^|\n]+?\.(?:png|jpe?g|bmp|webp|tif{1,2})"
    r"|(?:\.{0,2}[\\/])?[^|\n\s]+?\.(?:png|jpe?g|bmp|webp|tif{1,2}))", re.I)


def _missing_images(md, md_path):
    """正文明明写了 [IMAGE_x]，但路径不存在 → 排版会静默跳过，必须点名。"""
    base = os.path.dirname(os.path.abspath(md_path))
    miss = []
    for m in re.finditer(r"^\[(?:IMAGE|FIGURE)[_ ]([0-9]+(?:[-.][0-9]+)?)\](.*)$",
                         md, re.M | re.I):
        no, rest = m.group(1), m.group(2)
        hit = _PATH_RE.search(rest)
        if not hit:
            miss.append((no, "标签后面没写图片路径"))
            continue
        raw = hit.group(1).strip().strip('"\'')
        cand = raw if os.path.isabs(raw) else os.path.join(base, raw)
        if not os.path.exists(cand):
            miss.append((no, raw))
    return miss


def _plan_count(md, kind):
    """正文「计划」有几张图/表：DSL 标签 ∪ 图题/表题编号，去重。"""
    if kind == "fig":
        pat_num = r"(?:^\s*|\]\s*)(?:图注\s*[|｜:：]\s*)?图\s*([0-9]+(?:[-－.][0-9]+)?)"
        pat_tag = r"\[(?:IMAGE|FIGURE)[_ ]([0-9]+(?:[-.][0-9]+)?)\]"
    else:
        pat_num = r"(?:^\s*|\]\s*)(?:表注\s*[|｜:：]\s*)?表\s*([0-9]+(?:[-－.][0-9]+)?)"
        pat_tag = r"\[TABLE[_ ]([0-9]+(?:[-.][0-9]+)?)\]"
    nums = set(m.group(1) for m in re.finditer(pat_tag, md, re.I))
    nums |= set(m.group(1) for m in re.finditer(pat_num, md, re.M))
    return len(nums)


def _md_table_block(md, tag):
    """抠出正文里 [TABLE_<tag>] 开头的整块（含表注），到下一个标签为止。"""
    if not md or not tag:
        return None
    pat = r"^\[TABLE[_ ]%s\][^\n]*\n(.*?)(?=^\[|\Z)" % re.escape(str(tag))
    m = re.search(pat, md, re.M | re.S)
    if not m:
        return None
    return m.group(0)


# 把拟合数据写成实测的说法：排除「非实测 / 不是实测 / 并非实测」这类否定
CLAIM_RE = re.compile(r"(?<![非是不])实测|实验测得|实际测量")


def check_provenance(md_txt, texts, ds_path):
    """P15：拟合数据必须带【拟合数据｜非实测】标注，且不许写成实测。

    md_txt: 正文 markdown（可为空）；texts: PDF 每页文本列表。
    返回 (problems, ok_msg)；没有 datasheet 或没有拟合数据时为 ([], None/全用户)。
    """
    if not ds_path or not os.path.exists(ds_path):
        return [], None
    with open(ds_path, encoding="utf-8") as f:
        ds = json.load(f)
    tables = ds.get("tables") or []
    fitted = [t for t in tables if t.get("provenance") == "fitted"]
    user_n = sum(1 for t in tables if t.get("provenance") != "fitted")
    if not fitted:
        return [], "P15 数据来源：全部为用户提供的数据（无拟合）"
    pdf_txt = "\n".join(texts or [])
    problems = []
    # 1) 每张拟合表都要带【拟合数据｜非实测】表注
    for t in fitted:
        tag = str(t.get("tag") or "")
        if md_txt:
            blk = _md_table_block(md_txt, tag)
            if blk is None:
                problems.append("拟合表 %s 没出现在正文" % (tag or "?"))
            elif "拟合" not in blk or "非实测" not in blk:
                problems.append("表 %s 缺【拟合数据｜非实测】表注" % tag)
        elif "拟合" not in pdf_txt:
            problems.append("PDF 里完全没提「拟合数据」")
            break
    # 2) 整份都是拟合数据时，正文/PDF 不许出现“实测/实验测得”
    if user_n == 0:
        bad = []
        for label, txt in (("正文", md_txt), ("PDF", pdf_txt)):
            txt = txt or ""
            for m in CLAIM_RE.finditer(txt):
                s = max(0, m.start() - 14)
                e = min(len(txt), m.end() + 14)
                bad.append("%s「…%s…」" % (label, re.sub(r"\s+", "", txt[s:e])))
                if len(bad) >= 4:
                    break
            if len(bad) >= 4:
                break
        if bad:
            problems.append("把拟合数据写成了实测：" + "；".join(bad[:4]))
    if problems:
        return problems, None
    return [], ("P15 数据来源标注齐全：%d 份拟合数据均标明「拟合数据｜非实测」"
                % len(fitted))


def audit(pdf, docx=None, markdown=None, tol=2, render=False, render_dir=None,
          expect_body_pt=12.0, datasheet=None):
    import fitz

    res = {"file": pdf, "pages": 0, "fail": [], "warn": [], "pass": [], "stats": {}}

    doc = fitz.open(pdf)
    res["pages"] = doc.page_count
    res["stats"]["pages"] = doc.page_count
    res["stats"]["size_mb"] = round(os.path.getsize(pdf) / 1048576, 2)

    if doc.page_count < 2:
        res["fail"].append("P1 只有 %d 页，几乎肯定是导出失败" % doc.page_count)
    else:
        res["pass"].append("P1 页数 %d，%.2f MB" % (doc.page_count, res["stats"]["size_mb"]))

    # ── P12 纸张尺寸（A4 才算能交）──
    r0 = doc[0].rect
    w_cm, h_cm = r0.width / 72 * 2.54, r0.height / 72 * 2.54
    res["stats"]["page_size_cm"] = (round(w_cm, 2), round(h_cm, 2))
    a4 = abs(w_cm - 21.0) < 0.6 and abs(h_cm - 29.7) < 0.6
    portrait = r0.height > r0.width
    if a4 and portrait:
        res["pass"].append("P12 纸张 A4（%.1f×%.1f cm）" % (w_cm, h_cm))
    elif abs(w_cm - 21.59) < 0.6 and abs(h_cm - 27.94) < 0.6:
        res["warn"].append("P12 纸张是 US Letter（%.2f×%.2f cm），中文报告应改 A4"
                           % (w_cm, h_cm))
    else:
        res["warn"].append("P12 纸张 %.2f×%.2f cm，不是 A4 竖版" % (w_cm, h_cm))

    page_lines = [_lines(p) for p in doc]
    page_imgs = [[p.get_image_bbox(i) for i in p.get_images(full=True)] for p in doc]
    texts = [p.get_text() for p in doc]

    # ── P9 文本层（扫描件 / 字体未嵌入导出的 PDF 一律不能交）──
    total_chars = sum(len(re.sub(r"\s", "", t)) for t in texts)
    per_page = total_chars / max(doc.page_count, 1)
    res["stats"]["chars_per_page"] = round(per_page, 1)
    if per_page < 50:
        res["fail"].append(
            "P9 文本层几乎为空（%.0f 字/页）：这是扫描件或字体没嵌入的 PDF，"
            "交上去老师搜不到字、也判不了分" % per_page)
    else:
        res["pass"].append("P9 文本层正常（%.0f 字/页）" % per_page)

    # ── P2 页码 ──
    footers = []
    for i, p in enumerate(doc):
        h = p.rect.height
        low = [t for b, t, _ in page_lines[i] if b[1] > h - 70]
        footers.append("".join(low).strip())

    # 有封面的报告：首页是封面且不编页码；单实验报告没有封面，首页就是正文第 1 页
    has_cover = bool(re.search(r"课程名称|指导教师|实验名称", texts[0][:400]))
    if has_cover:
        if not footers[0]:
            res["pass"].append("P2 封面无页码")
        else:
            res["warn"].append("P2 封面出现了页码「%s」，一般封面不编号" % footers[0])

        head = re.sub(r"\s", "", texts[0][:1200])
        miss = [f for f in COVER_FIELDS if f not in head]
        # 「姓」既可能是「姓名」也可能是「姓    名」，用宽松匹配兜一下
        if "姓" in miss and re.search(r"姓\s*名", head):
            miss.remove("姓")
        if miss:
            res["warn"].append("P10 封面可能缺字段：%s" % "、".join(miss))
        else:
            res["pass"].append("P10 封面字段齐全")

    body = footers[1:] if has_cover else footers
    roman = [f for f in body if re.fullmatch(r"[ivxlcdm]+", f)]
    arabic = [f for f in body if re.fullmatch(r"\d+", f)]
    if roman:
        res["pass"].append("P2 目录页用罗马数字页码（%s）" % roman[0])
    if arabic:
        nums = [int(x) for x in arabic]
        res["stats"]["body_pages"] = len(nums)
        gaps = [(a, b) for a, b in zip(nums, nums[1:]) if b != a + 1]
        if not gaps:
            res["pass"].append("P2 正文页码 %d–%d 连续" % (nums[0], nums[-1]))
            if has_cover and nums[0] != 1:
                res["warn"].append("P2 正文页码从 %d 起，通常应从 1 起" % nums[0])
        else:
            res["fail"].append("P2 正文页码不连续：%s" % gaps[:5])
    else:
        res["warn"].append("P2 没读到正文阿拉伯页码，页码域可能是坏的")

    # ── P3 目录页码 ──
    toc_page = next((i for i, t in enumerate(texts) if re.search(r"目\s*录", t[:80])), None)
    if toc_page is not None:
        entries = re.findall(r"(.{2,30}?)\s*\.{3,}\s*(\d+)", texts[toc_page])
        entries = [(a.strip().split("\n")[-1], int(b)) for a, b in entries]
        if not entries:
            res["warn"].append("P3 目录页没解析出「标题……页码」条目，检查目录域是否已更新")
        else:
            offset = toc_page  # pdf 索引 → 正文页码 = index - offset
            bad = []
            for title, no in entries:
                key = re.sub(r"\s+", "", title)[:6]
                found = None
                for j in range(toc_page + 1, doc.page_count):
                    flat = re.sub(r"\s+", "", texts[j])
                    if key and flat.startswith(key):
                        found = j - offset
                        break
                if found is None:
                    continue
                if abs(found - no) > 0:
                    bad.append("%s 目录=%d 实际=%d" % (title[:12], no, found))
            if bad:
                res["fail"].append(
                    "P3 目录页码与实际不符（目录域没更新）：" + "；".join(bad[:4]))
            else:
                res["pass"].append("P3 目录 %d 条，页码全部对得上" % len(entries))
            res["stats"]["toc_entries"] = len(entries)

    # ── P4 图注与图分离 ──
    split = []
    for i in range(doc.page_count):
        for bbox, txt, _ in page_lines[i]:
            if not _is_caption(txt) or not txt.startswith("图"):
                continue
            near = [r for r in page_imgs[i] if -6 <= bbox[1] - r.y1 <= 90]
            if not near:
                # 图可能在同一页更上方（图注紧跟图），放宽到整页判断
                if not page_imgs[i]:
                    split.append("第%d页「%s」" % (i + 1, txt[:16]))
    if split:
        res["fail"].append("P4 图注与图不在同一页：" + "；".join(split[:5]))
    else:
        res["pass"].append("P4 图注均与图同页")

    # ── P5 图表编号 ──
    # 引用要在「去掉空白」的整页文本里找：换行会把「图1-1」拆成「图1」和「-1」，
    # 逐行扫会误报「引用了不存在的图 1」。
    caps_fig, caps_tab, refs_fig, refs_tab = set(), set(), set(), set()
    for i in range(doc.page_count):
        flat = re.sub(r"\s+", "", texts[i])
        for m in REF_RE.finditer(flat):
            kind, a, b = m.group(1), m.group(2), m.group(3)
            no = "%s-%s" % (a, b) if b else a
            (refs_fig if kind == "图" else refs_tab).add(no)
        for _, txt, _ in page_lines[i]:
            for m in REF_RE.finditer(txt):
                kind, a, b = m.group(1), m.group(2), m.group(3)
                no = "%s-%s" % (a, b) if b else a
                if _is_caption(txt) and txt.startswith(kind):
                    (caps_fig if kind == "图" else caps_tab).add(no)
    res["stats"]["figures"] = len(caps_fig)
    res["stats"]["tables"] = len(caps_tab)
    orphan = sorted(refs_fig - caps_fig, key=lambda s: (len(s), s))
    if orphan:
        res["fail"].append("P5 正文引用了不存在的图：%s" % "、".join(orphan[:6]))
    orphan_t = sorted(refs_tab - caps_tab, key=lambda s: (len(s), s))
    if orphan_t:
        res["fail"].append("P5 正文引用了不存在的表：%s" % "、".join(orphan_t[:6]))
    if not orphan and not orphan_t:
        res["pass"].append("P5 图 %d 张、表 %d 张，正文引用全部有对应编号"
                           % (len(caps_fig), len(caps_tab)))

    # ── P6 残留标记 ──
    hits = {}
    for i, t in enumerate(texts):
        for m in BAD_MARKERS:
            if m in t:
                hits.setdefault(m, []).append(i + 1)
    if hits:
        res["fail"].append("P6 残留标记：" + "；".join(
            "%s（第%s页）" % (k, ",".join(map(str, v[:3]))) for k, v in hits.items()))
    else:
        res["pass"].append("P6 无残留占位符/报错文本")

    # ── P7 版式抽查 ──
    sizes = {}
    for i in range(1, doc.page_count):
        for _, txt, sz in page_lines[i]:
            if len(txt) > 30 and sz:
                sizes[sz[0]] = sizes.get(sz[0], 0) + 1
    if sizes:
        main = max(sizes.items(), key=lambda kv: kv[1])
        res["stats"]["body_font_pt"] = main[0]
        # 套了老师的模板时正文本来就不是小四，按期望值比，别误报
        if abs(main[0] - float(expect_body_pt)) < 0.6:
            res["pass"].append("P7 正文字号 %.1f pt（期望 %.1f）"
                               % (main[0], float(expect_body_pt)))
        else:
            res["warn"].append("P7 正文字号 %.1f pt，与期望 %.1f pt 不符"
                               % (main[0], float(expect_body_pt)))

    thin = []
    for i in range(1, doc.page_count):
        body_len = sum(len(t) for b, t, _ in page_lines[i] if b[1] < doc[i].rect.height - 70)
        if body_len < 30:
            thin.append(i + 1)
    if thin:
        res["warn"].append("P7 近空白页：第 %s 页" % ",".join(map(str, thin[:6])))

    # ── P8 插图分辨率 ──
    low_dpi = []
    for i in range(doc.page_count):
        for item in doc[i].get_images(full=True):
            try:
                xref = item[0]
                info = doc.extract_image(xref)
                w, h = info["width"], info["height"]
                bbox = doc[i].get_image_bbox(item)
                if bbox.width <= 0:
                    continue
                dpi = w / (bbox.width / 72.0)
                if dpi < 110:
                    low_dpi.append("第%d页 %.0f dpi" % (i + 1, dpi))
            except Exception:
                continue
    if low_dpi:
        res["warn"].append(
            "P8 插图偏糊（<110 dpi）：%s → 先跑 "
            "`python scripts/image_prep.py 图片目录 --out _work/img --dpi 300`，"
            "再用处理后 PNG 替换正文里的 [IMAGE_] 路径"
            % "；".join(low_dpi[:5]))
    else:
        res["pass"].append("P8 插图分辨率足够（≥110 dpi）")

    # ── 附加：docx / md 对照 ──
    if markdown:
        md = open(markdown, encoding="utf-8").read()
        tags = len(re.findall(r"^\[(TABLE|CHART|FIGURE|FLOW|IMAGE)", md, re.M))
        res["stats"]["md_block_tags"] = tags
        if tags and not (len(caps_fig) + len(caps_tab)):
            res["fail"].append("P5 正文有 %d 个图表标签，PDF 里一个图表编号都没找到" % tags)

        # ── P13 图片路径 / 计划图表数对账 ──
        # 图片路径写错、或文件被挪走时，排版器会静默跳过，
        # 报告看起来「少了一张图」但没人知道少了哪张。这里点名。
        bad_img = _missing_images(md, markdown)
        if bad_img:
            res["fail"].append(
                "P13 图片路径不存在（这些图没进 PDF）：" + "；".join(
                    "图%s → %s" % (no, p) for no, p in bad_img[:5]))
        plan_fig = _plan_count(md, "fig")
        plan_tab = _plan_count(md, "tab")
        res["stats"]["plan_figures"] = plan_fig
        res["stats"]["plan_tables"] = plan_tab
        if plan_fig and len(caps_fig) < plan_fig:
            res["warn"].append(
                "P13 计划 %d 张图，PDF 里只认出 %d 张（差 %d）："
                "核对是否漏插，或图注与图被拆到两页"
                % (plan_fig, len(caps_fig), plan_fig - len(caps_fig)))
        if plan_tab and len(caps_tab) < plan_tab:
            res["warn"].append(
                "P13 计划 %d 张表，PDF 里只认出 %d 张（差 %d）"
                % (plan_tab, len(caps_tab), plan_tab - len(caps_tab)))
        if plan_fig and len(caps_fig) >= plan_fig and (
                not plan_tab or len(caps_tab) >= plan_tab):
            res["pass"].append("P13 图表对账：图 %d/%d、表 %d/%d"
                               % (len(caps_fig), plan_fig, len(caps_tab), plan_tab))

    # ── P11 逐页出图复核 ──
    if render:
        try:
            rr = render_pages(pdf, render_dir)
            res["stats"]["review_dir"] = rr["dir"]
            res["stats"]["contact_sheet"] = rr["contact"]
            if rr["blank"]:
                res["warn"].append("P11 近空白页（墨量过低）：第 %s 页"
                                   % ",".join(map(str, rr["blank"][:8])))
            if rr["dense"]:
                res["warn"].append("P11 页面过密（可能有挤压/重叠）：第 %s 页"
                                   % ",".join(map(str, rr["dense"][:8])))
            if not rr["blank"] and not rr["dense"]:
                res["pass"].append("P11 逐页出图 %d 张，墨量分布正常" % rr["pages"])
        except Exception as e:
            res["warn"].append("P11 逐页出图失败：%s" % e)

    # ── P14 交付目录里混进调试件 ──
    try:
        d = os.path.dirname(os.path.abspath(pdf))
        junk = []
        for f in sorted(os.listdir(d)):
            p = os.path.join(d, f)
            low = f.lower()
            if os.path.isdir(p) and low in ("_review", "_图表"):
                junk.append(f + "/")
                continue
            if os.path.isfile(p) and (
                    re.match(r"^(dbg|debug|test|tmp|temp)", low)
                    or ".bak" in low or low.endswith(".py")):
                junk.append(f)
        if junk:
            res["fail"].append("P14 交付目录里混进调试文件：%s（成品应只有 docx/pdf）"
                               % "、".join(junk[:6]))
        else:
            res["pass"].append("P14 交付目录干净（只有成品）")
    except Exception as e:
        res["warn"].append("P14 交付目录检查失败：%s" % e)

    # ── P15 数据来源：拟合数据（非实测）必须标注，不许写成实测 ──
    try:
        ds_path = datasheet
        if not ds_path and markdown:
            c = os.path.join(os.path.dirname(os.path.abspath(markdown)),
                             "datasheet.json")
            if os.path.exists(c):
                ds_path = c
        md_txt = open(markdown, encoding="utf-8").read() if markdown else ""
        if ds_path and os.path.exists(ds_path):
            with open(ds_path, encoding="utf-8") as f:
                ds = json.load(f)
            tables = ds.get("tables") or []
            res["stats"]["provenance"] = {
                "user": sum(1 for t in tables if t.get("provenance") != "fitted"),
                "fitted": sum(1 for t in tables if t.get("provenance") == "fitted"),
            }
            probs, ok_msg = check_provenance(md_txt, texts, ds_path)
            if probs:
                res["fail"].append("P15 " + "；".join(probs))
            elif ok_msg:
                res["pass"].append(ok_msg)
        elif markdown:
            res["pass"].append("P15 未发现 datasheet.json，按用户数据/无数据表处理")
    except Exception as e:
        res["warn"].append("P15 数据来源检查失败：%s" % e)

    # ── 结论 ──
    sev_rank = {"P0": 0, "P1": 1, "P2": 2}
    res["fail"].sort(key=lambda s: sev_rank.get(_sev(s), 1))
    res["warn"].sort(key=lambda s: sev_rank.get(_sev(s), 1))
    p0 = [s for s in res["fail"] if _sev(s) == "P0"]
    res["stats"]["p0_fail"] = len(p0)
    res["gate"] = "BLOCKED" if p0 else "OPEN"
    res["verdict"] = "FAIL" if res["fail"] else "PASS"
    return res


def main(argv=None):
    ap = argparse.ArgumentParser(description="实验报告交付前自检")
    ap.add_argument("pdf")
    ap.add_argument("--docx")
    ap.add_argument("--markdown")
    ap.add_argument("--render", action="store_true",
                    help="逐页出图 + 生成缩略图总览到 pdf 旁边的 _review/")
    ap.add_argument("--render-dir", default=None)
    ap.add_argument("--datasheet", default=None, help="datasheet.json（默认找正文旁的）")
    ap.add_argument("--json", action="store_true", help="只输出 JSON")
    args = ap.parse_args(argv)

    res = audit(args.pdf, args.docx, args.markdown,
                render=args.render, render_dir=args.render_dir,
                datasheet=args.datasheet)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["verdict"] == "PASS" else 1

    print("== 交付自检：%s ==" % os.path.basename(res["file"]))
    print("页数 %d ｜ 图 %s ｜ 表 %s ｜ 正文 %s 页 ｜ %.2f MB" % (
        res["pages"], res["stats"].get("figures"), res["stats"].get("tables"),
        res["stats"].get("body_pages"), res["stats"].get("size_mb", 0)))

    def dump(lines, tag):
        last_sev = None
        for s in lines:
            sev = _sev(s)
            if sev != last_sev:
                print("  -- %s --" % {"P0": "P0 必须改", "P1": "P1 该改",
                                      "P2": "P2 建议看"}.get(sev, sev))
                last_sev = sev
            print("  %s  %s" % (tag, s))

    for line in res["pass"]:
        print("  PASS  " + line)
    dump(res["warn"], "WARN ")
    dump(res["fail"], "FAIL ")
    if res["gate"] == "BLOCKED":
        print("结论：FAIL（%d 项 P0 硬闸门没过，不能交付）"
              % res["stats"].get("p0_fail", 0))
    else:
        print("结论：%s%s" % (res["verdict"],
                             "（P0 闸门已过）" if res["verdict"] == "PASS" else ""))
    if res["stats"].get("contact_sheet"):
        print("逐页总览：%s" % res["stats"]["contact_sheet"])
    return 0 if res["verdict"] == "PASS" else 1


if __name__ == "__main__":
    raise SystemExit(main())
