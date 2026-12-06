# -*- coding: utf-8 -*-
"""插图预处理：裁白边 → 按目标 dpi 整数倍放大 → 统一 PNG。

用法：
    python scripts/image_prep.py 图片目录 --out _work/img
    python scripts/image_prep.py 图1.png 图2.png --out _work/img --dpi 300 --width-cm 14.5
    python scripts/image_prep.py 图片目录 --out _work/img --crop none --fmt png

为什么要有这一步：
    报告里的图是「先截图、再插进 Word」，截图通常 96dpi、周围一圈白边、
   还有 Windows 缩放导致的半像素模糊。插到 14.5cm 宽时实际只有 120dpi 左右，
    打印出来发虚。以前是 agent 现场手搓 PIL/cv2 脚本放大（_2x.png 之类），
    每篇报告重写一遍，还经常把坐标轴标签裁掉。

    这里固定成一条命令：
      1) 只裁「四周连续的纯白/纯背景色」边，正文墨迹一律不碰；
      2) 按目标宽度算需要的像素，向上取整数倍放大（整数倍不产生半像素模糊）；
      3) 写 PNG 并把 dpi 元数据一起写进去，Word 按物理尺寸插入就不会缩糊。

边界：不做去水印、不做锐化增强、不做 OCR。图里的内容一个字都不改。
"""

import argparse
import json
import math
import os
import sys

try:
    from PIL import Image
except ImportError:  # pragma: no cover
    Image = None

IMG_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff")

DEFAULT_WIDTH_CM = 14.5   # 与 build.py 的 figure_width_cm 默认值一致
DEFAULT_DPI = 300


# ---------------------------------------------------------------- 裁剪

def _gray_array(im):
    """转灰度并铺到白底（带 alpha 的 PNG 先合成白底，避免裁到透明区）。"""
    import numpy as np
    if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
        rgba = im.convert("RGBA")
        bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
        im = Image.alpha_composite(bg, rgba).convert("RGB")
    return np.asarray(im.convert("L"), dtype=np.uint8)


def _content_bbox(gray, thresh=245, pad=8):
    """非白像素的外接框。四周全白才裁，任何一侧有墨迹就保留该侧。"""
    import numpy as np
    h, w = gray.shape
    ink = gray < thresh
    rows = np.where(ink.any(axis=1))[0]
    cols = np.where(ink.any(axis=0))[0]
    if rows.size == 0 or cols.size == 0:
        return None  # 整张就是白的，不动
    top, bottom = int(rows[0]), int(rows[-1]) + 1
    left, right = int(cols[0]), int(cols[-1]) + 1
    top = max(0, top - pad)
    left = max(0, left - pad)
    bottom = min(h, bottom + pad)
    right = min(w, right + pad)
    if (right - left) >= w * 0.985 and (bottom - top) >= h * 0.985:
        return None  # 本来就没有白边
    return (left, top, right, bottom)


# ---------------------------------------------------------------- 单图

def prep_one(src, out_dir, dpi=DEFAULT_DPI, width_cm=DEFAULT_WIDTH_CM,
             crop="auto", max_scale=6, suffix="", fmt="png"):
    """处理一张图，返回处理报告 dict。"""
    import numpy as np

    rec = {"src": os.path.abspath(src), "warnings": []}
    try:
        im = Image.open(src)
        im.load()
    except Exception as e:
        rec["error"] = "打不开：%s" % e
        return rec

    rec["orig_size"] = list(im.size)
    rec["mode"] = im.mode

    # 1) 裁白边
    box = None
    if crop == "auto":
        try:
            box = _content_bbox(_gray_array(im))
        except Exception as e:
            rec["warnings"].append("裁边失败，按原图输出：%s" % e)
    if box:
        im = im.crop(box)
        rec["crop_box"] = list(box)
        rec["cropped_to"] = list(im.size)
    else:
        rec["crop_box"] = None

    # 2) 按目标宽度算像素，向上取整数倍
    required = int(round(width_cm / 2.54 * dpi))
    cur_w = im.size[0]
    if cur_w <= 0:
        rec["error"] = "图像宽度为 0"
        return rec
    factor = 1
    if cur_w < required:
        factor = int(math.ceil(required / float(cur_w)))
        if factor > max_scale:
            rec["warnings"].append(
                "原图只有 %dpx 宽，按 %gcm／%ddpi 需要 %dpx，需放大约 %.1f 倍；"
                "已按上限 %d 倍处理。建议回到 Excel／MATLAB 重新导出矢量或高分辨率图。"
                % (cur_w, width_cm, dpi, required, required / float(cur_w), max_scale))
            factor = max_scale
    if factor > 1:
        new_size = (cur_w * factor, im.size[1] * factor)
        im = im.resize(new_size, Image.LANCZOS)
        rec["scale"] = factor

    rec["final_size"] = list(im.size)

    # 3) 输出
    os.makedirs(out_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(src))[0]
    if suffix:
        stem += suffix
    ext = ".png" if fmt.lower() == "png" else "." + fmt.lower()
    dst = os.path.join(out_dir, stem + ext)
    n = 2
    while os.path.exists(dst) and os.path.abspath(dst) != os.path.abspath(src):
        dst = os.path.join(out_dir, "%s_%d%s" % (stem, n, ext))
        n += 1

    save_kw = {}
    if ext == ".png":
        save_kw["optimize"] = True
        save_kw["dpi"] = (dpi, dpi)
        if im.mode not in ("RGB", "L"):
            im = im.convert("RGB")
    elif ext in (".jpg", ".jpeg"):
        save_kw["quality"] = 95
        save_kw["dpi"] = (dpi, dpi)
        if im.mode != "RGB":
            im = im.convert("RGB")
    im.save(dst, **save_kw)

    rec["out"] = os.path.abspath(dst)
    rec["effective_dpi"] = round(im.size[0] / (width_cm / 2.54), 1)
    if rec["effective_dpi"] < dpi * 0.9:
        rec["warnings"].append(
            "按 %gcm 宽打印实际只有 %dpi，低于目标 %ddpi，打印会略软"
            % (width_cm, rec["effective_dpi"], dpi))
    return rec


# ---------------------------------------------------------------- CLI

def _collect(paths):
    out = []
    for p in paths:
        if not os.path.exists(p):
            print("跳过不存在的路径：%s" % p, file=sys.stderr)
            continue
        if os.path.isdir(p):
            for dp, dn, fn in os.walk(p):
                dn[:] = [d for d in dn if d not in ("_work", "__pycache__")]
                for f in sorted(fn):
                    if f.lower().endswith(IMG_EXTS) and not f.startswith("~$"):
                        out.append(os.path.join(dp, f))
        elif p.lower().endswith(IMG_EXTS):
            out.append(p)
    return out


def resolve_out(paths, out):
    """输出目录缺省时：输入是单图 → 旁边建 _work/img；是目录 → 目录内 _work/img。"""
    if out:
        return out
    first = paths[0]
    base = first if os.path.isdir(first) else os.path.dirname(os.path.abspath(first))
    return os.path.join(base, "_work", "img")


def main(argv=None):
    ap = argparse.ArgumentParser(description="插图预处理：裁白边 + 按 dpi 整数倍放大 + 统一 PNG")
    ap.add_argument("paths", nargs="+", help="图片文件或目录")
    ap.add_argument("--out", default="", help="输出目录（默认 <输入目录>/_work/img）")
    ap.add_argument("--dpi", type=int, default=DEFAULT_DPI, help="目标 dpi（默认 300）")
    ap.add_argument("--width-cm", type=float, default=DEFAULT_WIDTH_CM,
                    help="插图在报告中的宽度 cm（默认 14.5，与正文图宽一致）")
    ap.add_argument("--crop", choices=["auto", "none"], default="auto",
                    help="auto=只裁四周纯白边（默认）；none=原样")
    ap.add_argument("--max-scale", type=int, default=6, help="最大放大倍数（默认 6）")
    ap.add_argument("--suffix", default="", help="输出文件名后缀，如 _300dpi")
    ap.add_argument("--fmt", default="png", choices=["png", "jpg"], help="输出格式")
    ap.add_argument("--json", action="store_true", help="只输出 JSON 清单")
    args = ap.parse_args(argv)

    if Image is None:
        print("缺少 Pillow。请让用户执行：pip install pillow", file=sys.stderr)
        return 2

    files = _collect(args.paths)
    if not files:
        print("没有找到图片。", file=sys.stderr)
        return 1

    out_dir = resolve_out(args.paths, args.out)
    records = []
    for p in files:
        rec = prep_one(p, out_dir, dpi=args.dpi, width_cm=args.width_cm,
                       crop=args.crop, max_scale=args.max_scale,
                       suffix=args.suffix, fmt=args.fmt)
        records.append(rec)

    manifest = {"out_dir": os.path.abspath(out_dir), "dpi": args.dpi,
                "width_cm": args.width_cm, "crop": args.crop, "images": records}
    os.makedirs(out_dir, exist_ok=True)
    with open(os.path.join(out_dir, "images.json"), "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=1)

    if args.json:
        print(json.dumps(manifest, ensure_ascii=False, indent=1))
        return 0

    ok = [r for r in records if r.get("out")]
    print("处理 %d 张，成功 %d 张 → %s\n" % (len(records), len(ok), out_dir))
    for r in records:
        name = os.path.basename(r["src"])
        if r.get("error"):
            print("  ! %-28s %s" % (name, r["error"]))
            continue
        o = "x".join(str(v) for v in r["orig_size"])
        f_ = "x".join(str(v) for v in r["final_size"])
        crop_s = "裁边" if r.get("crop_box") else "不裁"
        scale = ("×%d" % r["scale"]) if r.get("scale") else "原尺寸"
        print("  %-28s %s → %s  %s %s  ≈%ddpi"
              % (name, o, f_, crop_s, scale, r.get("effective_dpi") or 0))
        for w in r.get("warnings", []):
            print("      ! %s" % w)
    print("\n清单：%s" % os.path.join(out_dir, "images.json"))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
