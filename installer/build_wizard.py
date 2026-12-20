# -*- coding: utf-8 -*-
"""构建发布资产（开发用，Windows）：

    python installer/build_wizard.py

产物在 dist/：
    lab-report-setup.exe           一键安装向导（单文件，内置 skill 负载）
    lab-report-skill-v<版本>.zip   纯 skill 压缩包（命令行 / install.ps1 路线用）
    SHA256SUMS.txt                 上面两个的 sha256

需要：Python 3.10+、PyInstaller、Pillow（只用于生成 icon.ico）。
构建过程不联网。
"""

import hashlib
import json
import os
import shutil
import subprocess
import sys
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DIST = os.path.join(ROOT, "dist")
BUILD = os.path.join(ROOT, "build")
PAYLOAD = os.path.join(BUILD, "payload", "lab-report")

VERSION = "0.6.0"

EXCLUDE_DIRS = {
    "__pycache__", ".git", "_work", "corpus", "_t", "_t2", "_tp", "_figures",
    "dist", "build", ".venv", "installer",
}
EXCLUDE_FILE_SUFFIX = (".pyc", ".bak", ".zip", ".log")


def log(msg):
    print(msg, flush=True)


def _skip_dir(name):
    return name in EXCLUDE_DIRS


def stage_payload():
    """把仓库里的 skill 文件干净地拷到 build/payload/lab-report。"""
    if os.path.isdir(PAYLOAD):
        shutil.rmtree(PAYLOAD)
    os.makedirs(os.path.join(BUILD, "payload"), exist_ok=True)
    n = 0
    for dp, dn, fn in os.walk(ROOT):
        rel = os.path.relpath(dp, ROOT)
        rel_posix = "" if rel == "." else rel.replace("\\", "/")
        dn[:] = sorted(d for d in dn if not _skip_dir(d))
        # 字体目录（若开发机上有）不进 payload
        if rel_posix == "engine":
            dn[:] = [d for d in dn if d != "字体"]
        target_dir = PAYLOAD if rel == "." else os.path.join(PAYLOAD, rel)
        os.makedirs(target_dir, exist_ok=True)
        for f in fn:
            if f.lower().endswith(EXCLUDE_FILE_SUFFIX):
                continue
            shutil.copy2(os.path.join(dp, f), os.path.join(target_dir, f))
            n += 1
    if not os.path.isfile(os.path.join(PAYLOAD, "SKILL.md")):
        raise RuntimeError("payload 缺少 SKILL.md")
    log("payload: %d 个文件 -> %s" % (n, PAYLOAD))
    return n


def make_skill_zip():
    os.makedirs(DIST, exist_ok=True)
    out = os.path.join(DIST, "lab-report-skill-v%s.zip" % VERSION)
    if os.path.exists(out):
        os.remove(out)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for dp, _dn, fn in os.walk(PAYLOAD):
            for f in fn:
                p = os.path.join(dp, f)
                arc = os.path.join("lab-report", os.path.relpath(p, PAYLOAD))
                z.write(p, arc)
    log("zip: %s (%.1f KB)" % (out, os.path.getsize(out) / 1024.0))
    return out


def make_icon():
    from PIL import Image, ImageDraw
    ico = os.path.join(HERE, "icon.ico")
    img = Image.new("RGBA", (256, 256), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle((16, 16, 240, 240), radius=52, fill=(88, 101, 242, 255))
    d.rounded_rectangle((74, 48, 182, 200), radius=12, fill=(255, 255, 255, 255))
    for y in (84, 112, 140):
        d.rounded_rectangle((94, y, 162, y + 9), radius=4, fill=(165, 175, 232, 255))
    d.ellipse((138, 134, 236, 232), fill=(46, 160, 67, 255))
    d.line([(166, 184), (184, 202), (212, 162)], fill=(255, 255, 255, 255), width=14, joint="curve")
    img.save(ico, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
    log("icon: %s" % ico)
    return ico


def build_exe(icon):
    exe = os.path.join(DIST, "lab-report-setup.exe")
    if os.path.exists(exe):
        os.remove(exe)
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm", "--clean", "--onefile", "--windowed",
        "--name", "lab-report-setup",
        "--add-data", PAYLOAD + ";lab-report",
        "--icon", icon,
        "--distpath", DIST,
        "--workpath", os.path.join(BUILD, "pyinstaller"),
        "--specpath", BUILD,
        os.path.join(HERE, "lab_report_setup.py"),
    ]
    log("run: " + " ".join(cmd))
    r = subprocess.run(cmd)
    if r.returncode != 0 or not os.path.isfile(exe):
        raise RuntimeError("PyInstaller 失败，退出码 %d" % r.returncode)
    log("exe: %s (%.1f MB)" % (exe, os.path.getsize(exe) / 1048576.0))
    return exe


def sha256sums(files):
    out = os.path.join(DIST, "SHA256SUMS.txt")
    lines = []
    for p in files:
        h = hashlib.sha256()
        with open(p, "rb") as f:
            for chunk in iter(lambda: f.read(1 << 20), b""):
                h.update(chunk)
        lines.append("%s  %s" % (h.hexdigest(), os.path.basename(p)))
    with open(out, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(lines) + "\n")
    log("sha256: " + out)
    return out


def main():
    log("build lab-report v%s" % VERSION)
    n = stage_payload()
    zpath = make_skill_zip()
    icon = make_icon()
    exe = build_exe(icon)
    sums = sha256sums([exe, zpath])
    info = {
        "version": VERSION,
        "payload_files": n,
        "assets": [
            {"name": os.path.basename(exe), "bytes": os.path.getsize(exe), "path": exe},
            {"name": os.path.basename(zpath), "bytes": os.path.getsize(zpath), "path": zpath},
            {"name": os.path.basename(sums), "bytes": os.path.getsize(sums), "path": sums},
        ],
    }
    with open(os.path.join(BUILD, "build_info.json"), "w", encoding="utf-8") as f:
        json.dump(info, f, ensure_ascii=False, indent=1)
    log(json.dumps(info, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main()
