# -*- coding: utf-8 -*-
"""把原工具（或任一目录）的 core/ 同步到本技能的 engine/。

前端 GUI 已经不维护了。两边都会改：开发侧修 bug 时可能先改 Desktop 那份，
改完跑这里对齐；也可能先改技能里的副本，那就反过来把改动补回 Desktop。

    python scripts/sync_engine.py                       # Desktop → 技能（默认）
    python scripts/sync_engine.py D:\\work\\作业生成器     # 从指定目录 → 技能
    python scripts/sync_engine.py --dry-run             # 只看差异，不落盘
    python scripts/sync_engine.py --force               # 目标比源新也覆盖

安全策略：默认**不覆盖比源更新的目标文件**——防止有人改了技能里的权威副本，
下一次同步又把它冲掉（report_builder 的 asset_dir、handwrite_converter 的
字体路径修复就这么丢过一次）。
"""

import filecmp
import os
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL = os.path.dirname(HERE)
DST = os.path.join(SKILL, "engine", "core")
DEFAULT_SRC = os.path.join(os.path.expanduser("~"), "Desktop", "作业生成器", "core")


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    dry = "--dry-run" in argv
    force = "--force" in argv
    argv = [a for a in argv if not a.startswith("--")]
    src = argv[0] if argv else DEFAULT_SRC
    if not os.path.isdir(src):
        raise SystemExit("源目录不存在：%s" % src)

    os.makedirs(DST, exist_ok=True)
    copied, same, newer = [], [], []
    for f in sorted(os.listdir(src)):
        if not f.endswith(".py"):
            continue
        s, d = os.path.join(src, f), os.path.join(DST, f)
        if os.path.exists(d) and filecmp.cmp(s, d, shallow=False):
            same.append(f)
            continue
        if os.path.exists(d) and os.path.getmtime(d) > os.path.getmtime(s) and not force:
            newer.append(f)
            continue
        if not dry:
            shutil.copy2(s, d)
        copied.append(f)

    print("同步源：%s%s" % (src, "（dry-run，未落盘）" if dry else ""))
    print("更新 %d 个：%s" % (len(copied), "、".join(copied) or "无"))
    print("未变 %d 个" % len(same))
    if newer:
        print("跳过 %d 个（目标比源新，加 --force 才覆盖）：%s"
              % (len(newer), "、".join(newer)))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
