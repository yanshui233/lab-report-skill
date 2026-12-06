# -*- coding: utf-8 -*-
"""引擎定位（所有脚本共用，不要各写一份）。

优先级：
1. 环境变量 ZG_ENGINE 指向的目录（该目录下应有 core/）
2. 技能自带的 engine/
3. 原工具目录 ~/Desktop/作业生成器

同时把 ZG_FONT_DIR 兜底到能找到中文字写体的地方，
手写体 PDF 才不会因为找不到字体而静默降级。
"""

import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(HERE)

_DESKTOP_TOOL = os.path.join(os.path.expanduser("~"), "Desktop", "作业生成器")


def _has_core(path):
    return bool(path) and os.path.isfile(os.path.join(path, "core", "report_builder.py"))


def engine_root():
    for cand in (
        os.environ.get("ZG_ENGINE"),
        os.path.join(SKILL_DIR, "engine"),
        _DESKTOP_TOOL,
    ):
        if _has_core(cand):
            return os.path.abspath(cand)
    raise SystemExit(
        "找不到引擎：请把 core/ 放到 %s/engine/ 下，或设置 ZG_ENGINE 指向包含 core/ 的目录"
        % SKILL_DIR
    )


def bootstrap():
    """把引擎放进 sys.path，并兜底字体目录。返回引擎根目录。"""
    root = engine_root()
    if root not in sys.path:
        sys.path.insert(0, root)

    if not os.environ.get("ZG_FONT_DIR"):
        for cand in (
            os.path.join(root, "字体"),
            os.path.join(_DESKTOP_TOOL, "字体"),
        ):
            if os.path.isdir(cand) and any(f.lower().endswith(".ttf") for f in os.listdir(cand)):
                os.environ["ZG_FONT_DIR"] = cand
                break
    return root


FONT_HINT = (
    "手写体 PDF 需要中文手写字体（李国夫手写体等 .ttf）。"
    "把原工具的 字体/ 目录整个复制到 engine/字体/，或设置 ZG_FONT_DIR。"
)
