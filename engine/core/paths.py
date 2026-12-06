# -*- coding: utf-8 -*-
"""
统一路径解析 —— 兼容三种运行形态

1. 源码运行：基准目录 = 项目根目录
2. PyInstaller onefile：资源被解到 sys._MEIPASS
3. PyInstaller onedir：资源在 exe 同级目录

字体目录额外允许用户把 字体/ 放在 exe 旁边覆盖内置字体。
"""

import os
import sys


def is_frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def app_dir() -> str:
    """程序所在目录：打包后是 exe 目录，源码运行是项目根目录。"""
    if is_frozen():
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def resource_dir() -> str:
    """打包进程序内部的资源根目录。"""
    if is_frozen():
        return getattr(sys, "_MEIPASS", app_dir())
    return app_dir()


def font_dir() -> str:
    """字体目录，按优先级返回第一个存在的；都不存在时返回首选路径。

    手写体 PDF 依赖 23 MB 的中文手写字体，不适合跟着代码到处复制，
    所以额外支持用环境变量 ZG_FONT_DIR 指到别处的 字体/ 目录。
    """
    env = os.environ.get("ZG_FONT_DIR")
    if env and os.path.isdir(env) and any(
        f.lower().endswith(".ttf") for f in os.listdir(env)
    ):
        return env

    candidates = []
    if is_frozen():
        candidates.append(os.path.join(app_dir(), "字体"))        # 用户自备（优先覆盖）
        candidates.append(os.path.join(resource_dir(), "字体"))   # 内置字体
    else:
        candidates.append(os.path.join(app_dir(), "字体"))
        candidates.append(os.path.join(resource_dir(), "字体"))
    for c in candidates:
        if os.path.isdir(c) and any(f.lower().endswith(".ttf") for f in os.listdir(c)):
            return c
    return candidates[0]
