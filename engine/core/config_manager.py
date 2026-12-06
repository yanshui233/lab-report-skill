# -*- coding: utf-8 -*-
"""
API Key 配置管理器 —— 读写 config.json
"""

import json
import os

# 兼容开发/打包两种模式的路径解析
import sys

def _get_app_dir():
    """获取应用根目录：开发模式下是脚本目录，打包后是 exe 所在目录"""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

CONFIG_PATH = os.path.join(_get_app_dir(), "config.json")


def load_config() -> dict:
    """读取配置文件，不存在则返回空字典"""
    if not os.path.exists(CONFIG_PATH):
        return {}
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_config(config: dict):
    """保存配置到文件"""
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=2, ensure_ascii=False)