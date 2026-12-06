# -*- coding: utf-8 -*-
"""联网搜索 CLI：核规范、查公式出处用（不查数据）。

用法：
    python scripts/web_search.py "GB/T 7713.2 图题 表题 位置"
    python scripts/web_search.py "最小二乘 灵敏度 定义" --max 5
    python scripts/web_search.py "..." --json

边界：
    - 只用于查标准/规范/公式出处，**不用于找实验数据**；
    - 结果只当参考，写进报告前要标明来源；
    - 没有 duckduckgo_search 就直说缺什么，不自动安装。
"""

import argparse
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import engine  # noqa: E402

ROOT = engine.bootstrap()


def _load():
    from core.web_search import search_web
    return search_web


def main(argv=None):
    ap = argparse.ArgumentParser(description="联网搜索（规范/公式出处）")
    ap.add_argument("query", help="搜索词")
    ap.add_argument("--max", type=int, default=5, help="最多几条（默认 5）")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args(argv)

    try:
        search_web = _load()
    except Exception as e:
        print("搜索模块加载失败：%s" % e, file=sys.stderr)
        return 2

    try:
        from duckduckgo_search import DDGS  # noqa: F401
    except ImportError:
        msg = ("缺少搜索依赖。请让用户执行：\n"
               "  %s -m pip install duckduckgo-search\n"
               "（不要自己装；也可以用对话里自带的联网能力代替）" % sys.executable)
        print(msg, file=sys.stderr)
        if args.json:
            print(json.dumps({"ok": False, "reason": "missing_dependency",
                              "hint": msg}, ensure_ascii=False, indent=1))
        return 3

    text = search_web(args.query, max_results=args.max)
    if args.json:
        ok = not text.startswith("[搜索") and not text.startswith("[搜索功能")
        print(json.dumps({"ok": ok, "query": args.query, "result": text},
                         ensure_ascii=False, indent=1))
    else:
        print(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
