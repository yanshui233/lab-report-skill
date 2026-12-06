# -*- coding: utf-8 -*-
"""
联网搜索模块 —— 基于 DuckDuckGo（免费，无需 API Key）
"""


def search_web(query: str, max_results: int = 5) -> str:
    """
    搜索网页并返回格式化的结果文本，可直接喂给 AI。
    
    参数:
        query: 搜索关键词
        max_results: 最多返回几条结果
    
    返回:
        格式化后的搜索结果字符串，格式为:
        [1] 标题
            摘要
            链接: https://...
    """
    try:
        from duckduckgo_search import DDGS
    except ImportError:
        return "[搜索功能不可用: 请安装 duckduckgo_search 库]"

    try:
        with DDGS() as ddgs:
            results = list(ddgs.text(query, max_results=max_results))
    except Exception as e:
        return f"[搜索失败: {e}]"

    if not results:
        return "[搜索完成，未找到相关结果]"

    lines = []
    for i, r in enumerate(results, 1):
        title = r.get("title", "无标题")
        body = r.get("body", "")
        href = r.get("href", "")
        # 摘要截短
        if len(body) > 200:
            body = body[:200] + "..."
        lines.append(f"[{i}] {title}")
        lines.append(f"    {body}")
        lines.append(f"    链接: {href}")
        lines.append("")

    return "\n".join(lines)


# 测试
if __name__ == "__main__":
    result = search_web("电力工程课程设计 110kV变电所", max_results=3)
    print(result)