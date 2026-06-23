"""查询路由模块：根据问题内容选择查询方式。"""

from __future__ import annotations

import re

# 聚合关键词
AGG_KEYWORDS = {
    "max": ["最大", "最高", "最多", "最贵", "最长", "最大值", "最高值"],
    "min": ["最小", "最低", "最少", "最短", "最便宜", "最小值", "最低值"],
    "avg": ["平均", "均值", "平均值"],
    "sum": ["总和", "合计", "总共", "总计", "求和"],
    "count": ["多少个", "数量", "几个", "总数", "共有", "有多少"],
}

# 列举类关键词
LIST_KEYWORDS = ["哪些", "列出", "所有", "分别", "包含", "有哪些"]

# 是否类关键词
YESNO_KEYWORDS = ["是否", "是不是", "有没有", "对不对"]


def route_question(question: str) -> str:
    """根据问题内容选择查询方式。

    返回值:
      - "aggregation": 聚合类问题
      - "exact_lookup": 精确查找
      - "list_lookup": 列举类查找
      - "llm_fallback": LLM 兜底
    """
    q = question.lower().strip()

    # 检查聚合关键词
    for agg_type, keywords in AGG_KEYWORDS.items():
        for kw in keywords:
            if kw in question:
                return "aggregation"

    # 检查列举类
    for kw in LIST_KEYWORDS:
        if kw in question:
            return "exact_lookup"

    # 默认尝试精确查找
    return "exact_lookup"


def classify_aggregation(question: str) -> str | None:
    """进一步分类聚合类型。"""
    for agg_type, keywords in AGG_KEYWORDS.items():
        for kw in keywords:
            if kw in question:
                return agg_type
    return None
