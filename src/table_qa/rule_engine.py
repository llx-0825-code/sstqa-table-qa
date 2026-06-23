"""规则查询引擎：关键词匹配 + 简单聚合。"""

from __future__ import annotations

import re
from typing import Any

from .query_router import classify_aggregation
from .table_store import TableStore


def _to_number(s: str) -> float | None:
    """尝试将字符串转为数字。"""
    if not s:
        return None
    s = str(s).strip()
    s = re.sub(r"[元万亿%％,，。、个条人岁分秒]", "", s)
    s = s.replace("，", "").replace(" ", "")
    try:
        return float(s)
    except ValueError:
        return None


def _extract_numbers_from_row(row: dict[str, str]) -> dict[str, float]:
    """从行中提取所有数值列。"""
    result: dict[str, float] = {}
    for k, v in row.items():
        num = _to_number(v)
        if num is not None:
            result[k] = num
    return result


def _find_entity_rows(
    rows: list[dict[str, str]], headers: list[str], question: str
) -> list[dict[str, str]]:
    """根据表格单元格值在问题中的出现来匹配行。

    策略: 遍历所有行的所有单元格值，如果某个值出现在问题中，
    则该行为匹配行。优先匹配较长的值（更具体）。
    """
    # 收集所有 (value, row_idx) 对，按值长度降序排列
    cell_matches: list[tuple[str, int]] = []
    for idx, row in enumerate(rows):
        for h in headers:
            val = str(row.get(h, "")).strip()
            if val and len(val) >= 2 and val in question:
                cell_matches.append((val, idx))
            elif val and len(val) == 1 and val in question and _to_number(val) is None:
                # 单字非数字值也可能是实体（如单字名称）
                cell_matches.append((val, idx))

    if not cell_matches:
        return []

    # 按值长度降序排列（优先匹配更具体的实体）
    cell_matches.sort(key=lambda x: len(x[0]), reverse=True)

    # 取最佳匹配的行
    best_len = len(cell_matches[0][0])
    best_indices = {idx for val, idx in cell_matches if len(val) == best_len}

    return [rows[i] for i in sorted(best_indices)]


def _identify_target_column(
    headers: list[str], question: str, entity_cols: list[str] | None = None
) -> str | None:
    """识别问题中询问的列名。

    entity_cols 是已知的实体列（匹配行时用到的列），不作为目标列。
    支持精确匹配和部分匹配（如 "GDP" 匹配 "GDP亿元"）。
    """
    entity_set = set(entity_cols or [])

    # 第一轮：精确匹配
    for h in headers:
        if h and h in question and h not in entity_set:
            return h

    # 第二轮：部分匹配 - header 的关键部分出现在问题中
    for h in headers:
        if h in entity_set:
            continue
        # 去掉常见单位后缀，提取核心词
        core = re.sub(r"[（(].*?[)）亿元万万平方公里个条人岁分秒度]", "", h)
        core = core.strip()
        if core and len(core) >= 2 and core in question:
            return h

    # 第三轮：问题中的关键词出现在 header 中
    for h in headers:
        if h in entity_set:
            continue
        # 提取问题中的 2+ 字关键词
        for i in range(len(question) - 1):
            kw = question[i:i+2]
            if kw in h and not _to_number(kw):
                return h

    return None


def exact_lookup(store: TableStore, table_id: str, question: str) -> str | None:
    """精确实体查找。

    策略:
    1. 用表格值匹配问题中的实体，找到行
    2. 识别问题中询问的列
    3. 返回对应单元格值
    """
    table = store.get(table_id)
    if table is None:
        return None

    rows = table.get("rows", [])
    headers = table.get("headers", [])
    if not rows or not headers:
        return None

    # 实体匹配
    matched_rows = _find_entity_rows(rows, headers, question)

    if not matched_rows:
        return None

    # 找出匹配行中用到了哪些列（这些是实体列，不是目标列）
    entity_cols: list[str] = []
    for row in matched_rows:
        for h in headers:
            val = str(row.get(h, "")).strip()
            if val and val in question:
                entity_cols.append(h)
    entity_cols = list(set(entity_cols))

    # 识别目标列
    target_col = _identify_target_column(headers, question, entity_cols)

    if len(matched_rows) == 1:
        row = matched_rows[0]
        if target_col:
            val = row.get(target_col, "")
            if val:
                return val
        # 没有明确目标列，返回非实体列的第一个值
        for h in headers:
            if h not in entity_cols:
                val = row.get(h, "")
                if val:
                    return val
        return None

    # 多行匹配
    if target_col:
        values = [r.get(target_col, "") for r in matched_rows]
        values = [v for v in values if v]
        if values:
            if len(values) == 1:
                return values[0]
            return "、".join(values[:10])

    return None


def aggregation_lookup(store: TableStore, table_id: str, question: str) -> str | None:
    """聚合查询。"""
    table = store.get(table_id)
    if table is None:
        return None

    rows = table.get("rows", [])
    headers = table.get("headers", [])
    if not rows:
        return None

    agg_type = classify_aggregation(question)
    if agg_type is None:
        return None

    # 实体匹配（用于过滤行）
    matched_rows = _find_entity_rows(rows, headers, question)
    if not matched_rows:
        matched_rows = rows  # 没有实体匹配时使用全部行

    # 计数
    if agg_type == "count":
        count = len(matched_rows)
        return str(count)

    # 识别目标列（在 headers 中查找问题提到的列）
    entity_cols: list[str] = []
    for row in matched_rows:
        for h in headers:
            val = str(row.get(h, "")).strip()
            if val and val in question:
                entity_cols.append(h)
    entity_cols = list(set(entity_cols))

    target_col = _identify_target_column(headers, question, entity_cols)

    # 如果目标列是文本列（无数值），尝试找一个数值列
    if target_col:
        has_num = any(_to_number(r.get(target_col, "")) is not None for r in matched_rows)
        if not has_num:
            # 目标列无数值，排除后重新查找
            skip_cols = entity_cols + [target_col]
            for h in headers:
                if h in skip_cols:
                    continue
                if any(_to_number(r.get(h, "")) is not None for r in matched_rows):
                    # 检查这个列是否与问题相关
                    core = re.sub(r"[（(].*?[)）亿元万万平方公里个条人岁分秒度]", "", h).strip()
                    if core and len(core) >= 2 and core in question:
                        target_col = h
                        break
            else:
                target_col = None  # 找不到合适的数值列

    # 提取数值
    numeric_values: list[float] = []

    if target_col:
        # 使用指定列的值
        for row in matched_rows:
            num = _to_number(row.get(target_col, ""))
            if num is not None:
                numeric_values.append(num)
    else:
        # 没有指定列，取所有数值
        for row in matched_rows:
            nums = _extract_numbers_from_row(row)
            for v in nums.values():
                numeric_values.append(v)

    if not numeric_values and agg_type not in ("count",):
        return None

    if agg_type == "max":
        max_val = max(numeric_values)
        # 如果问题问的是"谁/哪个"，返回行标识
        if any(w in question for w in ["谁", "哪个", "哪个人", "哪个公司", "名称", "名字"]):
            for row in matched_rows:
                nums = _extract_numbers_from_row(row)
                for k, v in nums.items():
                    if v == max_val:
                        for h in headers:
                            if h != k:
                                val = row.get(h, "")
                                if val:
                                    return val
        return str(int(max_val) if max_val == int(max_val) else max_val)

    elif agg_type == "min":
        min_val = min(numeric_values)
        if any(w in question for w in ["谁", "哪个", "哪个人", "哪个公司", "名称", "名字"]):
            for row in matched_rows:
                nums = _extract_numbers_from_row(row)
                for k, v in nums.items():
                    if v == min_val:
                        for h in headers:
                            if h != k:
                                val = row.get(h, "")
                                if val:
                                    return val
        return str(int(min_val) if min_val == int(min_val) else min_val)

    elif agg_type == "avg":
        avg_val = sum(numeric_values) / len(numeric_values)
        return f"{avg_val:.2f}"

    elif agg_type == "sum":
        total = sum(numeric_values)
        return str(int(total) if total == int(total) else total)

    return None


def answer(store: TableStore, table_id: str, question: str, route: str) -> tuple[str | None, str]:
    """统一的规则查询入口。

    返回 (answer, method)
    method: "exact_lookup" / "aggregation" / "no_answer"
    """
    if route == "aggregation":
        result = aggregation_lookup(store, table_id, question)
        if result is not None:
            return result, "aggregation"

    if route in ("exact_lookup", "aggregation"):
        result = exact_lookup(store, table_id, question)
        if result is not None:
            return result, "exact_lookup"

    return None, "no_answer"
