"""表格解析模块：将 Excel/CSV 转换为统一数据结构。"""

from __future__ import annotations

import csv
import re
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


def _clean_cell(value: Any) -> str:
    """清洗单元格值：去空白、转字符串。"""
    if value is None:
        return ""
    s = str(value).strip()
    # 去掉 pandas NaN
    if s.lower() in ("nan", "none", "null"):
        return ""
    return s


def _build_markdown(headers: list[str], rows: list[dict[str, str]]) -> str:
    """根据 headers 和 rows 生成 Markdown 表格。"""
    if not headers:
        return ""
    lines = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join(["---"] * len(headers)) + " |",
    ]
    for row in rows:
        lines.append("| " + " | ".join(row.get(h, "") for h in headers) + " |")
    return "\n".join(lines)


def parse_excel(path: Path, table_id: str | None = None) -> list[dict]:
    """解析 Excel 文件，每个 sheet 返回一个统一结构。

    统一结构:
      {
        "table_id": str,
        "sheet_name": str,
        "headers": [str, ...],
        "rows": [{col: val, ...}, ...],
        "markdown": str
      }
    """
    if table_id is None:
        table_id = path.stem

    results: list[dict] = []
    wb = load_workbook(path, data_only=True)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        data_rows = []

        for row in ws.iter_rows(values_only=True):
            cleaned = [_clean_cell(c) for c in row]
            # 跳过完全空行
            if any(c for c in cleaned):
                data_rows.append(cleaned)

        if not data_rows:
            continue

        # 第一行作为表头
        headers = data_rows[0]
        # 过滤全空列
        non_empty_cols = [i for i, h in enumerate(headers) if h]
        if non_empty_cols:
            headers = [headers[i] for i in non_empty_cols]
            data_rows = [
                [r[i] if i < len(r) else "" for i in non_empty_cols]
                for r in data_rows[1:]
            ]
        else:
            headers = [f"col_{i}" for i in range(len(data_rows[0]))]
            data_rows = data_rows[1:]

        # 去重表头
        seen: dict[str, int] = {}
        final_headers: list[str] = []
        for h in headers:
            if h in seen:
                seen[h] += 1
                final_headers.append(f"{h}_{seen[h]}")
            else:
                seen[h] = 0
                final_headers.append(h)

        rows = [
            {final_headers[i]: r[i] if i < len(r) else "" for i in range(len(final_headers))}
            for r in data_rows
        ]

        # 去掉全空行
        rows = [r for r in rows if any(v for v in r.values())]

        tid = f"{table_id}__{sheet_name}" if len(wb.sheetnames) > 1 else table_id
        results.append(
            {
                "table_id": tid,
                "sheet_name": sheet_name,
                "headers": final_headers,
                "rows": rows,
                "markdown": _build_markdown(final_headers, rows),
            }
        )

    wb.close()
    return results


def parse_csv(path: Path, table_id: str | None = None) -> list[dict]:
    """解析 CSV 文件。"""
    if table_id is None:
        table_id = path.stem

    # 尝试不同编码
    data_rows: list[list[str]] = []
    for encoding in ["utf-8", "utf-8-sig", "gbk", "gb2312"]:
        try:
            with open(path, encoding=encoding, newline="") as f:
                reader = csv.reader(f)
                data_rows = [list(row) for row in reader]
            break
        except (UnicodeDecodeError, csv.Error):
            continue

    if not data_rows:
        return []

    # 清洗
    data_rows = [[_clean_cell(c) for c in row] for row in data_rows]
    # 去空行
    data_rows = [r for r in data_rows if any(c for c in r)]
    if not data_rows:
        return []

    headers = data_rows[0]
    # 过滤空列
    non_empty_cols = [i for i, h in enumerate(headers) if h]
    if non_empty_cols:
        headers = [headers[i] for i in non_empty_cols]
        data_rows = [
            [r[i] if i < len(r) else "" for i in non_empty_cols]
            for r in data_rows[1:]
        ]
    else:
        headers = [f"col_{i}" for i in range(len(data_rows[0]))]
        data_rows = data_rows[1:]

    rows = [
        {headers[i]: r[i] if i < len(r) else "" for i in range(len(headers))}
        for r in data_rows
    ]
    rows = [r for r in rows if any(v for v in r.values())]

    return [
        {
            "table_id": table_id,
            "sheet_name": path.stem,
            "headers": headers,
            "rows": rows,
            "markdown": _build_markdown(headers, rows),
        }
    ]


def parse_table(path: Path | str, table_id: str | None = None) -> list[dict]:
    """根据文件扩展名自动选择解析器。"""
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"表格文件不存在: {path}")
    ext = path.suffix.lower()
    if ext in (".xlsx", ".xls"):
        return parse_excel(path, table_id)
    elif ext == ".csv":
        return parse_csv(path, table_id)
    else:
        raise ValueError(f"不支持的文件格式: {ext}")


def to_markdown(table: dict) -> str:
    """返回表格的 Markdown 表示。"""
    return table.get("markdown", _build_markdown(table.get("headers", []), table.get("rows", [])))
