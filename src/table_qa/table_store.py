"""表格存储模块：内存字典 + JSON 文件持久化。"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from .config import PROCESSED_DIR


class TableStore:
    """简单的表格存储，支持内存访问和 JSON 持久化。"""

    def __init__(self) -> None:
        self._tables: dict[str, dict] = {}

    def add(self, table: dict) -> None:
        """添加一个表格。"""
        tid = table["table_id"]
        self._tables[tid] = table

    def get(self, table_id: str) -> dict | None:
        """通过 table_id 获取表格。"""
        # 精确匹配
        if table_id in self._tables:
            return self._tables[table_id]
        # 模糊匹配：table_id 可能是 file__sheet 格式的一部分
        for key, val in self._tables.items():
            if key == table_id or key.startswith(f"{table_id}__"):
                return val
            if table_id.startswith(key):
                return val
        # 包含匹配
        for key, val in self._tables.items():
            if table_id in key or key in table_id:
                return val
        return None

    def get_markdown(self, table_id: str) -> str:
        """获取表格的 markdown 表示。"""
        t = self.get(table_id)
        if t is None:
            return ""
        return t.get("markdown", "")

    def get_rows(self, table_id: str) -> list[dict]:
        """获取表格的行列表。"""
        t = self.get(table_id)
        if t is None:
            return []
        return t.get("rows", [])

    def get_headers(self, table_id: str) -> list[str]:
        """获取表头列表。"""
        t = self.get(table_id)
        if t is None:
            return []
        return t.get("headers", [])

    def all_ids(self) -> list[str]:
        """返回所有 table_id。"""
        return list(self._tables.keys())

    def __len__(self) -> int:
        return len(self._tables)

    def save_to_dir(self, output_dir: Path | None = None) -> None:
        """将所有表格保存为 JSON 文件。"""
        out = output_dir or PROCESSED_DIR
        out.mkdir(parents=True, exist_ok=True)
        for tid, table in self._tables.items():
            safe_name = tid.replace("/", "_").replace("\\", "_")
            with open(out / f"{safe_name}.json", "w", encoding="utf-8") as f:
                json.dump(table, f, ensure_ascii=False, indent=2)

    def load_from_dir(self, input_dir: Path | None = None) -> int:
        """从 JSON 目录加载表格，返回加载数量。"""
        src = input_dir or PROCESSED_DIR
        if not src.exists():
            return 0
        count = 0
        for f in src.glob("*.json"):
            with open(f, encoding="utf-8") as fh:
                table = json.load(fh)
            if "table_id" in table:
                self._tables[table["table_id"]] = table
                count += 1
        return count
