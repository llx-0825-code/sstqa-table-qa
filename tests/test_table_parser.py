"""测试表格解析模块。"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

import csv
import tempfile

import pytest

from table_qa.table_parser import parse_csv, parse_excel, to_markdown
from table_qa.table_store import TableStore


@pytest.fixture
def tmp_csv():
    """创建临时 CSV 测试文件。"""
    fd, path = tempfile.mkstemp(suffix=".csv")
    with open(fd, "w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["姓名", "年龄", "城市"])
        writer.writerow(["张三", "25", "北京"])
        writer.writerow(["李四", "30", "上海"])
        writer.writerow(["", "", ""])  # 空行
        writer.writerow(["王五", "28", "广州"])
    return Path(path)


@pytest.fixture
def tmp_xlsx():
    """创建临时 Excel 测试文件。"""
    from openpyxl import Workbook

    fd, path = tempfile.mkstemp(suffix=".xlsx")
    path = Path(path)

    wb = Workbook()
    ws = wb.active
    ws.title = "员工信息"
    ws.append(["姓名", "年龄", "部门"])
    ws.append(["张三", 25, "技术部"])
    ws.append(["李四", 30, "市场部"])
    ws.append([None, None, None])  # 空行
    ws.append(["王五", 28, "技术部"])
    wb.save(path)
    wb.close()

    return path


class TestTableParser:
    def test_csv_parse(self, tmp_csv):
        """测试 CSV 解析。"""
        tables = parse_csv(tmp_csv, "test_csv")
        assert len(tables) == 1
        t = tables[0]
        assert t["table_id"] == "test_csv"
        assert t["headers"] == ["姓名", "年龄", "城市"]
        assert len(t["rows"]) == 3  # 空行被过滤
        assert t["rows"][0]["姓名"] == "张三"

    def test_xlsx_parse(self, tmp_xlsx):
        """测试 Excel 解析。"""
        tables = parse_excel(tmp_xlsx, "test_xlsx")
        assert len(tables) == 1
        t = tables[0]
        assert t["headers"] == ["姓名", "年龄", "部门"]
        assert len(t["rows"]) == 3
        assert t["rows"][0]["姓名"] == "张三"

    def test_empty_row_filtered(self, tmp_csv):
        """测试空行过滤。"""
        tables = parse_csv(tmp_csv)
        t = tables[0]
        for row in t["rows"]:
            assert any(v for v in row.values())  # 没有全空行

    def test_markdown_generation(self, tmp_csv):
        """测试 Markdown 生成。"""
        tables = parse_csv(tmp_csv)
        t = tables[0]
        md = to_markdown(t)
        assert "| 姓名 | 年龄 | 城市 |" in md
        assert "| --- | --- | --- |" in md
        assert "张三" in md

    def test_table_store(self, tmp_csv):
        """测试表格存储。"""
        tables = parse_csv(tmp_csv, "store_test")
        store = TableStore()
        store.add(tables[0])

        assert len(store) == 1
        assert store.get("store_test") is not None
        assert len(store.get_rows("store_test")) == 3
        assert "姓名" in store.get_headers("store_test")
        assert "张三" in store.get_markdown("store_test")
