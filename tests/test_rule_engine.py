"""测试规则查询引擎。"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

import pytest

from table_qa.query_router import classify_aggregation, route_question
from table_qa.rule_engine import aggregation_lookup, answer, exact_lookup
from table_qa.table_store import TableStore


@pytest.fixture
def sample_store():
    """构建示例表格存储。"""
    store = TableStore()
    store.add({
        "table_id": "employees",
        "sheet_name": "Sheet1",
        "headers": ["姓名", "年龄", "部门", "工资"],
        "rows": [
            {"姓名": "张三", "年龄": "25", "部门": "技术部", "工资": "8000"},
            {"姓名": "李四", "年龄": "30", "部门": "市场部", "工资": "12000"},
            {"姓名": "王五", "年龄": "28", "部门": "技术部", "工资": "9000"},
            {"姓名": "赵六", "年龄": "35", "部门": "财务部", "工资": "15000"},
        ],
        "markdown": "",
    })
    return store


class TestQueryRouter:
    def test_route_aggregation_max(self):
        assert route_question("谁的工资最大？") == "aggregation"

    def test_route_aggregation_min(self):
        assert route_question("谁的年龄最小？") == "aggregation"

    def test_route_aggregation_avg(self):
        assert route_question("平均工资是多少？") == "aggregation"

    def test_route_aggregation_sum(self):
        assert route_question("工资总和是多少？") == "aggregation"

    def test_route_aggregation_count(self):
        assert route_question("技术部有多少个人？") == "aggregation"

    def test_route_exact_lookup(self):
        assert route_question("张三的部门是什么？") == "exact_lookup"

    def test_classify_max(self):
        assert classify_aggregation("最高的工资") == "max"

    def test_classify_min(self):
        assert classify_aggregation("最低的工资") == "min"


class TestRuleEngine:
    def test_exact_lookup_simple(self, sample_store):
        """测试简单精确查找。"""
        result = exact_lookup(sample_store, "employees", "张三的年龄")
        assert result is not None

    def test_aggregation_max(self, sample_store):
        """测试最大值聚合。"""
        result = aggregation_lookup(sample_store, "employees", "谁的工资最高")
        assert result is not None
        assert "15000" in str(result) or "赵六" in str(result)

    def test_aggregation_min(self, sample_store):
        """测试最小值聚合。"""
        result = aggregation_lookup(sample_store, "employees", "谁的工资最低")
        assert result is not None
        assert "8000" in str(result) or "张三" in str(result)

    def test_aggregation_count(self, sample_store):
        """测试计数。"""
        result = aggregation_lookup(sample_store, "employees", "有多少个人")
        assert result is not None

    def test_aggregation_sum(self, sample_store):
        """测试求和。"""
        result = aggregation_lookup(sample_store, "employees", "工资总和是多少")
        assert result is not None

    def test_aggregation_avg(self, sample_store):
        """测试平均值。"""
        result = aggregation_lookup(sample_store, "employees", "平均工资是多少")
        assert result is not None

    def test_answer_no_result(self, sample_store):
        """测试无法回答的情况。"""
        result, method = answer(sample_store, "employees", "今天天气怎么样", "exact_lookup")
        assert result is None or method == "no_answer"

    def test_answer_aggregation_route(self, sample_store):
        """测试聚合路由的 answer 函数。"""
        result, method = answer(sample_store, "employees", "谁的工资最高", "aggregation")
        assert method == "aggregation"
        assert result is not None
