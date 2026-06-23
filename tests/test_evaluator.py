"""测试评测模块。"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from table_qa.evaluator import (
    contains_match,
    exact_match,
    is_correct,
    normalized_match,
    normalize_text,
)


class TestEvaluator:
    def test_exact_match(self):
        assert exact_match("张三", "张三") is True
        assert exact_match("张三", "李四") is False
        # exact_match 会 strip 两边空白
        assert exact_match(" 25 ", "25") is True

    def test_exact_match_with_spaces(self):
        assert exact_match("25", "25") is True

    def test_contains_match(self):
        assert contains_match("张三今年25岁", "25") is True
        assert contains_match("25", "张三今年25岁") is True
        assert contains_match("张三", "李四") is False

    def test_contains_match_empty(self):
        assert contains_match("", "答案") is False
        assert contains_match("答案", "") is False

    def test_normalized_match(self):
        assert normalized_match("25元", "25") is True
        assert normalized_match("张三。", "张三") is True
        assert normalized_match("8000元", "8,000") is True

    def test_normalized_match_case(self):
        assert normalized_match("Hello", "hello") is True

    def test_normalize_text(self):
        assert normalize_text("  Hello  ") == "hello"
        assert normalize_text("25元") == "25"
        assert normalize_text("张三，") == "张三"

    def test_is_correct_exact(self):
        ok, match_type = is_correct("张三", "张三")
        assert ok is True
        assert match_type == "exact_match"

    def test_is_correct_contains(self):
        ok, match_type = is_correct("答案是张三", "张三")
        assert ok is True
        assert match_type == "contains_match"

    def test_is_correct_normalized(self):
        ok, match_type = is_correct("25元", "25")
        assert ok is True
        assert match_type == "normalized_match"

    def test_is_correct_wrong(self):
        ok, match_type = is_correct("李四", "张三")
        assert ok is False
