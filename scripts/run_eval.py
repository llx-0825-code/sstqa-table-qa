"""运行评测脚本。"""

from __future__ import annotations

import json
import sys
from pathlib import Path

# 将 src 加入路径
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from table_qa.config import OUTPUTS_DIR  # noqa: E402
from table_qa.evaluator import evaluate  # noqa: E402


def main() -> None:
    result = evaluate()

    print("=" * 50)
    print("评测结果")
    print("=" * 50)
    print(f"总问题数:     {result['total']}")
    print(f"正确数:       {result['correct']}")
    print(f"准确率:       {result['accuracy']:.2%}")
    print(f"---")
    print(f"精确匹配:     {result['exact_match_count']}")
    print(f"包含匹配:     {result['contains_match_count']}")
    print(f"归一化匹配:   {result['normalized_match_count']}")
    print(f"---")
    print(f"规则查询回答: {result['rule_answer_count']}")
    print(f"LLM兜底回答:  {result['llm_answer_count']}")
    print(f"无法回答:     {result['no_answer_count']}")
    print("=" * 50)

    # 打印错误案例摘要
    error_path = OUTPUTS_DIR / "error_cases.jsonl"
    if error_path.exists():
        errors = []
        with open(error_path, encoding="utf-8") as f:
            for line in f:
                errors.append(json.loads(line.strip()))
        if errors:
            print(f"\n错误案例 (前 5 个):")
            for e in errors[:5]:
                print(f"  Q: {e['question'][:60]}")
                print(f"  预测: {e['pred_answer'][:60]}")
                print(f"  正确: {e['gold_answer'][:60]}")
                print()

    print(f"\n详细结果:")
    print(f"  {OUTPUTS_DIR / 'evaluation.json'}")
    print(f"  {OUTPUTS_DIR / 'error_cases.jsonl'}")


if __name__ == "__main__":
    main()
