"""运行预测脚本：读取问题、路由、查询、输出预测。"""

from __future__ import annotations

import json
import sys
from pathlib import Path

# 将 src 加入路径
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from table_qa.config import (  # noqa: E402
    OUTPUTS_DIR,
    PROCESSED_DIR,
    SSTQA_DIR,
    ensure_dirs,
    is_llm_enabled,
)
from table_qa.data_loader import load_questions  # noqa: E402
from table_qa.evaluator import is_correct  # noqa: E402
from table_qa.llm_client import answer_with_llm  # noqa: E402
from table_qa.query_router import route_question  # noqa: E402
from table_qa.rule_engine import answer as rule_answer  # noqa: E402
from table_qa.table_store import TableStore  # noqa: E402


def main(split: str = "test", use_llm: bool = True) -> None:
    ensure_dirs()

    # 加载表格存储
    store = TableStore()
    loaded = store.load_from_dir(PROCESSED_DIR)
    if loaded == 0:
        print("[WARN] 未找到预处理表格，尝试从原始数据加载...")
        from table_qa.data_loader import scan_table_files
        from table_qa.table_parser import parse_table

        files = scan_table_files(SSTQA_DIR)
        for f in files:
            try:
                for t in parse_table(f):
                    store.add(t)
            except Exception:
                pass

    print(f"已加载 {len(store)} 个表格")

    # 加载问题
    questions = load_questions(split, SSTQA_DIR)
    if not questions:
        print(f"[WARN] 未找到 {split}.jsonl 文件")
        print(f"请将数据集放入 {SSTQA_DIR} 目录")

        # 尝试使用示例数据
        sample_path = SSTQA_DIR / f"{split}.jsonl"
        if not sample_path.exists():
            print("运行示例数据模式...")
            from table_qa.data_loader import Question
            questions = _generate_sample_questions(store)
            if not questions:
                print("[ERROR] 没有可用数据")
                return

    print(f"共 {len(questions)} 个问题")

    # 决定是否使用 LLM
    llm_on = use_llm and is_llm_enabled()
    if use_llm and not llm_on:
        print("[INFO] LLM 未配置，使用 no-llm 模式")

    predictions: list[dict] = []

    for q in questions:
        route = route_question(q.question)

        # 规则查询
        pred, method = rule_answer(store, q.table_id, q.question, route)

        # LLM 兜底
        final_route = method
        if pred is None and llm_on:
            md = store.get_markdown(q.table_id)
            if md:
                llm_result = answer_with_llm(md, q.question)
                if llm_result:
                    pred = llm_result
                    final_route = "llm_fallback"

        if pred is None:
            final_route = "no_answer"
            pred = ""

        predictions.append({
            "question_id": q.question_id,
            "table_id": q.table_id,
            "question": q.question,
            "gold_answer": q.answer,
            "pred_answer": pred,
            "route": final_route,
        })

    # 保存预测结果
    OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
    out_path = OUTPUTS_DIR / "predictions.jsonl"
    with open(out_path, "w", encoding="utf-8") as f:
        for p in predictions:
            f.write(json.dumps(p, ensure_ascii=False) + "\n")

    print(f"\n预测完成！结果已保存到 {out_path}")

    # 打印简要统计
    rule_count = sum(1 for p in predictions if "exact" in p["route"] or "aggregation" in p["route"])
    llm_count = sum(1 for p in predictions if "llm" in p["route"])
    no_ans = sum(1 for p in predictions if p["route"] == "no_answer")

    print(f"  规则查询回答: {rule_count}")
    print(f"  LLM 兜底回答: {llm_count}")
    print(f"  无法回答: {no_ans}")

    # 如果有标准答案，打印临时准确率
    has_gold = any(p["gold_answer"] for p in predictions)
    if has_gold:
        correct = sum(1 for p in predictions if is_correct(p["pred_answer"], p["gold_answer"])[0])
        print(f"  当前准确率: {correct}/{len(predictions)} = {correct/len(predictions):.2%}")


def _generate_sample_questions(store: TableStore) -> list:
    """当没有数据集时，生成基于已加载表格的示例问题。"""
    from table_qa.data_loader import Question

    questions = []
    for tid in store.all_ids()[:5]:  # 取前5个表格
        table = store.get(tid)
        if not table or not table.get("rows"):
            continue
        headers = table.get("headers", [])
        first_row = table["rows"][0]

        # 生成一些简单问题
        if headers:
            questions.append(Question(
                question_id=f"sample_{tid}_1",
                table_id=tid,
                question=f"表格中有哪些{headers[0]}？",
                answer="",
            ))
            # 如果有数值列
            for h in headers[1:]:
                val = first_row.get(h, "")
                if val:
                    try:
                        float(val)
                        questions.append(Question(
                            question_id=f"sample_{tid}_2",
                            table_id=tid,
                            question=f"{headers[0]}为{first_row.get(headers[0], '')}的{h}是多少？",
                            answer=str(val),
                        ))
                        break
                    except (ValueError, TypeError):
                        continue

    return questions


if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument("--split", default="test")
    parser.add_argument("--no-llm", action="store_true")
    args = parser.parse_args()
    main(split=args.split, use_llm=not args.no_llm)
