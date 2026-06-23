"""评测模块：对比预测答案和标准答案。"""

from __future__ import annotations

import json
import re
import unicodedata
from pathlib import Path

from .config import OUTPUTS_DIR


def normalize_text(text: str) -> str:
    """归一化文本：去空格、标点、常见单位。"""
    if not text:
        return ""
    # 全角转半角
    text = unicodedata.normalize("NFKC", text)
    # 去空白
    text = re.sub(r"\s+", "", text)
    # 去标点
    text = re.sub(r"[]，。、；：！？""''（）【】《»,.;:!?'()<>[]", "", text)
    # 去常见单位
    text = re.sub(r"[元万亿%％个条人岁分秒度]", "", text)
    return text.lower().strip()


def exact_match(pred: str, gold: str) -> bool:
    """完全匹配。"""
    return pred.strip() == gold.strip()


def contains_match(pred: str, gold: str) -> bool:
    """包含匹配：预测包含标准答案，或标准答案包含预测。"""
    if not pred or not gold:
        return False
    p = pred.strip()
    g = gold.strip()
    return g in p or p in g


def normalized_match(pred: str, gold: str) -> bool:
    """归一化匹配。"""
    np = normalize_text(pred)
    ng = normalize_text(gold)
    if not np and not ng:
        return True
    return np == ng


def is_correct(pred: str, gold: str) -> tuple[bool, str]:
    """综合判断是否正确，返回 (是否正确, 匹配方式)。"""
    if not pred and not gold:
        return True, "exact_match"
    if exact_match(pred, gold):
        return True, "exact_match"
    if normalized_match(pred, gold):
        return True, "normalized_match"
    if contains_match(pred, gold):
        return True, "contains_match"
    return False, ""


def evaluate(predictions_path: Path | None = None) -> dict:
    """读取 predictions.jsonl，评估并返回统计结果。"""
    if predictions_path is None:
        predictions_path = OUTPUTS_DIR / "predictions.jsonl"

    predictions: list[dict] = []
    if predictions_path.exists():
        for encoding in ["utf-8", "utf-8-sig", "gbk"]:
            try:
                with open(predictions_path, encoding=encoding) as f:
                    for line in f:
                        line = line.strip()
                        if line:
                            predictions.append(json.loads(line))
                break
            except UnicodeDecodeError:
                continue

    total = len(predictions)
    correct = 0
    exact_count = 0
    contains_count = 0
    normalized_count = 0
    rule_count = 0
    llm_count = 0
    no_answer_count = 0
    error_cases: list[dict] = []

    for pred in predictions:
        gold = pred.get("gold_answer", "")
        pa = pred.get("pred_answer", "")
        method = pred.get("route", "")

        if not pa:
            no_answer_count += 1

        if "exact_lookup" in method or "aggregation" in method:
            rule_count += 1
        elif "llm" in method:
            llm_count += 1

        ok, match_type = is_correct(pa, gold)
        if ok:
            correct += 1
            if match_type == "exact_match":
                exact_count += 1
            elif match_type == "contains_match":
                contains_count += 1
            elif match_type == "normalized_match":
                normalized_count += 1
        else:
            error_cases.append(pred)

    result = {
        "total": total,
        "correct": correct,
        "accuracy": round(correct / total, 4) if total > 0 else 0.0,
        "exact_match_count": exact_count,
        "contains_match_count": contains_count,
        "normalized_match_count": normalized_count,
        "rule_answer_count": rule_count,
        "llm_answer_count": llm_count,
        "no_answer_count": no_answer_count,
    }

    # 保存结果
    OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
    with open(OUTPUTS_DIR / "evaluation.json", "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    with open(OUTPUTS_DIR / "error_cases.jsonl", "w", encoding="utf-8") as f:
        for case in error_cases:
            f.write(json.dumps(case, ensure_ascii=False) + "\n")

    return result
