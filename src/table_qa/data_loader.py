"""数据加载模块：扫描数据集并加载表格和问题。"""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .config import JSONL_CANDIDATES, SSTQA_DIR, TABLE_EXTENSIONS


@dataclass
class Question:
    """统一问题对象。"""
    question_id: str
    table_id: str
    question: str
    answer: str = ""
    metadata: dict[str, Any] = field(default_factory=dict)


def scan_table_files(base_dir: Path | None = None) -> list[Path]:
    """扫描目录中的所有表格文件。"""
    base = base_dir or SSTQA_DIR
    if not base.exists():
        return []
    files: list[Path] = []
    for ext in TABLE_EXTENSIONS:
        files.extend(base.rglob(f"*{ext}"))
    # 也扫描子目录
    for sub in base.iterdir():
        if sub.is_dir():
            for ext in TABLE_EXTENSIONS:
                files.extend(sub.rglob(f"*{ext}"))
    return sorted(set(files))


def _try_get(data: dict, *keys: str, default: Any = "") -> Any:
    """尝试多个键名。"""
    for k in keys:
        if k in data:
            return data[k]
    return default


def load_jsonl(path: Path) -> list[dict]:
    """读取 JSONL 文件。"""
    results: list[dict] = []
    if not path.exists():
        return results
    for encoding in ["utf-8", "utf-8-sig", "gbk"]:
        try:
            with open(path, encoding=encoding) as f:
                for line in f:
                    line = line.strip()
                    if line:
                        results.append(json.loads(line))
            break
        except UnicodeDecodeError:
            continue
    return results


def find_jsonl(split: str = "test", base_dir: Path | None = None) -> Path | None:
    """根据 split 名称查找 JSONL 文件。"""
    base = base_dir or SSTQA_DIR
    candidates = JSONL_CANDIDATES.get(split, [f"{split}.jsonl"])
    for name in candidates:
        # 在根目录找
        p = base / name
        if p.exists():
            return p
        # 在子目录找
        for sub in base.iterdir() if base.exists() else []:
            if sub.is_dir():
                p = sub / name
                if p.exists():
                    return p
    return None


def load_questions(split: str = "test", base_dir: Path | None = None) -> list[Question]:
    """加载问题列表。

    自动适配多种 JSONL 字段格式。
    """
    path = find_jsonl(split, base_dir)
    if path is None:
        # 如果没有 JSONL 文件，返回空列表
        return []

    raw = load_jsonl(path)
    questions: list[Question] = []

    for i, item in enumerate(raw):
        qid = str(_try_get(item, "id", "question_id", "qid", "idx", default=str(i)))
        table_id = str(_try_get(item, "table_id", "table", "tid", "sheet", default=""))
        question = str(_try_get(item, "question", "q", "query", "input", default=""))
        answer = str(_try_get(item, "answer", "answers", "gold", "output", "label", default=""))

        if not question:
            continue

        questions.append(
            Question(
                question_id=qid,
                table_id=table_id,
                question=question,
                answer=answer,
                metadata=item,
            )
        )

    return questions


def load_table_mapping(base_dir: Path | None = None) -> dict[str, Path]:
    """构建 table_id -> 文件路径 的映射。"""
    files = scan_table_files(base_dir)
    mapping: dict[str, Path] = {}
    for f in files:
        mapping[f.stem] = f
    return mapping
