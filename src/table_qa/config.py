"""配置模块：管理路径和 LLM 配置。"""

import os
from pathlib import Path

from dotenv import load_dotenv

# 项目根目录
PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent

# 数据目录
DATA_DIR = PROJECT_ROOT / "data"
SSTQA_DIR = DATA_DIR / "SSTQA-zh"
PROCESSED_DIR = DATA_DIR / "processed"

# 输出目录
OUTPUTS_DIR = PROJECT_ROOT / "outputs"

# 加载 .env
load_dotenv(PROJECT_ROOT / ".env")

# LLM 配置（来自环境变量）
LLM_PROVIDER = os.getenv("LLM_PROVIDER", "none")
LLM_API_KEY = os.getenv("LLM_API_KEY", "")
LLM_BASE_URL = os.getenv("LLM_BASE_URL", "")
LLM_MODEL = os.getenv("LLM_MODEL", "")

# JSONL 文件名候选（按优先级尝试）
JSONL_CANDIDATES = {
    "train": ["train.jsonl", "train_zh.jsonl"],
    "dev": ["dev.jsonl", "valid.jsonl", "validation.jsonl", "dev_zh.jsonl"],
    "test": ["test.jsonl", "test_zh.jsonl"],
}

# 表格文件扩展名
TABLE_EXTENSIONS = [".xlsx", ".xls", ".csv"]


def is_llm_enabled() -> bool:
    """判断是否启用了 LLM。"""
    return LLM_PROVIDER.lower() not in ("none", "", "null")


def ensure_dirs() -> None:
    """确保关键目录存在。"""
    for d in [SSTQA_DIR, PROCESSED_DIR, OUTPUTS_DIR]:
        d.mkdir(parents=True, exist_ok=True)
