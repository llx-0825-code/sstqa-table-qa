"""LLM 兜底模块：支持 no-llm 模式和 API 调用。"""

from __future__ import annotations

import json
from typing import Any

from .config import LLM_API_KEY, LLM_BASE_URL, LLM_MODEL, LLM_PROVIDER, is_llm_enabled


def _build_prompt(table_markdown: str, question: str) -> str:
    """构建 LLM prompt。"""
    return (
        "你是一个表格问答助手。请根据以下表格回答问题。\n\n"
        "要求：只输出最终答案，不要解释过程。\n\n"
        f"表格：\n{table_markdown}\n\n"
        f"问题：{question}\n\n"
        "答案："
    )


def call_llm_api(prompt: str) -> str | None:
    """调用 LLM API（OpenAI 兼容格式）。"""
    if not LLM_API_KEY or not LLM_BASE_URL:
        return None

    try:
        import requests

        headers = {
            "Authorization": f"Bearer {LLM_API_KEY}",
            "Content-Type": "application/json",
        }
        payload = {
            "model": LLM_MODEL or "gpt-3.5-turbo",
            "messages": [
                {"role": "user", "content": prompt},
            ],
            "temperature": 0.1,
            "max_tokens": 256,
        }
        resp = requests.post(
            f"{LLM_BASE_URL.rstrip('/')}/chat/completions",
            headers=headers,
            json=payload,
            timeout=30,
        )
        resp.raise_for_status()
        data = resp.json()
        content = data["choices"][0]["message"]["content"].strip()
        return content if content else None
    except Exception:
        return None


def answer_with_llm(table_markdown: str, question: str) -> str | None:
    """使用 LLM 回答问题。如果未配置 LLM，返回 None。"""
    if not is_llm_enabled():
        return None

    prompt = _build_prompt(table_markdown, question)
    result = call_llm_api(prompt)
    return result
