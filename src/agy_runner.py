"""本地 agy CLI 调用器兼容层（核心多引擎实现已统一迁移至 `src.ai_runner`）。"""

from __future__ import annotations

from src.ai_runner import (
    AgyCliRunner as AgyRunner,
    AiRunnerError as AgyRunnerError,
    extract_json_payload,
    strip_ansi,
)

__all__ = [
    "AgyRunner",
    "AgyRunnerError",
    "extract_json_payload",
    "strip_ansi",
]
