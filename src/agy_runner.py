"""本地 agy CLI 调用器与结构化 JSON 提取、Pydantic 校验器。"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Any, TypeVar

from pydantic import BaseModel, ValidationError

from src.config import AgyConfig

ModelT = TypeVar("ModelT", bound=BaseModel)

_ANSI_RE = re.compile(r"\x1b\[[0-9;]*[A-Za-z]")
_CODE_FENCE_RE = re.compile(r"```(?:json)?\s*(.*?)\s*```", re.DOTALL | re.IGNORECASE)
_WRAPPER_KEYS = ("structured_output", "result", "response", "content", "output", "text", "message")
_DEFAULT_STDIN_PRINT_INSTRUCTION = (
    "请严格按照标准输入（stdin）中的完整提示词、真实素材与 JSON Schema 执行任务，仅输出一个合法的纯 JSON 对象，不要输出任何额外说明。"
)


class AgyRunnerError(RuntimeError):
    """agy CLI 调用或结构化输出校验失败异常。"""


def strip_ansi(text: str) -> str:
    """移除终端 ANSI 颜色控制符与 UTF-8 BOM。"""
    cleaned = text.lstrip("\ufeff")
    return _ANSI_RE.sub("", cleaned).strip()


def _find_balanced_json_objects(text: str) -> list[str]:
    """从包含前后说明文字的文本中提取平衡括号的顶层 JSON 对象片段。"""
    candidates: list[str] = []
    depth = 0
    in_string = False
    escape = False
    start_idx: int | None = None

    for idx, ch in enumerate(text):
        if in_string:
            if escape:
                escape = False
            elif ch == "\\":
                escape = True
            elif ch == '"':
                in_string = False
            continue

        if ch == '"':
            in_string = True
        elif ch == "{":
            if depth == 0:
                start_idx = idx
            depth += 1
        elif ch == "}":
            if depth > 0:
                depth -= 1
                if depth == 0 and start_idx is not None:
                    candidates.append(text[start_idx : idx + 1])
                    start_idx = None

    return candidates


def extract_json_payload(raw_output: str, expected_keys: set[str] | None = None) -> dict[str, Any]:
    """从 agy CLI 的原始输出中鲁棒提取 JSON 对象。

    兼容：
    1. 纯 JSON 字符串
    2. `agy --output-format json` 包装结构（如 {"result": "..."}）
    3. Markdown ```json ... ``` 代码块
    4. 前后带有解释文字的 JSON 对象
    """
    cleaned = strip_ansi(raw_output)
    if not cleaned:
        raise ValueError("agy CLI 返回内容为空")

    def _try_unwrap_dict(obj: Any) -> dict[str, Any] | None:
        if not isinstance(obj, dict):
            return None
        if expected_keys and expected_keys.intersection(obj.keys()):
            return obj
        # 检查是否是 CLI 输出包装层（如 {"result": "{...}"}）
        for key in _WRAPPER_KEYS:
            if key in obj:
                inner = obj[key]
                if isinstance(inner, dict):
                    unwrapped = _try_unwrap_dict(inner)
                    if unwrapped is not None:
                        return unwrapped
                elif isinstance(inner, str) and inner.strip():
                    try:
                        return extract_json_payload(inner, expected_keys=expected_keys)
                    except ValueError:
                        pass
        return obj

    # 1. 直接解析整体文本
    try:
        parsed = json.loads(cleaned)
        unwrapped = _try_unwrap_dict(parsed)
        if unwrapped is not None:
            return unwrapped
    except json.JSONDecodeError:
        pass

    # 2. 尝试解析 Markdown 代码块
    for match in _CODE_FENCE_RE.finditer(cleaned):
        block = match.group(1).strip()
        try:
            parsed = json.loads(block)
            unwrapped = _try_unwrap_dict(parsed)
            if unwrapped is not None:
                return unwrapped
        except json.JSONDecodeError:
            continue

    # 3. 扫描所有顶层平衡 JSON 对象（优先匹配包含预期字段的对象）
    candidates = _find_balanced_json_objects(cleaned)
    parsed_dicts: list[dict[str, Any]] = []
    for cand in candidates:
        try:
            parsed = json.loads(cand)
            unwrapped = _try_unwrap_dict(parsed)
            if unwrapped is not None:
                parsed_dicts.append(unwrapped)
        except json.JSONDecodeError:
            continue

    if parsed_dicts:
        if expected_keys:
            for item in parsed_dicts:
                if expected_keys.intersection(item.keys()):
                    return item
        # 若无明确匹配，取最后一个（通常是最终答案）
        return parsed_dicts[-1]

    preview = cleaned[:300].replace("\n", "\\n")
    raise ValueError(f"未能从 agy 输出中提取合法 JSON 对象。输出片段: {preview}")


class AgyRunner:
    """本地 agy CLI 调用与结构化解析器。"""

    def __init__(self, config: AgyConfig, log_dir: Path | None = None) -> None:
        self.config = config
        self.log_dir = log_dir

    def _resolve_executable(self) -> str:
        exe = shutil.which(self.config.command)
        if exe:
            return exe
        candidate = Path(self.config.command).expanduser()
        if candidate.is_file():
            return str(candidate)
        raise AgyRunnerError(
            f"未找到本地 agy CLI 可执行文件 ({self.config.command!r})。"
            "请确认已安装 agy 并加入 PATH，或在 config.yaml 的 agy.command 中填写完整路径。"
        )

    @staticmethod
    def _ensure_json_output_format(rendered_args: list[str]) -> None:
        """确保使用 --json-schema 时 --output-format 为 json 或 stream-json。"""
        for i, arg in enumerate(rendered_args):
            if arg == "--output-format" and i + 1 < len(rendered_args):
                if rendered_args[i + 1] not in ("json", "stream-json"):
                    rendered_args[i + 1] = "json"
                return
            if arg.startswith("--output-format="):
                val = arg.split("=", 1)[1]
                if val not in ("json", "stream-json"):
                    rendered_args[i] = "--output-format=json"
                return
        rendered_args.extend(["--output-format", "json"])

    def _build_command(
        self,
        executable: str,
        prompt: str,
        schema_file: Path | None,
        prompt_file: Path | None,
    ) -> tuple[list[str], str | None]:
        """构建命令行参数与标准输入内容。

        注意：agy CLI 的 -p / --print 参数要求绑定提示词字符串（-p=...）；
        长提示词与大量 Git 日志通过 UTF-8 stdin 管道传入，避免 Windows 命令行长度限制与参数误吞。
        """
        uses_prompt_placeholder = False
        rendered_args: list[str] = []

        raw_args = list(self.config.args_template)
        idx = 0
        while idx < len(raw_args):
            arg = raw_args[idx]
            if "{prompt_file}" in arg:
                uses_prompt_placeholder = True
                rendered_args.append(arg.replace("{prompt_file}", str(prompt_file or "")))
            elif "{prompt}" in arg:
                uses_prompt_placeholder = True
                rendered_args.append(arg.replace("{prompt}", prompt))
            elif "{schema_file}" in arg and schema_file is not None:
                rendered_args.append(arg.replace("{schema_file}", str(schema_file)))
            elif arg in ("-p", "--print", "--prompt"):
                # 兼容旧配置中的裸 -p：若后面没有非选项参数，则绑定默认 stdin 指引，防止吞掉后续 --output-format 等参数
                next_arg = raw_args[idx + 1] if idx + 1 < len(raw_args) else None
                if next_arg is None or next_arg.startswith("-"):
                    rendered_args.append(f"{arg}={_DEFAULT_STDIN_PRINT_INSTRUCTION}")
                else:
                    rendered_args.append(arg)
                    rendered_args.append(next_arg)
                    idx += 1
            else:
                rendered_args.append(arg)
            idx += 1

        if self.config.model.strip() and "--model" not in rendered_args:
            rendered_args.extend(["--model", self.config.model.strip()])

        if self.config.effort.strip() and "--effort" not in rendered_args:
            rendered_args.extend(["--effort", self.config.effort.strip()])

        if (
            self.config.use_json_schema
            and schema_file is not None
            and "--json-schema" not in rendered_args
        ):
            # agy CLI 要求 --json-schema 必须搭配 --output-format json 或 stream-json
            self._ensure_json_output_format(rendered_args)
            rendered_args.extend(["--json-schema", str(schema_file)])

        has_print_flag = any(
            a in ("-p", "--print", "--prompt")
            or a.startswith(("-p=", "--print=", "--prompt="))
            for a in rendered_args
        )
        if has_print_flag and "--print-timeout" not in rendered_args:
            rendered_args.extend(["--print-timeout", f"{self.config.timeout_seconds}s"])

        stdin_payload = None if uses_prompt_placeholder else prompt
        return [executable, *rendered_args], stdin_payload

    def _invoke_once(self, prompt: str, schema_dict: dict[str, Any] | None = None) -> str:
        executable = self._resolve_executable()
        env = os.environ.copy()
        env["PYTHONUTF8"] = "1"
        env["PYTHONIOENCODING"] = "utf-8"

        needs_prompt_file = any("{prompt_file}" in arg for arg in self.config.args_template)
        schema_path: Path | None = None
        prompt_path: Path | None = None

        try:
            if self.config.use_json_schema and schema_dict is not None:
                with tempfile.NamedTemporaryFile(
                    mode="w",
                    suffix=".schema.json",
                    encoding="utf-8",
                    delete=False,
                ) as sf:
                    json.dump(schema_dict, sf, ensure_ascii=False, indent=2)
                    schema_path = Path(sf.name)

            if needs_prompt_file:
                with tempfile.NamedTemporaryFile(
                    mode="w",
                    suffix=".prompt.txt",
                    encoding="utf-8",
                    delete=False,
                ) as pf:
                    pf.write(prompt)
                    prompt_path = Path(pf.name)

            cmd, stdin_payload = self._build_command(executable, prompt, schema_path, prompt_path)
            try:
                proc = subprocess.run(
                    cmd,
                    input=stdin_payload,
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    timeout=self.config.timeout_seconds + 15,
                    env=env,
                    check=False,
                )
            except subprocess.TimeoutExpired as exc:
                raise AgyRunnerError(
                    f"调用本地 agy CLI 超时（超过 {self.config.timeout_seconds} 秒）。"
                ) from exc
            except OSError as exc:
                raise AgyRunnerError(f"启动本地 agy CLI 失败: {exc}") from exc

            if proc.returncode != 0:
                stderr_text = strip_ansi(proc.stderr or "")
                stdout_text = strip_ansi(proc.stdout or "")
                detail = stderr_text or stdout_text or f"退出码 {proc.returncode}"
                self._dump_debug_log("cli_error", prompt, stdout_text, stderr_text)
                raise AgyRunnerError(f"agy CLI 返回非零退出码 ({proc.returncode}): {detail[:500]}")

            return proc.stdout or ""
        finally:
            for tmp in (schema_path, prompt_path):
                if tmp is not None and tmp.exists():
                    try:
                        tmp.unlink()
                    except OSError:
                        pass

    def _dump_debug_log(self, tag: str, prompt: str, stdout: str, stderr: str) -> Path | None:
        if self.log_dir is None:
            return None
        try:
            self.log_dir.mkdir(parents=True, exist_ok=True)
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            log_file = self.log_dir / f"agy_{tag}_{ts}.log"
            content = (
                f"=== TAG: {tag} ({ts}) ===\n\n"
                f"--- STDOUT ---\n{stdout}\n\n"
                f"--- STDERR ---\n{stderr}\n\n"
                f"--- PROMPT (first 2000 chars) ---\n{prompt[:2000]}\n"
            )
            log_file.write_text(content, encoding="utf-8")
            return log_file
        except OSError:
            return None

    def generate_structured(self, prompt: str, model_cls: type[ModelT]) -> ModelT:
        """调用 agy CLI 生成结构化结果，并使用 Pydantic 严格校验（支持自动纠错重试）。"""
        schema_dict = model_cls.model_json_schema()
        expected_keys = set(model_cls.model_fields.keys())
        current_prompt = prompt
        last_error: Exception | None = None
        last_raw = ""

        total_attempts = 1 + self.config.max_retries
        for attempt in range(1, total_attempts + 1):
            raw_output = self._invoke_once(current_prompt, schema_dict=schema_dict)
            last_raw = raw_output
            try:
                payload = extract_json_payload(raw_output, expected_keys=expected_keys)
                return model_cls.model_validate(payload)
            except (ValueError, ValidationError) as exc:
                last_error = exc
                self._dump_debug_log(f"parse_fail_attempt_{attempt}", current_prompt, raw_output, str(exc))
                if attempt >= total_attempts:
                    break

                # 构造定向修复提示词进行下一次重试
                schema_str = json.dumps(schema_dict, ensure_ascii=False, indent=2)
                current_prompt = (
                    "你上一次返回的 JSON 未通过严格格式或字段校验，请仅修复错误并重新输出合法 JSON。\n"
                    "要求：只输出一个纯 JSON 对象，不要附加任何解释或 Markdown 包裹。\n\n"
                    f"## 校验错误信息\n{exc}\n\n"
                    f"## 你上一次的输出\n{strip_ansi(raw_output)[:4000]}\n\n"
                    f"## 目标 JSON Schema\n```json\n{schema_str}\n```\n"
                )

        raise AgyRunnerError(
            f"agy CLI 输出连续 {total_attempts} 次未能通过 {model_cls.__name__} JSON 校验。\n"
            f"最后一次错误: {last_error}\n"
            f"原始输出摘要: {strip_ansi(last_raw)[:300]}"
        )
