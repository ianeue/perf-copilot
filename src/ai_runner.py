"""多 AI CLI 引擎统一调用、环境探测、一键安装与账号登录引导模块。

支持三种本地 AI CLI 引擎自由切换：
- agy    : Antigravity CLI (`agy --input-format stream-json --output-format stream-json`)
- cursor : Cursor Agent CLI (`cursor-agent` / `agent -p --output-format json`)
- codex  : OpenAI Codex CLI (`codex exec - --skip-git-repo-check --output-schema ... -o ...`)

所有引擎均优先通过 UTF-8 stdin 传递完整提示词以规避 Windows 命令行长度限制，
并共用结构化 JSON 提取、Pydantic 严格校验与自动纠错重试机制。
"""

from __future__ import annotations

import copy
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import webbrowser
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Literal, TypeVar

from pydantic import BaseModel, ValidationError
from rich.console import Console
from rich.panel import Panel
from rich.prompt import Confirm

from src.config import AgyConfig, AiConfig, AiProvider, CodexConfig, CursorConfig

ModelT = TypeVar("ModelT", bound=BaseModel)

_ANSI_RE = re.compile(r"\x1b\[[0-9;]*[A-Za-z]")
_CODE_FENCE_RE = re.compile(r"```(?:json)?\s*(.*?)\s*```", re.DOTALL | re.IGNORECASE)
_WRAPPER_KEYS = ("structured_output", "result", "response", "content", "output", "text", "message")

_AUTH_ERROR_PATTERNS = (
    "not logged in",
    "not authenticated",
    "unauthenticated",
    "unauthorized",
    "please login",
    "please log in",
    "login required",
    "auth required",
    "authentication required",
    "authentication failed",
    "invalid api key",
    "missing api key",
    "token expired",
    "session expired",
    "codex login",
    "agent login",
    "cursor-agent login",
    "agy login",
    "401 unauthorized",
    "status 401",
    "未登录",
    "请先登录",
    "登录已过期",
)

PROVIDER_ORDER: tuple[AiProvider, ...] = ("agy", "cursor", "codex")


class AiRunnerError(RuntimeError):
    """本地 AI CLI 调用、安装缺失、鉴权失败或结构化校验失败异常。"""

    def __init__(
        self,
        message: str,
        *,
        provider: AiProvider = "agy",
        is_missing_cli: bool = False,
        is_auth_error: bool = False,
    ) -> None:
        super().__init__(message)
        self.provider: AiProvider = provider
        self.is_missing_cli = is_missing_cli
        self.is_auth_error = is_auth_error


@dataclass(frozen=True)
class ProviderSpec:
    """单个 AI CLI 引擎的静态元信息。"""

    provider: AiProvider
    label: str
    short_name: str
    candidate_commands: tuple[str, ...]
    login_args: tuple[str, ...]
    install_mode: Literal["powershell_script", "npm_global", "manual"]
    install_display_cmd: str
    login_display_cmd: str
    description: str


def _cursor_install_command() -> str:
    if sys.platform == "win32":
        return "irm 'https://cursor.com/install?win32=true' | iex"
    return "curl https://cursor.com/install -fsS | bash"


PROVIDER_SPECS: dict[AiProvider, ProviderSpec] = {
    "agy": ProviderSpec(
        provider="agy",
        label="agy CLI (Antigravity)",
        short_name="agy",
        candidate_commands=("agy",),
        login_args=("login",),
        install_mode="manual",
        install_display_cmd="安装 Antigravity / agy CLI 并将其加入 PATH",
        login_display_cmd="agy login",
        description="原生支持 stream-json 与 --json-schema 结构化约束",
    ),
    "cursor": ProviderSpec(
        provider="cursor",
        label="Cursor CLI (agent)",
        short_name="Cursor",
        candidate_commands=("cursor-agent", "agent"),
        login_args=("login",),
        install_mode="powershell_script",
        install_display_cmd=_cursor_install_command(),
        login_display_cmd="agent login",
        description="使用 Cursor 独立命令行 Agent（支持 Cursor 账号登录）",
    ),
    "codex": ProviderSpec(
        provider="codex",
        label="Codex CLI (OpenAI)",
        short_name="Codex",
        candidate_commands=("codex",),
        login_args=("login",),
        install_mode="npm_global",
        install_display_cmd="npm install -g @openai/codex",
        login_display_cmd="codex login",
        description="原生支持 codex exec --output-schema（支持 ChatGPT 账号登录）",
    ),
}


@dataclass(frozen=True)
class ProviderStatus:
    """本机某 AI CLI 引擎的实时探测结果。"""

    provider: AiProvider
    label: str
    installed: bool
    executable: str = ""
    hint: str = ""
    has_cursor_ide_only: bool = False


def get_provider_spec(provider: AiProvider) -> ProviderSpec:
    if provider not in PROVIDER_SPECS:
        raise ValueError(f"不支持的 AI CLI 引擎: {provider!r}")
    return PROVIDER_SPECS[provider]


def get_provider_label(provider: AiProvider) -> str:
    return get_provider_spec(provider).label


# ============================================================
# 通用文本清理、JSON 提取、OpenAI Strict Schema 规整
# ============================================================


def strip_ansi(text: str) -> str:
    """移除终端 ANSI 颜色控制符与 UTF-8 BOM。"""
    cleaned = text.lstrip("\ufeff")
    return _ANSI_RE.sub("", cleaned).strip()


def looks_like_auth_error(text: str) -> bool:
    """判断 CLI 报错文本是否属于未登录 / 授权失效。"""
    lowered = strip_ansi(text).lower()
    if not lowered:
        return False
    return any(pat in lowered for pat in _AUTH_ERROR_PATTERNS)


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
    """从各 AI CLI 的原始输出中鲁棒提取 JSON 对象。

    兼容：
    1. 纯 JSON 字符串（如 Codex `-o` 输出）
    2. `agy --output-format stream-json` 的 NDJSON 事件流
    3. `agy` / `cursor-agent` `--output-format json` 包装结构（如 {"result": "..."}）
    4. Markdown ```json ... ``` 代码块
    5. 前后带有解释文字的 JSON 对象
    """
    cleaned = strip_ansi(raw_output)
    if not cleaned:
        raise ValueError("CLI 返回内容为空")

    def _raise_if_error_envelope(obj: dict[str, Any]) -> None:
        if str(obj.get("status", "")).upper() == "ERROR" or obj.get("is_error") is True:
            err_msg = (
                obj.get("error")
                or obj.get("result")
                or obj.get("response")
                or obj.get("message")
                or "未知 CLI 错误"
            )
            raise ValueError(f"CLI 返回错误状态: {err_msg}")

    def _try_unwrap_dict(obj: Any) -> dict[str, Any] | None:
        if not isinstance(obj, dict):
            return None
        _raise_if_error_envelope(obj)
        if expected_keys and expected_keys.intersection(obj.keys()):
            return obj
        # 检查是否是 CLI 输出包装层（如 {"result": "{...}"} / {"structured_output": {...}}）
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

    # 0. 优先识别 agy/cursor stream-json 的 NDJSON 事件流（提取最终 result 事件）
    lines = [ln.strip() for ln in cleaned.splitlines() if ln.strip()]
    if len(lines) >= 2:
        for line in reversed(lines):
            if not (line.startswith("{") and line.endswith("}")):
                continue
            try:
                ev = json.loads(line)
            except json.JSONDecodeError:
                continue
            if not isinstance(ev, dict):
                continue
            if ev.get("event") == "result" and isinstance(ev.get("result"), dict):
                unwrapped = _try_unwrap_dict(ev["result"])
                if unwrapped is not None:
                    return unwrapped
            if ev.get("type") == "result":
                unwrapped = _try_unwrap_dict(ev)
                if unwrapped is not None:
                    return unwrapped

    # 1. 直接解析整体文本
    try:
        parsed = json.loads(cleaned)
        if isinstance(parsed, dict):
            _raise_if_error_envelope(parsed)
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
        return parsed_dicts[-1]

    preview = cleaned[:300].replace("\n", "\\n")
    raise ValueError(f"未能从 CLI 输出中提取合法 JSON 对象。输出片段: {preview}")


def normalize_openai_strict_schema(schema: dict[str, Any]) -> dict[str, Any]:
    """将 Pydantic 生成的 JSON Schema 规整为 OpenAI Structured Outputs 严格模式兼容格式。

    Codex CLI (`codex exec --output-schema`) 依赖 OpenAI strict JSON Schema 约束：
    - 所有 `object` 节点必须显式声明 `additionalProperties: false`
    - 所有含 `properties` 的 `object` 节点，其 `required` 必须包含全部属性键
    """
    normalized = copy.deepcopy(schema)

    def _visit(node: Any) -> None:
        if not isinstance(node, dict):
            return
        props = node.get("properties")
        is_obj = node.get("type") == "object" or isinstance(props, dict)
        if is_obj:
            node["additionalProperties"] = False
            if isinstance(props, dict):
                node["required"] = list(props.keys())
                for prop_schema in props.values():
                    _visit(prop_schema)

        for key in ("items", "additionalProperties"):
            sub = node.get(key)
            if isinstance(sub, dict):
                _visit(sub)

        for combo in ("anyOf", "oneOf", "allOf"):
            items = node.get(combo)
            if isinstance(items, list):
                for item in items:
                    _visit(item)

        for defs_key in ("$defs", "definitions"):
            defs = node.get(defs_key)
            if isinstance(defs, dict):
                for def_schema in defs.values():
                    _visit(def_schema)

    _visit(normalized)
    return normalized


# ============================================================
# Windows 友好的可执行文件探测、PATH 刷新与子进程包装
# ============================================================


def _extra_search_dirs(provider: AiProvider) -> list[Path]:
    """返回 Windows / 类 Unix 常见 CLI 安装目录（用于新安装后免重启探测）。"""
    dirs: list[Path] = []
    home = Path.home()
    local_app = Path(os.environ.get("LOCALAPPDATA", "")) if os.environ.get("LOCALAPPDATA") else None
    app_data = Path(os.environ.get("APPDATA", "")) if os.environ.get("APPDATA") else None

    if provider == "agy":
        if local_app:
            dirs.append(local_app / "agy" / "bin")
        dirs.extend([home / ".agy" / "bin", home / ".local" / "bin"])
    elif provider == "cursor":
        if local_app:
            dirs.extend(
                [
                    local_app / "cursor-agent",
                    local_app / "cursor-agent" / "bin",
                    local_app / "Programs" / "cursor-agent",
                ]
            )
        dirs.extend([home / ".local" / "bin", home / ".cursor" / "bin"])
    elif provider == "codex":
        if app_data:
            dirs.append(app_data / "npm")
        if local_app:
            dirs.append(local_app / "npm")
        dirs.extend([home / ".npm-global" / "bin", home / ".local" / "bin"])
        if os.name == "nt":
            dirs.append(Path(r"C:\Program Files\nodejs"))

    # macOS / Linux 常见 Homebrew、Node 版本管理器与 App 内置 CLI 路径（兼容 Apple Silicon /opt/homebrew/bin）
    if os.name != "nt":
        dirs.extend(
            [
                Path("/opt/homebrew/bin"),
                Path("/usr/local/bin"),
                home / ".volta" / "bin",
                home / ".asdf" / "shims",
                home / ".nodenv" / "shims",
                home / ".fnm" / "current" / "bin",
            ]
        )
        if provider == "codex":
            nvm_versions = home / ".nvm" / "versions" / "node"
            if nvm_versions.is_dir():
                try:
                    for ver_dir in sorted(nvm_versions.iterdir(), reverse=True):
                        bin_dir = ver_dir / "bin"
                        if bin_dir.is_dir():
                            dirs.append(bin_dir)
                except OSError:
                    pass
        if sys.platform == "darwin":
            if provider == "agy":
                dirs.append(Path("/Applications/Antigravity.app/Contents/Resources/app/bin"))
            elif provider == "cursor":
                dirs.append(Path("/Applications/Cursor.app/Contents/Resources/app/bin"))

    return [d for d in dirs if d and d.is_dir()]


def refresh_process_path() -> None:
    """刷新当前进程的 PATH（Windows 下从注册表读取最新 User/Machine PATH，安装新工具后无需重启终端）。"""
    existing = [p for p in os.environ.get("PATH", "").split(os.pathsep) if p]
    seen_lower = {p.rstrip("\\/").lower() for p in existing}

    def _append_dir(raw_dir: str) -> None:
        expanded = os.path.expandvars(raw_dir).strip()
        if not expanded:
            return
        norm = expanded.rstrip("\\/").lower()
        if norm not in seen_lower:
            seen_lower.add(norm)
            existing.append(expanded)

    if os.name == "nt":
        try:
            import winreg

            reg_locations = (
                (winreg.HKEY_CURRENT_USER, r"Environment"),
                (
                    winreg.HKEY_LOCAL_MACHINE,
                    r"SYSTEM\CurrentControlSet\Control\Session Manager\Environment",
                ),
            )
            for root, subkey in reg_locations:
                try:
                    with winreg.OpenKey(root, subkey) as key:
                        val, _ = winreg.QueryValueEx(key, "Path")
                        if isinstance(val, str):
                            for seg in val.split(os.pathsep):
                                _append_dir(seg)
                except OSError:
                    continue
        except ImportError:
            pass

    for provider in PROVIDER_ORDER:
        for d in _extra_search_dirs(provider):
            _append_dir(str(d))

    os.environ["PATH"] = os.pathsep.join(existing)


def _find_in_directory_windows(directory: Path, cmd_name: str) -> str | None:
    """在指定目录中按 `.exe > .cmd > .bat > .com > .ps1` 优先级寻找可执行文件。"""
    p = Path(cmd_name)
    if p.suffix:
        cand = directory / cmd_name
        return str(cand) if cand.is_file() else None

    for ext in (".exe", ".cmd", ".bat", ".com", ".ps1"):
        cand = directory / f"{cmd_name}{ext}"
        if cand.is_file():
            return str(cand)
    return None


def resolve_command_executable(
    cmd_name: str,
    *,
    extra_dirs: list[Path] | None = None,
) -> str | None:
    """将命令名或显式路径解析为可执行文件绝对路径（Windows 优先选 .exe/.cmd 避开 .ps1 启动异常）。"""
    cleaned = cmd_name.strip()
    if not cleaned:
        return None

    # 1. 显式文件路径
    explicit = Path(cleaned).expanduser()
    if explicit.is_file():
        return str(explicit)

    # 2. Windows 下按 PATH + extra_dirs 优先选择 .exe / .cmd / .bat，再回退 .ps1
    if os.name == "nt":
        search_dirs: list[Path] = []
        for raw_dir in os.environ.get("PATH", "").split(os.pathsep):
            if raw_dir.strip():
                d = Path(raw_dir.strip())
                if d.is_dir():
                    search_dirs.append(d)
        for d in extra_dirs or []:
            if d.is_dir():
                search_dirs.append(d)

        # 第一轮优先非 .ps1（exe/cmd/bat/com）
        ps1_fallback: str | None = None
        for d in search_dirs:
            found = _find_in_directory_windows(d, cleaned)
            if not found:
                continue
            if found.lower().endswith(".ps1"):
                if ps1_fallback is None:
                    ps1_fallback = found
            else:
                return found

        which_hit = shutil.which(cleaned)
        if which_hit:
            # 若 shutil.which 命中了 .ps1，优先检查同目录是否有 .cmd / .exe
            hit_path = Path(which_hit)
            if hit_path.suffix.lower() == ".ps1":
                for ext in (".exe", ".cmd", ".bat"):
                    sibling = hit_path.with_suffix(ext)
                    if sibling.is_file():
                        return str(sibling)
            return which_hit
        return ps1_fallback

    # 3. 非 Windows 平台
    which_hit = shutil.which(cleaned)
    if which_hit:
        return which_hit
    for d in extra_dirs or []:
        cand = d / cleaned
        if cand.is_file() and os.access(cand, os.X_OK):
            return str(cand)
    return None


def wrap_executable_command(executable: str, args: list[str]) -> list[str]:
    """针对 Windows `.ps1` 脚本自动套一层 PowerShell 调用，避免 WinError 193。"""
    if os.name == "nt" and executable.lower().endswith(".ps1"):
        shell_exe = shutil.which("pwsh") or shutil.which("powershell") or "powershell"
        return [shell_exe, "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", executable, *args]
    return [executable, *args]


def detect_provider(provider: AiProvider, ai_config: AiConfig | None = None) -> ProviderStatus:
    """探测指定 AI CLI 引擎是否已安装在本机。"""
    spec = get_provider_spec(provider)
    extra_dirs = _extra_search_dirs(provider)

    configured_cmd = ""
    if ai_config is not None:
        configured_cmd = ai_config.get_provider_config(provider).command.strip()

    candidates: list[str] = []
    if configured_cmd:
        candidates.append(configured_cmd)
    for c in spec.candidate_commands:
        if c not in candidates:
            candidates.append(c)

    for cand in candidates:
        exe = resolve_command_executable(cand, extra_dirs=extra_dirs)
        if exe:
            return ProviderStatus(
                provider=provider,
                label=spec.label,
                installed=True,
                executable=exe,
                hint="已就绪",
            )

    # Cursor 特殊提示：区分桌面端 `cursor` 与独立的 Cursor CLI (`agent` / `cursor-agent`)
    if provider == "cursor":
        desktop_cursor = resolve_command_executable("cursor")
        if desktop_cursor:
            return ProviderStatus(
                provider=provider,
                label=spec.label,
                installed=False,
                executable="",
                hint="仅检测到 Cursor 桌面端，需单独安装 Cursor CLI (agent)",
                has_cursor_ide_only=True,
            )

    hint_map = {
        "agy": "未检测到 agy 命令（需安装 Antigravity CLI 或配置路径）",
        "cursor": "未安装（支持一键下载安装）",
        "codex": "未安装（支持一键通过 npm 下载安装）",
    }
    return ProviderStatus(
        provider=provider,
        label=spec.label,
        installed=False,
        executable="",
        hint=hint_map[provider],
    )


def detect_all_providers(ai_config: AiConfig | None = None) -> list[ProviderStatus]:
    """探测全部三个 AI CLI 引擎的本机安装状态。"""
    return [detect_provider(p, ai_config) for p in PROVIDER_ORDER]


def pick_recommended_provider(ai_config: AiConfig | None = None) -> AiProvider:
    """根据本机安装环境自动推荐默认 AI 引擎（优先保持当前已装，否则挑第一个已装的）。"""
    statuses = {st.provider: st for st in detect_all_providers(ai_config)}
    if ai_config is not None and statuses[ai_config.provider].installed:
        return ai_config.provider
    for p in PROVIDER_ORDER:
        if statuses[p].installed:
            return p
    return ai_config.provider if ai_config is not None else "agy"


# ============================================================
# 统一多引擎 CLI 调用器基类 & 三个引擎适配器
# ============================================================


class BaseCliRunner:
    """AI CLI 调用器公共底座：封装子进程调用、调试日志落盘、JSON 提取、Pydantic 校验与纠错重试。"""

    provider: AiProvider = "agy"

    def __init__(
        self,
        *,
        timeout_seconds: int = 180,
        max_retries: int = 2,
        log_dir: Path | None = None,
    ) -> None:
        self.timeout_seconds = timeout_seconds
        self.max_retries = max_retries
        self.log_dir = log_dir

    def _resolve_executable(self) -> str:
        raise NotImplementedError

    def _invoke_once(self, prompt: str, schema_dict: dict[str, Any] | None = None) -> str:
        raise NotImplementedError

    def _dump_debug_log(self, tag: str, prompt: str, stdout: str, stderr: str) -> Path | None:
        if self.log_dir is None:
            return None
        try:
            self.log_dir.mkdir(parents=True, exist_ok=True)
            ts = datetime.now().strftime("%Y%m%d_%H%M%S")
            log_file = self.log_dir / f"{self.provider}_{tag}_{ts}.log"
            content = (
                f"=== PROVIDER: {self.provider} | TAG: {tag} ({ts}) ===\n\n"
                f"--- STDOUT ---\n{stdout}\n\n"
                f"--- STDERR ---\n{stderr}\n\n"
                f"--- PROMPT (first 2000 chars) ---\n{prompt[:2000]}\n"
            )
            log_file.write_text(content, encoding="utf-8")
            return log_file
        except OSError:
            return None

    def _run_subprocess(
        self,
        cmd: list[str],
        *,
        stdin_payload: str | None,
        prompt_for_log: str,
    ) -> subprocess.CompletedProcess[str]:
        env = os.environ.copy()
        env["PYTHONUTF8"] = "1"
        env["PYTHONIOENCODING"] = "utf-8"

        wrapped_cmd = wrap_executable_command(cmd[0], cmd[1:])
        label = get_provider_label(self.provider)
        try:
            proc = subprocess.run(
                wrapped_cmd,
                input=stdin_payload,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=self.timeout_seconds + 15,
                env=env,
                check=False,
            )
        except subprocess.TimeoutExpired as exc:
            raise AiRunnerError(
                f"调用本地 {label} 超时（超过 {self.timeout_seconds} 秒）。",
                provider=self.provider,
            ) from exc
        except OSError as exc:
            raise AiRunnerError(
                f"启动本地 {label} 失败: {exc}",
                provider=self.provider,
            ) from exc

        if proc.returncode != 0:
            stderr_text = strip_ansi(proc.stderr or "")
            stdout_text = strip_ansi(proc.stdout or "")
            combined = f"{stderr_text}\n{stdout_text}".strip()
            detail = stderr_text or stdout_text or f"退出码 {proc.returncode}"
            self._dump_debug_log("cli_error", prompt_for_log, stdout_text, stderr_text)
            is_auth = looks_like_auth_error(combined)
            auth_hint = (
                f"\n提示：检测到可能尚未登录或登录已过期，请执行 `{get_provider_spec(self.provider).login_display_cmd}` 重新登录。"
                if is_auth
                else ""
            )
            raise AiRunnerError(
                f"{label} 返回非零退出码 ({proc.returncode}): {detail[:500]}{auth_hint}",
                provider=self.provider,
                is_auth_error=is_auth,
            )
        return proc

    def generate_structured(self, prompt: str, model_cls: type[ModelT]) -> ModelT:
        """调用本地 AI CLI 生成结构化结果，并使用 Pydantic 严格校验（支持自动纠错重试）。"""
        schema_dict = model_cls.model_json_schema()
        expected_keys = set(model_cls.model_fields.keys())
        current_prompt = prompt
        last_error: Exception | None = None
        last_raw = ""
        label = get_provider_label(self.provider)

        total_attempts = 1 + self.max_retries
        for attempt in range(1, total_attempts + 1):
            raw_output = self._invoke_once(current_prompt, schema_dict=schema_dict)
            last_raw = raw_output
            try:
                payload = extract_json_payload(raw_output, expected_keys=expected_keys)
                return model_cls.model_validate(payload)
            except (ValueError, ValidationError) as exc:
                if isinstance(exc, ValueError) and looks_like_auth_error(str(exc)):
                    raise AiRunnerError(
                        f"{label} 鉴权失败：{exc}",
                        provider=self.provider,
                        is_auth_error=True,
                    ) from exc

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

        raise AiRunnerError(
            f"{label} 输出连续 {total_attempts} 次未能通过 {model_cls.__name__} JSON 校验。\n"
            f"最后一次错误: {last_error}\n"
            f"原始输出摘要: {strip_ansi(last_raw)[:300]}",
            provider=self.provider,
        )


class AgyCliRunner(BaseCliRunner):
    """本地 agy CLI 调用器。"""

    provider: AiProvider = "agy"

    def __init__(self, config: AgyConfig, log_dir: Path | None = None) -> None:
        super().__init__(
            timeout_seconds=config.timeout_seconds,
            max_retries=config.max_retries,
            log_dir=log_dir,
        )
        self.config = config

    def _resolve_executable(self) -> str:
        exe = resolve_command_executable(self.config.command, extra_dirs=_extra_search_dirs("agy"))
        if exe:
            return exe
        raise AiRunnerError(
            f"未找到本地 agy CLI 可执行文件 ({self.config.command!r})。"
            "请确认已安装 agy 并加入 PATH，或在配置菜单中切换到其他已安装的 AI 引擎（Cursor / Codex）。",
            provider="agy",
            is_missing_cli=True,
        )

    @staticmethod
    def _set_flag_value(rendered_args: list[str], flag: str, value: str) -> None:
        prefix = f"{flag}="
        for i, arg in enumerate(rendered_args):
            if arg == flag and i + 1 < len(rendered_args):
                rendered_args[i + 1] = value
                return
            if arg.startswith(prefix):
                rendered_args[i] = f"{flag}={value}"
                return
        rendered_args.extend([flag, value])

    @staticmethod
    def _get_flag_value(rendered_args: list[str], flag: str) -> str | None:
        prefix = f"{flag}="
        for i, arg in enumerate(rendered_args):
            if arg == flag and i + 1 < len(rendered_args):
                return rendered_args[i + 1]
            if arg.startswith(prefix):
                return arg.split("=", 1)[1]
        return None

    @staticmethod
    def _ensure_json_output_format(rendered_args: list[str]) -> None:
        cur = AgyCliRunner._get_flag_value(rendered_args, "--output-format")
        if cur not in ("json", "stream-json"):
            AgyCliRunner._set_flag_value(rendered_args, "--output-format", "json")

    @staticmethod
    def format_stream_json_user_message(prompt: str) -> str:
        return json.dumps({"event": "user", "message": {"content": prompt}}, ensure_ascii=False) + "\n"

    def _build_command(
        self,
        executable: str,
        prompt: str,
        schema_file: Path | None,
        prompt_file: Path | None,
    ) -> tuple[list[str], str | None]:
        uses_prompt_placeholder = any(
            ("{prompt}" in a or "{prompt_file}" in a) for a in self.config.args_template
        )
        rendered_args: list[str] = []

        raw_args = list(self.config.args_template)
        idx = 0
        while idx < len(raw_args):
            arg = raw_args[idx]
            if "{prompt_file}" in arg:
                rendered_args.append(arg.replace("{prompt_file}", str(prompt_file or "")))
            elif "{prompt}" in arg:
                rendered_args.append(arg.replace("{prompt}", prompt))
            elif "{schema_file}" in arg and schema_file is not None:
                rendered_args.append(arg.replace("{schema_file}", str(schema_file)))
            elif not uses_prompt_placeholder and (
                arg in ("-p", "--print", "--prompt")
                or arg.startswith(("-p=", "--print=", "--prompt="))
            ):
                if arg in ("-p", "--print", "--prompt"):
                    next_arg = raw_args[idx + 1] if idx + 1 < len(raw_args) else None
                    if next_arg is not None and not next_arg.startswith("-"):
                        idx += 1
            else:
                rendered_args.append(arg)
            idx += 1

        if not uses_prompt_placeholder:
            if "--disable-slash-commands" in rendered_args:
                cleaned_args: list[str] = []
                i = 0
                while i < len(rendered_args):
                    cur = rendered_args[i]
                    if cur == "--mode" and i + 1 < len(rendered_args) and rendered_args[i + 1] == "plan":
                        i += 2
                        continue
                    if cur == "--mode=plan":
                        i += 1
                        continue
                    cleaned_args.append(cur)
                    i += 1
                rendered_args = cleaned_args

            self._set_flag_value(rendered_args, "--input-format", "stream-json")
            self._set_flag_value(rendered_args, "--output-format", "stream-json")

        if self.config.model.strip() and "--model" not in rendered_args:
            rendered_args.extend(["--model", self.config.model.strip()])

        if self.config.effort.strip() and "--effort" not in rendered_args:
            rendered_args.extend(["--effort", self.config.effort.strip()])

        if (
            self.config.use_json_schema
            and schema_file is not None
            and "--json-schema" not in rendered_args
        ):
            self._ensure_json_output_format(rendered_args)
            rendered_args.extend(["--json-schema", str(schema_file)])

        is_headless_print = (
            self._get_flag_value(rendered_args, "--input-format") == "stream-json"
            or any(
                a in ("-p", "--print", "--prompt")
                or a.startswith(("-p=", "--print=", "--prompt="))
                for a in rendered_args
            )
        )
        if is_headless_print and "--print-timeout" not in rendered_args:
            rendered_args.extend(["--print-timeout", f"{self.config.timeout_seconds}s"])

        stdin_payload = None if uses_prompt_placeholder else self.format_stream_json_user_message(prompt)
        return [executable, *rendered_args], stdin_payload

    def _invoke_once(self, prompt: str, schema_dict: dict[str, Any] | None = None) -> str:
        executable = self._resolve_executable()
        needs_prompt_file = any("{prompt_file}" in arg for arg in self.config.args_template)
        schema_path: Path | None = None
        prompt_path: Path | None = None

        try:
            if self.config.use_json_schema and schema_dict is not None:
                with tempfile.NamedTemporaryFile(
                    mode="w", suffix=".schema.json", encoding="utf-8", delete=False
                ) as sf:
                    json.dump(schema_dict, sf, ensure_ascii=False, indent=2)
                    schema_path = Path(sf.name)

            if needs_prompt_file:
                with tempfile.NamedTemporaryFile(
                    mode="w", suffix=".prompt.txt", encoding="utf-8", delete=False
                ) as pf:
                    pf.write(prompt)
                    prompt_path = Path(pf.name)

            cmd, stdin_payload = self._build_command(executable, prompt, schema_path, prompt_path)
            proc = self._run_subprocess(cmd, stdin_payload=stdin_payload, prompt_for_log=prompt)
            return proc.stdout or ""
        finally:
            for tmp in (schema_path, prompt_path):
                if tmp is not None and tmp.exists():
                    try:
                        tmp.unlink()
                    except OSError:
                        pass


class CursorCliRunner(BaseCliRunner):
    """本地 Cursor CLI (`cursor-agent` / `agent`) 调用器。"""

    provider: AiProvider = "cursor"

    def __init__(self, config: CursorConfig, log_dir: Path | None = None) -> None:
        super().__init__(
            timeout_seconds=config.timeout_seconds,
            max_retries=config.max_retries,
            log_dir=log_dir,
        )
        self.config = config

    def _resolve_executable(self) -> str:
        candidates: list[str] = []
        if self.config.command.strip():
            candidates.append(self.config.command.strip())
        for c in ("cursor-agent", "agent"):
            if c not in candidates:
                candidates.append(c)

        extra_dirs = _extra_search_dirs("cursor")
        for cand in candidates:
            exe = resolve_command_executable(cand, extra_dirs=extra_dirs)
            if exe:
                return exe

        desktop = resolve_command_executable("cursor")
        extra_note = (
            "（检测到桌面端 cursor 命令，但它仅用于打开编辑器，不是 Cursor CLI）"
            if desktop
            else ""
        )
        install_cmd = _cursor_install_command()
        shell_hint = "PowerShell" if sys.platform == "win32" else "终端"
        raise AiRunnerError(
            f"未找到本地 Cursor CLI 可执行文件 (`cursor-agent` / `agent`){extra_note}。"
            f"请在配置菜单中一键安装，或在{shell_hint}运行：`{install_cmd}`。",
            provider="cursor",
            is_missing_cli=True,
        )

    def _build_command(
        self,
        executable: str,
        prompt: str,
        prompt_file: Path | None = None,
    ) -> tuple[list[str], str | None]:
        uses_prompt_placeholder = any(
            ("{prompt}" in a or "{prompt_file}" in a) for a in self.config.args_template
        )
        rendered_args: list[str] = []
        for arg in self.config.args_template:
            if "{prompt_file}" in arg:
                rendered_args.append(arg.replace("{prompt_file}", str(prompt_file or "")))
            elif "{prompt}" in arg:
                rendered_args.append(arg.replace("{prompt}", prompt))
            else:
                rendered_args.append(arg)

        if "-p" not in rendered_args and "--print" not in rendered_args:
            rendered_args.insert(0, "-p")

        if self.config.model.strip() and not any(
            a == "--model" or a.startswith("--model=") for a in rendered_args
        ):
            rendered_args.extend(["--model", self.config.model.strip()])

        stdin_payload = None if uses_prompt_placeholder else prompt
        return [executable, *rendered_args], stdin_payload

    def _invoke_once(self, prompt: str, schema_dict: dict[str, Any] | None = None) -> str:
        executable = self._resolve_executable()
        needs_prompt_file = any("{prompt_file}" in arg for arg in self.config.args_template)
        prompt_path: Path | None = None

        try:
            if needs_prompt_file:
                with tempfile.NamedTemporaryFile(
                    mode="w", suffix=".prompt.txt", encoding="utf-8", delete=False
                ) as pf:
                    pf.write(prompt)
                    prompt_path = Path(pf.name)

            cmd, stdin_payload = self._build_command(executable, prompt, prompt_file=prompt_path)
            proc = self._run_subprocess(cmd, stdin_payload=stdin_payload, prompt_for_log=prompt)
            return proc.stdout or ""
        finally:
            if prompt_path is not None and prompt_path.exists():
                try:
                    prompt_path.unlink()
                except OSError:
                    pass


class CodexCliRunner(BaseCliRunner):
    """本地 OpenAI Codex CLI (`codex exec`) 调用器。"""

    provider: AiProvider = "codex"

    def __init__(self, config: CodexConfig, log_dir: Path | None = None) -> None:
        super().__init__(
            timeout_seconds=config.timeout_seconds,
            max_retries=config.max_retries,
            log_dir=log_dir,
        )
        self.config = config

    def _resolve_executable(self) -> str:
        cmd = self.config.command.strip() or "codex"
        exe = resolve_command_executable(cmd, extra_dirs=_extra_search_dirs("codex"))
        if exe:
            return exe
        raise AiRunnerError(
            f"未找到本地 Codex CLI 可执行文件 ({cmd!r})。"
            "请在配置菜单中一键安装，或执行：`npm install -g @openai/codex`。",
            provider="codex",
            is_missing_cli=True,
        )

    def _build_command(
        self,
        executable: str,
        prompt: str,
        schema_file: Path | None = None,
        output_file: Path | None = None,
        prompt_file: Path | None = None,
    ) -> tuple[list[str], str | None]:
        uses_prompt_placeholder = any(
            ("{prompt}" in a or "{prompt_file}" in a) for a in self.config.args_template
        )
        rendered_args: list[str] = []
        for arg in self.config.args_template:
            if "{prompt_file}" in arg:
                rendered_args.append(arg.replace("{prompt_file}", str(prompt_file or "")))
            elif "{prompt}" in arg:
                rendered_args.append(arg.replace("{prompt}", prompt))
            elif "{schema_file}" in arg and schema_file is not None:
                rendered_args.append(arg.replace("{schema_file}", str(schema_file)))
            else:
                rendered_args.append(arg)

        if not rendered_args or rendered_args[0] != "exec":
            rendered_args.insert(0, "exec")

        if self.config.model.strip() and not any(
            a in ("-m", "--model") or a.startswith("--model=") for a in rendered_args
        ):
            rendered_args.extend(["-m", self.config.model.strip()])

        if self.config.reasoning_effort.strip() and not any(
            "model_reasoning_effort" in a for a in rendered_args
        ):
            rendered_args.extend(["-c", f"model_reasoning_effort={self.config.reasoning_effort.strip()}"])

        if (
            self.config.use_output_schema
            and schema_file is not None
            and not any(a == "--output-schema" or a.startswith("--output-schema=") for a in rendered_args)
        ):
            rendered_args.extend(["--output-schema", str(schema_file)])

        if output_file is not None and not any(
            a in ("-o", "--output-last-message") or a.startswith("--output-last-message=")
            for a in rendered_args
        ):
            rendered_args.extend(["-o", str(output_file)])

        # 若使用 stdin 传入 prompt，确保位置参数 `-` 位于末尾或存在
        if not uses_prompt_placeholder and "-" not in rendered_args:
            rendered_args.append("-")

        stdin_payload = None if uses_prompt_placeholder else prompt
        return [executable, *rendered_args], stdin_payload

    def _invoke_once(self, prompt: str, schema_dict: dict[str, Any] | None = None) -> str:
        executable = self._resolve_executable()
        needs_prompt_file = any("{prompt_file}" in arg for arg in self.config.args_template)
        schema_path: Path | None = None
        output_path: Path | None = None
        prompt_path: Path | None = None

        try:
            if self.config.use_output_schema and schema_dict is not None:
                strict_schema = normalize_openai_strict_schema(schema_dict)
                with tempfile.NamedTemporaryFile(
                    mode="w", suffix=".schema.json", encoding="utf-8", delete=False
                ) as sf:
                    json.dump(strict_schema, sf, ensure_ascii=False, indent=2)
                    schema_path = Path(sf.name)

            with tempfile.NamedTemporaryFile(
                mode="w", suffix=".codex_last.txt", encoding="utf-8", delete=False
            ) as of:
                output_path = Path(of.name)

            if needs_prompt_file:
                with tempfile.NamedTemporaryFile(
                    mode="w", suffix=".prompt.txt", encoding="utf-8", delete=False
                ) as pf:
                    pf.write(prompt)
                    prompt_path = Path(pf.name)

            cmd, stdin_payload = self._build_command(
                executable,
                prompt,
                schema_file=schema_path,
                output_file=output_path,
                prompt_file=prompt_path,
            )
            proc = self._run_subprocess(cmd, stdin_payload=stdin_payload, prompt_for_log=prompt)

            # 优先读取 `-o` 输出的最终干净消息，避免 stdout 中混杂进度文本
            if output_path is not None and output_path.is_file():
                last_msg = output_path.read_text(encoding="utf-8", errors="replace").strip()
                if last_msg:
                    return last_msg
            return proc.stdout or ""
        finally:
            for tmp in (schema_path, output_path, prompt_path):
                if tmp is not None and tmp.exists():
                    try:
                        tmp.unlink()
                    except OSError:
                        pass


def create_ai_runner(
    ai_config: AiConfig,
    *,
    provider_override: AiProvider | None = None,
    log_dir: Path | None = None,
) -> BaseCliRunner:
    """工厂方法：按配置创建对应 AI CLI 调用器。"""
    target: AiProvider = provider_override or ai_config.provider
    if target == "agy":
        return AgyCliRunner(ai_config.agy, log_dir=log_dir)
    if target == "cursor":
        return CursorCliRunner(ai_config.cursor, log_dir=log_dir)
    if target == "codex":
        return CodexCliRunner(ai_config.codex, log_dir=log_dir)
    raise ValueError(f"不支持的 AI CLI 引擎: {target!r}")


# ============================================================
# 交互式安装、账号登录引导与连通性自检
# ============================================================


class _PingResult(BaseModel):
    ok: bool


def test_provider_connection(
    provider: AiProvider,
    ai_config: AiConfig,
) -> tuple[bool, str, bool]:
    """执行一次极简连通性测试，验证 CLI 已安装、已登录且能正常返回 JSON。

    返回 `(success, message, is_auth_error)`。
    """
    status = detect_provider(provider, ai_config)
    if not status.installed:
        return False, f"尚未安装 {status.label}（{status.hint}）", False

    # 拷贝一份短超时、不重试的配置做快速自检
    probe_cfg = ai_config.model_copy(deep=True)
    p_cfg = probe_cfg.get_provider_config(provider)
    p_cfg.timeout_seconds = min(p_cfg.timeout_seconds, 60)
    p_cfg.max_retries = 0

    runner = create_ai_runner(probe_cfg, provider_override=provider)
    try:
        res = runner.generate_structured(
            '请仅返回如下 JSON 对象，不要包含任何其他说明文字：{"ok": true}',
            _PingResult,
        )
        if res.ok:
            return True, f"{status.label} 连通性测试通过（可执行文件：{status.executable}）", False
        return True, f"{status.label} 响应正常（ok={res.ok}）", False
    except AiRunnerError as exc:
        return False, str(exc), exc.is_auth_error


def login_provider_interactive(
    console: Console,
    provider: AiProvider,
    ai_config: AiConfig,
) -> bool:
    """交互式拉起对应 CLI 的官方账号登录命令。"""
    refresh_process_path()
    status = detect_provider(provider, ai_config)
    spec = get_provider_spec(provider)
    if not status.installed:
        console.print(f"[red]未检测到 {spec.label}，请先完成安装再登录。[/red]")
        return False

    cmd = wrap_executable_command(status.executable, list(spec.login_args))
    console.print(
        Panel(
            f"即将启动 [bold cyan]{spec.label}[/bold cyan] 账号登录：\n"
            f"• 执行命令：[bold]{spec.login_display_cmd}[/bold]\n"
            "• 通常会自动打开浏览器或输出授权链接，请按终端提示完成账号登录。",
            title="AI CLI 账号登录",
            border_style="cyan",
        )
    )
    try:
        proc = subprocess.run(cmd, check=False)
        if proc.returncode == 0:
            console.print(f"[bold green]✓ {spec.label} 登录流程已结束。[/bold green]")
            return True
        console.print(
            f"[yellow]⚠ 登录命令退出码为 {proc.returncode}。如已完成浏览器授权可进行连通性测试验证，或手动执行 `{spec.login_display_cmd}`。[/yellow]"
        )
        return False
    except OSError as exc:
        console.print(f"[red]启动登录命令失败：{exc}[/red]")
        return False


def _run_live_install_command(console: Console, cmd: list[str], display_cmd: str) -> bool:
    """实时回显安装命令执行过程。"""
    console.print(f"[cyan]>>> 正在执行：{display_cmd}[/cyan]")
    try:
        proc = subprocess.run(cmd, check=False)
        return proc.returncode == 0
    except OSError as exc:
        console.print(f"[red]启动安装命令失败：{exc}[/red]")
        return False


def install_provider_interactive(
    console: Console,
    provider: AiProvider,
    ai_config: AiConfig,
    *,
    prompt_login_after: bool = True,
) -> bool:
    """检测到未安装 CLI 时，确认后一键下载安装，并自动刷新 PATH 与引导账号登录。"""
    spec = get_provider_spec(provider)

    if spec.install_mode == "manual":
        agy_bin_name = "agy.exe" if sys.platform == "win32" else "agy"
        console.print(
            Panel(
                f"[bold]{spec.label}[/bold] 暂不支持通用脚本自动下载。\n\n"
                "请按以下方式准备环境：\n"
                "1. 安装 Antigravity / agy CLI 并确认 `agy` 已加入系统 PATH；\n"
                f"2. 或者在「AI 引擎高级设置」中直接指定 `{agy_bin_name}` 的完整路径；\n"
                "3. 如果你平时用 Cursor 或 Codex，也可以直接切换到 Cursor CLI / Codex CLI。",
                title="安装指引 - agy CLI",
                border_style="yellow",
            )
        )
        return False

    if spec.install_mode == "powershell_script":
        install_cmd = _cursor_install_command()
        console.print(
            Panel(
                f"准备为你下载并安装 [bold cyan]{spec.label}[/bold cyan]（独立的 Cursor 命令行 Agent，不会影响桌面端 Cursor IDE）。\n\n"
                f"将执行官方安装命令：\n  [bold green]{install_cmd}[/bold green]\n\n"
                "[dim]提示：下载依赖外网访问；若处于公司内网，请确认终端代理已开启。[/dim]",
                title="一键安装 Cursor CLI",
                border_style="cyan",
            )
        )
        if not Confirm.ask("是否立即开始自动下载并安装 Cursor CLI？", default=True):
            console.print("[dim]已取消自动安装。后续可随时手动执行上述命令。[/dim]")
            return False

        if sys.platform == "win32":
            shell_exe = shutil.which("pwsh") or shutil.which("powershell") or "powershell"
            ok = _run_live_install_command(
                console,
                [shell_exe, "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", install_cmd],
                install_cmd,
            )
        else:
            bash_exe = shutil.which("bash") or "/bin/bash"
            ok = _run_live_install_command(console, [bash_exe, "-c", install_cmd], install_cmd)
    elif spec.install_mode == "npm_global":
        refresh_process_path()
        npm_exe = resolve_command_executable("npm")
        if not npm_exe:
            console.print(
                Panel(
                    f"安装 [bold cyan]{spec.label}[/bold cyan] 需要先具备 Node.js（`npm`）环境，当前未检测到 `npm`。",
                    title="缺少前置依赖：Node.js / npm",
                    border_style="yellow",
                )
            )
            winget_exe = resolve_command_executable("winget") if sys.platform == "win32" else None
            brew_exe = resolve_command_executable("brew") if sys.platform == "darwin" else None
            if winget_exe and Confirm.ask(
                "检测到系统有 winget，是否自动安装 Node.js LTS（`winget install -e --id OpenJS.NodeJS.LTS`）？",
                default=True,
            ):
                node_ok = _run_live_install_command(
                    console,
                    [
                        winget_exe,
                        "install",
                        "-e",
                        "--id",
                        "OpenJS.NodeJS.LTS",
                        "--accept-package-agreements",
                        "--accept-source-agreements",
                    ],
                    "winget install -e --id OpenJS.NodeJS.LTS",
                )
                refresh_process_path()
                npm_exe = resolve_command_executable("npm")
                if not node_ok or not npm_exe:
                    console.print(
                        "[yellow]⚠ Node.js 安装尚未在当前窗口生效或失败，请重启工具后重试，或手动前往 https://nodejs.org/ 安装。[/yellow]"
                    )
                    return False
            elif brew_exe and Confirm.ask(
                "检测到系统有 Homebrew，是否自动安装 Node.js（`brew install node`）？",
                default=True,
            ):
                node_ok = _run_live_install_command(
                    console,
                    [brew_exe, "install", "node"],
                    "brew install node",
                )
                refresh_process_path()
                npm_exe = resolve_command_executable("npm")
                if not node_ok or not npm_exe:
                    console.print(
                        "[yellow]⚠ Node.js 安装尚未生效或失败，请重启终端后重试，或手动前往 https://nodejs.org/ 安装。[/yellow]"
                    )
                    return False
            else:
                if Confirm.ask("是否在浏览器打开 Node.js 官网下载页（https://nodejs.org/）？", default=True):
                    try:
                        webbrowser.open("https://nodejs.org/")
                    except Exception:
                        pass
                console.print(
                    "[dim]安装完 Node.js 后重新打开本工具，即可自动执行 `npm install -g @openai/codex`。[/dim]"
                )
                return False

        console.print(
            Panel(
                f"准备为你下载并安装 [bold cyan]{spec.label}[/bold cyan]。\n\n"
                f"将执行官方安装命令：\n  [bold green]{spec.install_display_cmd}[/bold green]\n\n"
                "[dim]提示：若下载缓慢或超时，可检查公司代理或 npm 镜像源设置。[/dim]",
                title="一键安装 Codex CLI",
                border_style="cyan",
            )
        )
        if not Confirm.ask("是否立即开始自动下载并安装 Codex CLI？", default=True):
            console.print("[dim]已取消自动安装。后续可随时手动执行上述命令。[/dim]")
            return False

        cmd = wrap_executable_command(npm_exe, ["install", "-g", "@openai/codex"])
        ok = _run_live_install_command(console, cmd, spec.install_display_cmd)
    else:
        return False

    # 安装后刷新当前进程 PATH 并二次探测
    refresh_process_path()
    status = detect_provider(provider, ai_config)
    if ok and status.installed:
        console.print(
            f"[bold green]✓ {spec.label} 安装成功！[/bold green]（路径：{status.executable}）"
        )
        if prompt_login_after:
            if Confirm.ask(f"现在立即启动 {spec.label} 账号登录吗？（推荐，将打开浏览器授权）", default=True):
                login_provider_interactive(console, provider, ai_config)
        return True

    if status.installed:
        console.print(
            f"[green]✓ 已检测到 {spec.label}（{status.executable}），但安装命令返回非零状态，请确认可用。[/green]"
        )
        return True

    launcher_name = "点我启动助手.command" if sys.platform == "darwin" else "点我启动助手.bat"
    console.print(
        Panel(
            f"[bold red]未能自动完成 {spec.label} 安装或暂未在 PATH 中检测到可执行文件。[/bold red]\n\n"
            "常见排查与手动安装方式：\n"
            f"1. 手动在新终端执行：[bold]{spec.install_display_cmd}[/bold]\n"
            "2. 如在公司内网，请确认 HTTP/HTTPS 代理已配置；\n"
            f"3. 若安装程序已成功但尚未写入当前窗口，重新双击 `{launcher_name}` 即可生效。",
            title="安装未完成",
            border_style="red",
        )
    )
    return False
