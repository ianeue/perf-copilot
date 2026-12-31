"""配置加载、路径解析与敏感信息管理模块。"""

from __future__ import annotations

import calendar
import json
import os
import re
import shlex
from datetime import date, datetime
from pathlib import Path
from typing import Any, Literal
from urllib.parse import urlparse

import yaml
from dotenv import load_dotenv
from pydantic import BaseModel, Field, field_validator, model_validator

MONTH_PATTERN = re.compile(r"^\d{4}-(0[1-9]|1[0-2])$")
DATE_PATTERN = re.compile(r"^\d{4}-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$")
_POSIX_SHELL_UNESCAPE_RE = re.compile(r"\\([ \t()\[\]&'\"\\;~$#*?<>|`!])")


def clean_path_input(raw: str, *, posix: bool | None = None) -> str:
    """清理终端输入的路径（兼容 Windows 拖入带引号与 macOS 访达拖入带反斜杠转义空格）。"""
    cleaned = (raw or "").strip()
    if not cleaned:
        return ""
    if len(cleaned) >= 2 and cleaned[0] == cleaned[-1] and cleaned[0] in ('"', "'"):
        return cleaned[1:-1].strip()

    is_posix = (os.name != "nt") if posix is None else posix
    if is_posix and "\\" in cleaned:
        try:
            tokens = shlex.split(cleaned, posix=True)
            if len(tokens) == 1:
                return tokens[0].strip()
        except ValueError:
            pass
        return _POSIX_SHELL_UNESCAPE_RE.sub(r"\1", cleaned).strip()
    return cleaned


def validate_date_str(raw: str) -> date:
    """校验 YYYY-MM-DD 格式日期字符串并返回 date 对象。"""
    cleaned = raw.strip()
    if not DATE_PATTERN.match(cleaned):
        raise ValueError(f"日期格式无效: {raw!r}，请使用 YYYY-MM-DD 格式（例如 2026-12-01）")
    try:
        return datetime.strptime(cleaned, "%Y-%m-%d").date()
    except ValueError as exc:
        raise ValueError(f"日期无效: {raw!r}") from exc


def get_months_between(start_date: date, end_date: date) -> list[str]:
    """返回覆盖 [start_date, end_date] 的所有 YYYY-MM 月份列表（升序）。"""
    if end_date < start_date:
        raise ValueError(f"结束日期 {end_date.isoformat()} 不能早于开始日期 {start_date.isoformat()}")
    months: list[str] = []
    y, m = start_date.year, start_date.month
    while (y, m) <= (end_date.year, end_date.month):
        months.append(f"{y:04d}-{m:02d}")
        if m == 12:
            y += 1
            m = 1
        else:
            m += 1
    return months


def infer_project_name_from_repo(repo_name: str, repo_path: str = "") -> str:
    """当仓库未显式配置 project_name 时，根据仓库名/路径智能推断部门项目名。"""
    combined = f"{repo_name} {repo_path}".upper()
    if "WMS" in combined:
        return "WMS"
    if "MES" in combined:
        return "MES"
    if "QMS" in combined:
        return "QMS"
    if "LIS" in combined:
        return "LIS"
    if "CRM" in combined:
        return "销售后台、CRM"
    if "ERP" in combined:
        if "国际" in combined or "INTL" in combined or "OVERSEA" in combined:
            return "国际ERP系统"
        if "普利泰" in combined or "PLT" in combined:
            return "普利泰ERP"
        if "深圳" in combined or "SZ" in combined:
            return "ERP项目"
        if "斯马特" in combined:
            return "斯马特ERP"
        return "成都诊断ERP"
    return repo_name.strip() or "MES"


def validate_month_str(month: str) -> str:
    """校验 YYYY-MM 格式月份字符串。"""
    cleaned = month.strip()
    if not MONTH_PATTERN.match(cleaned):
        raise ValueError(f"月份格式无效: {month!r}，请使用 YYYY-MM 格式（例如 2026-12）")
    return cleaned


def get_current_month(today: date | None = None) -> str:
    """获取当前月份 YYYY-MM。"""
    d = today or date.today()
    return f"{d.year:04d}-{d.month:02d}"


def get_next_month(month: str) -> str:
    """给定 YYYY-MM，返回下个月 YYYY-MM。"""
    validate_month_str(month)
    year, mon = map(int, month.split("-"))
    if mon == 12:
        return f"{year + 1:04d}-01"
    return f"{year:04d}-{mon + 1:02d}"


def get_prev_month(month: str) -> str:
    """给定 YYYY-MM，返回上个月 YYYY-MM。"""
    validate_month_str(month)
    year, mon = map(int, month.split("-"))
    if mon == 1:
        return f"{year - 1:04d}-12"
    return f"{year:04d}-{mon - 1:02d}"


def get_month_date_range(month: str) -> tuple[str, str]:
    """返回某月的起止时间字符串（供 git log --since / --until 使用）。"""
    validate_month_str(month)
    year, mon = map(int, month.split("-"))
    last_day = calendar.monthrange(year, mon)[1]
    return f"{year:04d}-{mon:02d}-01 00:00:00", f"{year:04d}-{mon:02d}-{last_day:02d} 23:59:59"


WorklogRole = Literal["dev", "qa", "pm"]
RepoRole = Literal["inherit", "dev", "qa", "pm"]
AttendanceSource = Literal["api", "file"]

WORKLOG_ROLE_LABELS: dict[str, str] = {
    "dev": "研发",
    "qa": "测试",
    "pm": "产品/需求",
    "inherit": "继承全局",
}

ATTENDANCE_SOURCE_LABELS: dict[str, str] = {
    "api": "公司小程序",
    "file": "本地打卡文件",
}


class RepoConfig(BaseModel):
    """单个代码仓库配置（支持本地项目目录/多子仓库父目录 与 远程 Git 仓库）。"""

    type: Literal["local", "remote"] = "local"
    path: str = ""
    url: str = ""
    name: str = ""
    project_name: str = ""
    role: RepoRole = "inherit"
    branch: str = ""
    scan_all_branches: bool = True
    include_merges: bool = False
    auto_fetch: bool = False
    discover_subrepos: Literal["auto", "always", "never"] = "auto"
    max_depth: int = Field(default=2, ge=1, le=5)
    auth_env_prefix: str = "GIT_HTTP_"
    ssl_verify: bool = True

    @field_validator("discover_subrepos", mode="before")
    @classmethod
    def _normalize_discover_subrepos(cls, v: object) -> str:
        if isinstance(v, bool):
            return "always" if v else "never"
        val = str(v).strip().lower()
        if val in ("auto", "always", "never"):
            return val
        raise ValueError(f"discover_subrepos 无效: {v!r}（支持 auto / always / never 或 true / false）")

    @model_validator(mode="after")
    def _validate_source(self) -> "RepoConfig":
        if self.type == "local":
            if not self.path.strip():
                raise ValueError("type=local 的仓库必须配置 path（本地目录路径）")
        elif self.type == "remote":
            raw_url = self.url.strip()
            if not raw_url:
                raise ValueError("type=remote 的仓库必须配置 url（远程 Git 地址）")
            parsed = urlparse(raw_url)
            if parsed.scheme in ("http", "https") and parsed.password is not None:
                raise ValueError(
                    "安全拦截：禁止在 config.yaml 的仓库 url 中硬编码明文密码！"
                    "请移除 URL 中的密码，并在 .env 中配置 GIT_HTTP_USERNAME / GIT_HTTP_PASSWORD。"
                )
        return self

    def display_name(self, resolved_path: Path | None = None) -> str:
        if self.name.strip():
            return self.name.strip()
        if self.type == "remote":
            tail = self.url.rstrip("/").rsplit("/", 1)[-1].rsplit(":", 1)[-1]
            return tail[:-4] if tail.endswith(".git") else (tail or "remote-repo")
        if resolved_path is not None:
            return resolved_path.name
        return Path(self.path).name or "local-repo"

    def effective_project_name(self, resolved_path: Path | None = None) -> str:
        """返回该仓库对应的工作日志项目名称（优先显式配置，其次按仓库名/路径推断）。"""
        if self.project_name.strip():
            return self.project_name.strip()
        disp = self.display_name(resolved_path)
        loc = str(resolved_path) if resolved_path is not None else (self.path or self.url)
        return infer_project_name_from_repo(disp, loc)

    def effective_role(self, default_role: WorklogRole = "dev") -> WorklogRole:
        """返回该仓库对应的工作日志岗位角色（inherit 时继承全局默认角色）。"""
        if self.role == "inherit":
            return default_role
        return self.role


class GitConfig(BaseModel):
    """Git 提交扫描配置。"""

    repos: list[RepoConfig] = Field(default_factory=list)
    authors: list[str] = Field(default_factory=list)
    cache_dir: str = ".cache/repos"
    max_commits_per_repo: int = Field(default=200, ge=1, le=2000)
    include_diff_stat: bool = True
    plan_lookback_days: int = Field(default=45, ge=7, le=365)


class NotesConfig(BaseModel):
    """手动补充笔记配置。"""

    path: str = "notes.md"


AiProvider = Literal["agy", "cursor", "codex"]


class AgyConfig(BaseModel):
    """本地 agy CLI 调用配置。"""

    command: str = "agy"
    args_template: list[str] = Field(
        default_factory=lambda: [
            "--input-format",
            "stream-json",
            "--output-format",
            "stream-json",
            "--disable-slash-commands",
        ]
    )
    model: str = ""
    effort: str = ""
    use_json_schema: bool = True
    timeout_seconds: int = Field(default=180, ge=10, le=900)
    max_retries: int = Field(default=2, ge=0, le=5)


class CursorConfig(BaseModel):
    """本地 Cursor CLI (cursor-agent / agent) 调用配置。"""

    # 留空时自动探测 cursor-agent / agent（绝不误用桌面端编辑器命令 cursor）
    command: str = ""
    args_template: list[str] = Field(
        default_factory=lambda: [
            "-p",
            "--output-format",
            "json",
        ]
    )
    model: str = ""
    timeout_seconds: int = Field(default=180, ge=10, le=900)
    max_retries: int = Field(default=2, ge=0, le=5)


class CodexConfig(BaseModel):
    """本地 OpenAI Codex CLI (codex exec) 调用配置。"""

    command: str = "codex"
    args_template: list[str] = Field(
        default_factory=lambda: [
            "exec",
            "-",
            "--skip-git-repo-check",
        ]
    )
    model: str = ""
    reasoning_effort: str = ""
    use_output_schema: bool = True
    timeout_seconds: int = Field(default=180, ge=10, le=900)
    max_retries: int = Field(default=2, ge=0, le=5)


class AiConfig(BaseModel):
    """多 AI CLI 引擎统一配置（支持 agy / cursor / codex 自由切换）。"""

    provider: AiProvider = "agy"
    agy: AgyConfig = Field(default_factory=AgyConfig)
    cursor: CursorConfig = Field(default_factory=CursorConfig)
    codex: CodexConfig = Field(default_factory=CodexConfig)

    def get_provider_config(self, provider: AiProvider | None = None) -> AgyConfig | CursorConfig | CodexConfig:
        target = provider or self.provider
        if target == "agy":
            return self.agy
        if target == "cursor":
            return self.cursor
        if target == "codex":
            return self.codex
        raise ValueError(f"不支持的 AI CLI 引擎: {target!r}")


class EndpointConfig(BaseModel):
    """单个 HTTP 接口定义。"""

    method: Literal["GET", "POST", "PUT", "PATCH"] = "GET"
    path: str
    query_template: dict[str, str] = Field(default_factory=dict)
    body_template: dict[str, Any] = Field(default_factory=dict)

    @field_validator("method", mode="before")
    @classmethod
    def _upper_method(cls, v: str) -> str:
        return str(v).strip().upper()


class ApiEndpointsConfig(BaseModel):
    """小程序后端接口集合（仅允许读取接口和保存草稿接口）。"""

    list_forms: EndpointConfig = Field(
        default_factory=lambda: EndpointConfig(method="GET", path="/api/perf/forms")
    )
    get_form_detail: EndpointConfig = Field(
        default_factory=lambda: EndpointConfig(method="GET", path="/api/perf/forms/{form_id}")
    )
    save_review_draft: EndpointConfig = Field(
        default_factory=lambda: EndpointConfig(method="POST", path="/api/perf/review/draft")
    )
    save_plan_draft: EndpointConfig = Field(
        default_factory=lambda: EndpointConfig(method="POST", path="/api/perf/plan/draft")
    )
    attendance_records: EndpointConfig = Field(
        default_factory=lambda: EndpointConfig(method="POST", path="")
    )


class ApiConfig(BaseModel):
    """小程序后端 API 适配配置。"""

    base_url: str = "https://perf-api.your-company.internal"
    timeout_seconds: int = Field(default=20, ge=3, le=120)
    verify_ssl: bool = True
    mock_dir: str = "mock"
    token_header: str = ""
    token_prefix: str | None = None
    default_headers: dict[str, str] = Field(default_factory=dict)
    endpoints: ApiEndpointsConfig = Field(default_factory=ApiEndpointsConfig)
    forbidden_path_keywords: list[str] = Field(
        default_factory=lambda: [
            "submit",
            "approve",
            "approval",
            "confirm",
            "finalize",
            "publish",
            "audit",
            "commit",
        ]
    )


class OutputConfig(BaseModel):
    """本地草稿与预览归档目录配置。"""

    dir: str = "output"


class WecomFieldConfig(BaseModel):
    """企业微信智能表格「工作日志表」5 个可写列的 field_id（公式列自动跳过）。"""

    project_field_id: str = "fQs2hW"
    task_field_id: str = "fwsQGy"
    start_time_field_id: str = "fuYBzw"
    end_time_field_id: str = "fYJEgc"
    person_field_id: str = "fmNv5O"


class WecomSmartsheetConfig(BaseModel):
    """企业微信智能表格「工作日志表」Webhook 对接配置（仅允许 add_records 新增行）。"""

    timeout_seconds: int = Field(default=20, ge=5, le=120)
    verify_ssl: bool = True
    batch_size: int = Field(default=200, ge=1, le=500)
    batch_interval_seconds: float = Field(default=0.5, ge=0.0, le=10.0)
    fields: WecomFieldConfig = Field(default_factory=WecomFieldConfig)
    project_record_map: dict[str, str] = Field(default_factory=dict)


class WorklogConfig(BaseModel):
    """每日工作日志补写/生成配置（对齐信息技术部项目管理工作日志表）。"""

    employee_name: str = ""
    default_project: str = ""
    role: WorklogRole = "dev"
    standard_start: str = "08:40"
    standard_end: str = "17:30"
    early_grace_end: str = "08:45"
    normal_end_grace: str = "18:15"
    overtime_round_minutes: int = Field(default=30, ge=5, le=60)
    split_strategy: Literal["by_day_project", "single_per_day"] = "by_day_project"
    style: Literal["concise", "balanced"] = "concise"
    attendance_source: AttendanceSource = "api"
    attendance_file: str = ""
    attendance_user: str = ""
    zentao_file: str = ""
    zentao_user: str = ""
    max_days_per_ai_batch: int = Field(default=15, ge=5, le=40)
    wecom: WecomSmartsheetConfig = Field(default_factory=WecomSmartsheetConfig)

    @model_validator(mode="before")
    @classmethod
    def _migrate_legacy_attendance_source(cls, data: object) -> object:
        """向后兼容旧版仅配置了 attendance_file 但未写 attendance_source 的 config.yaml。"""
        if not isinstance(data, dict):
            return data
        if "attendance_source" not in data and str(data.get("attendance_file", "") or "").strip():
            copied = dict(data)
            copied["attendance_source"] = "file"
            return copied
        return data


class WecomSecrets(BaseModel):
    """企业微信智能表格 Webhook 凭证（仅从 .env / 环境变量加载，绝不写入 config.yaml）。"""

    webhook_url: str = ""

    def has_webhook_url(self) -> bool:
        return bool(self.webhook_url.strip())

    def is_ready(self) -> bool:
        return self.has_webhook_url()


class ApiSecrets(BaseModel):
    """仅从 .env / 环境变量加载的敏感鉴权配置（绝不硬编码或写入 config.yaml）。"""

    base_url_override: str = ""
    token: str = ""
    token_header: str = "Authorization"
    token_prefix: str = "Bearer "
    cookie: str = ""
    extra_headers: dict[str, str] = Field(default_factory=dict)

    def build_headers(self) -> dict[str, str]:
        """构建 HTTP 请求头（仅在内存中组装，不落盘）。"""
        headers: dict[str, str] = {
            "Accept": "application/json",
            "Content-Type": "application/json; charset=utf-8",
        }
        headers.update(self.extra_headers)
        if self.token:
            token_val = (
                self.token
                if (self.token_prefix and self.token.startswith(self.token_prefix))
                else f"{self.token_prefix}{self.token}"
            )
            headers[self.token_header] = token_val
        if self.cookie:
            headers["Cookie"] = self.cookie
        return headers

    def has_credentials(self) -> bool:
        return bool(self.token.strip() or self.cookie.strip())


class AppConfig(BaseModel):
    """应用总配置。"""

    configured: bool = False
    mode: Literal["mock", "real"] = "mock"
    git: GitConfig = Field(default_factory=GitConfig)
    notes: NotesConfig = Field(default_factory=NotesConfig)
    ai: AiConfig = Field(default_factory=AiConfig)
    api: ApiConfig = Field(default_factory=ApiConfig)
    output: OutputConfig = Field(default_factory=OutputConfig)
    worklog: WorklogConfig = Field(default_factory=WorklogConfig)

    # 运行时路径上下文（不参与 YAML 序列化，绝不泄漏敏感信息）
    base_dir: Path = Field(default_factory=lambda: Path.cwd(), exclude=True)
    config_path: Path = Field(default_factory=lambda: Path.cwd() / "config.yaml", exclude=True)
    secrets: ApiSecrets = Field(default_factory=ApiSecrets, exclude=True)
    wecom_secrets: WecomSecrets = Field(default_factory=WecomSecrets, exclude=True)

    @model_validator(mode="before")
    @classmethod
    def _migrate_legacy_agy_section(cls, data: object) -> object:
        """向后兼容旧版顶层 `agy:` 配置，自动合入 `ai.agy`。"""
        if not isinstance(data, dict):
            return data
        if "agy" not in data:
            return data
        copied = dict(data)
        legacy_agy = copied.pop("agy")
        if isinstance(legacy_agy, dict):
            ai_raw = copied.get("ai")
            if not isinstance(ai_raw, dict):
                copied["ai"] = {"provider": "agy", "agy": legacy_agy}
            else:
                ai_copy = dict(ai_raw)
                if "agy" not in ai_copy:
                    ai_copy["agy"] = legacy_agy
                copied["ai"] = ai_copy
        return copied

    @property
    def agy(self) -> AgyConfig:
        """向后兼容快捷属性，等价于 `config.ai.agy`。"""
        return self.ai.agy

    @agy.setter
    def agy(self, value: AgyConfig) -> None:
        self.ai.agy = value

    @property
    def env_file_path(self) -> Path:
        return self.base_dir / ".env"

    @property
    def needs_initial_setup(self) -> bool:
        return not self.configured

    def resolve_path(self, raw_path: str) -> Path:
        """将配置中的相对路径解析为基于项目根目录的绝对路径。"""
        p = Path(raw_path).expanduser()
        if p.is_absolute():
            return p.resolve()
        return (self.base_dir / p).resolve()

    @property
    def effective_api_base_url(self) -> str:
        url = self.secrets.base_url_override.strip() or self.api.base_url.strip()
        return url.rstrip("/")

    @property
    def mock_dir_path(self) -> Path:
        return self.resolve_path(self.api.mock_dir)

    @property
    def notes_file_path(self) -> Path:
        return self.resolve_path(self.notes.path)

    @property
    def output_dir_path(self) -> Path:
        return self.resolve_path(self.output.dir)

    @property
    def git_cache_dir_path(self) -> Path:
        return self.resolve_path(self.git.cache_dir)

    def get_git_credentials(self, env_prefix: str = "GIT_HTTP_") -> tuple[str, str]:
        """按前缀从环境变量（由 .env 加载）读取 Git HTTPS 账号密码。"""
        prefix = env_prefix.strip() or "GIT_HTTP_"
        username = os.getenv(f"{prefix}USERNAME", "").strip()
        password = os.getenv(f"{prefix}PASSWORD", "").strip()
        return username, password


def _load_secrets_from_env(
    env_file: Path | None = None,
    *,
    api_config: ApiConfig | None = None,
) -> ApiSecrets:
    """从 .env 文件与当前环境变量加载敏感配置，并与 config.yaml 中的非敏感协议头默认值合并。"""
    if env_file is not None and env_file.is_file():
        load_dotenv(dotenv_path=env_file, override=False, encoding="utf-8")

    extra_raw = os.getenv("PERF_API_EXTRA_HEADERS_JSON", "").strip()
    extra_headers: dict[str, str] = dict(api_config.default_headers) if api_config else {}
    if extra_raw:
        try:
            parsed = json.loads(extra_raw)
            if not isinstance(parsed, dict):
                raise ValueError("PERF_API_EXTRA_HEADERS_JSON 必须是 JSON 对象")
            extra_headers.update({str(k): str(v) for k, v in parsed.items()})
        except json.JSONDecodeError as exc:
            raise ValueError(f"PERF_API_EXTRA_HEADERS_JSON 解析失败: {exc}") from exc

    default_token_header = (
        api_config.token_header.strip()
        if (api_config and api_config.token_header.strip())
        else "Authorization"
    )
    default_token_prefix = (
        api_config.token_prefix
        if (api_config and api_config.token_prefix is not None)
        else "Bearer "
    )

    env_token_header = os.getenv("PERF_API_TOKEN_HEADER", "").strip()
    token_header = env_token_header or default_token_header
    token_prefix = (
        os.environ["PERF_API_TOKEN_PREFIX"]
        if "PERF_API_TOKEN_PREFIX" in os.environ
        else default_token_prefix
    )

    return ApiSecrets(
        base_url_override=os.getenv("PERF_API_BASE_URL", "").strip(),
        token=os.getenv("PERF_API_TOKEN", "").strip(),
        token_header=token_header,
        token_prefix=token_prefix,
        cookie=os.getenv("PERF_API_COOKIE", "").strip(),
        extra_headers=extra_headers,
    )


def _load_wecom_secrets_from_env(env_file: Path | None = None) -> WecomSecrets:
    """从 .env 与当前环境变量加载企业微信智能表格 Webhook 地址。"""
    if env_file is not None and env_file.is_file():
        load_dotenv(dotenv_path=env_file, override=False, encoding="utf-8")
    return WecomSecrets(
        webhook_url=os.getenv("WECOM_WEBHOOK_URL", "").strip(),
    )


def mask_secret(value: str) -> str:
    """对敏感凭证进行脱敏展示，绝不在终端明文打印完整密码或 Token。"""
    cleaned = value.strip()
    if not cleaned:
        return "未配置"
    if len(cleaned) <= 6:
        return "*" * len(cleaned)
    return f"{cleaned[:3]}{'*' * min(8, len(cleaned) - 5)}{cleaned[-2:]}"


def _format_env_value(value: str) -> str:
    """安全格式化 .env 值（保留尾随空格如 'Bearer '，转义引号与换行）。"""
    safe_val = value.replace("\r", "").replace("\n", "")
    if not safe_val:
        return ""
    needs_quotes = (
        safe_val != safe_val.strip()
        or any(ch in safe_val for ch in (" ", "#", '"', "'", "="))
    )
    if needs_quotes:
        escaped = safe_val.replace("\\", "\\\\").replace('"', '\\"')
        return f'"{escaped}"'
    return safe_val


def update_env_file(env_path: Path, updates: dict[str, str]) -> Path:
    """安全更新或创建 .env 文件（仅更新指定键，保留其余注释与配置，并同步当前进程环境变量）。"""
    existing_lines: list[str] = []
    if env_path.is_file():
        existing_lines = env_path.read_text(encoding="utf-8").splitlines()
    else:
        existing_lines = [
            "# perf-copilot 敏感鉴权配置（由交互式配置向导自动维护，已加入 .gitignore）",
            "",
        ]

    remaining = dict(updates)
    new_lines: list[str] = []
    key_line_re = re.compile(r"^\s*([A-Za-z_][A-Za-z0-9_]*)\s*=")

    for line in existing_lines:
        m = key_line_re.match(line)
        if m and m.group(1) in remaining:
            key = m.group(1)
            val = remaining.pop(key)
            new_lines.append(f"{key}={_format_env_value(val)}")
        else:
            new_lines.append(line)

    if remaining:
        if new_lines and new_lines[-1].strip():
            new_lines.append("")
        for key, val in remaining.items():
            new_lines.append(f"{key}={_format_env_value(val)}")

    env_path.parent.mkdir(parents=True, exist_ok=True)
    env_path.write_text("\n".join(new_lines).rstrip("\n") + "\n", encoding="utf-8")

    # 立即同步到当前进程环境变量，无需重启程序
    for key, val in updates.items():
        os.environ[key] = val
    return env_path


def save_config(config: AppConfig) -> Path:
    """将非敏感配置安全持久化回 config.yaml（secrets / base_dir 均已标记 exclude=True，绝不落盘）。"""
    data = config.model_dump(mode="json")
    header = (
        "# ============================================================\n"
        "# perf-copilot 核心配置文件（由交互式配置向导维护，也可手动微调）\n"
        "# 注意：所有密码 / Token / Cookie 均存放在 .env，绝不会写入本文件\n"
        "# ============================================================\n\n"
    )
    yaml_body = yaml.safe_dump(
        data,
        allow_unicode=True,
        sort_keys=False,
        default_flow_style=False,
        indent=2,
    )
    config.config_path.write_text(header + yaml_body, encoding="utf-8")
    return config.config_path


def reload_secrets(config: AppConfig) -> ApiSecrets:
    """重新从 .env / 环境变量刷新内存中的敏感凭证（含小程序与企微）。"""
    if config.env_file_path.is_file():
        load_dotenv(dotenv_path=config.env_file_path, override=True, encoding="utf-8")
    config.secrets = _load_secrets_from_env(None, api_config=config.api)
    config.wecom_secrets = _load_wecom_secrets_from_env(None)
    return config.secrets


def load_config(config_path: str | Path | None = None) -> AppConfig:
    """加载并校验 config.yaml 与同级目录的 .env 文件。"""
    if config_path is None:
        # 优先使用当前目录，若不存在则回退到项目根目录（src 的上一级）
        candidate = Path.cwd() / "config.yaml"
        if not candidate.is_file():
            candidate = Path(__file__).resolve().parent.parent / "config.yaml"
        cfg_file = candidate.resolve()
    else:
        cfg_file = Path(config_path).expanduser().resolve()

    if not cfg_file.is_file():
        # 新克隆仓库首次启动时，自动从 config.example.yaml 初始化本地 config.yaml
        example_file = cfg_file.parent / "config.example.yaml"
        if cfg_file.name == "config.yaml" and example_file.is_file():
            cfg_file.write_text(example_file.read_text(encoding="utf-8"), encoding="utf-8")
        else:
            raise FileNotFoundError(f"未找到配置文件: {cfg_file}")

    base_dir = cfg_file.parent
    raw_text = cfg_file.read_text(encoding="utf-8")
    raw_data = yaml.safe_load(raw_text) or {}
    if not isinstance(raw_data, dict):
        raise ValueError(f"配置文件格式错误（根节点必须是映射对象）: {cfg_file}")

    config = AppConfig.model_validate(raw_data)
    secrets = _load_secrets_from_env(base_dir / ".env", api_config=config.api)
    wecom_secrets = _load_wecom_secrets_from_env(base_dir / ".env")
    config.base_dir = base_dir
    config.config_path = cfg_file
    config.secrets = secrets
    config.wecom_secrets = wecom_secrets
    return config
