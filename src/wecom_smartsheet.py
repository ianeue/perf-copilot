"""企业微信智能表格（Smartsheet）「工作日志表」Webhook 对接模块（极简免管理员版）。

【安全红线】
1. 仅支持智能表格「接收外部数据」Webhook（`/cgi-bin/wedoc/smartsheet/webhook?key=...`），
   且顶层请求体强白名单只允许包含 `add_records`（仅新增行，物理拦截 update/delete）。
2. 所有真实写入前必须先在本地生成脱敏预览 JSON 并显式传入 `confirmed=True`（由用户输入 `y` 确认）；
   支持 Dry-Run 仅预览（零网络请求）与单条首测（`limit=1`）。
3. Webhook 地址与个人企微 `user_id` 仅来自 `.env`，绝不写入 `config.yaml` 或预览文件。
4. 每批写入成功后即时持久化 `wecom_sync_state.json`，后续批量推送自动跳过已同步记录防重插。
"""

from __future__ import annotations

import json
import re
import time
from collections.abc import Callable
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlparse

import httpx
import yaml
from pydantic import BaseModel, Field

from src.config import AppConfig, clean_path_input
from src.worklog import WorklogDraft, WorklogEntry

# 东八区（Asia/Shanghai 永久 UTC+8，无夏令时；不依赖 Windows tzdata）
ASIA_SHANGHAI_TZ = timezone(timedelta(hours=8))

# 企微智能表格单次新增硬上限
MAX_RECORDS_PER_REQUEST = 500

WECOM_ERRCODE_HINTS: dict[int, str] = {
    40031: "人员字段无法匹配到本企业成员，请检查工作日志中的「人员」中文姓名是否与企微通讯录一致。",
    60020: "出口 IP 不在 Webhook 来源白名单中，请检查表格「接收外部数据」里的 IP 白名单设置。",
    840001: "Webhook 地址无效或已失效：请检查表格「接收外部数据」是否已点击保存并开启，确认 key 完整无截断且未被重新生成，然后重新粘贴配置。",
    851003: "无权写入该表格，请确认 Webhook 未被停用或重新生成。",
    2022004: "字段 ID 不存在，请核对「工作日志表」接收外部数据示例 JSON 中的 field_id。",
    2023010: "选项值不合法，请核对字段值格式。",
    45033: "触发企微频率限制，请稍后重试或适当调小 batch_size / 增大 batch_interval_seconds。",
}

_CN_DATETIME_RE = re.compile(
    r"^\s*(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*$"
)
_ISO_DATETIME_RE = re.compile(
    r"^\s*(\d{4})[-/](\d{1,2})[-/](\d{1,2})[\sT]+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*$"
)
_HHMM_ONLY_RE = re.compile(r"^\s*(\d{1,2}):(\d{2})(?::(\d{2}))?\s*$")


# ============================================================
# 异常与模型
# ============================================================


class WecomApiError(RuntimeError):
    """企业微信 Webhook 请求或业务错误。"""

    def __init__(
        self,
        message: str,
        *,
        errcode: int | None = None,
        errmsg: str = "",
        hint: str = "",
    ) -> None:
        self.errcode = errcode
        self.errmsg = errmsg
        self.hint = hint
        full = f"{message}\n排查建议：{hint}" if (hint and hint not in message) else message
        super().__init__(full)


class WecomUnsafeOperationError(WecomApiError):
    """安全红线拦截：非法 Webhook 地址或非 add_records 操作。"""


class WecomValidationError(ValueError):
    """推送前本地校验未通过（未发出任何网络请求）。"""

    def __init__(self, errors: list[str]) -> None:
        self.errors = errors
        super().__init__(
            "推送前本地校验未通过（未发起任何网络请求）：\n" + "\n".join(f"  - {e}" for e in errors)
        )


class SyncedSlotRecord(BaseModel):
    """单条已成功写入企微表的本地去重记录。"""

    slot_id: str
    record_id: str = ""
    work_date: str = ""
    project: str = ""
    project_record_id: str = ""
    synced_at: str = ""


class WecomSyncState(BaseModel):
    """单个工作日志周期目录的企微同步状态归档（防重复提交）。"""

    period_label: str = ""
    synced_slots: dict[str, SyncedSlotRecord] = Field(default_factory=dict)


class WecomPushResult(BaseModel):
    """工作日志推送（或 Dry-Run 预览）结果汇总。"""

    dry_run: bool
    requested_count: int
    pushed_count: int
    skipped_already_synced_count: int
    batch_count: int
    returned_record_ids: list[str] = Field(default_factory=list)
    preview_path: str = ""
    state_path: str = ""
    message: str = ""


# ============================================================
# 安全校验、脱敏与时间/映射解析工具
# ============================================================


def assert_safe_wecom_webhook_url(url: str) -> str:
    """校验智能表格 Webhook 地址格式合法（必须是 wedoc/smartsheet/webhook 且携带单个合法 key）。"""
    cleaned = (url or "").strip().strip('"').strip("'").strip()
    if not cleaned:
        raise WecomApiError("缺少企业微信智能表格 Webhook 地址（.env 中的 WECOM_WEBHOOK_URL）。")
    if cleaned.lower().count("http://") + cleaned.lower().count("https://") > 1:
        raise WecomUnsafeOperationError("安全拦截：Webhook 地址疑似重复粘贴了多次，请仅粘贴单个完整 URL。")
    if any(ch.isspace() for ch in cleaned):
        raise WecomUnsafeOperationError("安全拦截：Webhook 地址包含空格或换行，请核对后重新粘贴。")
    parsed = urlparse(cleaned)
    if parsed.scheme not in ("https", "http") or not parsed.netloc:
        raise WecomUnsafeOperationError(f"安全拦截：Webhook 地址格式非法（需为完整 https:// URL）：{cleaned!r}")
    if not parsed.path.rstrip("/").endswith("/cgi-bin/wedoc/smartsheet/webhook"):
        raise WecomUnsafeOperationError(
            f"安全红线拦截：Webhook 路径必须为 /cgi-bin/wedoc/smartsheet/webhook，当前为 {parsed.path!r}"
        )
    qs = parse_qs(parsed.query)
    key_vals = qs.get("key")
    if not key_vals or len(key_vals) != 1 or not key_vals[0].strip():
        raise WecomUnsafeOperationError("安全拦截：Webhook 地址缺少必需的单个 key 查询参数。")
    key = key_vals[0].strip()
    if not re.fullmatch(r"[A-Za-z0-9._-]+", key):
        raise WecomUnsafeOperationError(
            "安全拦截：Webhook 的 key 参数包含非法字符（可能重复粘贴或带入了多余文本），请重新复制完整地址。"
        )
    return cleaned


def assert_add_only_webhook_payload(body: dict[str, Any]) -> None:
    """强白名单校验：Webhook 请求体顶层只允许包含 `add_records`，严禁 update/delete。"""
    keys = set(body.keys())
    if keys != {"add_records"}:
        raise WecomUnsafeOperationError(
            f"安全红线拦截：Webhook 请求体仅允许包含 'add_records'，检测到非法字段：{sorted(keys)}"
        )


def mask_webhook_url(url: str) -> str:
    """对 Webhook 地址中的 key 参数进行脱敏展示，绝不在终端或预览文件输出明文 key。"""
    cleaned = (url or "").strip()
    if not cleaned:
        return "未配置"
    parsed = urlparse(cleaned)
    qs = parse_qs(parsed.query)
    key_vals = qs.get("key")
    if key_vals and key_vals[0]:
        k = key_vals[0]
        masked_k = f"{k[:4]}***{k[-4:]}" if len(k) > 10 else "***"
        return f"{parsed.scheme}://{parsed.netloc}{parsed.path}?key={masked_k}"
    return f"{parsed.scheme}://{parsed.netloc}{parsed.path}"


def get_wecom_error_hint(errcode: int | None, errmsg: str = "") -> str:
    if errcode is not None and errcode in WECOM_ERRCODE_HINTS:
        return WECOM_ERRCODE_HINTS[errcode]
    low = errmsg.lower()
    if "no authority" in low or "permission" in low:
        return WECOM_ERRCODE_HINTS[851003]
    if "not allow to access from your ip" in low:
        return WECOM_ERRCODE_HINTS[60020]
    return ""


def parse_worklog_datetime_to_ms(raw_text: str, *, fallback_date: str = "") -> int:
    """将工作日志时间文本解析为东八区（UTC+8）毫秒级 Unix 时间戳整数。"""
    text = (raw_text or "").strip()
    if not text:
        raise ValueError("日期时间为空")

    m = _CN_DATETIME_RE.match(text) or _ISO_DATETIME_RE.match(text)
    if m:
        year, mon, day = int(m.group(1)), int(m.group(2)), int(m.group(3))
        hour, minute = int(m.group(4)), int(m.group(5))
        second = int(m.group(6)) if m.group(6) else 0
        dt = datetime(year, mon, day, hour, minute, second, tzinfo=ASIA_SHANGHAI_TZ)
        return int(round(dt.timestamp() * 1000))

    m_hm = _HHMM_ONLY_RE.match(text)
    if m_hm and fallback_date.strip():
        parts = fallback_date.strip().split("-")
        if len(parts) == 3:
            year, mon, day = int(parts[0]), int(parts[1]), int(parts[2])
            hour, minute = int(m_hm.group(1)), int(m_hm.group(2))
            second = int(m_hm.group(3)) if m_hm.group(3) else 0
            dt = datetime(year, mon, day, hour, minute, second, tzinfo=ASIA_SHANGHAI_TZ)
            return int(round(dt.timestamp() * 1000))

    raise ValueError(f"无法解析日期时间格式: {raw_text!r}")


def parse_project_record_map_text(raw_text: str) -> dict[str, str]:
    """解析粘贴的 `项目名 -> record_id` 文本（支持 YAML / JSON / Markdown 表格 / 逐行 `项目: rXXX`）。"""
    text = (raw_text or "").strip()
    if not text:
        return {}

    fence_m = re.match(r"^```[a-zA-Z0-9_-]*\s*\n(.*?)\n```\s*$", text, re.S)
    if fence_m:
        text = fence_m.group(1).strip()

    try:
        loaded = yaml.safe_load(text)
        if isinstance(loaded, dict):
            if "project_record_map" in loaded and isinstance(loaded["project_record_map"], dict):
                loaded = loaded["project_record_map"]
            parsed_dict = {
                str(k).strip(): str(v).strip()
                for k, v in loaded.items()
                if str(k).strip() and str(v).strip() and not str(v).strip().startswith("{")
            }
            if parsed_dict:
                return parsed_dict
    except Exception:
        pass

    result: dict[str, str] = {}
    rid_re = re.compile(r"\b(r[A-Za-z0-9_-]{4,})\b")
    for line in text.splitlines():
        s = line.strip()
        if not s or s.startswith("#") or set(s.replace("|", "").replace("-", "").replace(":", "").strip()) == set():
            continue
        if "|" in s:
            cells = [c.strip().strip("`") for c in s.strip("|").split("|")]
            rid_cell = ""
            name_cells: list[str] = []
            for cell in cells:
                m_rid = rid_re.fullmatch(cell)
                if m_rid and not rid_cell:
                    rid_cell = m_rid.group(1)
                elif cell and cell not in ("项目", "项目名称", "目标", "record_id", "记录ID", "进行中", "已完成"):
                    name_cells.append(cell)
            if rid_cell and name_cells:
                for nc in name_cells:
                    if nc not in result:
                        result[nc] = rid_cell
            continue
        for sep in ("=", ":", "：", "\t"):
            if sep in s:
                left, right = s.split(sep, 1)
                k = left.strip().lstrip("-•* ").strip("\"'`")
                v = right.strip().strip("\"'`,")
                if k and v:
                    result[k] = v
                break
    return result


# ============================================================
# 字段校验与 Webhook add_records 请求体构造
# ============================================================


def resolve_project_record_id(project_name: str, project_record_map: dict[str, str]) -> str:
    """根据项目名查找「项目管理」子表的 record_id（精确匹配 + 去空格大小写兜底）。"""
    key = project_name.strip()
    if not key:
        return ""
    if key in project_record_map and project_record_map[key].strip():
        return project_record_map[key].strip()
    low = key.lower()
    for k, v in project_record_map.items():
        if k.strip().lower() == low and v.strip():
            return v.strip()
    return ""


def _resolve_person_name(entry: WorklogEntry, config: AppConfig) -> str:
    return (entry.person or config.worklog.employee_name or "").strip()


def validate_entries_for_wecom(
    entries: list[WorklogEntry],
    config: AppConfig,
) -> list[str]:
    """推送前全量本地校验：提前拦截缺失字段、未映射项目、缺失人员姓名与非法时间。"""
    errors: list[str] = []
    wcfg = config.worklog.wecom

    if not entries:
        errors.append("没有待写入的工作日志条目。")
        return errors

    missing_projects: list[str] = []
    for idx, entry in enumerate(entries, start=1):
        proj = entry.project.strip()
        if not proj:
            errors.append(f"第 {idx} 条（{entry.slot_id}）项目名为空。")
        elif not resolve_project_record_id(proj, wcfg.project_record_map):
            if proj not in missing_projects:
                missing_projects.append(proj)

        if not entry.task.strip():
            errors.append(f"第 {idx} 条（{entry.slot_id}）拆解任务为空。")

        if not _resolve_person_name(entry, config):
            errors.append(f"第 {idx} 条（{entry.slot_id}）人员姓名为空，请在 config.yaml 的 worklog.employee_name 中配置姓名。")

        try:
            s_ms = parse_worklog_datetime_to_ms(entry.start_time, fallback_date=entry.work_date)
            e_ms = parse_worklog_datetime_to_ms(entry.end_time, fallback_date=entry.work_date)
            if e_ms <= s_ms:
                errors.append(
                    f"第 {idx} 条（{entry.slot_id}）结束时间（{entry.end_time}）必须晚于开始时间（{entry.start_time}）。"
                )
        except ValueError as exc:
            errors.append(f"第 {idx} 条（{entry.slot_id}）时间解析失败：{exc}")

    if missing_projects:
        errors.append(
            f"以下项目尚未映射 record_id：{', '.join(missing_projects)}。"
            "请在「系统设置 → [6] 企微工作日志表配置」粘贴大圆提供的项目 record_id 映射。"
        )

    return errors


def build_add_record_values(
    entry: WorklogEntry,
    config: AppConfig,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """按智能表格 Webhook 示例 JSON 组装单条 5 列 values（人员列用中文姓名数组，跳过公式列）。"""
    wcfg = config.worklog.wecom
    f = wcfg.fields

    proj_rec_id = resolve_project_record_id(entry.project, wcfg.project_record_map)
    if not proj_rec_id:
        raise ValueError(f"项目 {entry.project!r} 未找到对应的「项目管理」子表 record_id")

    start_ms = parse_worklog_datetime_to_ms(entry.start_time, fallback_date=entry.work_date)
    end_ms = parse_worklog_datetime_to_ms(entry.end_time, fallback_date=entry.work_date)
    if end_ms <= start_ms:
        raise ValueError(f"条目标识 {entry.slot_id} 结束时间早于或等于开始时间")

    person_name = _resolve_person_name(entry, config)
    if not person_name:
        raise ValueError(f"条目标识 {entry.slot_id} 缺少人员姓名")

    api_values: dict[str, Any] = {
        f.project_field_id: [{"record_id": proj_rec_id}],
        f.task_field_id: entry.task.strip(),
        f.start_time_field_id: str(start_ms),
        f.end_time_field_id: str(end_ms),
        f.person_field_id: [person_name],
    }
    readable_values: dict[str, Any] = {
        "项目": f"{entry.project} (record_id={proj_rec_id})",
        "拆解任务": entry.task.strip(),
        "开始时间": f"{entry.start_time} -> {start_ms}",
        "结束时间": f"{entry.end_time} -> {end_ms}",
        "人员": person_name,
    }
    return api_values, readable_values


def build_add_records_request_body(
    entries: list[WorklogEntry],
    config: AppConfig,
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """构建单批 Webhook `{"add_records": [...]}` 请求体与可读对照预览。"""
    if not entries:
        raise ValueError("add_records 列表不能为空")
    if len(entries) > MAX_RECORDS_PER_REQUEST:
        raise ValueError(f"单次新增记录不能超过 {MAX_RECORDS_PER_REQUEST} 条，当前为 {len(entries)} 条")

    records: list[dict[str, Any]] = []
    readable_items: list[dict[str, Any]] = []
    for entry in entries:
        api_vals, read_vals = build_add_record_values(entry, config)
        records.append({"values": api_vals})
        readable_items.append(
            {
                "slot_id": entry.slot_id,
                "work_date": entry.work_date,
                "readable": read_vals,
                "api_values": api_vals,
            }
        )

    body = {"add_records": records}
    assert_add_only_webhook_payload(body)
    return body, readable_items


# ============================================================
# 本地草稿发现 & 同步去重状态
# ============================================================


def load_worklog_draft(json_path: Path) -> WorklogDraft:
    if not json_path.is_file():
        raise FileNotFoundError(f"工作日志 JSON 草稿不存在: {json_path}")
    return WorklogDraft.model_validate(json.loads(json_path.read_text(encoding="utf-8")))


def find_worklog_draft_files(output_root: Path) -> list[Path]:
    wl_root = output_root / "worklog"
    if not wl_root.is_dir():
        return []
    found = [p for p in wl_root.glob("*/worklog_*.json") if p.is_file()]
    found.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    return found


def resolve_worklog_draft_path(output_root: Path, target: str) -> Path:
    cleaned = clean_path_input(target)
    direct = Path(cleaned).expanduser()
    if direct.is_file():
        return direct.resolve()
    if direct.is_dir():
        cands = sorted(direct.glob("worklog_*.json"))
        if cands:
            return cands[0].resolve()
    candidate = output_root / "worklog" / cleaned / f"worklog_{cleaned}.json"
    if candidate.is_file():
        return candidate.resolve()
    raise FileNotFoundError(
        f"未找到对应的工作日志草稿：{target!r}（请提供 worklog_*.json 路径或周期名如 2026-12）"
    )


def get_sync_state_path(draft_dir: Path) -> Path:
    return draft_dir / "wecom_sync_state.json"


def load_sync_state(draft_dir: Path) -> WecomSyncState:
    state_path = get_sync_state_path(draft_dir)
    if not state_path.is_file():
        return WecomSyncState()
    try:
        return WecomSyncState.model_validate(json.loads(state_path.read_text(encoding="utf-8")))
    except Exception:
        return WecomSyncState()


def save_sync_state(draft_dir: Path, state: WecomSyncState) -> Path:
    draft_dir.mkdir(parents=True, exist_ok=True)
    state_path = get_sync_state_path(draft_dir)
    state_path.write_text(
        json.dumps(state.model_dump(mode="json"), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return state_path


def filter_unsynced_entries(
    entries: list[WorklogEntry],
    state: WecomSyncState,
) -> tuple[list[WorklogEntry], list[WorklogEntry]]:
    """拆分出 `(待同步条目, 已同步需跳过条目)`。"""
    pending: list[WorklogEntry] = []
    skipped: list[WorklogEntry] = []
    for e in entries:
        if e.slot_id in state.synced_slots:
            skipped.append(e)
        else:
            pending.append(e)
    return pending, skipped


# ============================================================
# 纯 Webhook HTTP 客户端与分批推送编排
# ============================================================


class WecomWebhookClient:
    """企业微信智能表格纯 Webhook 客户端：仅允许发送 `add_records` 新增行。"""

    def __init__(
        self,
        config: AppConfig,
        *,
        transport: httpx.BaseTransport | None = None,
        sleep_fn: Callable[[float], None] = time.sleep,
    ) -> None:
        self.config = config
        self._transport = transport
        self._sleep = sleep_fn

    def add_records(
        self,
        add_records: list[dict[str, Any]],
        *,
        confirmed: bool = False,
        webhook_url: str | None = None,
    ) -> dict[str, Any]:
        """向智能表格 Webhook 发送 `add_records`（需显式 confirmed=True）。"""
        if not confirmed:
            raise PermissionError(
                "安全拦截：调用企业微信智能表格 Webhook 新增记录前，必须先经用户预览并显式确认 (confirmed=True)。"
            )
        if not add_records:
            raise ValueError("待写入的 add_records 不能为空")
        if len(add_records) > MAX_RECORDS_PER_REQUEST:
            raise ValueError(f"单次 Webhook 写入最多支持 {MAX_RECORDS_PER_REQUEST} 条，当前为 {len(add_records)} 条")

        eff_url = assert_safe_wecom_webhook_url(webhook_url or self.config.wecom_secrets.webhook_url)
        body = {"add_records": add_records}
        assert_add_only_webhook_payload(body)

        wcfg = self.config.worklog.wecom
        kwargs: dict[str, Any] = {
            "timeout": wcfg.timeout_seconds,
            "verify": wcfg.verify_ssl,
            "headers": {
                "Accept": "application/json",
                "Content-Type": "application/json; charset=utf-8",
            },
        }
        if self._transport is not None:
            kwargs["transport"] = self._transport

        try:
            with httpx.Client(**kwargs) as client:
                resp = client.post(eff_url, json=body)
                resp.raise_for_status()
                payload = resp.json()
        except httpx.HTTPError as exc:
            raise WecomApiError(f"调用企微智能表格 Webhook 网络异常：{exc}") from exc
        except ValueError as exc:
            raise WecomApiError(f"企微智能表格 Webhook 响应非合法 JSON：{exc}") from exc

        if not isinstance(payload, dict):
            raise WecomApiError("企微智能表格 Webhook 响应结构异常（非 JSON 对象）")

        errcode = int(payload.get("errcode", 0))
        errmsg = str(payload.get("errmsg") or "")
        if errcode != 0:
            raise WecomApiError(
                f"企微智能表格 Webhook 返回错误 (errcode={errcode}): {errmsg}",
                errcode=errcode,
                errmsg=errmsg,
                hint=get_wecom_error_hint(errcode, errmsg),
            )
        return payload


def push_worklog_entries(
    draft: WorklogDraft,
    draft_dir: Path,
    config: AppConfig,
    *,
    client: WecomWebhookClient | None = None,
    selected_entries: list[WorklogEntry] | None = None,
    limit: int | None = None,
    dry_run: bool = False,
    confirmed: bool = False,
    progress_callback: Callable[[str], None] | None = None,
) -> WecomPushResult:
    """将工作日志草稿按批次通过 Webhook 写入企微「工作日志表」（支持 Dry-Run / 单条试写 / 自动去重）。"""
    wcfg = config.worklog.wecom

    state = load_sync_state(draft_dir)
    base_entries = list(selected_entries) if selected_entries is not None else list(draft.entries)
    pending_entries, skipped_entries = filter_unsynced_entries(base_entries, state)

    if limit is not None and limit > 0:
        pending_entries = pending_entries[:limit]

    if not pending_entries:
        state_path = get_sync_state_path(draft_dir)
        return WecomPushResult(
            dry_run=dry_run,
            requested_count=0,
            pushed_count=0,
            skipped_already_synced_count=len(skipped_entries),
            batch_count=0,
            state_path=str(state_path) if state_path.is_file() else "",
            message=(
                f"所有待选条目（{len(skipped_entries)} 条）均已同步到企微工作日志表，无需重复写入。"
                if skipped_entries
                else "没有可写入的工作日志条目。"
            ),
        )

    validation_errors = validate_entries_for_wecom(pending_entries, config)
    if validation_errors:
        raise WecomValidationError(validation_errors)

    chunk_size = max(1, min(wcfg.batch_size, MAX_RECORDS_PER_REQUEST))
    chunks: list[list[WorklogEntry]] = [
        pending_entries[i : i + chunk_size] for i in range(0, len(pending_entries), chunk_size)
    ]

    built_batches: list[tuple[list[WorklogEntry], dict[str, Any], list[dict[str, Any]]]] = []
    for chunk in chunks:
        body, readable_items = build_add_records_request_body(chunk, config)
        built_batches.append((chunk, body, readable_items))

    draft_dir.mkdir(parents=True, exist_ok=True)
    preview_path = draft_dir / "wecom_payload_preview.json"
    preview_doc = {
        "generated_at": datetime.now(ASIA_SHANGHAI_TZ).isoformat(timespec="seconds"),
        "dry_run": dry_run,
        "endpoint": f"POST {mask_webhook_url(config.wecom_secrets.webhook_url)}",
        "total_pending_records": len(pending_entries),
        "skipped_already_synced": len(skipped_entries),
        "batches": [
            {
                "batch_index": idx,
                "count": len(chunk),
                "request_body": body,
                "readable_preview": readable_items,
            }
            for idx, (chunk, body, readable_items) in enumerate(built_batches, start=1)
        ],
    }
    preview_path.write_text(json.dumps(preview_doc, ensure_ascii=False, indent=2), encoding="utf-8")

    if dry_run:
        return WecomPushResult(
            dry_run=True,
            requested_count=len(pending_entries),
            pushed_count=0,
            skipped_already_synced_count=len(skipped_entries),
            batch_count=len(built_batches),
            preview_path=str(preview_path),
            message=f"Dry-Run 预览已生成（共 {len(pending_entries)} 条，分 {len(built_batches)} 批，未发起任何网络请求）。",
        )

    if not confirmed:
        raise PermissionError(
            "安全拦截：执行企微 Webhook 新增记录前必须经过用户确认 (confirmed=True)。"
        )

    cli = client or WecomWebhookClient(config)
    state.period_label = draft.period_label

    returned_ids: list[str] = []
    pushed_total = 0
    state_path = get_sync_state_path(draft_dir)

    for idx, (chunk, body, _readable) in enumerate(built_batches, start=1):
        if progress_callback is not None:
            progress_callback(f"正在写入第 {idx}/{len(built_batches)} 批（{len(chunk)} 条）...")

        resp = cli.add_records(body["add_records"], confirmed=True)
        resp_records = resp.get("add_records") or resp.get("records") or []
        now_iso = datetime.now(ASIA_SHANGHAI_TZ).isoformat(timespec="seconds")

        for item_idx, entry in enumerate(chunk):
            rid = ""
            if item_idx < len(resp_records) and isinstance(resp_records[item_idx], dict):
                rid = str(resp_records[item_idx].get("record_id") or "").strip()
            if rid:
                returned_ids.append(rid)
            proj_rid = resolve_project_record_id(entry.project, wcfg.project_record_map)
            state.synced_slots[entry.slot_id] = SyncedSlotRecord(
                slot_id=entry.slot_id,
                record_id=rid,
                work_date=entry.work_date,
                project=entry.project,
                project_record_id=proj_rid,
                synced_at=now_iso,
            )
            pushed_total += 1

        state_path = save_sync_state(draft_dir, state)

        if idx < len(built_batches) and wcfg.batch_interval_seconds > 0:
            cli._sleep(wcfg.batch_interval_seconds)

    return WecomPushResult(
        dry_run=False,
        requested_count=len(pending_entries),
        pushed_count=pushed_total,
        skipped_already_synced_count=len(skipped_entries),
        batch_count=len(built_batches),
        returned_record_ids=returned_ids,
        preview_path=str(preview_path),
        state_path=str(state_path),
        message=f"已成功向企微「工作日志表」新增 {pushed_total} 条记录（跳过已同步 {len(skipped_entries)} 条）。",
    )
