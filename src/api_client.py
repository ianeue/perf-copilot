"""小程序后端 API 适配层（支持 mock / real 模式切换，兼容通用 REST 与 .NET 绩效小程序结构）与核心领域模型。

【安全红线】
1. 本模块严禁实现或调用任何“正式提交 / 发起审批”接口，仅允许读取与“保存草稿”。
2. 所有写请求在发送前必须通过：
   - 路径关键词安全校验（拦截 submit / approve / confirm 等高危路径）
   - 调用方显式传入 confirmed=True（对应终端预览 preview.md 后用户输入 y 确认）
"""

from __future__ import annotations

import json
import re
from abc import ABC, abstractmethod
from datetime import datetime
from pathlib import Path
from typing import Any

import httpx
from pydantic import BaseModel, Field, model_validator

from src.config import AppConfig, EndpointConfig

_MONTH_IN_TEXT_RE = re.compile(r"(20\d{2})[-年/](1[0-2]|0?[1-9])")

_SEAMATY_STATUS_MAP = {
    0: "草稿(0)",
    1: "计划草稿(1)",
    2: "计划审批中(2)",
    3: "计划已通过/待自评(3)",
    4: "自评审批中(4)",
    5: "自评已驳回(5)",
    6: "已完成(6)",
}


class ApiClientError(RuntimeError):
    """API 请求或响应解析异常。"""


class UnsafeEndpointError(ApiClientError):
    """触发安全红线：检测到疑似正式提交/审批接口。"""


# ============================================================
# 核心业务数据模型（兼容通用与 Seamaty 小程序考核表结构）
# ============================================================


class PerfFormSummary(BaseModel):
    """绩效列表项摘要。"""

    form_id: str
    month: str
    title: str
    status: str = ""
    employee_name: str = ""
    department: str = ""
    job_title: str = ""
    user_id: str = ""


class PerfGoalItem(BaseModel):
    """单条绩效考核目标项（对应 Seamaty 的 KpiIndex / OtherIndex / VetoIndex 条目）。"""

    item_id: str
    item_type: str = "kpi"  # kpi | other | veto
    category: str = ""
    title: str
    description: str = ""
    weight: float = Field(default=0, ge=0, le=100)
    target_metric: str = ""
    actual_result: str = ""
    self_score: float | None = Field(default=None, ge=0, le=100)
    approver_score: float | None = Field(default=None, ge=0, le=100)
    self_comment: str = ""


class PerfForm(BaseModel):
    """完整月度绩效考核表。"""

    form_id: str
    month: str
    title: str
    status: str = ""
    employee_name: str = ""
    department: str = ""
    job_title: str = ""
    user_id: str = ""
    direct_superior: str = ""
    items: list[PerfGoalItem] = Field(default_factory=list)
    veto_items: list[PerfGoalItem] = Field(default_factory=list)
    staff_self_evaluate: str = ""
    ach_upgrade_evaluate: str = ""


class ReviewDraftItem(BaseModel):
    """AI 生成的单条当月绩效自评草稿。"""

    item_id: str = Field(description="对应原绩效考核表中的 item_id")
    title: str = Field(description="绩效目标名称（IndexName）")
    weight: float = Field(ge=0, le=100, description="该项权重（%）")
    completion_rate: str = Field(description="完成度描述，如 100%、基本达成、90%（部分顺延）")
    actual_result: str = Field(description="具体完成情况与量化产出")
    evidence: list[str] = Field(default_factory=list, description="关联的 Git 提交、模块或工作依据")
    self_score: float = Field(
        ge=0,
        le=100,
        description="建议自评分（Seamaty 考核表按该项权重为满分，例如权重 90 满分 90、权重 10 满分 10）",
    )
    self_comment: str = Field(description="自评说明（亮点、扣分项或待核对点）")


class ReviewDraft(BaseModel):
    """AI 生成的完整当月绩效自评草稿。"""

    month: str = Field(description="考核月份，格式 YYYY-MM")
    form_id: str = Field(description="对应考核表 ID")
    summary: str = Field(description="本月整体工作一句话/简短概括")
    staff_self_evaluate: str = Field(
        default="",
        description="可直接填入小程序「员工自评(StaffSelfEvaluate)」的完整文本，按历史分条风格撰写",
    )
    ach_upgrade_evaluate: str = Field(
        default="",
        description="可直接填入小程序「改进提升计划(AchUpgradeEvaluate)」的完整文本（2-3 条）",
    )
    items: list[ReviewDraftItem] = Field(min_length=1, description="逐项自评明细")
    highlights: list[str] = Field(default_factory=list, description="本月核心亮点列表")
    risks_and_improvements: list[str] = Field(default_factory=list, description="不足、风险与下月改进项")
    unmatched_work: list[str] = Field(
        default_factory=list,
        description="Git 或补充备注中体现、但未覆盖在原目标中的额外产出（供补充参考）",
    )

    @property
    def weighted_self_score(self) -> float:
        """计算总建议自评分：自动识别权重满分制（如 75/90 + 10/10 = 85）与百分制加权。"""
        total_weight = sum(item.weight for item in self.items)
        if total_weight <= 0:
            return 0.0
        # 若每项自评分均不超过该项权重且总权重接近 100，则为公司分项权重满分制（直接求和）
        if abs(total_weight - 100.0) <= 0.1 and all(item.self_score <= item.weight + 0.01 for item in self.items):
            return round(sum(item.self_score for item in self.items), 2)
        return round(sum(item.self_score * item.weight for item in self.items) / total_weight, 2)


class PlanDraftItem(BaseModel):
    """AI 生成的单条下月绩效目标草稿（对应小程序 KpiIndex / OtherIndex）。"""

    category: str = Field(description="目标分类，如 KPI核心指标 或 其他事项")
    title: str = Field(description="指标名称（IndexName），如 MES系统开发 / 上级交办工作及其他事项完成情况")
    description: str = Field(description="工作重点与实施思路概述")
    target_metric: str = Field(
        description="小程序「考核标准(AssessmentCriteria)」原文，按公司格式分条编号并注明预计完成时间与未达成扣分"
    )
    weight: float = Field(gt=0, le=100, description="权重（%），所有项权重之和必须等于 100")
    planned_deadline: str = Field(description="主要完成节点，例如 2027-01-31 或 1月下旬")
    rationale: str = Field(default="", description="制定依据（延续近期项目进展或补充备注方向）")


class PlanDraft(BaseModel):
    """AI 生成的完整下月绩效目标草稿。"""

    month: str = Field(description="下月目标月份，格式 YYYY-MM")
    reference_month: str = Field(description="作为格式参考的模板月份，格式 YYYY-MM")
    summary: str = Field(description="下月整体工作重心概述")
    items: list[PlanDraftItem] = Field(min_length=1, description="下月正向目标明细（KPI+其他事项），权重总和必须为 100")
    veto_items: list[dict[str, Any]] = Field(
        default_factory=list,
        description="否决项（沿用历史模板，默认工作失职造成公司损失，权重100）",
    )

    @model_validator(mode="after")
    def _check_total_weight(self) -> "PlanDraft":
        total = round(sum(item.weight for item in self.items), 2)
        if abs(total - 100.0) > 0.01:
            raise ValueError(f"下月绩效目标各项权重总和必须等于 100，当前总和为 {total}")
        return self


class SaveDraftResult(BaseModel):
    """保存草稿接口执行结果。"""

    success: bool
    mode: str
    endpoint: str
    message: str
    saved_payload_path: str = ""
    raw_response: dict[str, Any] = Field(default_factory=dict)


# ============================================================
# 安全校验与 Seamaty 响应适配工具
# ============================================================


def assert_safe_draft_endpoint(endpoint: EndpointConfig, forbidden_keywords: list[str]) -> None:
    """校验写接口路径不包含任何疑似正式提交/审批的高危关键词。"""
    lowered_path = endpoint.path.lower()
    for kw in forbidden_keywords:
        cleaned = kw.strip().lower()
        if cleaned and cleaned in lowered_path:
            raise UnsafeEndpointError(
                f"安全红线拦截：写接口路径 {endpoint.path!r} 包含高危关键词 {cleaned!r}，"
                "工具严禁调用正式提交/发起审批接口，仅允许调用保存草稿接口！"
            )


def _require_confirmation(confirmed: bool) -> None:
    if not confirmed:
        raise PermissionError(
            "安全拦截：调用保存草稿写接口前，必须先生成 preview.md 并经终端用户确认 (confirmed=True)。"
        )


def _unwrap_data(payload: Any) -> Any:
    """兼容 Seamaty 响应格式 {Code, BusCode, Msg, Data} 及常见小写格式 {code, message, data}。"""
    if not isinstance(payload, dict):
        return payload

    # Seamaty PascalCase 包装
    if "Data" in payload and ("Code" in payload or "BusCode" in payload):
        code = payload.get("Code")
        bus_code = payload.get("BusCode")
        msg = payload.get("Msg") or ""
        if code is not None and code not in (0, 200, "0", "200"):
            raise ApiClientError(f"接口返回错误 Code={code}, BusCode={bus_code}, Msg={msg}")
        if bus_code is not None and bus_code not in (0, 200, "0", "200"):
            raise ApiClientError(f"业务返回错误 BusCode={bus_code}, Msg={msg}")
        return payload["Data"]

    # 通用小写包装
    if "data" in payload:
        code = payload.get("code")
        if code is not None and code not in (0, 200, "0", "200"):
            raise ApiClientError(f"接口返回错误码 code={code}, message={payload.get('message', '')}")
        return payload["data"]

    return payload


def _clean_multiline_text(text: str | None) -> str:
    """清理 Seamaty 文本字段中每行尾部多余的填充空格。"""
    if not text:
        return ""
    lines = [line.rstrip() for line in str(text).replace("\r\n", "\n").split("\n")]
    return "\n".join(lines).strip()


def _extract_month_from_seamaty(raw: dict[str, Any]) -> str:
    ach_month = str(raw.get("AchMonth") or "").strip()
    if ach_month and not ach_month.startswith("0001") and not ach_month.startswith("1900"):
        m = _MONTH_IN_TEXT_RE.search(ach_month)
        if m:
            return f"{m.group(1)}-{int(m.group(2)):02d}"
    ach_name = str(raw.get("AchName") or "")
    m = _MONTH_IN_TEXT_RE.search(ach_name)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}"
    return ""


def _safe_float(val: Any) -> float | None:
    if val is None or val == "":
        return None
    try:
        return float(val)
    except (TypeError, ValueError):
        return None


def _parse_seamaty_index_array(
    raw_json_str: Any,
    *,
    item_type: str,
    category_label: str,
    prefix: str,
) -> list[PerfGoalItem]:
    if not raw_json_str:
        return []
    parsed: Any = raw_json_str
    if isinstance(raw_json_str, str):
        try:
            parsed = json.loads(raw_json_str)
        except json.JSONDecodeError:
            return []
    if not isinstance(parsed, list):
        return []

    items: list[PerfGoalItem] = []
    for idx, entry in enumerate(parsed, start=1):
        if not isinstance(entry, dict):
            continue
        no = entry.get("No", idx)
        title = str(entry.get("IndexName") or f"{category_label}{no}").strip()
        criteria = _clean_multiline_text(entry.get("AssessmentCriteria"))
        weight = _safe_float(entry.get("IndexWeight")) or 0.0
        staff_score = _safe_float(entry.get("StaffScore"))
        approver_score = _safe_float(entry.get("RatingsApprover"))
        items.append(
            PerfGoalItem(
                item_id=f"{prefix}-{no}",
                item_type=item_type,
                category=category_label,
                title=title,
                description=criteria,
                weight=weight,
                target_metric=criteria,
                self_score=staff_score,
                approver_score=approver_score,
            )
        )
    return items


def _is_seamaty_record(raw: dict[str, Any]) -> bool:
    return "ID" in raw and ("AchName" in raw or "KpiIndex" in raw or "SubmitStatus" in raw)


def parse_form_summary(raw: dict[str, Any]) -> PerfFormSummary:
    """将通用格式或 Seamaty 列表项统一解析为 PerfFormSummary。"""
    if _is_seamaty_record(raw):
        status_code = raw.get("SubmitStatus")
        status_label = _SEAMATY_STATUS_MAP.get(status_code, str(status_code)) if status_code is not None else ""
        return PerfFormSummary(
            form_id=str(raw.get("ID", "")),
            month=_extract_month_from_seamaty(raw),
            title=str(raw.get("AchName") or ""),
            status=status_label,
            employee_name=str(raw.get("CreaterName") or raw.get("JxUserName") or ""),
            department=str(raw.get("DepName") or ""),
            job_title=str(raw.get("Job") or ""),
            user_id=str(raw.get("UserID") or ""),
        )
    return PerfFormSummary.model_validate(raw)


def parse_form_detail(raw: dict[str, Any]) -> PerfForm:
    """将通用格式或 Seamaty 详情对象统一解析为 PerfForm。"""
    if _is_seamaty_record(raw):
        kpi_items = _parse_seamaty_index_array(
            raw.get("KpiIndex"),
            item_type="kpi",
            category_label="KPI核心指标",
            prefix="KPI",
        )
        other_items = _parse_seamaty_index_array(
            raw.get("OtherIndex"),
            item_type="other",
            category_label="其他事项",
            prefix="OTHER",
        )
        veto_items = _parse_seamaty_index_array(
            raw.get("VetoIndex"),
            item_type="veto",
            category_label="否决项",
            prefix="VETO",
        )
        status_code = raw.get("SubmitStatus")
        status_label = _SEAMATY_STATUS_MAP.get(status_code, str(status_code)) if status_code is not None else ""
        return PerfForm(
            form_id=str(raw.get("ID", "")),
            month=_extract_month_from_seamaty(raw),
            title=str(raw.get("AchName") or ""),
            status=status_label,
            employee_name=str(raw.get("CreaterName") or raw.get("JxUserName") or ""),
            department=str(raw.get("DepName") or ""),
            job_title=str(raw.get("Job") or ""),
            user_id=str(raw.get("UserID") or ""),
            direct_superior=str(raw.get("DirectSuperiorApproverName") or ""),
            items=[*kpi_items, *other_items],
            veto_items=veto_items,
            staff_self_evaluate=_clean_multiline_text(raw.get("StaffSelfEvaluate")),
            ach_upgrade_evaluate=_clean_multiline_text(raw.get("AchUpgradeEvaluate")),
        )
    return PerfForm.model_validate(raw)


# ============================================================
# 抽象基类 & Mock / Real 实现
# ============================================================


class PerfApiClient(ABC):
    """小程序绩效后端 API 客户端抽象基类。"""

    mode_name: str = "base"

    def __init__(self, config: AppConfig) -> None:
        self.config = config

    @abstractmethod
    def list_forms(self) -> list[PerfFormSummary]:
        """拉取历史与当月绩效考核表列表。"""

    @abstractmethod
    def get_form_detail(self, form_id: str) -> PerfForm:
        """按 form_id 拉取单张考核表详情。"""

    def get_form_by_month(self, month: str) -> PerfForm | None:
        """按月份 YYYY-MM 查找并拉取考核表详情。"""
        forms = self.list_forms()
        for item in forms:
            if item.month == month:
                return self.get_form_detail(item.form_id)
        return None

    def get_latest_template_form(self, preferred_month: str | None = None) -> PerfForm:
        """获取用于下月目标生成的格式模板表（优先指定月份，否则取最新一份）。"""
        if preferred_month:
            matched = self.get_form_by_month(preferred_month)
            if matched is not None:
                return matched
        forms = self.list_forms()
        if not forms:
            raise ApiClientError("未拉取到任何历史绩效表，无法作为模板参考。")
        forms_sorted = sorted(forms, key=lambda f: f.month, reverse=True)
        return self.get_form_detail(forms_sorted[0].form_id)

    def get_recent_history_forms(
        self,
        limit: int = 2,
        exclude_month: str | None = None,
        max_month: str | None = None,
    ) -> list[PerfForm]:
        """拉取最近若干个月的历史绩效详情（自动跳过未来月份与空白草稿），作为 AI 写作风格与公司格式范例。"""
        forms = self.list_forms()
        forms_sorted = sorted([f for f in forms if f.month], key=lambda f: f.month, reverse=True)
        results: list[PerfForm] = []
        for summary in forms_sorted:
            if exclude_month and summary.month == exclude_month:
                continue
            if max_month and summary.month > max_month:
                continue
            if "草稿" in summary.status:
                continue
            try:
                detail = self.get_form_detail(summary.form_id)
            except ApiClientError:
                continue
            # 跳过几乎空白的测试表单
            has_criteria = any(item.target_metric.strip() for item in detail.items)
            if not has_criteria and not detail.staff_self_evaluate.strip():
                continue
            results.append(detail)
            if len(results) >= limit:
                break
        return results

    @abstractmethod
    def save_review_draft(
        self,
        draft: ReviewDraft,
        *,
        confirmed: bool = False,
        output_month_dir: Path | None = None,
    ) -> SaveDraftResult:
        """保存当月绩效自评草稿（严禁提交审批）。"""

    @abstractmethod
    def save_plan_draft(
        self,
        draft: PlanDraft,
        *,
        confirmed: bool = False,
        output_month_dir: Path | None = None,
    ) -> SaveDraftResult:
        """保存下月绩效目标草稿（严禁提交审批）。"""

    def fetch_attendance_month(self, month: str) -> Any:
        """拉取指定月份（YYYY-MM）的个人打卡记录原始响应（默认空列表，由 Real 客户端覆盖）。"""
        return []


class MockPerfApiClient(PerfApiClient):
    """基于本地 mock/*.json 的模拟客户端（抓包前全流程测试）。"""

    mode_name = "mock"

    def _read_mock_json(self, filename: str) -> Any:
        file_path = self.config.mock_dir_path / filename
        if not file_path.is_file():
            raise ApiClientError(f"Mock 数据文件不存在: {file_path}")
        return json.loads(file_path.read_text(encoding="utf-8"))

    def list_forms(self) -> list[PerfFormSummary]:
        raw = _unwrap_data(self._read_mock_json("perf_list.json"))
        return [parse_form_summary(item) for item in raw]

    def get_form_detail(self, form_id: str) -> PerfForm:
        for filename in ("current_review.json", "history_detail.json"):
            file_path = self.config.mock_dir_path / filename
            if not file_path.is_file():
                continue
            data = _unwrap_data(json.loads(file_path.read_text(encoding="utf-8")))
            form = parse_form_detail(data)
            if form.form_id == form_id:
                return form

        fallback = _unwrap_data(self._read_mock_json("current_review.json"))
        return parse_form_detail(fallback)

    def get_form_by_month(self, month: str) -> PerfForm | None:
        matched = super().get_form_by_month(month)
        if matched is not None:
            return matched
        fallback = _unwrap_data(self._read_mock_json("current_review.json"))
        form = parse_form_detail(fallback)
        form.month = month
        form.title = f"{month} 研发工程师月度绩效考核表（Mock样本）"
        return form

    def save_review_draft(
        self,
        draft: ReviewDraft,
        *,
        confirmed: bool = False,
        output_month_dir: Path | None = None,
    ) -> SaveDraftResult:
        _require_confirmation(confirmed)
        ep = self.config.api.endpoints.save_review_draft
        assert_safe_draft_endpoint(ep, self.config.api.forbidden_path_keywords)

        payload = build_review_draft_payload(draft)
        saved_path = self._write_mock_request_record("review", payload, draft.month, output_month_dir)
        return SaveDraftResult(
            success=True,
            mode=self.mode_name,
            endpoint=f"[MOCK] {ep.method} {ep.path}",
            message="Mock 模式已模拟调用「保存自评草稿」接口（未发起任何真实网络请求）。",
            saved_payload_path=str(saved_path),
            raw_response={"code": 0, "message": "mock draft saved", "draft_id": f"MOCK-REV-{draft.month}"},
        )

    def save_plan_draft(
        self,
        draft: PlanDraft,
        *,
        confirmed: bool = False,
        output_month_dir: Path | None = None,
    ) -> SaveDraftResult:
        _require_confirmation(confirmed)
        ep = self.config.api.endpoints.save_plan_draft
        assert_safe_draft_endpoint(ep, self.config.api.forbidden_path_keywords)

        payload = build_plan_draft_payload(draft)
        saved_path = self._write_mock_request_record("plan", payload, draft.month, output_month_dir)
        return SaveDraftResult(
            success=True,
            mode=self.mode_name,
            endpoint=f"[MOCK] {ep.method} {ep.path}",
            message="Mock 模式已模拟调用「保存下月目标草稿」接口（未发起任何真实网络请求）。",
            saved_payload_path=str(saved_path),
            raw_response={"code": 0, "message": "mock draft saved", "draft_id": f"MOCK-PLAN-{draft.month}"},
        )

    def _write_mock_request_record(
        self,
        kind: str,
        payload: dict[str, Any],
        month: str,
        output_month_dir: Path | None,
    ) -> Path:
        target_dir = output_month_dir or (self.config.output_dir_path / month)
        target_dir.mkdir(parents=True, exist_ok=True)
        record_path = target_dir / f"mock_api_saved_{kind}_draft.json"
        record = {
            "simulated_at": datetime.now().isoformat(timespec="seconds"),
            "is_draft_only": True,
            "payload": payload,
        }
        record_path.write_text(json.dumps(record, ensure_ascii=False, indent=2), encoding="utf-8")
        return record_path


class RealPerfApiClient(PerfApiClient):
    """真实小程序后端 API 客户端（鉴权头完全来自 .env，已原生兼容 Seamaty 小程序）。"""

    mode_name = "real"

    def _make_client(self) -> httpx.Client:
        if not self.config.secrets.has_credentials():
            raise ApiClientError(
                "Real 模式缺少鉴权凭证：请进入主菜单 [3] 小程序登录与抓包 一键录制导入或手动配置 Token。"
            )
        return httpx.Client(
            base_url=self.config.effective_api_base_url,
            headers=self.config.secrets.build_headers(),
            timeout=self.config.api.timeout_seconds,
            verify=self.config.api.verify_ssl,
        )

    def _request_json(
        self,
        endpoint: EndpointConfig,
        *,
        path_params: dict[str, str] | None = None,
        json_body: dict[str, Any] | None = None,
        is_write: bool = False,
    ) -> Any:
        path = endpoint.path.format(**(path_params or {}))
        if is_write:
            assert_safe_draft_endpoint(
                EndpointConfig(method=endpoint.method, path=path),
                self.config.api.forbidden_path_keywords,
            )

        # Seamaty 等 .NET 后端的 POST 查询接口需要传 {} 空 JSON 对象
        body_to_send = json_body
        if body_to_send is None and endpoint.method in ("POST", "PUT", "PATCH"):
            body_to_send = {}

        try:
            with self._make_client() as client:
                resp = client.request(endpoint.method, path, json=body_to_send)
                resp.raise_for_status()
                return resp.json()
        except httpx.HTTPStatusError as exc:
            status = exc.response.status_code
            body_preview = exc.response.text[:300]
            hint = "（Token/Cookie 可能已过期，请在主菜单选 [3] 小程序登录与抓包 重新录制刷新）" if status in (401, 403) else ""
            raise ApiClientError(f"API 请求失败 [{status}] {endpoint.method} {path}{hint}: {body_preview}") from exc
        except httpx.HTTPError as exc:
            raise ApiClientError(f"网络请求异常 {endpoint.method} {path}: {exc}") from exc
        except ValueError as exc:
            raise ApiClientError(f"接口响应非合法 JSON ({endpoint.method} {path}): {exc}") from exc

    def list_forms(self) -> list[PerfFormSummary]:
        raw = _unwrap_data(self._request_json(self.config.api.endpoints.list_forms))
        if not isinstance(raw, list):
            raise ApiClientError("绩效列表接口返回的数据不是数组结构，请检查抓包配置。")
        return [parse_form_summary(item) for item in raw if isinstance(item, dict)]

    def get_form_detail(self, form_id: str) -> PerfForm:
        raw = _unwrap_data(
            self._request_json(
                self.config.api.endpoints.get_form_detail,
                path_params={"form_id": form_id},
            )
        )
        if not isinstance(raw, dict):
            raise ApiClientError("绩效详情接口返回的数据不是对象结构。")
        return parse_form_detail(raw)

    def _is_achievement_applet_backend(self) -> bool:
        eps = self.config.api.endpoints
        combined = f"{eps.list_forms.path} {eps.get_form_detail.path} {eps.save_plan_draft.path}"
        return "AchievementApplets" in combined or "AddPerformancePlanning" in combined

    def _resolve_applet_user_id(self) -> str:
        forms = self.list_forms()
        for f in forms:
            if f.user_id:
                return f.user_id
        # 兜底：通过权限校验接口获取当前登录用户 ID
        raw = _unwrap_data(
            self._request_json(
                EndpointConfig(
                    method="POST",
                    path="/Performance/AchievementApplets/AchievementsAppletsMethod/AddAchVerifyPermissions",
                ),
                json_body={},
            )
        )
        if isinstance(raw, dict) and raw.get("ID"):
            return str(raw["ID"])
        raise ApiClientError("无法从小程序接口解析当前用户的 userID，请先确认登录态有效。")

    def _guard_placeholder_write_endpoint(self, ep: EndpointConfig, kind: str) -> None:
        if self._is_achievement_applet_backend() and ep.path in (
            "/api/perf/review/draft",
            "/api/perf/plan/draft",
        ):
            raise ApiClientError(
                f"当前尚未抓包对接小程序的「{kind}保存草稿」写接口。\n"
                "本地 preview.md 已按公司真实格式生成好，你可以直接复制填入小程序；\n"
                f"如需自动保存，请在主菜单选 [3] 小程序登录与抓包 录制一次小程序内点击「{kind}保存草稿」的请求即可接入。"
            )

    def save_review_draft(
        self,
        draft: ReviewDraft,
        *,
        confirmed: bool = False,
        output_month_dir: Path | None = None,
    ) -> SaveDraftResult:
        _require_confirmation(confirmed)
        ep = self.config.api.endpoints.save_review_draft
        assert_safe_draft_endpoint(ep, self.config.api.forbidden_path_keywords)
        self._guard_placeholder_write_endpoint(ep, "当月自评")

        payload = build_review_draft_payload(draft)
        raw_resp = self._request_json(ep, json_body=payload, is_write=True)
        _unwrap_data(raw_resp)
        return SaveDraftResult(
            success=True,
            mode=self.mode_name,
            endpoint=f"{ep.method} {self.config.effective_api_base_url}{ep.path}",
            message="已成功保存到小程序草稿箱（未发起正式提交/审批）。",
            raw_response=raw_resp if isinstance(raw_resp, dict) else {"data": raw_resp},
        )

    def save_plan_draft(
        self,
        draft: PlanDraft,
        *,
        confirmed: bool = False,
        output_month_dir: Path | None = None,
    ) -> SaveDraftResult:
        _require_confirmation(confirmed)
        ep = self.config.api.endpoints.save_plan_draft
        assert_safe_draft_endpoint(ep, self.config.api.forbidden_path_keywords)
        self._guard_placeholder_write_endpoint(ep, "下月目标")

        if self._is_achievement_applet_backend() and "AddPerformancePlanning" in ep.path:
            user_id = self._resolve_applet_user_id()
            payload = build_seamaty_plan_draft_payload(draft, user_id=user_id)
        else:
            payload = build_plan_draft_payload(draft)

        raw_resp = self._request_json(ep, json_body=payload, is_write=True)
        _unwrap_data(raw_resp)
        msg = (
            str(raw_resp.get("Msg") or "").strip()
            if isinstance(raw_resp, dict)
            else ""
        )
        return SaveDraftResult(
            success=True,
            mode=self.mode_name,
            endpoint=f"{ep.method} {self.config.effective_api_base_url}{ep.path}",
            message=f"已成功保存 {draft.month} 下月绩效目标草稿（仅草稿态，未发起审批）{('：' + msg) if msg else ''}。",
            raw_response=raw_resp if isinstance(raw_resp, dict) else {"data": raw_resp},
        )

    def fetch_attendance_month(self, month: str) -> Any:
        """按已抓包配置的 attendance_records 端点拉取指定月份的个人打卡数据。"""
        from src.attendance import render_attendance_endpoint_request

        ep = self.config.api.endpoints.attendance_records
        if not ep.path.strip():
            raise ApiClientError(
                "尚未配置小程序考勤打卡接口（api.endpoints.attendance_records.path 为空）。"
                "请在主菜单选 [3] 小程序登录与抓包 一键录制并打开一次小程序考勤记录页面完成接入。"
            )
        user_id = ""
        # 仅当路径/参数模板需要 {user_id} 时才去查 user_id，避免多余请求
        serialized = f"{ep.path} {ep.query_template} {ep.body_template}"
        if "{user_id}" in serialized:
            try:
                user_id = self._resolve_applet_user_id()
            except ApiClientError:
                user_id = ""
        rendered_path, body = render_attendance_endpoint_request(ep, month=month, user_id=user_id)
        raw_resp = self._request_json(
            EndpointConfig(method=ep.method, path=rendered_path),
            json_body=body,
            is_write=False,
        )
        return _unwrap_data(raw_resp)


def build_review_draft_payload(draft: ReviewDraft) -> dict[str, Any]:
    """将 ReviewDraft 转换为后端保存自评草稿的请求体（抓包草稿接口后可按实际字段名微调）。"""
    return {
        "action": "save_draft",
        "isDraft": True,
        "form_id": draft.form_id,
        "month": draft.month,
        "summary": draft.summary,
        "StaffSelfEvaluate": draft.staff_self_evaluate,
        "AchUpgradeEvaluate": draft.ach_upgrade_evaluate,
        "weighted_self_score": draft.weighted_self_score,
        "items": [
            {
                "item_id": item.item_id,
                "title": item.title,
                "weight": item.weight,
                "completion_rate": item.completion_rate,
                "actual_result": item.actual_result,
                "self_score": item.self_score,
                "self_comment": item.self_comment,
                "evidence": item.evidence,
            }
            for item in draft.items
        ],
        "highlights": draft.highlights,
        "risks_and_improvements": draft.risks_and_improvements,
    }


def _format_weight_str(weight: float) -> str:
    return str(int(weight)) if float(weight).is_integer() else f"{weight:g}"


def build_seamaty_plan_draft_payload(draft: PlanDraft, *, user_id: str) -> dict[str, Any]:
    """将 PlanDraft 转换为 Seamaty 小程序 AddPerformancePlanning 草稿请求体。

    【安全红线硬编码】：
    - submitStatus 强制锁死为 1（计划草稿态，AuditRecords=[]，绝不触发审批流）
    - DirectSuperiorApproverID 强制锁死为 0、DirectSuperiorApproverName=""
    """
    kpi_entries: list[dict[str, Any]] = []
    other_entries: list[dict[str, Any]] = []

    for item in draft.items:
        is_other = "其他" in item.category or "上级交办" in item.title
        if is_other:
            other_entries.append(
                {
                    "IndexName": item.title,
                    "AssessmentCriteria": item.target_metric,
                    "IndexWeight": _format_weight_str(item.weight),
                    "No": len(other_entries) + 1,
                }
            )
        else:
            kpi_entries.append(
                {
                    "IndexName": item.title,
                    "AssessmentCriteria": item.target_metric,
                    "IndexWeight": _format_weight_str(item.weight),
                    "No": len(kpi_entries) + 1,
                    "placeholder": "不得低于10%",
                }
            )

    if not other_entries:
        other_entries.append(
            {
                "IndexName": "",
                "AssessmentCriteria": "",
                "IndexWeight": "",
                "No": 1,
            }
        )

    veto_entries: list[dict[str, Any]] = []
    for idx, v in enumerate(draft.veto_items, start=1):
        veto_entries.append(
            {
                "IndexName": str(v.get("IndexName") or "工作失职造成公司损失"),
                "AssessmentCriteria": str(v.get("AssessmentCriteria") or "因个人开发问题,造成项目延迟完成。"),
                "IndexWeight": str(v.get("IndexWeight") or "100"),
                "No": idx,
            }
        )
    if not veto_entries:
        veto_entries.append(
            {
                "IndexName": "工作失职造成公司损失",
                "AssessmentCriteria": "因个人开发问题,造成项目延迟完成。",
                "IndexWeight": "100",
                "No": 1,
            }
        )

    return {
        "addType": 1,
        "userID": str(user_id),
        "submitStatus": 1,  # 强制锁死草稿态，绝不提交审批
        "achMonth": draft.month,
        "DirectSuperiorApproverName": "",
        "DirectSuperiorApproverID": 0,
        "kpiIndex": json.dumps(kpi_entries, ensure_ascii=False, separators=(",", ":")),
        "otherIndex": json.dumps(other_entries, ensure_ascii=False, separators=(",", ":")),
        "vetoIndex": json.dumps(veto_entries, ensure_ascii=False, separators=(",", ":")),
    }


def build_plan_draft_payload(draft: PlanDraft) -> dict[str, Any]:
    """将 PlanDraft 转换为后端保存下月目标草稿的请求体（抓包草稿接口后可按实际字段名微调）。"""
    return {
        "action": "save_draft",
        "isDraft": True,
        "month": draft.month,
        "reference_month": draft.reference_month,
        "summary": draft.summary,
        "items": [
            {
                "category": item.category,
                "title": item.title,
                "description": item.description,
                "target_metric": item.target_metric,
                "weight": item.weight,
                "planned_deadline": item.planned_deadline,
                "rationale": item.rationale,
            }
            for item in draft.items
        ],
        "veto_items": draft.veto_items,
    }


def create_api_client(config: AppConfig, force_mode: str | None = None) -> PerfApiClient:
    """工厂方法：根据配置或命令行覆盖创建 Mock 或 Real API 客户端。"""
    mode = (force_mode or config.mode).strip().lower()
    if mode == "mock":
        return MockPerfApiClient(config)
    if mode == "real":
        return RealPerfApiClient(config)
    raise ValueError(f"不支持的 API 模式: {mode!r}（仅支持 mock 或 real）")
