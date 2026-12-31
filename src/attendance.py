"""考勤打卡数据获取、解析与日志时间规整模块。

支持四种考勤来源（按优先级自动选择）：
1. 本地导入文件（--attendance-file 或 config.worklog.attendance_file，支持 .json / .csv）
2. 小程序考勤打卡接口（Real 模式且已通过主菜单 [3] 小程序登录与抓包配置 api.endpoints.attendance_records）
3. Mock 模式样本（mock/attendance.json 或自动生成仿真月度考勤样本）
4. 回退推断模式（未对接打卡接口时，按工作日 08:40-17:30 + 晚间/周末 Git 提交时间自动推断）

时间规整策略（对齐信息技术部项目管理工作日志表习惯）：
- 上班打卡 <= early_grace_end (08:45) -> 规整为 standard_start (08:40)；否则按 15 分钟取整
- 下班打卡在 [17:25, normal_end_grace (18:15)] -> 规整为 standard_end (17:30)
- 下班打卡 > normal_end_grace (18:15) -> 视为加班，按 overtime_round_minutes (30 分钟) 取整（如 20:52 -> 21:00）
- 下班打卡 < 17:25（早退/下午请假）-> 按 15 分钟取整
"""

from __future__ import annotations

import calendar
import csv
import json
import re
from datetime import date, timedelta
from pathlib import Path
from typing import Any, Literal
from urllib.parse import urlencode

from pydantic import BaseModel, Field

from src.config import AppConfig, EndpointConfig, WorklogConfig, get_months_between
from src.git_collector import CommitRecord

_DATE_YMD_RE = re.compile(r"(20\d{2})[-/年.](\d{1,2})[-/月.](\d{1,2})")
_HHMM_RE = re.compile(r"(?:^|[\sT])([01]?\d|2[0-3]):([0-5]\d)(?::[0-5]\d)?")

_NON_WORK_KEYWORDS = (
    "休息",
    "公休",
    "节假日",
    "法定假",
    "年假",
    "病假",
    "事假",
    "调休",
    "婚假",
    "产假",
    "陪产假",
    "丧假",
    "旷工",
    "未出勤",
    "放假",
    "off",
    "rest",
    "leave",
    "holiday",
)

_DATE_FIELD_CANDIDATES = (
    "work_date",
    "workdate",
    "kqdate",
    "checkdate",
    "punchdate",
    "attenddate",
    "clockdate",
    "signdate",
    "attdate",
    "recorddate",
    "datetime",
    "date",
    "day",
    "rq",
    "日期",
    "考勤日期",
)

_SINGLE_PUNCH_CANDIDATES = (
    "attendancetime",
    "punchtime",
    "clocktime",
    "signtime",
    "checktime",
    "dktime",
    "dksj",
)

_CLOCK_IN_CANDIDATES = (
    "clock_in",
    "clockin",
    "checkin",
    "checkintime",
    "firsttime",
    "firstclock",
    "firstpunch",
    "ontime",
    "onworktime",
    "ondutytime",
    "starttime",
    "signintime",
    "sbtime",
    "morningtime",
    "amtime",
    "in_time",
    "intime",
    "上班打卡",
    "上班时间",
    "首次打卡",
    "开始时间",
)

_CLOCK_OUT_CANDIDATES = (
    "clock_out",
    "clockout",
    "checkout",
    "checkouttime",
    "lasttime",
    "lastclock",
    "lastpunch",
    "offtime",
    "offworktime",
    "offdutytime",
    "endtime",
    "signouttime",
    "xbtime",
    "eveningtime",
    "pmtime",
    "out_time",
    "outtime",
    "下班打卡",
    "下班时间",
    "末次打卡",
    "结束时间",
)

_PUNCH_LIST_CANDIDATES = (
    "punchtimes",
    "clocklist",
    "clocktimes",
    "records",
    "signlist",
    "times",
    "details",
    "checktimes",
    "dklist",
    "打卡记录",
    "打卡时间",
)

_STATUS_CANDIDATES = (
    "status",
    "attendstatus",
    "kqstatus",
    "state",
    "result",
    "leavetype",
    "statustext",
    "statusname",
    "remark",
    "note",
    "type",
    "状态",
    "考勤状态",
    "备注",
)

_EMPLOYEE_NAME_CANDIDATES = (
    "employeename",
    "employee_name",
    "staffname",
    "staff_name",
    "creatername",
    "username",
    "user_name",
    "name",
    "姓名",
    "人员",
)


class DailyAttendance(BaseModel):
    """单日考勤打卡记录。"""

    work_date: str  # YYYY-MM-DD
    clock_in: str = ""  # HH:MM
    clock_out: str = ""  # HH:MM
    status: str = ""
    is_working_day: bool = True
    source: Literal["api", "file", "mock", "inferred"] = "inferred"
    note: str = ""
    employee_name: str = ""


class NormalizedDayTime(BaseModel):
    """规整后的单日工作日志起止时间。"""

    work_date: str
    start_hhmm: str
    end_hhmm: str
    raw_clock_in: str = ""
    raw_clock_out: str = ""
    is_overtime: bool = False
    source: str = "inferred"
    note: str = ""


# ============================================================
# 时间解析、规整与跨项目时段分配
# ============================================================


def parse_hhmm(raw: Any) -> int | None:
    """从 '08:40' / '2026-12-01 08:37:12' / '2026-12-01T17:35:00' 中提取分钟数（0~1439）。"""
    if raw is None:
        return None
    text = str(raw).strip()
    if not text or text.startswith("0001") or text.startswith("1900"):
        return None
    m = _HHMM_RE.search(text)
    if not m:
        return None
    hour = int(m.group(1))
    minute = int(m.group(2))
    return hour * 60 + minute


def format_hhmm(minutes: int) -> str:
    """将分钟数格式化为 HH:MM（自动限制在 00:00 ~ 23:59）。"""
    clamped = max(0, min(23 * 60 + 59, int(minutes)))
    return f"{clamped // 60:02d}:{clamped % 60:02d}"


def round_minutes(minutes: int, step: int) -> int:
    """四舍五入取整到最近的 step 分钟刻度。"""
    if step <= 1:
        return minutes
    return ((minutes + step // 2) // step) * step


def normalize_work_times(att: DailyAttendance, cfg: WorklogConfig) -> NormalizedDayTime:
    """将原始打卡时间规整为贴合公司日志习惯的起止时间。"""
    std_start = parse_hhmm(cfg.standard_start)
    if std_start is None:
        std_start = 8 * 60 + 40
    std_end = parse_hhmm(cfg.standard_end)
    if std_end is None:
        std_end = 17 * 60 + 30
    early_grace = parse_hhmm(cfg.early_grace_end)
    if early_grace is None:
        early_grace = 8 * 60 + 45
    normal_grace = parse_hhmm(cfg.normal_end_grace)
    if normal_grace is None:
        normal_grace = 18 * 60 + 15
    ot_step = max(5, cfg.overtime_round_minutes)

    notes: list[str] = [att.note] if att.note else []
    ci = parse_hhmm(att.clock_in)
    co = parse_hhmm(att.clock_out)

    # 1. 上班时间规整
    if ci is not None:
        if ci <= early_grace:
            norm_start = std_start
        else:
            norm_start = round_minutes(ci, 15)
    else:
        norm_start = std_start
        if att.source in ("api", "file"):
            notes.append("上班缺卡，按标准上班时间补齐")

    # 2. 下班时间规整
    is_overtime = False
    if co is not None:
        if std_end - 5 <= co <= normal_grace:
            norm_end = std_end
        elif co > normal_grace:
            rounded = round_minutes(co, ot_step)
            min_ot = std_end + max(30, ot_step)
            norm_end = max(min_ot, min(23 * 60 + 30, rounded))
            is_overtime = True
        else:
            norm_end = round_minutes(co, 15)
    else:
        norm_end = std_end
        if att.source in ("api", "file"):
            notes.append("下班缺卡，按标准下班时间补齐")

    # 3. 异常兜底：防止起止倒挂或过短（例如全天只有一次打卡）
    if norm_end <= norm_start:
        if norm_start < std_end:
            norm_end = std_end
            notes.append("单次/异常打卡，结束时间按标准下班补齐")
        else:
            norm_start = std_start
            norm_end = max(std_end, norm_end)
            notes.append("异常打卡，起止时间按标准工时补齐")

    # 周末有出勤统一视为加班
    try:
        dt = date.fromisoformat(att.work_date)
        if dt.weekday() >= 5:
            is_overtime = True
    except ValueError:
        pass

    return NormalizedDayTime(
        work_date=att.work_date,
        start_hhmm=format_hhmm(norm_start),
        end_hhmm=format_hhmm(norm_end),
        raw_clock_in=format_hhmm(ci) if ci is not None else "",
        raw_clock_out=format_hhmm(co) if co is not None else "",
        is_overtime=is_overtime,
        source=att.source,
        note="；".join(n for n in notes if n),
    )


def allocate_project_slots(
    start_hhmm: str,
    end_hhmm: str,
    project_weights: list[tuple[str, int]],
) -> list[tuple[str, str, str]]:
    """当同一天涉及多个项目时，按权重将 [start_hhmm, end_hhmm] 切分为首尾相连的整点/半点时段。"""
    if not project_weights:
        return []
    if len(project_weights) == 1:
        return [(project_weights[0][0], start_hhmm, end_hhmm)]

    start_min = parse_hhmm(start_hhmm) or (8 * 60 + 40)
    end_min = parse_hhmm(end_hhmm) or (17 * 60 + 30)
    total_span = max(30, end_min - start_min)
    weights = [max(1, int(w)) for _, w in project_weights]
    total_w = sum(weights)

    n = len(project_weights)
    step = 30 if total_span >= n * 60 else 15
    min_slot = min(step, max(15, total_span // max(1, n)))

    boundaries: list[int] = [start_min]
    acc_w = 0
    for idx in range(n - 1):
        acc_w += weights[idx]
        ideal = start_min + int(round(total_span * acc_w / total_w))
        snapped = round_minutes(ideal, step)
        lower = boundaries[-1] + min_slot
        upper = end_min - (n - 1 - idx) * min_slot
        if upper < lower:
            cut = min(end_min, max(boundaries[-1], ideal))
        else:
            cut = max(lower, min(upper, snapped))
        boundaries.append(cut)
    boundaries.append(end_min)

    slots: list[tuple[str, str, str]] = []
    for idx, (proj, _) in enumerate(project_weights):
        s_m = boundaries[idx]
        e_m = boundaries[idx + 1]
        if e_m <= s_m:
            e_m = min(end_min, s_m + 15)
        slots.append((proj, format_hhmm(s_m), format_hhmm(e_m)))
    return slots


# ============================================================
# 模板参数渲染（供小程序考勤接口调用）
# ============================================================


def build_month_template_vars(month: str, user_id: str = "") -> dict[str, str]:
    year, mon = map(int, month.split("-"))
    last_day = calendar.monthrange(year, mon)[1]
    return {
        "month": f"{year:04d}-{mon:02d}",
        "year": f"{year:04d}",
        "month_num": f"{mon:02d}",
        "month_no_zero": str(mon),
        "start_date": f"{year:04d}-{mon:02d}-01",
        "end_date": f"{year:04d}-{mon:02d}-{last_day:02d}",
        "user_id": user_id,
    }


def _render_template_value(value: Any, vars_map: dict[str, str], *, coerce_int_keys: bool = False) -> Any:
    if isinstance(value, str):
        if coerce_int_keys and value.strip() == "{user_id}" and vars_map.get("user_id", "").isdigit():
            return int(vars_map["user_id"])
        rendered = value
        for k, v in vars_map.items():
            rendered = rendered.replace("{" + k + "}", v)
        return rendered
    if isinstance(value, list):
        return [_render_template_value(item, vars_map, coerce_int_keys=coerce_int_keys) for item in value]
    if isinstance(value, dict):
        return {k: _render_template_value(v, vars_map, coerce_int_keys=coerce_int_keys) for k, v in value.items()}
    return value


def render_attendance_endpoint_request(
    endpoint: EndpointConfig,
    *,
    month: str,
    user_id: str = "",
) -> tuple[str, dict[str, Any] | None]:
    """根据月份与 user_id 渲染考勤查询接口路径（含 query）和 JSON 请求体。"""
    vars_map = build_month_template_vars(month, user_id=user_id)
    path = str(_render_template_value(endpoint.path.strip(), vars_map))

    if endpoint.query_template:
        rendered_q = {
            k: str(_render_template_value(v, vars_map))
            for k, v in endpoint.query_template.items()
        }
        qs = urlencode(rendered_q)
        if qs:
            sep = "&" if "?" in path else "?"
            path = f"{path}{sep}{qs}"

    body: dict[str, Any] | None = None
    if endpoint.body_template:
        rendered_body = _render_template_value(endpoint.body_template, vars_map, coerce_int_keys=True)
        if isinstance(rendered_body, dict):
            body = rendered_body
    elif endpoint.method in ("POST", "PUT", "PATCH"):
        body = {}

    return path, body


# ============================================================
# 通用考勤 JSON / CSV 解析器
# ============================================================


def _extract_iso_date(raw: Any) -> str | None:
    if raw is None:
        return None
    text = str(raw).strip()
    if not text or text.startswith("0001") or text.startswith("1900"):
        return None
    m = _DATE_YMD_RE.search(text)
    if not m:
        return None
    try:
        dt = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        return dt.isoformat()
    except ValueError:
        return None


def _lookup_field(record: dict[str, Any], candidates: tuple[str, ...]) -> Any:
    lower_map = {str(k).strip().lower(): v for k, v in record.items()}
    for cand in candidates:
        if cand in lower_map:
            val = lower_map[cand]
            if val is not None and str(val).strip() != "":
                return val
    return None


def _extract_punch_list(raw: Any) -> list[int]:
    """从数组/逗号分隔字符串/对象列表中提取所有合法 HH:MM 分钟值。"""
    results: list[int] = []
    if raw is None:
        return results
    if isinstance(raw, str):
        for token in re.split(r"[,;|\n]+", raw):
            t = parse_hhmm(token)
            if t is not None:
                results.append(t)
        return sorted(set(results))
    if isinstance(raw, list):
        for item in raw:
            if isinstance(item, dict):
                for k, v in item.items():
                    low = str(k).lower()
                    if "time" in low or "clock" in low or "punch" in low or "sign" in low or "sj" in low:
                        t = parse_hhmm(v)
                        if t is not None:
                            results.append(t)
            else:
                t = parse_hhmm(item)
                if t is not None:
                    results.append(t)
        return sorted(set(results))
    return results


def _find_record_list(payload: Any) -> list[dict[str, Any]]:
    """递归从常见后端响应包装中找到考勤明细数组。"""
    if isinstance(payload, list):
        return [item for item in payload if isinstance(item, dict)]
    if not isinstance(payload, dict):
        return []

    # 优先检查常见包装键
    for key in (
        "Data",
        "data",
        "records",
        "Records",
        "list",
        "List",
        "rows",
        "Rows",
        "items",
        "Items",
        "AttendanceList",
        "attendanceList",
        "ClockList",
        "clockList",
        "DetailList",
        "detailList",
        "Days",
        "days",
    ):
        val = payload.get(key)
        if isinstance(val, list) and any(isinstance(x, dict) for x in val):
            return [x for x in val if isinstance(x, dict)]
        if isinstance(val, dict):
            nested = _find_record_list(val)
            if nested:
                return nested
        if isinstance(val, str) and val.strip().startswith("["):
            try:
                parsed = json.loads(val)
                if isinstance(parsed, list):
                    return [x for x in parsed if isinstance(x, dict)]
            except json.JSONDecodeError:
                pass

    # 兜底：遍历字典所有字段，寻找包含日期字段的对象列表
    for val in payload.values():
        if isinstance(val, list) and any(isinstance(x, dict) for x in val):
            dicts = [x for x in val if isinstance(x, dict)]
            if any(_lookup_field(d, _DATE_FIELD_CANDIDATES) is not None for d in dicts[:3]):
                return dicts
        if isinstance(val, dict):
            nested = _find_record_list(val)
            if nested:
                return nested
    return []


def parse_attendance_payload(
    payload: Any,
    *,
    start_date: date,
    end_date: date,
    source: Literal["api", "file", "mock"] = "api",
) -> list[DailyAttendance]:
    """将小程序接口或 JSON 文件中的月度考勤响应解析为标准 DailyAttendance 列表。"""
    raw_items = _find_record_list(payload)
    by_date: dict[str, DailyAttendance] = {}

    for rec in raw_items:
        raw_date = _lookup_field(rec, _DATE_FIELD_CANDIDATES)
        iso_date = _extract_iso_date(raw_date)
        if not iso_date:
            continue
        dt = date.fromisoformat(iso_date)
        if dt < start_date or dt > end_date:
            continue

        ci_min = parse_hhmm(_lookup_field(rec, _CLOCK_IN_CANDIDATES))
        co_min = parse_hhmm(_lookup_field(rec, _CLOCK_OUT_CANDIDATES))

        # 兼容单条打卡流水格式（如 Seamaty 的 {"DateTime": "...", "Name": "...", "AttendanceTime": "..."}）
        single_punch = parse_hhmm(_lookup_field(rec, _SINGLE_PUNCH_CANDIDATES))
        if single_punch is not None:
            if ci_min is None and co_min is None:
                if single_punch < 13 * 60:
                    ci_min = single_punch
                else:
                    co_min = single_punch
            else:
                all_s = [t for t in (ci_min, co_min, single_punch) if t is not None]
                ci_min, co_min = min(all_s), max(all_s)

        punch_raw = _lookup_field(rec, _PUNCH_LIST_CANDIDATES)
        punches = _extract_punch_list(punch_raw)
        if punches:
            if ci_min is None:
                if len(punches) == 1 and punches[0] >= 13 * 60:
                    co_min = co_min if co_min is not None else punches[0]
                else:
                    ci_min = punches[0]
            if co_min is None and len(punches) >= 2:
                co_min = punches[-1]

        status_raw = _lookup_field(rec, _STATUS_CANDIDATES)
        status_str = str(status_raw).strip() if status_raw is not None else ""
        status_low = status_str.lower()

        is_rest_flag = False
        for rest_key in ("isrest", "is_rest", "isholiday", "is_holiday"):
            v = rec.get(rest_key)
            if v is True or str(v).lower() in ("true", "1"):
                is_rest_flag = True

        has_punch = ci_min is not None or co_min is not None
        explicit_non_work = is_rest_flag or any(kw in status_low for kw in _NON_WORK_KEYWORDS)
        # 若显式标了休息/请假且没有任何打卡，则视为不出勤；只要有实际打卡（如周末加班或半天请假），仍记为出勤
        is_working = has_punch or (not explicit_non_work and dt.weekday() < 5 and status_str != "")
        if not has_punch and (explicit_non_work or not status_str):
            is_working = False

        raw_emp = _lookup_field(rec, _EMPLOYEE_NAME_CANDIDATES)
        emp_name = str(raw_emp).strip() if raw_emp is not None else ""

        # 同日多条原始打卡流水记录时合并取最早与最晚（自动去重，单条唯一打卡按 13:00 分界）
        if iso_date in by_date:
            prev = by_date[iso_date]
            prev_ci = parse_hhmm(prev.clock_in)
            prev_co = parse_hhmm(prev.clock_out)
            unique_t = sorted({t for t in (prev_ci, prev_co, ci_min, co_min) if t is not None})
            if len(unique_t) >= 2:
                ci_min, co_min = unique_t[0], unique_t[-1]
            elif len(unique_t) == 1:
                if unique_t[0] < 13 * 60:
                    ci_min, co_min = unique_t[0], None
                else:
                    ci_min, co_min = None, unique_t[0]
            else:
                ci_min, co_min = None, None
            is_working = prev.is_working_day or is_working
            status_str = status_str or prev.status
            emp_name = emp_name or prev.employee_name

        by_date[iso_date] = DailyAttendance(
            work_date=iso_date,
            clock_in=format_hhmm(ci_min) if ci_min is not None else "",
            clock_out=format_hhmm(co_min) if co_min is not None else "",
            status=status_str or ("正常" if is_working else "休息"),
            is_working_day=is_working,
            source=source,
            employee_name=emp_name,
        )

    return [by_date[k] for k in sorted(by_date.keys())]


def load_attendance_file(
    file_path: Path,
    *,
    start_date: date,
    end_date: date,
) -> list[DailyAttendance]:
    """从本地 JSON 或 CSV 文件读取打卡记录。"""
    if not file_path.is_file():
        raise FileNotFoundError(f"打卡记录文件不存在: {file_path}")

    suffix = file_path.suffix.lower()
    if suffix == ".csv":
        records: list[dict[str, Any]] = []
        with file_path.open("r", encoding="utf-8-sig", newline="") as fh:
            reader = csv.DictReader(fh)
            for row in reader:
                records.append(dict(row))
        return parse_attendance_payload(records, start_date=start_date, end_date=end_date, source="file")

    raw = json.loads(file_path.read_text(encoding="utf-8-sig"))
    return parse_attendance_payload(raw, start_date=start_date, end_date=end_date, source="file")


# ============================================================
# Mock 样本与回退推断
# ============================================================


def build_mock_attendance(
    start_date: date,
    end_date: date,
    *,
    mock_dir: Path | None = None,
) -> list[DailyAttendance]:
    """Mock 模式下读取 mock/attendance.json，若不存在则生成含加班/休息的仿真打卡样本。"""
    if mock_dir is not None:
        mock_file = mock_dir / "attendance.json"
        if mock_file.is_file():
            parsed = load_attendance_file(mock_file, start_date=start_date, end_date=end_date)
            if parsed:
                return [item.model_copy(update={"source": "mock"}) for item in parsed]

    records: list[DailyAttendance] = []
    cur = start_date
    weekday_idx = 0
    while cur <= end_date:
        if cur.weekday() < 5:
            weekday_idx += 1
            if weekday_idx % 7 == 3:
                # 模拟典型加班日（约 21:00 下班）
                records.append(
                    DailyAttendance(
                        work_date=cur.isoformat(),
                        clock_in="08:36",
                        clock_out="21:04",
                        status="加班",
                        is_working_day=True,
                        source="mock",
                    )
                )
            elif weekday_idx % 11 == 5:
                # 模拟请假 1 天
                records.append(
                    DailyAttendance(
                        work_date=cur.isoformat(),
                        clock_in="",
                        clock_out="",
                        status="年假",
                        is_working_day=False,
                        source="mock",
                    )
                )
            else:
                records.append(
                    DailyAttendance(
                        work_date=cur.isoformat(),
                        clock_in="08:35",
                        clock_out="17:38",
                        status="正常",
                        is_working_day=True,
                        source="mock",
                    )
                )
        cur += timedelta(days=1)
    return records


def infer_attendance_from_git(
    start_date: date,
    end_date: date,
    commits_by_date: dict[str, list[CommitRecord]],
    cfg: WorklogConfig,
    *,
    extra_activity_dates: set[str] | None = None,
) -> list[DailyAttendance]:
    """尚未对接打卡接口时的兜底推断：工作日默认标准工时，结合晚间/周末 Git 或禅道活动推断加班。"""
    std_start = cfg.standard_start or "08:40"
    std_end = cfg.standard_end or "17:30"
    ot_threshold = parse_hhmm(cfg.normal_end_grace) or (18 * 60 + 15)
    extra_dates = extra_activity_dates or set()

    records: list[DailyAttendance] = []
    cur = start_date
    while cur <= end_date:
        iso = cur.isoformat()
        day_commits = commits_by_date.get(iso, [])
        commit_mins = [
            m for m in (parse_hhmm(c.committed_at) for c in day_commits) if m is not None
        ]

        if cur.weekday() < 5:
            clock_out = std_end
            status = "工作日(未接打卡)"
            note = ""
            if commit_mins and max(commit_mins) > ot_threshold:
                clock_out = format_hhmm(max(commit_mins))
                status = "工作日加班(按提交推断)"
                note = f"最晚提交 {clock_out}"
            records.append(
                DailyAttendance(
                    work_date=iso,
                    clock_in=std_start,
                    clock_out=clock_out,
                    status=status,
                    is_working_day=True,
                    source="inferred",
                    note=note,
                )
            )
        elif day_commits or iso in extra_dates:
            # 周末仅当有 Git 提交或禅道测试活动时才自动计入加班日
            ci = std_start
            co = std_end
            if commit_mins:
                earliest = min(commit_mins)
                latest = max(commit_mins)
                if earliest >= 13 * 60:
                    ci = format_hhmm(max(13 * 60, earliest - 60))
                if latest > (parse_hhmm(std_end) or 1050):
                    co = format_hhmm(latest)
                elif latest < 12 * 60 + 30:
                    co = "12:00"
            note_txt = (
                f"周末检测到 {len(day_commits)} 条提交"
                if day_commits
                else "周末检测到禅道测试记录"
            )
            records.append(
                DailyAttendance(
                    work_date=iso,
                    clock_in=ci,
                    clock_out=co,
                    status="周末加班(按活动推断)",
                    is_working_day=True,
                    source="inferred",
                    note=note_txt,
                )
            )
        cur += timedelta(days=1)

    return records


def collect_attendance_for_range(
    config: AppConfig,
    *,
    api_client: Any,
    start_date: date,
    end_date: date,
    commits_by_date: dict[str, list[CommitRecord]],
    attendance_file: Path | None = None,
    extra_activity_dates: set[str] | None = None,
) -> tuple[list[DailyAttendance], str]:
    """按优先级加载考勤记录，返回 `(DailyAttendance 列表, 来源说明文案)`。"""
    # 1. 显式指定或配置了本地打卡文件
    effective_file = attendance_file
    if effective_file is None and config.worklog.attendance_file.strip():
        effective_file = config.resolve_path(config.worklog.attendance_file)
    if effective_file is not None:
        items = load_attendance_file(effective_file, start_date=start_date, end_date=end_date)
        return items, f"本地打卡文件（{effective_file.name}，共 {sum(1 for i in items if i.is_working_day)} 个出勤日）"

    # 2. 真实 API 模式且已配置考勤打卡查询接口
    att_ep = config.api.endpoints.attendance_records
    if getattr(api_client, "mode_name", "") == "real" and att_ep.path.strip():
        months = get_months_between(start_date, end_date)
        all_items: dict[str, DailyAttendance] = {}
        for mon in months:
            raw_payload = api_client.fetch_attendance_month(mon)
            parsed = parse_attendance_payload(
                raw_payload,
                start_date=start_date,
                end_date=end_date,
                source="api",
            )
            for rec in parsed:
                all_items[rec.work_date] = rec
        ordered = [all_items[k] for k in sorted(all_items.keys())]
        if ordered:
            working_cnt = sum(1 for i in ordered if i.is_working_day)
            return ordered, f"小程序考勤打卡接口（{len(months)} 个月，共 {working_cnt} 个出勤日）"

    # 3. Mock 模式
    if getattr(api_client, "mode_name", "") == "mock":
        items = build_mock_attendance(start_date, end_date, mock_dir=config.mock_dir_path)
        working_cnt = sum(1 for i in items if i.is_working_day)
        return items, f"Mock 仿真打卡数据（共 {working_cnt} 个出勤日）"

    # 4. Real 模式但尚未抓包对接打卡接口：安全回退到工作日 + Git/禅道活动推断
    items = infer_attendance_from_git(
        start_date,
        end_date,
        commits_by_date,
        config.worklog,
        extra_activity_dates=extra_activity_dates,
    )
    working_cnt = sum(1 for i in items if i.is_working_day)
    return (
        items,
        f"自动推断（尚未对接小程序打卡接口：按工作日 08:40-17:30 + 晚间/周末提交推断，共 {working_cnt} 天；"
        "可在主菜单选 [3] 小程序登录与抓包接入月度打卡接口）",
    )
