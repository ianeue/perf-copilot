"""考勤打卡数据获取、解析与日志时间规整模块。

支持两种显式考勤模式（config.worklog.attendance_source）：
1. 公司小程序模式（api，默认）：Real 模式下自动拉取小程序考勤接口；Mock 模式下使用仿真样本；
   若小程序未接入或返回 0 条记录，则安全回退按工作日 08:40-17:30 + 晚间/周末活动推断并给出提示。
2. 本地打卡文件模式（file，可手动切换，或通过 --attendance-file 单次覆盖）：
   纯标准库零依赖支持 .xlsx / .csv / .json，支持单文件或文件夹批量合并，
   自动兼容按日明细表、单次打卡流水表与企微/HR 横向月度日历矩阵表，
   并在多人汇总表中自动按本人姓名过滤；路径缺失或所选日期无记录时明确报错防误推。

时间规整策略（对齐信息技术部项目管理工作日志表习惯）：
- 上班打卡 <= early_grace_end (08:45) -> 规整为 standard_start (08:40)；否则按 15 分钟取整
- 下班打卡在 [17:25, normal_end_grace (18:15)] -> 规整为 standard_end (17:30)
- 下班打卡 > normal_end_grace (18:15) -> 视为加班，按 overtime_round_minutes (30 分钟) 取整（如 20:52 -> 21:00）
- 下班打卡 < 17:25（早退/下午请假）-> 按 15 分钟取整
"""

from __future__ import annotations

import calendar
import csv
import io
import json
import re
import xml.etree.ElementTree as ET
import zipfile
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Literal
from urllib.parse import urlencode

from pydantic import BaseModel

from src.config import (
    AppConfig,
    AttendanceSource,
    EndpointConfig,
    WorklogConfig,
    get_current_month,
    get_months_between,
)
from src.git_collector import CommitRecord
from src.xlsx_writer import SheetColumn, SheetSpec, write_xlsx_workbook

_DATE_YMD_RE = re.compile(r"(20\d{2})[-/年.](\d{1,2})[-/月.](\d{1,2})")
_DATE_COMPACT_RE = re.compile(r"^(20\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])$")
_YM_RE = re.compile(r"(20\d{2})[-/年.](0?[1-9]|1[0-2])(?:\D|$)")
_YM_COMPACT_RE = re.compile(r"(?<!\d)(20\d{2})(0[1-9]|1[0-2])(?!\d)")
_MD_RE = re.compile(r"^(0?[1-9]|1[0-2])[-/月.](0?[1-9]|[12]\d|3[01])日?(?:\s*[(（]?[一二三四五六日天周\w]*[)）]?)?$")
_DAY_HEADER_RE = re.compile(
    r"^(0?[1-9]|[12]\d|3[01])(?:[日号])?(?:[\s\n]*[(（]?(?:周[一二三四五六日天]|星期[一二三四五六日天]|[一二三四五六日天])[)）]?)?$"
)
_HHMM_RE = re.compile(r"(?:^|[\sT\-~～(（\[【,;；/])([01]?\d|2[0-3]):([0-5]\d)(?::[0-5]\d)?")
_HHMM_ANY_RE = re.compile(r"(?<!\d)([01]?\d|2[0-3]):([0-5]\d)(?::[0-5]\d)?(?!\d)")
_COL_LETTERS_RE = re.compile(r"^([A-Za-z]+)")
_PAREN_SUFFIX_RE = re.compile(r"\s*[(（][^()（）]*[)）]\s*$")
_WEEKDAY_CELL_RE = re.compile(r"^(?:周|星期)?[一二三四五六日天]$")

_SUPPORTED_FILE_EXTS = {".xlsx", ".csv", ".json"}
_EXCEL_BASE_DT = datetime(1899, 12, 30)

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

_POSITIVE_WORK_KEYWORDS = (
    "正常",
    "出勤",
    "出差",
    "外勤",
    "加班",
    "补卡",
    "迟到",
    "早退",
    "缺卡",
    "✓",
    "√",
    "normal",
    "present",
)

_SUMMARY_ROW_PREFIXES = ("合计", "总计", "小计", "统计", "说明", "备注", "注：", "注:", "制表", "导出")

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
    "打卡日期",
    "工作日期",
    "出勤日期",
)

_SINGLE_PUNCH_CANDIDATES = (
    "attendancetime",
    "punchtime",
    "clocktime",
    "signtime",
    "checktime",
    "dktime",
    "dksj",
    "打卡时间",
    "考勤时间",
    "签到时间",
    "刷卡时间",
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
    "上班打卡时间",
    "上班时间",
    "首次打卡",
    "首次打卡时间",
    "最早打卡",
    "最早打卡时间",
    "第一次打卡",
    "签入时间",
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
    "下班打卡时间",
    "下班时间",
    "末次打卡",
    "末次打卡时间",
    "最晚打卡",
    "最晚打卡时间",
    "最后一次打卡",
    "签退时间",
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
    "打卡明细",
    "打卡时间列表",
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
    "考勤结果",
    "打卡状态",
    "打卡结果",
    "假勤状态",
    "出勤状态",
    "异常情况",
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
    "员工姓名",
    "成员姓名",
    "成员",
    "员工",
    "人员",
    "打卡人",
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
    """从 '08:40' / '2026-12-01 08:37:12' / '2026-12-01T17:35:00' / Excel 时间小数中提取分钟数（0~1439）。"""
    if raw is None:
        return None
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        return _parse_excel_time_float(float(raw))

    text = str(raw).strip()
    if not text or text.startswith("0001") or text.startswith("1900"):
        return None
    m = _HHMM_RE.search(text)
    if m:
        hour = int(m.group(1))
        minute = int(m.group(2))
        return hour * 60 + minute

    try:
        num = float(text)
    except ValueError:
        return None
    return _parse_excel_time_float(num)


def _parse_excel_time_float(num: float) -> int | None:
    """解析 Excel 小数时间（0<x<1）或日期时间序列值（35000~65000 且带小数部分）。"""
    if 0.0 < num < 1.0:
        mins = int(round(num * 1440))
        return max(0, min(23 * 60 + 59, mins))
    if 35000.0 <= num <= 65000.0:
        frac = num - int(num)
        if frac > 1e-6:
            mins = int(round(frac * 1440))
            return max(0, min(23 * 60 + 59, mins))
    return None


def _extract_all_hhmm(raw: Any) -> list[int]:
    """从一段文本（可能含多行或多组打卡时间）中提取所有合法 HH:MM 分钟数并升序去重。"""
    if raw is None:
        return []
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        parsed = _parse_excel_time_float(float(raw))
        return [parsed] if parsed is not None else []
    text = str(raw).strip()
    if not text:
        return []
    found = [int(h) * 60 + int(m) for h, m in _HHMM_ANY_RE.findall(text)]
    if found:
        return sorted(set(found))
    single = parse_hhmm(text)
    return [single] if single is not None else []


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
# 通用考勤 JSON / CSV / XLSX 解析器
# ============================================================


def _normalize_header_key(raw_key: Any) -> str:
    text = str(raw_key or "").strip().replace("\r", "").replace("\n", "")
    text = re.sub(r"\s+", "", text)
    return text.lower()


def _strip_header_parens(key: str) -> str:
    return _PAREN_SUFFIX_RE.sub("", key).strip()


def _extract_iso_date(raw: Any) -> str | None:
    if raw is None:
        return None
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        if 35000.0 <= float(raw) <= 65000.0:
            return (_EXCEL_BASE_DT + timedelta(days=int(float(raw)))).date().isoformat()
        return None

    text = str(raw).strip()
    if not text or text.startswith(("0000", "0001", "1900")):
        return None
    m = _DATE_YMD_RE.search(text)
    if m:
        try:
            dt = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            return dt.isoformat()
        except ValueError:
            return None

    m2 = _DATE_COMPACT_RE.match(text)
    if m2:
        try:
            return date(int(m2.group(1)), int(m2.group(2)), int(m2.group(3))).isoformat()
        except ValueError:
            return None

    try:
        num = float(text)
        if 35000.0 <= num <= 65000.0:
            return (_EXCEL_BASE_DT + timedelta(days=int(num))).date().isoformat()
    except ValueError:
        pass
    return None


def _lookup_field(record: dict[str, Any], candidates: tuple[str, ...]) -> Any:
    lower_map: dict[str, Any] = {}
    stripped_map: dict[str, Any] = {}
    for k, v in record.items():
        norm = _normalize_header_key(k)
        if not norm:
            continue
        if norm not in lower_map or lower_map[norm] in (None, ""):
            lower_map[norm] = v
        stripped = _strip_header_parens(norm)
        if stripped and (stripped not in stripped_map or stripped_map[stripped] in (None, "")):
            stripped_map[stripped] = v

    for cand in candidates:
        if cand in lower_map:
            val = lower_map[cand]
            if val is not None and str(val).strip() != "":
                return val
    for cand in candidates:
        if cand in stripped_map:
            val = stripped_map[cand]
            if val is not None and str(val).strip() != "":
                return val
    return None


def _extract_punch_list(raw: Any) -> list[int]:
    """从数组/逗号分隔字符串/对象列表中提取所有合法 HH:MM 分钟值。"""
    results: list[int] = []
    if raw is None:
        return results
    if isinstance(raw, str):
        found = _extract_all_hhmm(raw)
        if found:
            return found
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


def _extract_record_date(rec: dict[str, Any]) -> str | None:
    """优先从日期列提取 YYYY-MM-DD；若表只有带日期的打卡时间列（如企微流水），则回退从中提取日期。"""
    raw_date = _lookup_field(rec, _DATE_FIELD_CANDIDATES)
    iso = _extract_iso_date(raw_date)
    if iso:
        return iso
    for group in (_SINGLE_PUNCH_CANDIDATES, _CLOCK_IN_CANDIDATES, _CLOCK_OUT_CANDIDATES):
        val = _lookup_field(rec, group)
        iso = _extract_iso_date(val)
        if iso:
            return iso
    return None


def parse_attendance_payload(
    payload: Any,
    *,
    start_date: date,
    end_date: date,
    source: Literal["api", "file", "mock"] = "api",
) -> list[DailyAttendance]:
    """将小程序接口或本地文件中的考勤数据解析为标准 DailyAttendance 列表。"""
    raw_items = _find_record_list(payload)
    by_date: dict[str, DailyAttendance] = {}

    for rec in raw_items:
        iso_date = _extract_record_date(rec)
        if not iso_date:
            continue
        dt = date.fromisoformat(iso_date)
        if dt < start_date or dt > end_date:
            continue

        ci_min = parse_hhmm(_lookup_field(rec, _CLOCK_IN_CANDIDATES))
        co_min = parse_hhmm(_lookup_field(rec, _CLOCK_OUT_CANDIDATES))

        # 兼容单条打卡流水格式（如 Seamaty 的 {"DateTime": "...", "Name": "...", "AttendanceTime": "..."}）
        single_raw = _lookup_field(rec, _SINGLE_PUNCH_CANDIDATES)
        single_punches = _extract_all_hhmm(single_raw)
        if single_punches:
            if len(single_punches) >= 2:
                all_s = [t for t in (ci_min, co_min, *single_punches) if t is not None]
                ci_min, co_min = min(all_s), max(all_s)
            else:
                single_punch = single_punches[0]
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
        explicit_positive_work = any(kw in status_low for kw in _POSITIVE_WORK_KEYWORDS)
        # 若显式标了休息/请假且没有任何打卡，则视为不出勤；只要有实际打卡（如周末加班或半天请假）或明确标记正常/出差/外勤，记为出勤
        is_working = (
            has_punch
            or (not explicit_non_work and explicit_positive_work)
            or (not explicit_non_work and dt.weekday() < 5 and status_str != "")
        )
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


# ============================================================
# 纯标准库 .xlsx / .csv 表格读取与多结构识别（明细 / 流水 / 企微横向日历）
# ============================================================


def _col_letters_to_index(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _read_xlsx_sheets(path: Path) -> list[tuple[str, list[list[str]]]]:
    """纯标准库按工作簿顺序读取 .xlsx 所有工作表为 `(sheet_name, 二维字符串矩阵)`。"""
    ns_uri = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    pkg_rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    ns = {"s": ns_uri}

    sheets_out: list[tuple[str, list[list[str]]]] = []
    with zipfile.ZipFile(path, "r") as zf:
        names_set = set(zf.namelist())
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in names_set:
            sst_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sst_root.findall("s:si", ns):
                parts = [t.text or "" for t in si.iter(f"{{{ns_uri}}}t")]
                shared_strings.append("".join(parts))

        # 尝试按 workbook.xml 顺序解析 sheet 名称与文件路径
        sheet_entries: list[tuple[str, str]] = []
        if "xl/workbook.xml" in names_set and "xl/_rels/workbook.xml.rels" in names_set:
            rel_map: dict[str, str] = {}
            rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            for rel in rels_root.findall(f"{{{pkg_rel_ns}}}Relationship"):
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "").lstrip("/")
                if rid and target:
                    if not target.startswith("xl/"):
                        target = f"xl/{target}"
                    rel_map[rid] = target

            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            for sh in wb_root.findall(".//s:sheets/s:sheet", ns):
                s_name = sh.attrib.get("name", "")
                rid = sh.attrib.get(f"{{{rel_ns}}}id", "")
                target = rel_map.get(rid, "")
                if target in names_set:
                    sheet_entries.append((s_name, target))

        if not sheet_entries:
            sheet_entries = [
                (Path(n).stem, n)
                for n in sorted(names_set)
                if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")
            ]

        for s_name, target in sheet_entries:
            sheet_root = ET.fromstring(zf.read(target))
            rows_matrix: list[list[str]] = []
            for row_el in sheet_root.findall(".//s:sheetData/s:row", ns):
                row_vals: list[str] = []
                for cell in row_el.findall("s:c", ns):
                    ref = cell.attrib.get("r", "")
                    m = _COL_LETTERS_RE.match(ref)
                    col_idx = _col_letters_to_index(m.group(1)) if m else len(row_vals)
                    while len(row_vals) <= col_idx:
                        row_vals.append("")

                    cell_type = cell.attrib.get("t", "")
                    if cell_type == "inlineStr":
                        val = "".join(t.text or "" for t in cell.iter(f"{{{ns_uri}}}t"))
                    elif cell_type == "s":
                        v_el = cell.find("s:v", ns)
                        s_idx = int(v_el.text) if (v_el is not None and v_el.text and v_el.text.isdigit()) else -1
                        val = shared_strings[s_idx] if 0 <= s_idx < len(shared_strings) else ""
                    else:
                        v_el = cell.find("s:v", ns)
                        val = v_el.text if (v_el is not None and v_el.text is not None) else ""
                    row_vals[col_idx] = val
                if any(v.strip() for v in row_vals):
                    rows_matrix.append(row_vals)
            if rows_matrix:
                sheets_out.append((s_name, rows_matrix))

    return sheets_out


def _read_csv_matrix(path: Path) -> list[list[str]]:
    """自动兼容 UTF-8-SIG / UTF-8 / GB18030 / GBK 读取 CSV 为二维矩阵。"""
    raw_bytes = path.read_bytes()
    text: str | None = None
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw_bytes.decode("utf-8", errors="replace")

    reader = csv.reader(io.StringIO(text, newline=""))
    return [row for row in reader if any(cell.strip() for cell in row)]


def _extract_year_month_from_text(text: str) -> tuple[int, int] | None:
    m = _YM_RE.search(text)
    if m:
        return int(m.group(1)), int(m.group(2))
    m2 = _YM_COMPACT_RE.search(text)
    if m2:
        return int(m2.group(1)), int(m2.group(2))
    return None


def _parse_calendar_day_header(
    raw_cell: str,
    *,
    fallback_ym: tuple[int, int] | None,
) -> str | None:
    """解析横向月度考勤表中的日期表头（支持 YYYY-MM-DD / Excel序列 / MM-DD / 1..31 / 1日(二)）。"""
    text = raw_cell.strip()
    if not text:
        return None
    full_iso = _extract_iso_date(text)
    if full_iso:
        return full_iso

    m_md = _MD_RE.match(text)
    if m_md and fallback_ym is not None:
        try:
            return date(fallback_ym[0], int(m_md.group(1)), int(m_md.group(2))).isoformat()
        except ValueError:
            return None

    m_day = _DAY_HEADER_RE.match(text)
    if m_day and fallback_ym is not None:
        try:
            return date(fallback_ym[0], fallback_ym[1], int(m_day.group(1))).isoformat()
        except ValueError:
            return None
    return None


def _is_summary_row(row: list[str]) -> bool:
    for cell in row[:3]:
        s = cell.strip()
        if s:
            return any(s.startswith(prefix) for prefix in _SUMMARY_ROW_PREFIXES)
    return False


def _header_matches_any(cell: str, candidates: tuple[str, ...]) -> bool:
    norm = _normalize_header_key(cell)
    if not norm:
        return False
    stripped = _strip_header_parens(norm)
    return norm in candidates or stripped in candidates


def _detect_row_table_header_idx(matrix: list[list[str]]) -> int | None:
    """在前 20 行内定位按行记录的考勤表头（支持按日明细表与单次打卡流水表）。"""
    all_att_cols = (
        _CLOCK_IN_CANDIDATES
        + _CLOCK_OUT_CANDIDATES
        + _SINGLE_PUNCH_CANDIDATES
        + _PUNCH_LIST_CANDIDATES
        + _STATUS_CANDIDATES
    )
    scan_limit = min(20, len(matrix))
    for idx in range(scan_limit):
        row = matrix[idx]
        has_date_col = any(_header_matches_any(c, _DATE_FIELD_CANDIDATES) for c in row)
        has_single_punch = any(_header_matches_any(c, _SINGLE_PUNCH_CANDIDATES) for c in row)
        has_att_col = any(_header_matches_any(c, all_att_cols) for c in row)
        has_emp_col = any(_header_matches_any(c, _EMPLOYEE_NAME_CANDIDATES) for c in row)
        if has_date_col and has_att_col:
            return idx
        # 兼容无独立日期列、只有「姓名 + 打卡时间」的流水表
        if has_single_punch and (has_emp_col or sum(1 for c in row if c.strip()) >= 2):
            return idx
    return None


def _detect_calendar_matrix_header(
    matrix: list[list[str]],
    *,
    hint_texts: list[str],
    default_ym: tuple[int, int] | None,
) -> tuple[int, int | None, dict[int, str]] | None:
    """探测企微/HR 横向月度日历矩阵表，返回 `(header_row_idx, emp_col_idx, {col_idx: iso_date})`。"""
    scan_limit = min(20, len(matrix))
    hint_ym: tuple[int, int] | None = None
    for txt in hint_texts:
        hint_ym = _extract_year_month_from_text(txt)
        if hint_ym is not None:
            break

    for idx in range(scan_limit):
        row = matrix[idx]
        # 优先从表内标题行提取年月（如“统计时间：2026-12-01 至 2026-12-31”），其次工作表名/文件名，最后查询单月兜底
        row_ym: tuple[int, int] | None = None
        for prev_row in matrix[:idx]:
            joined = " ".join(c.strip() for c in prev_row if c.strip())
            ym = _extract_year_month_from_text(joined)
            if ym is not None:
                row_ym = ym
                break
        if row_ym is None:
            row_ym = hint_ym or default_ym

        day_cols: dict[int, str] = {}
        for col_idx, cell in enumerate(row):
            iso = _parse_calendar_day_header(cell, fallback_ym=row_ym)
            if iso is not None:
                day_cols[col_idx] = iso

        if len(day_cols) >= 5:
            # 找姓名列（支持跨行合并单元格导致“姓名”在上一行的情况）
            emp_col: int | None = None
            candidate_rows = [row] + ([matrix[idx - 1]] if idx > 0 else [])
            for crow in candidate_rows:
                for col_idx, cell in enumerate(crow):
                    if col_idx in day_cols:
                        continue
                    if _header_matches_any(cell, _EMPLOYEE_NAME_CANDIDATES):
                        emp_col = col_idx
                        break
                if emp_col is not None:
                    break
            return idx, emp_col, day_cols
    return None


def _extract_records_from_matrix(
    matrix: list[list[str]],
    *,
    hint_texts: list[str],
    default_ym: tuple[int, int] | None,
) -> list[dict[str, Any]]:
    """自动识别行式明细/流水表或横向日历矩阵表，统一转换为标准记录字典列表。"""
    if len(matrix) < 2:
        return []

    # 1. 优先尝试横向月度日历矩阵表（因为企微月报可能也有“备注/状态”列，先用 >=5 天列特征精准区分）
    cal = _detect_calendar_matrix_header(matrix, hint_texts=hint_texts, default_ym=default_ym)
    if cal is not None:
        hdr_idx, emp_col, day_cols = cal
        records: list[dict[str, Any]] = []
        for row in matrix[hdr_idx + 1 :]:
            if _is_summary_row(row):
                continue
            # 跳过紧跟日期行下面的星期子表头行（如 一 / 二 / 三 / 四 / 五 / 六 / 日）
            weekday_hits = sum(
                1
                for c_idx in day_cols
                if c_idx < len(row) and _WEEKDAY_CELL_RE.match(row[c_idx].strip())
            )
            if weekday_hits >= 5:
                continue

            emp_name = row[emp_col].strip() if (emp_col is not None and emp_col < len(row)) else ""
            if emp_col is not None and not emp_name:
                continue

            for c_idx, iso_date in day_cols.items():
                if c_idx >= len(row):
                    continue
                cell_val = row[c_idx].strip()
                if not cell_val or cell_val in ("-", "--", "/", "—", "无"):
                    continue
                times = _extract_all_hhmm(cell_val)
                rec: dict[str, Any] = {
                    "work_date": iso_date,
                    "employee_name": emp_name,
                    "status": cell_val,
                }
                if times:
                    rec["punchtimes"] = [format_hhmm(t) for t in times]
                records.append(rec)
        return records

    # 2. 常规行式表（按日明细表 / 单次打卡流水表）
    hdr_idx = _detect_row_table_header_idx(matrix)
    if hdr_idx is None:
        return []

    headers = [h.strip() for h in matrix[hdr_idx]]
    records = []
    for row in matrix[hdr_idx + 1 :]:
        if _is_summary_row(row):
            continue
        row_dict: dict[str, Any] = {}
        for i, h in enumerate(headers):
            if not h:
                continue
            row_dict[h] = row[i].strip() if i < len(row) else ""
        if any(str(v).strip() for v in row_dict.values()):
            records.append(row_dict)
    return records


# ============================================================
# 多人汇总表姓名过滤 & 本地文件/文件夹批量加载
# ============================================================


def _clean_employee_name(raw: str) -> str:
    return _PAREN_SUFFIX_RE.sub("", (raw or "").strip()).strip()


def _employee_name_matches(rec_name: str, target_user: str, *, fuzzy: bool = False) -> bool:
    a = _clean_employee_name(rec_name).lower()
    b = _clean_employee_name(target_user).lower()
    if not a or not b:
        return False
    if a == b:
        return True
    if fuzzy:
        return b in a or a in b
    return False


def _filter_records_by_employee(
    records: list[dict[str, Any]],
    *,
    target_user: str,
    source_label: str,
) -> tuple[list[dict[str, Any]], str]:
    """当本地考勤表包含多名员工时自动按目标姓名过滤；单人表或无姓名列直接全量保留。"""
    unique_names: list[str] = []
    seen_low: set[str] = set()
    for rec in records:
        raw_emp = _lookup_field(rec, _EMPLOYEE_NAME_CANDIDATES)
        name = str(raw_emp).strip() if raw_emp is not None else ""
        if not name:
            continue
        key = _clean_employee_name(name).lower()
        if key and key not in seen_low:
            seen_low.add(key)
            unique_names.append(name)

    if len(unique_names) <= 1:
        return records, (unique_names[0] if unique_names else "")

    cleaned_target = target_user.strip()
    preview_names = "、".join(unique_names[:12]) + (f" 等共 {len(unique_names)} 人" if len(unique_names) > 12 else "")
    if not cleaned_target:
        raise ValueError(
            f"本地考勤文件（{source_label}）包含多名员工记录（{preview_names}），"
            "请先配置你的姓名（worklog.employee_name 或 worklog.attendance_user），或在工作日志菜单 [7] 设置姓名过滤。"
        )

    # 先精确匹配（忽略括号部门后缀与大小写），未命中再宽松包含匹配
    matched = [
        rec
        for rec in records
        if _employee_name_matches(str(_lookup_field(rec, _EMPLOYEE_NAME_CANDIDATES) or ""), cleaned_target, fuzzy=False)
    ]
    if not matched:
        matched = [
            rec
            for rec in records
            if _employee_name_matches(str(_lookup_field(rec, _EMPLOYEE_NAME_CANDIDATES) or ""), cleaned_target, fuzzy=True)
        ]

    if not matched:
        raise ValueError(
            f"本地考勤文件（{source_label}）包含 {len(unique_names)} 名员工，但未匹配到姓名「{cleaned_target}」。\n"
            f"文件中可选姓名：{preview_names}。\n"
            "请在工作日志菜单 [7]「配置考勤打卡来源」中修改姓名过滤，或核对 config.yaml 中的 employee_name。"
        )

    first_matched_name = str(_lookup_field(matched[0], _EMPLOYEE_NAME_CANDIDATES) or cleaned_target).strip()
    return matched, first_matched_name


def _discover_attendance_files(source_path: Path) -> list[Path]:
    if not source_path.exists():
        raise FileNotFoundError(f"本地打卡路径不存在: {source_path}")
    if source_path.is_file():
        if source_path.suffix.lower() == ".xls":
            raise ValueError(
                f"暂不支持老式 .xls 二进制格式（{source_path.name}），请用 Excel/WPS「另存为 .xlsx」后再导入。"
            )
        return [source_path]
    if source_path.is_dir():
        files = [
            p
            for p in sorted(source_path.iterdir())
            if p.is_file()
            and not p.name.startswith((".", "~$"))
            and p.suffix.lower() in _SUPPORTED_FILE_EXTS
        ]
        if not files:
            xls_files = [
                p for p in sorted(source_path.iterdir())
                if p.is_file() and not p.name.startswith((".", "~$")) and p.suffix.lower() == ".xls"
            ]
            if xls_files:
                raise ValueError(
                    f"目录 {source_path} 中仅检测到老式 .xls 文件（如 {xls_files[0].name}），请先用 Excel/WPS「另存为 .xlsx」。"
                )
            raise ValueError(f"目录 {source_path} 中未找到可读取的考勤文件（支持 .xlsx / .csv / .json）。")
        return files
    raise FileNotFoundError(f"无效的本地打卡路径: {source_path}")


def _read_single_attendance_file_records(
    file_path: Path,
    *,
    default_ym: tuple[int, int] | None,
) -> list[dict[str, Any]]:
    suffix = file_path.suffix.lower()
    if suffix == ".json":
        raw = json.loads(file_path.read_text(encoding="utf-8-sig"))
        return _find_record_list(raw)

    if suffix == ".xlsx" or file_path.read_bytes()[:4] == b"PK\x03\x04":
        sheets = _read_xlsx_sheets(file_path)
        all_recs: list[dict[str, Any]] = []
        for sheet_name, matrix in sheets:
            recs = _extract_records_from_matrix(
                matrix,
                hint_texts=[sheet_name, file_path.stem],
                default_ym=default_ym,
            )
            all_recs.extend(recs)
        return all_recs

    # 默认按 CSV（自动兼容 UTF-8 / GBK / GB18030，且同样支持前置标题行与横向矩阵）
    matrix = _read_csv_matrix(file_path)
    return _extract_records_from_matrix(
        matrix,
        hint_texts=[file_path.stem],
        default_ym=default_ym,
    )


def load_attendance_from_path(
    source_path: Path,
    *,
    start_date: date,
    end_date: date,
    target_user: str = "",
) -> tuple[list[DailyAttendance], str]:
    """从单个文件或目录批量加载本地打卡记录（.xlsx/.csv/.json），返回 `(记录列表, 来源说明)`。"""
    files = _discover_attendance_files(source_path)
    default_ym = (
        (start_date.year, start_date.month)
        if (start_date.year == end_date.year and start_date.month == end_date.month)
        else None
    )

    all_raw_records: list[dict[str, Any]] = []
    loaded_file_names: list[str] = []
    for fpath in files:
        recs = _read_single_attendance_file_records(fpath, default_ym=default_ym)
        if recs:
            all_raw_records.extend(recs)
            loaded_file_names.append(fpath.name)

    if not all_raw_records:
        raise ValueError(
            f"未能从本地打卡文件（{source_path.name}）中识别到有效的考勤表结构。\n"
            "请确认表头包含「日期 + 上班打卡/下班打卡/打卡时间/状态」或企微月度日历列；"
            "也可在工作日志菜单 [7] 导出标准空白 Excel 模板按模板填写。"
        )

    filtered_records, matched_user = _filter_records_by_employee(
        all_raw_records,
        target_user=target_user,
        source_label=source_path.name,
    )

    items = parse_attendance_payload(
        filtered_records,
        start_date=start_date,
        end_date=end_date,
        source="file",
    )

    if not items:
        all_dates = sorted(
            d for d in (_extract_record_date(r) for r in filtered_records) if d is not None
        )
        if all_dates:
            raise ValueError(
                f"本地打卡文件（{source_path.name}）在所选日期 {start_date.isoformat()} ～ {end_date.isoformat()} 内无匹配记录"
                f"（文件内实际日期范围：{all_dates[0]} ～ {all_dates[-1]}）。\n"
                "请检查所选月份/起止日期，或在工作日志菜单 [7] 更换考勤文件 / 切回公司小程序模式。"
            )
        raise ValueError(
            f"本地打卡文件（{source_path.name}）未解析出有效日期记录，请核对日期列格式（推荐 YYYY-MM-DD）或使用标准模板。"
        )

    working_cnt = sum(1 for i in items if i.is_working_day)
    if source_path.is_dir():
        loc_desc = f"{source_path.name}/ · {len(loaded_file_names)} 个文件"
    else:
        loc_desc = source_path.name
    user_part = f"，人员：{matched_user}" if matched_user else ""
    summary = f"本地打卡文件（{loc_desc}{user_part}，共 {working_cnt} 个出勤日）"
    return items, summary


def load_attendance_file(
    file_path: Path,
    *,
    start_date: date,
    end_date: date,
    target_user: str = "",
) -> list[DailyAttendance]:
    """从本地 .xlsx / .csv / .json 文件或目录读取打卡记录（兼容单文件与文件夹）。"""
    items, _ = load_attendance_from_path(
        file_path,
        start_date=start_date,
        end_date=end_date,
        target_user=target_user,
    )
    return items


def export_attendance_template_xlsx(
    output_path: Path,
    *,
    employee_name: str = "",
    month: str = "",
) -> Path:
    """导出标准空白本地打卡 Excel (.xlsx) 模板（含示例行与填写说明，导出后可直接回读）。"""
    target_month = month.strip() or get_current_month()
    try:
        year, mon = map(int, target_month.split("-"))
    except ValueError:
        today = date.today()
        year, mon = today.year, today.month
        target_month = f"{year:04d}-{mon:02d}"

    sample_person = employee_name.strip() or "张三"
    # 找该月前 3 个工作日 + 1 个周六作为直观示例
    workdays: list[date] = []
    weekend_day: date | None = None
    last_d = calendar.monthrange(year, mon)[1]
    for d_num in range(1, last_d + 1):
        dt = date(year, mon, d_num)
        if dt.weekday() < 5 and len(workdays) < 3:
            workdays.append(dt)
        elif dt.weekday() == 5 and weekend_day is None:
            weekend_day = dt
        if len(workdays) >= 3 and weekend_day is not None:
            break

    d1 = workdays[0].isoformat() if len(workdays) >= 1 else f"{target_month}-01"
    d2 = workdays[1].isoformat() if len(workdays) >= 2 else f"{target_month}-02"
    d3 = workdays[2].isoformat() if len(workdays) >= 3 else f"{target_month}-03"
    d4 = weekend_day.isoformat() if weekend_day is not None else f"{target_month}-06"

    main_cols = [
        SheetColumn("日期", width=16.0, align="center"),
        SheetColumn("姓名", width=12.0, align="center"),
        SheetColumn("上班打卡", width=14.0, align="center"),
        SheetColumn("下班打卡", width=14.0, align="center"),
        SheetColumn("状态", width=12.0, align="center"),
        SheetColumn("备注", width=34.0, align="left"),
    ]
    sample_rows = [
        [d1, sample_person, "08:35", "17:38", "正常", "示例：正常工作日（填真实数据前请覆盖或删除示例行）"],
        [d2, sample_person, "08:38", "20:55", "加班", "示例：工作日加班（>18:15 自动按 30 分钟取整）"],
        [d3, sample_person, "", "", "年假", "示例：请假/休息日（留空打卡时间并填 年假/病假/调休/休息）"],
        [d4, sample_person, "09:05", "17:40", "周末加班", "示例：周末出勤加班（若无周末加班可不写）"],
    ]

    guide_cols = [
        SheetColumn("填写项 / 规则", width=22.0, align="left"),
        SheetColumn("说明", width=68.0, align="left"),
    ]
    guide_rows = [
        ["日期格式", "推荐 YYYY-MM-DD（如 2026-12-01），也兼容 Excel 日期格式与 YYYY/MM/DD。"],
        ["上班 / 下班打卡", "推荐 HH:MM（如 08:35 / 17:38），也支持完整时间如 2026-12-01 08:35:12；若同日有多条流水行会自动取最早和最晚。"],
        ["请假 / 休息日", "打卡时间留空，并在「状态」列填写：休息 / 年假 / 病假 / 事假 / 调休 / 节假日，生成日志时将自动跳过。"],
        ["多人汇总表", "支持直接放入部门/团队多人考勤表（含企业微信导出的横向月度日历表），系统会按本人姓名自动过滤。"],
        ["多月批量导入", "跨月补写日志时，可将多个月的 .xlsx/.csv 放在同一个文件夹里，配置考勤路径时直接拖入该文件夹即可。"],
        ["如何启用", "在助手主菜单选 [2] 工作日志 -> [7] 配置考勤打卡来源 -> 切换为「本地打卡文件」并拖入本文件即可。"],
    ]

    return write_xlsx_workbook(
        output_path,
        [
            SheetSpec(name="考勤打卡记录", columns=main_cols, rows=sample_rows),
            SheetSpec(name="填写说明", columns=guide_cols, rows=guide_rows),
        ],
    )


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
            try:
                parsed = load_attendance_file(mock_file, start_date=start_date, end_date=end_date)
                if parsed:
                    return [item.model_copy(update={"source": "mock"}) for item in parsed]
            except ValueError:
                pass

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
    attendance_source_override: AttendanceSource | None = None,
    attendance_user: str = "",
    extra_activity_dates: set[str] | None = None,
) -> tuple[list[DailyAttendance], str]:
    """按配置的考勤模式加载考勤记录，返回 `(DailyAttendance 列表, 来源说明文案)`。"""
    # 1. 本地打卡文件模式（单次 --attendance-file 覆盖，或配置已切换为 attendance_source == "file"）
    effective_source: AttendanceSource = (
        "file"
        if attendance_file is not None
        else (attendance_source_override or config.worklog.attendance_source)
    )
    if effective_source == "file":
        effective_file = attendance_file
        if effective_file is None and config.worklog.attendance_file.strip():
            effective_file = config.resolve_path(config.worklog.attendance_file)
        if effective_file is None:
            raise ValueError(
                "当前考勤来源已设为「本地打卡文件」，但尚未配置考勤文件路径。\n"
                "请在工作日志菜单 [7]「配置考勤打卡来源」拖入本地打卡 Excel/CSV/JSON 文件或文件夹，或切回「公司小程序」模式。"
            )
        target_user = (
            attendance_user.strip()
            or config.worklog.attendance_user.strip()
            or config.worklog.employee_name.strip()
        )
        return load_attendance_from_path(
            effective_file,
            start_date=start_date,
            end_date=end_date,
            target_user=target_user,
        )

    # 2. 公司小程序模式（默认）：Real 模式且已配置考勤打卡查询接口
    att_ep = config.api.endpoints.attendance_records
    api_returned_empty = False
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
        api_returned_empty = True

    # 3. Mock 模式
    if getattr(api_client, "mode_name", "") == "mock":
        items = build_mock_attendance(start_date, end_date, mock_dir=config.mock_dir_path)
        working_cnt = sum(1 for i in items if i.is_working_day)
        return items, f"Mock 仿真打卡数据（共 {working_cnt} 个出勤日）"

    # 4. Real 模式但尚未抓包对接打卡接口，或接口返回 0 条记录：安全回退到工作日 + Git/禅道活动推断
    items = infer_attendance_from_git(
        start_date,
        end_date,
        commits_by_date,
        config.worklog,
        extra_activity_dates=extra_activity_dates,
    )
    working_cnt = sum(1 for i in items if i.is_working_day)
    if api_returned_empty:
        return (
            items,
            f"自动推断（小程序考勤接口返回 0 条记录，按工作日 08:40-17:30 + 晚间/周末提交推断，共 {working_cnt} 天；"
            "如你在小程序无打卡数据，可在工作日志菜单 [7] 切换为「本地打卡 Excel」模式）",
        )
    return (
        items,
        f"自动推断（尚未对接小程序打卡接口：按工作日 08:40-17:30 + 晚间/周末提交推断，共 {working_cnt} 天；"
        "可在主菜单 [3] 抓包接入，或在工作日志菜单 [7] 切换为本地打卡 Excel）",
    )
