"""每日工作日志补写/生成核心模块（对齐信息技术部项目管理「工作日志表」）。

核心设计：
1. 确定性排期（零时间幻觉）：先由考勤打卡记录 + 规整取整规则 + 仓库项目映射，按「天 + 项目」策略（方案 A）
   确定每天精确的项目、开始时间、结束时间与人员；同一天仅涉及 1 个项目时无论加班与否统一合并为 1 条，
   仅当同一天跨多个项目时才按提交/禅道工作量自动拆分成首尾相连的整点/半点时段。
2. 多角色与多信号源融合（研发 / 测试 / 产品需求 / 兼顾开发与需求）：
   - 研发（dev）：个人 Git 代码提交为主锚点；
   - 测试（qa）：禅道 Bug 导出（创建提报 / 关闭回归 / 复测修改）+ 个人文档/用例提交为主锚点，无记录日结合同仓库团队研发提交与当月目标/自评推测；
   - 产品/需求（pm）：个人需求/原型文档提交（自动透传文件名）为主锚点，无提交日结合同仓库团队文档更新与研发时间线（前置调研评审 / 后置答疑验收）+ 当月目标/自评推测；
   - 混合角色（仓库级 role 覆盖，如某项目配 pm、其他系统配 dev）：按槽位自动切换角色视角，无个人提交日可在候选项目间按上下文择优分配。
3. 长周期连贯分批生成：默认每批最多 15 条，按批次精准注入当月完整自评与绩效目标，并将上一批末尾 3 天日志传入下一批做自然衔接。
4. 多格式交付：输出可直接框选粘贴进企业微信智能表格的 `.xlsx`（含「工作日志表」），
   同步落盘 `.md` 预览、`.tsv`（5 列纯文本方便快速复制）与 `.json` 归档。
"""

from __future__ import annotations

import csv
import io
import json
import subprocess
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Literal

from pydantic import BaseModel, Field

from src.ai_runner import BaseCliRunner, create_ai_runner, get_provider_label
from src.api_client import ApiClientError, PerfApiClient, PerfForm
from src.attendance import (
    DailyAttendance,
    allocate_project_slots,
    collect_attendance_for_range,
    normalize_work_times,
    parse_hhmm,
)
from src.config import (
    WORKLOG_ROLE_LABELS,
    AiProvider,
    AppConfig,
    AttendanceSource,
    WorklogRole,
    get_months_between,
)
from src.git_collector import CommitRecord, GitCollectionResult, GitCollector
from src.prompt_builder import load_notes
from src.task_progress import TaskChecklist
from src.xlsx_writer import SheetColumn, SheetSpec, write_xlsx_workbook
from src.zentao import (
    ZentaoBugEvent,
    ZentaoCollectionResult,
    format_zentao_events_for_prompt,
    load_zentao_events,
)

WEEKDAY_CN = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")

WorklogSourceType = Literal["git", "zentao", "doc", "inferred", "mixed"]

_DOC_EXTENSIONS = {
    ".md",
    ".markdown",
    ".doc",
    ".docx",
    ".xls",
    ".xlsx",
    ".ppt",
    ".pptx",
    ".pdf",
    ".xmind",
    ".rp",
    ".drawio",
    ".vsdx",
    ".txt",
    ".csv",
}
_IMAGE_DOC_EXTENSIONS = {".png", ".jpg", ".jpeg", ".svg", ".gif", ".webp"}
_DOC_PATH_KEYWORDS = (
    "doc",
    "docs",
    "prd",
    "spec",
    "design",
    "需求",
    "原型",
    "用例",
    "测试",
    "方案",
    "文档",
    "设计",
)


# ============================================================
# 领域模型
# ============================================================


class WorklogSlot(BaseModel):
    """预规划好的单条日志槽位（日期、起止时间完全由规则确定，AI 只需填写拆解任务）。"""

    slot_id: str
    work_date: str  # YYYY-MM-DD
    weekday: str
    project: str
    slot_role: WorklogRole = "dev"
    allow_project_override: bool = False
    candidate_projects: list[str] = Field(default_factory=list)
    candidate_project_roles: dict[str, WorklogRole] = Field(default_factory=dict)
    start_hhmm: str
    end_hhmm: str
    start_time_display: str  # 如 2026年12月1日 08:40
    end_time_display: str  # 如 2026年12月1日 17:30
    raw_clock_in: str = ""
    raw_clock_out: str = ""
    is_overtime: bool = False
    attendance_source: str = "inferred"
    attendance_note: str = ""
    day_commits: list[CommitRecord] = Field(default_factory=list)
    prev_context_commits: list[CommitRecord] = Field(default_factory=list)
    next_context_commits: list[CommitRecord] = Field(default_factory=list)
    day_zentao_events: list[ZentaoBugEvent] = Field(default_factory=list)
    prev_zentao_events: list[ZentaoBugEvent] = Field(default_factory=list)
    next_zentao_events: list[ZentaoBugEvent] = Field(default_factory=list)
    team_context_lines: list[str] = Field(default_factory=list)


class WorklogAiEntry(BaseModel):
    """AI 返回的单条拆解任务结果。"""

    slot_id: str = Field(description="必须与输入清单中的 slot_id 完全一致")
    project: str = Field(
        default="",
        description="仅当槽位明确标记为可多项目动态择优时填写候选项目名；其余槽位请留空或与输入项目保持一致",
    )
    task: str = Field(
        description="极简干练的拆解任务正文（默认 12~40 字单行，只说模块级做了什么/测了什么/梳理了什么，不写底层实现细节）"
    )
    source_type: WorklogSourceType = Field(
        default="git",
        description="git（代码提交）| zentao（禅道Bug记录）| doc（文档/用例提交）| mixed（多来源）| inferred（上下文推测）",
    )
    commit_refs: list[str] = Field(default_factory=list, description="关联的短 commit hash 列表")
    zentao_refs: list[str] = Field(default_factory=list, description="关联的禅道 Bug 编号列表")


class WorklogAiBatchResult(BaseModel):
    """单批次 AI 结构化输出。"""

    summary: str = Field(default="", description="本批次工作日志一句话总结")
    entries: list[WorklogAiEntry] = Field(min_length=1, description="与输入 slot_id 一一对应的拆解任务列表")


class WorklogEntry(BaseModel):
    """最终落盘与导出的单条工作日志记录（直接对应工作日志表行）。"""

    slot_id: str
    work_date: str
    weekday: str
    project: str
    role: WorklogRole = "dev"
    task: str
    start_time: str  # 2026年12月1日 08:40
    end_time: str  # 2026年12月1日 17:30
    person: str
    hours: float
    days_fraction: float
    raw_clock_in: str = ""
    raw_clock_out: str = ""
    is_overtime: bool = False
    attendance_source: str = "inferred"
    attendance_note: str = ""
    source_type: WorklogSourceType = "git"
    commit_refs: list[str] = Field(default_factory=list)
    zentao_refs: list[str] = Field(default_factory=list)


class WorklogDraft(BaseModel):
    """完整周期的工作日志草稿归档。"""

    period_label: str
    start_date: str
    end_date: str
    employee_name: str
    attendance_summary: str
    role_summary: str = ""
    zentao_summary: str = ""
    summary: str = ""
    entries: list[WorklogEntry] = Field(default_factory=list)

    @property
    def git_backed_count(self) -> int:
        return sum(1 for e in self.entries if e.source_type in ("git", "doc", "mixed"))

    @property
    def zentao_backed_count(self) -> int:
        return sum(1 for e in self.entries if e.source_type == "zentao" or (e.source_type == "mixed" and e.zentao_refs))

    @property
    def evidence_backed_count(self) -> int:
        return sum(1 for e in self.entries if e.source_type != "inferred")

    @property
    def inferred_count(self) -> int:
        return sum(1 for e in self.entries if e.source_type == "inferred")

    @property
    def overtime_count(self) -> int:
        return sum(1 for e in self.entries if e.is_overtime)


# ============================================================
# 时间格式、角色映射与文档文件识别工具
# ============================================================


def format_worklog_datetime(iso_date: str, hhmm: str) -> str:
    """格式化为部门工作日志表标准格式：2026年5月6日 08:40（月日不补零，时分补零）。"""
    dt = date.fromisoformat(iso_date)
    mins = parse_hhmm(hhmm)
    if mins is None:
        return f"{dt.year}年{dt.month}月{dt.day}日 {hhmm}"
    return f"{dt.year}年{dt.month}月{dt.day}日 {mins // 60:02d}:{mins % 60:02d}"


def calc_work_duration(start_hhmm: str, end_hhmm: str) -> tuple[float, float]:
    """计算工时：返回 `(小时数, 按天折算小数)`，与原工作日志表「工时」列公式 `(结束-开始)` 一致。"""
    s = parse_hhmm(start_hhmm)
    e = parse_hhmm(end_hhmm)
    if s is None or e is None or e <= s:
        return 0.0, 0.0
    diff_min = e - s
    hours = round(diff_min / 60.0, 2)
    days_frac = round(diff_min / 1440.0, 9)
    return hours, days_frac


def resolve_default_project(config: AppConfig, project_override: str = "") -> str:
    if project_override.strip():
        return project_override.strip()
    if config.worklog.default_project.strip():
        return config.worklog.default_project.strip()
    if config.git.repos:
        return config.git.repos[0].effective_project_name()
    return "MES"


def resolve_project_roles(
    config: AppConfig,
    *,
    role_override: WorklogRole | None = None,
) -> tuple[WorklogRole, dict[str, WorklogRole]]:
    """解析全局默认角色及各项目对应的有效角色（支持仓库级角色覆盖）。"""
    effective_default: WorklogRole = role_override or config.worklog.role
    project_roles: dict[str, WorklogRole] = {}
    for repo in config.git.repos:
        proj = repo.effective_project_name()
        role = repo.effective_role(effective_default)
        # 若同一项目下有多个仓库，显式非 inherit 角色优先覆盖
        if proj not in project_roles or repo.role != "inherit":
            project_roles[proj] = role
    return effective_default, project_roles


def format_role_summary(default_role: WorklogRole, project_roles: dict[str, WorklogRole]) -> str:
    base_label = WORKLOG_ROLE_LABELS.get(default_role, default_role)
    overrides = [
        f"{proj}={WORKLOG_ROLE_LABELS.get(role, role)}"
        for proj, role in project_roles.items()
        if role != default_role
    ]
    if not overrides:
        return base_label
    return f"默认{base_label}（{' / '.join(overrides)}）"


def _detect_git_global_user_name() -> str:
    """读取本机全局 `git config --global --get user.name` 作为兜底人员姓名。"""
    try:
        res = subprocess.run(
            ["git", "config", "--global", "--get", "user.name"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=5,
            check=False,
        )
        if res.returncode == 0:
            return res.stdout.strip()
    except OSError:
        pass
    return ""


def resolve_employee_name(
    config: AppConfig,
    *,
    name_override: str = "",
    perf_forms: list[PerfForm] | None = None,
    attendance_records: list[DailyAttendance] | None = None,
    zentao_result: ZentaoCollectionResult | None = None,
    git_result: GitCollectionResult | None = None,
    allow_perf_form_name: bool = True,
) -> str:
    if name_override.strip():
        return name_override.strip()
    if config.worklog.employee_name.strip():
        return config.worklog.employee_name.strip()
    if allow_perf_form_name:
        for form in perf_forms or []:
            if form.employee_name.strip():
                return form.employee_name.strip()
        for att in attendance_records or []:
            if att.source == "api" and att.employee_name.strip():
                return att.employee_name.strip()
    for att in attendance_records or []:
        if att.source == "file" and att.employee_name.strip():
            return att.employee_name.strip()
    if zentao_result and zentao_result.matched_user.strip():
        return zentao_result.matched_user.strip()
    if git_result:
        author_counts: Counter[str] = Counter()
        for rep in git_result.repos:
            for c in rep.commits:
                name = c.author_name.strip()
                if name:
                    author_counts[name] += 1
        if author_counts:
            return author_counts.most_common(1)[0][0]
    for author in config.git.authors:
        cleaned = author.strip()
        if cleaned and "@" not in cleaned:
            return cleaned
    return _detect_git_global_user_name()


def _is_doc_file_path(file_path: str) -> bool:
    norm = file_path.replace("\\", "/").strip()
    if not norm:
        return False
    p = Path(norm)
    ext = p.suffix.lower()
    if ext in _DOC_EXTENSIONS:
        return True
    lower_path = norm.lower()
    if ext in _IMAGE_DOC_EXTENSIONS and any(kw in lower_path for kw in _DOC_PATH_KEYWORDS):
        return True
    return False


def extract_doc_filenames(commit: CommitRecord, *, limit: int = 4) -> list[str]:
    """提取提交中涉及的需求/原型/测试用例等可读文档文件名。"""
    names: list[str] = []
    for f in commit.files:
        if not _is_doc_file_path(f):
            continue
        base = Path(f.replace("\\", "/")).name.strip()
        if base and base not in names:
            names.append(base)
        if len(names) >= limit:
            break
    return names


def is_doc_commit(commit: CommitRecord) -> bool:
    """判断一条提交是否主要为文档/需求/原型/测试用例类提交。"""
    if not commit.files:
        return False
    doc_cnt = sum(1 for f in commit.files if _is_doc_file_path(f))
    return doc_cnt > 0 and doc_cnt * 2 >= len(commit.files)


def _clean_commit_subject(raw: str) -> str:
    cleaned = raw.strip()
    for prefix in ("feat:", "fix:", "refactor:", "chore:", "docs:", "perf:", "style:", "test:"):
        if cleaned.lower().startswith(prefix):
            cleaned = cleaned[len(prefix) :].strip()
            break
    return cleaned


# ============================================================
# 确定性槽位排期（方案 A：按天+项目聚合 + 禅道/团队双轨）
# ============================================================


def group_commits_by_date(git_result: GitCollectionResult) -> dict[str, list[CommitRecord]]:
    by_date: dict[str, list[CommitRecord]] = defaultdict(list)
    for rep in git_result.repos:
        for c in rep.commits:
            day_key = c.committed_at[:10]
            if len(day_key) == 10 and day_key[4] == "-" and day_key[7] == "-":
                by_date[day_key].append(c)
    for day_key in by_date:
        by_date[day_key].sort(key=lambda x: x.committed_at)
    return dict(by_date)


def _find_neighbor_commits(
    work_date: date,
    commits_by_date: dict[str, list[CommitRecord]],
    *,
    direction: int,
    window_days: int = 5,
    limit: int = 6,
) -> list[CommitRecord]:
    collected: list[CommitRecord] = []
    for offset in range(1, window_days + 1):
        d = work_date + timedelta(days=offset * direction)
        day_list = commits_by_date.get(d.isoformat(), [])
        if direction < 0:
            collected.extend(reversed(day_list))
        else:
            collected.extend(day_list)
        if len(collected) >= limit:
            break
    result = collected[:limit]
    if direction < 0:
        result.reverse()
    return result


def _find_neighbor_zentao(
    work_date: date,
    zentao_by_date: dict[str, list[ZentaoBugEvent]],
    *,
    direction: int,
    window_days: int = 5,
    limit: int = 6,
) -> list[ZentaoBugEvent]:
    collected: list[ZentaoBugEvent] = []
    for offset in range(1, window_days + 1):
        d = work_date + timedelta(days=offset * direction)
        day_list = zentao_by_date.get(d.isoformat(), [])
        if direction < 0:
            collected.extend(reversed(day_list))
        else:
            collected.extend(day_list)
        if len(collected) >= limit:
            break
    result = collected[:limit]
    if direction < 0:
        result.reverse()
    return result


def _build_team_context_lines(
    work_date: date,
    *,
    role: WorklogRole,
    target_projects: list[str],
    team_commits_by_date: dict[str, list[CommitRecord]],
    max_lines: int = 8,
) -> list[str]:
    """为 qa / pm 槽位构建同仓库团队提交的精简时间线摘要（自动区分文档方案更新与研发代码推进）。"""
    if not team_commits_by_date or not target_projects:
        return []

    project_set = {p.strip() for p in target_projects if p.strip()}
    if role == "qa":
        # 测试重点看前 3 天到后 1 天的团队开发/提测/文档更新
        offsets = list(range(-3, 2))
    elif role == "pm":
        # 产品/需求看前 3 天到后 7 天（后几天的开发新功能反推当下需求梳理/评审，前几天对应答疑/验收）
        offsets = list(range(-3, 8))
    else:
        offsets = list(range(-3, 5))

    lines: list[str] = []
    for offset in offsets:
        d = work_date + timedelta(days=offset)
        iso = d.isoformat()
        day_all = [
            c
            for c in team_commits_by_date.get(iso, [])
            if (c.project_name.strip() or "") in project_set
        ]
        if not day_all:
            continue

        rel_tag = "当天" if offset == 0 else (f"前{-offset}天" if offset < 0 else f"后{offset}天")
        by_proj: dict[str, list[CommitRecord]] = {}
        for c in day_all:
            by_proj.setdefault(c.project_name.strip(), []).append(c)

        for proj, clist in by_proj.items():
            doc_items: list[str] = []
            code_items: list[str] = []
            for c in clist:
                doc_names = extract_doc_filenames(c, limit=2)
                subj = _clean_commit_subject(c.subject)
                if doc_names and (is_doc_commit(c) or role == "pm"):
                    desc = f"{', '.join(doc_names)}" + (f"({subj[:24]})" if subj else "")
                    if desc not in doc_items:
                        doc_items.append(desc)
                if not is_doc_commit(c) and subj:
                    short_subj = subj[:34] + ("…" if len(subj) > 34 else "")
                    if short_subj not in code_items:
                        code_items.append(short_subj)

            parts: list[str] = []
            if doc_items:
                parts.append("文档/方案更新: " + "；".join(doc_items[:3]))
            if code_items:
                parts.append(f"研发推进({len(clist)}提交): " + "；".join(code_items[:3]))
            if parts:
                lines.append(f"`{iso}`（{rel_tag}）[{proj}] " + " | ".join(parts))
            if len(lines) >= max_lines:
                return lines
    return lines


def build_worklog_slots(
    attendance_records: list[DailyAttendance],
    commits_by_date: dict[str, list[CommitRecord]],
    config: AppConfig,
    *,
    default_project: str,
    zentao_by_date: dict[str, list[ZentaoBugEvent]] | None = None,
    team_commits_by_date: dict[str, list[CommitRecord]] | None = None,
    project_roles: dict[str, WorklogRole] | None = None,
    default_role: WorklogRole = "dev",
) -> list[WorklogSlot]:
    """根据出勤日 + 规整工时 + 个人 Git / 禅道事件 + 团队动态生成日志槽位清单。"""
    working_days = sorted(
        [a for a in attendance_records if a.is_working_day],
        key=lambda a: a.work_date,
    )
    strategy = config.worklog.split_strategy
    zt_map = zentao_by_date or {}
    team_map = team_commits_by_date or {}
    proj_roles: dict[str, WorklogRole] = dict(project_roles or {})
    if default_project and default_project not in proj_roles:
        proj_roles[default_project] = default_role

    all_candidate_projects = list(dict.fromkeys([default_project, *proj_roles.keys()]))
    non_dev_projects = [p for p, r in proj_roles.items() if r in ("qa", "pm")]
    has_hybrid_roles = len(all_candidate_projects) > 1 and bool(non_dev_projects)

    slots: list[WorklogSlot] = []

    for att in working_days:
        norm = normalize_work_times(att, config.worklog)
        dt = date.fromisoformat(att.work_date)
        weekday = WEEKDAY_CN[dt.weekday()]
        day_commits = list(commits_by_date.get(att.work_date, []))
        day_zentao = list(zt_map.get(att.work_date, []))
        prev_ctx = _find_neighbor_commits(dt, commits_by_date, direction=-1)
        next_ctx = _find_neighbor_commits(dt, commits_by_date, direction=1)
        prev_zt = _find_neighbor_zentao(dt, zt_map, direction=-1)
        next_zt = _find_neighbor_zentao(dt, zt_map, direction=1)

        if not day_commits and not day_zentao:
            # 无个人提交与无禅道记录日
            neighbor_projs = {
                p
                for p in (
                    *(c.project_name.strip() for c in (*prev_ctx[-2:], *next_ctx[:2])),
                    *(z.project_name.strip() for z in (*prev_zt[-2:], *next_zt[:2])),
                )
                if p
            }
            inferred_proj = next(iter(neighbor_projs)) if len(neighbor_projs) == 1 else default_project
            inferred_role = proj_roles.get(inferred_proj, default_role)

            allow_override = False
            cand_projs: list[str] = []
            cand_role_map: dict[str, WorklogRole] = {}
            team_lines: list[str] = []

            if has_hybrid_roles:
                # 混合多角色（如领导同时负责 MES 需求 + 其他系统开发）：允许 AI 结合两边证据动态择优归属项目
                allow_override = True
                cand_projs = list(all_candidate_projects)
                cand_role_map = {p: proj_roles.get(p, default_role) for p in cand_projs}
                team_lines = _build_team_context_lines(
                    dt,
                    role="pm" if any(proj_roles.get(p) == "pm" for p in non_dev_projects) else "qa",
                    target_projects=non_dev_projects,
                    team_commits_by_date=team_map,
                )
                # 若当天前后没有任何个人开发提交但非开发项目有团队动态，优先把默认参考项目指向首个非开发项目
                if not prev_ctx and not next_ctx and team_lines:
                    inferred_proj = non_dev_projects[0]
                    inferred_role = proj_roles.get(inferred_proj, default_role)
            elif inferred_role in ("qa", "pm"):
                team_lines = _build_team_context_lines(
                    dt,
                    role=inferred_role,
                    target_projects=[inferred_proj],
                    team_commits_by_date=team_map,
                )

            slots.append(
                WorklogSlot(
                    slot_id=f"{att.work_date}#1",
                    work_date=att.work_date,
                    weekday=weekday,
                    project=inferred_proj,
                    slot_role=inferred_role,
                    allow_project_override=allow_override,
                    candidate_projects=cand_projs,
                    candidate_project_roles=cand_role_map,
                    start_hhmm=norm.start_hhmm,
                    end_hhmm=norm.end_hhmm,
                    start_time_display=format_worklog_datetime(att.work_date, norm.start_hhmm),
                    end_time_display=format_worklog_datetime(att.work_date, norm.end_hhmm),
                    raw_clock_in=norm.raw_clock_in,
                    raw_clock_out=norm.raw_clock_out,
                    is_overtime=norm.is_overtime,
                    attendance_source=norm.source,
                    attendance_note=norm.note,
                    day_commits=[],
                    prev_context_commits=prev_ctx,
                    next_context_commits=next_ctx,
                    day_zentao_events=[],
                    prev_zentao_events=prev_zt,
                    next_zentao_events=next_zt,
                    team_context_lines=team_lines,
                )
            )
            continue

        # 按项目归组当天个人提交与禅道事件（保持首次出现顺序）
        commits_by_proj: dict[str, list[CommitRecord]] = {}
        zentao_by_proj: dict[str, list[ZentaoBugEvent]] = {}
        ordered_projects: list[str] = []

        for c in day_commits:
            proj = c.project_name.strip() or default_project
            if proj not in ordered_projects:
                ordered_projects.append(proj)
            commits_by_proj.setdefault(proj, []).append(c)

        for ev in day_zentao:
            proj = ev.project_name.strip() or default_project
            if proj not in ordered_projects:
                ordered_projects.append(proj)
            zentao_by_proj.setdefault(proj, []).append(ev)

        if strategy == "single_per_day" or len(ordered_projects) == 1:
            primary_proj = max(
                ordered_projects,
                key=lambda p: len(commits_by_proj.get(p, [])) + len(zentao_by_proj.get(p, [])),
            )
            s_role = proj_roles.get(primary_proj, default_role)
            if day_zentao and not day_commits and s_role == "dev":
                s_role = "qa"
            t_lines = (
                _build_team_context_lines(
                    dt,
                    role=s_role,
                    target_projects=[primary_proj],
                    team_commits_by_date=team_map,
                    max_lines=4,
                )
                if s_role in ("qa", "pm")
                else []
            )
            slots.append(
                WorklogSlot(
                    slot_id=f"{att.work_date}#1",
                    work_date=att.work_date,
                    weekday=weekday,
                    project=primary_proj,
                    slot_role=s_role,
                    start_hhmm=norm.start_hhmm,
                    end_hhmm=norm.end_hhmm,
                    start_time_display=format_worklog_datetime(att.work_date, norm.start_hhmm),
                    end_time_display=format_worklog_datetime(att.work_date, norm.end_hhmm),
                    raw_clock_in=norm.raw_clock_in,
                    raw_clock_out=norm.raw_clock_out,
                    is_overtime=norm.is_overtime,
                    attendance_source=norm.source,
                    attendance_note=norm.note,
                    day_commits=day_commits,
                    prev_context_commits=prev_ctx,
                    next_context_commits=next_ctx,
                    day_zentao_events=day_zentao,
                    prev_zentao_events=prev_zt,
                    next_zentao_events=next_zt,
                    team_context_lines=t_lines,
                )
            )
        else:
            # 方案 A：同天跨多项目 -> 按工作量拆条并首尾相连分配时段，每条独立携带其项目角色
            weights = [
                (p, len(commits_by_proj.get(p, [])) + len(zentao_by_proj.get(p, [])))
                for p in ordered_projects
            ]
            allocated = allocate_project_slots(norm.start_hhmm, norm.end_hhmm, weights)
            for idx, (proj, s_hhmm, e_hhmm) in enumerate(allocated, start=1):
                p_commits = commits_by_proj.get(proj, [])
                p_zentao = zentao_by_proj.get(proj, [])
                s_role = proj_roles.get(proj, default_role)
                if p_zentao and not p_commits and s_role == "dev":
                    s_role = "qa"
                t_lines = (
                    _build_team_context_lines(
                        dt,
                        role=s_role,
                        target_projects=[proj],
                        team_commits_by_date=team_map,
                        max_lines=4,
                    )
                    if s_role in ("qa", "pm")
                    else []
                )
                slots.append(
                    WorklogSlot(
                        slot_id=f"{att.work_date}#{idx}",
                        work_date=att.work_date,
                        weekday=weekday,
                        project=proj,
                        slot_role=s_role,
                        start_hhmm=s_hhmm,
                        end_hhmm=e_hhmm,
                        start_time_display=format_worklog_datetime(att.work_date, s_hhmm),
                        end_time_display=format_worklog_datetime(att.work_date, e_hhmm),
                        raw_clock_in=norm.raw_clock_in if idx == 1 else "",
                        raw_clock_out=norm.raw_clock_out if idx == len(allocated) else "",
                        is_overtime=norm.is_overtime,
                        attendance_source=norm.source,
                        attendance_note=norm.note,
                        day_commits=p_commits,
                        prev_context_commits=prev_ctx,
                        next_context_commits=next_ctx,
                        day_zentao_events=p_zentao,
                        prev_zentao_events=prev_zt,
                        next_zentao_events=next_zt,
                        team_context_lines=t_lines,
                    )
                )

    return slots


# ============================================================
# 提示词组装与分批生成
# ============================================================


def _format_commit_compact(
    c: CommitRecord,
    *,
    include_body: bool = True,
    show_doc_files: bool = False,
) -> str:
    time_part = c.committed_at[11:16] if len(c.committed_at) >= 16 else c.committed_at[:10]
    day_part = c.committed_at[:10]
    doc_names = extract_doc_filenames(c, limit=4) if (show_doc_files or is_doc_commit(c)) else []
    doc_hint = f" [文档: {', '.join(doc_names)}]" if doc_names else ""
    if not include_body:
        return f"`{day_part} {time_part}` `{c.short_hash}` {c.subject}{doc_hint}"
    stat = ""
    if c.insertions or c.deletions:
        stat = f" (+{c.insertions}/-{c.deletions}, {len(c.files)}文件)"
    elif c.files:
        stat = f" ({len(c.files)}文件)"
    body_hint = ""
    if c.body:
        compact_body = " ".join(c.body.split())[:100]
        body_hint = f" | 说明: {compact_body}"
    return f"`{day_part} {time_part}` `{c.short_hash}` [{c.repo_name}] {c.subject}{doc_hint}{stat}{body_hint}"


def _format_perf_goals_brief(
    perf_forms: list[PerfForm],
    *,
    target_months: set[str] | None = None,
) -> str:
    if not perf_forms:
        return "（未提供当月绩效目标，仅依据提交/禅道记录与备注生成）"

    selected = perf_forms
    if target_months:
        matched = [f for f in perf_forms if f.month in target_months]
        if matched:
            selected = matched

    lines: list[str] = []
    for f in selected:
        lines.append(f"### {f.month} 绩效目标与实际自评（{f.title}）")
        for item in f.items:
            if item.item_type == "veto":
                continue
            lines.append(f"- [{item.title}]（权重 {item.weight:g}%）")
            if item.target_metric:
                for sub in item.target_metric.splitlines()[:10]:
                    if sub.strip():
                        lines.append(f"  {sub.strip()}")
        if f.staff_self_evaluate:
            lines.append("- **该月实际员工自评（高度反映真实交付内容，优先级高于纯计划）**：")
            for sub in f.staff_self_evaluate.splitlines()[:25]:
                if sub.strip():
                    lines.append(f"  {sub.strip()}")
        if f.ach_upgrade_evaluate:
            lines.append("- 该月改进/后续跟进项：")
            for sub in f.ach_upgrade_evaluate.splitlines()[:6]:
                if sub.strip():
                    lines.append(f"  {sub.strip()}")
    return "\n".join(lines).strip()


def _format_prev_batch_tail(prev_entries: list[WorklogEntry] | None) -> str:
    if not prev_entries:
        return ""
    lines = ["## 上一批次末尾日志衔接（供连贯过渡，请避免与下列最近几天内容重复套话）"]
    for e in prev_entries[-3:]:
        compact = e.task.replace("\n", " / ")
        lines.append(f"- `{e.work_date}`（{e.weekday}）[{e.project}] {compact}")
    return "\n".join(lines)


def _build_role_guidance_section(roles_present: set[WorklogRole], has_dynamic_slots: bool) -> str:
    blocks: list[str] = []
    if "qa" in roles_present:
        blocks.append(
            "### 测试（QA）视角写作要点\n"
            "- 有当天禅道 Bug 记录时：按「所属模块」合并浓缩当天测试范围与回归验证内容，**严禁**把 `#9329` 编号或冗长重现步骤直接抄进 `task`（编号放入 `zentao_refs`）；设 `source_type='zentao'`（若同时有本人提交则设 `'mixed'`）。\n"
            "- 常用真实措辞：`测试xxx模块功能并提报bug`、`回归验证xxx修复项`、`编写/完善xxx测试用例`、`协助研发复现排查xxx问题`、`执行xxx发版前冒烟测试`。\n"
            "- 无禅道且无本人提交日：结合前后禅道测试脉络 + 团队研发近期提交/文档更新，推测编写用例、准备测试数据、功能验证或缺陷复测。"
        )
    if "pm" in roles_present:
        blocks.append(
            "### 产品 / 需求（PM）视角写作要点\n"
            "- 有本人文档提交时：结合改动文档文件名提炼具体业务模块（如需求方案、原型、PRD 修改），设 `source_type='doc'`。\n"
            "- 无本人提交日：结合**同仓库团队动态时间线**进行自然前后推导——若团队在后几天开始开发某模块，则当前大概率在做该模块的**需求调研、原型/PRD 整理、需求评审与口径确认**；若团队正在密集修复/提测某模块，则大概率在做**开发答疑、功能验收与业务方试用跟进**。\n"
            "- 常用真实措辞：`梳理xxx业务需求与流程`、`编写/调整xxx需求方案与原型`、`组织xxx需求评审并确认口径`、`跟进xxx开发答疑与功能验收`、`收集xxx试用反馈并整理优化点`。"
        )
    if has_dynamic_slots:
        blocks.append(
            "### 多角色/多项目空白日择优规则（重要）\n"
            "- 当某个槽位标记为 **「可多项目动态择优」** 时，请综合「个人开发前后文」、「非开发项目团队动态」与「当月绩效目标/自评中的工作占比」，从该槽位列出的候选项目中选择当天最合理的一个项目填入返回 JSON 的 `project` 字段，并严格使用该项目对应角色的口吻撰写 `task`。\n"
            "- 其余未标记动态择优的槽位，`project` 必须保持留空或与输入项目完全一致。"
        )
    return "\n\n".join(blocks)


def build_worklog_batch_prompt(
    slots: list[WorklogSlot],
    *,
    employee_name: str,
    period_label: str,
    perf_forms: list[PerfForm],
    notes_text: str,
    batch_index: int,
    total_batches: int,
    style: Literal["concise", "balanced"] = "concise",
    prev_batch_entries: list[WorklogEntry] | None = None,
    default_role: WorklogRole = "dev",
) -> str:
    """为一批日志槽位构建高信噪比提示词，支持研发/测试/产品需求与多角色混合槽位。"""
    schema_str = json.dumps(WorklogAiBatchResult.model_json_schema(), ensure_ascii=False, indent=2)
    notes_block = notes_text if notes_text else "（无额外手动补充备注）"
    batch_months = {s.work_date[:7] for s in slots if len(s.work_date) >= 7}
    goals_block = _format_perf_goals_brief(perf_forms, target_months=batch_months)
    include_body = style != "concise"

    roles_present: set[WorklogRole] = {s.slot_role for s in slots}
    for s in slots:
        roles_present.update(s.candidate_project_roles.values())
    has_dynamic_slots = any(s.allow_project_override for s in slots)

    slot_blocks: list[str] = []
    for sl in slots:
        ot_tag = "【加班】" if sl.is_overtime else ""
        hours, _ = calc_work_duration(sl.start_hhmm, sl.end_hhmm)
        role_cn = WORKLOG_ROLE_LABELS.get(sl.slot_role, sl.slot_role)

        if sl.allow_project_override and sl.candidate_projects:
            cand_desc = " / ".join(
                f"{p}({WORKLOG_ROLE_LABELS.get(sl.candidate_project_roles.get(p, default_role), default_role)})"
                for p in sl.candidate_projects
            )
            proj_part = f"默认项目：{sl.project} | 【可多项目动态择优，候选：{cand_desc}】"
        else:
            proj_part = f"项目：{sl.project} | 角色视角：{role_cn}"

        header = (
            f"### slot_id: `{sl.slot_id}` | {sl.work_date}（{sl.weekday}）"
            f"{sl.start_hhmm}-{sl.end_hhmm}（{hours:g}h）{ot_tag} | {proj_part}"
        )
        lines = [header]

        show_doc_files = sl.slot_role in ("qa", "pm")
        if sl.day_commits:
            lines.append(f"- 当天本人 Git 提交（共 {len(sl.day_commits)} 条，请高度浓缩为当天主线任务）：")
            for c in sl.day_commits[:18]:
                lines.append(
                    f"  - {_format_commit_compact(c, include_body=include_body, show_doc_files=show_doc_files)}"
                )
            if len(sl.day_commits) > 18:
                lines.append(f"  - ...（其余 {len(sl.day_commits) - 18} 条已省略）")

        if sl.day_zentao_events:
            lines.append(f"- 当天禅道 Bug 记录（共 {len(sl.day_zentao_events)} 条，已按模块聚合，请浓缩为当天测试/回归工作）：")
            for zline in format_zentao_events_for_prompt(sl.day_zentao_events):
                lines.append(f"  - {zline}")

        if not sl.day_commits and not sl.day_zentao_events:
            lines.append("- 当天直接记录：**无本人代码提交与禅道记录**（请设 source_type='inferred'，结合前后文、团队动态与月度自评/目标合理推测）")
            if sl.prev_context_commits:
                lines.append("  - 前几日个人提交参考：")
                for c in sl.prev_context_commits[-4:]:
                    lines.append(
                        f"    - {_format_commit_compact(c, include_body=False, show_doc_files=show_doc_files)}"
                    )
            if sl.next_context_commits:
                lines.append("  - 后几日个人提交参考：")
                for c in sl.next_context_commits[:4:]:
                    lines.append(
                        f"    - {_format_commit_compact(c, include_body=False, show_doc_files=show_doc_files)}"
                    )
            if sl.prev_zentao_events:
                lines.append("  - 前几日禅道测试脉络参考：")
                for zline in format_zentao_events_for_prompt(sl.prev_zentao_events[-6:], max_titles_per_module=2, max_modules=3):
                    lines.append(f"    - {zline}")
            if sl.next_zentao_events:
                lines.append("  - 后几日禅道测试脉络参考：")
                for zline in format_zentao_events_for_prompt(sl.next_zentao_events[:6], max_titles_per_module=2, max_modules=3):
                    lines.append(f"    - {zline}")

        if sl.team_context_lines:
            lines.append("- 同仓库团队近期动态（仅供推导所涉模块与协作节奏，请转换成本人对应角色的工作描述）：")
            for tline in sl.team_context_lines:
                lines.append(f"  - {tline}")

        slot_blocks.append("\n".join(lines))

    if style == "balanced":
        style_section = """## 部门真实工作日志写法参考（精炼 25~60 字，1~2 短点）
- 研发单行精炼型：`完善产线送检推送QMS与单据编号规则，对齐ERP返包接口`
- 测试精炼型：`测试生产计划最小产量校验与派工工序流转，提报并跟进异常bug`
- 产品/需求精炼型：`梳理储运协同与品质协同业务需求，更新原型并组织研发评审`
- 2短点型（适合多事项/加班日）：
  `1. 重构线边仓发料单与退料逻辑，优化库存查询`
  `2. 修复PDA扫码领料异常并配合测试联调`

## 严格要求
1. **逐槽位 100% 覆盖**：返回的 `entries` 必须与下方待填清单中的每一个 `slot_id` 严格一一对应，**不得遗漏、不得合并、不得新增 `slot_id`**。
2. **字数与行数控制**：每条 `task` 控制在 **20 ~ 60 字**；正常班 1 行或最多 2 行短点，只有加班日事项很多时最多 3 短点。
3. **只写模块级“做了什么”，砍掉底层代码词与官话**：
   - 严禁堆砌“数据库迁移脚本、表结构迁移、唯一键、事务处理、字段透传、单测、弹窗样式/布局、跟踪缺陷闭环、交付清单”等过细的实现词或汇报套话。
   - 不要照抄 `feat:`、`fix:`、commit hash 或禅道 `#9329` 编号到 `task` 正文（短 hash 放入 `commit_refs`，Bug 编号放入 `zentao_refs`）。
4. **无直接记录日（`source_type="inferred"`）**：控制在 **18 ~ 38 字**，紧扣前后文、团队动态和当月绩效自评/目标，按槽位角色自然衔接，相邻天错开、不套话。
5. **纯 JSON 输出且无需调用工具**：所有真实素材已附在下方，请勿调用任何外部工具或读取本地文件；必须**只输出一个合法 JSON 对象**，不要 Markdown 包裹，严格满足下方 JSON Schema。"""
    else:
        style_section = """## 部门真实工作日志写法参考（极简干练，贴近全组中位数 18~30 字单行画风）
- 研发开发日：`开发自动化装珠机上报协议及模拟采集界面`（19字）
- 研发多提交合并日：`完善送检推送QMS与单据编号规则，对齐ERP返包接口`（26字）
- 研发修 Bug / 联调日：`修复完工入库与退仓领出bug，配合测试环境联调`（23字）
- 测试执行日：`测试生产计划最小产量校验与排产入池逻辑，提报相关bug`（26字）
- 测试回归日：`回归验证派工工序区域码与完工入库单修复项，补充测试用例`（27字）
- 产品/需求日：`梳理储运协同与品质协同需求方案，更新原型并对齐开发口径`（27字）
- 需求评审/验收日：`组织线边仓发料需求评审，跟进PDA扫码流程功能验收`（25字）

## 严格要求（务必遵守，宁简勿繁！）
1. **逐槽位 100% 覆盖**：返回的 `entries` 必须与下方待填清单中的每一个 `slot_id` 严格一一对应，**不得遗漏、不得合并、不得新增 `slot_id`**。
2. **字数硬红线**：
   - 绝大多数日子严格控制在 **12 ~ 38 字**（像真人下班花 20 秒顺手填的一句话）；
   - 即便是加班或当天提交/Bug 很多的日子，**绝对不超过 50 字**！把多条碎提交/碎 Bug 高度浓缩为 1~2 个业务模块动作，**千万不要逐条列举**。
3. **默认单行、不强行编号**：
   - **80% 以上日期写单行**（用逗号/顿号连接，不加 `1. 2.` 编号，末尾不加句号）；
   - 仅当某天确实同时干了 2 件完全不相关的模块时，最多拆成 **2 行短句**（每行 ≤ 22 字），严禁出现 3 行、4 行长列表！
4. **说人话，严禁堆砌底层代码词与官话**：
   - **严禁出现**：表结构迁移、迁移脚本、唯一键、事务处理、幂等接口、字段透传、单元测试/单测、弹窗布局/样式微调、跟踪缺陷闭环、整理交付清单、圆满完成、显著提升等。
   - 研发改用：`开发xxx功能`、`完善xxx逻辑`、`重构xxx单据`、`修复xxx bug`、`对接xxx接口`、`配合测试联调xxx`；
   - 测试改用：`测试xxx功能`、`回归验证xxx修复项`、`编写xxx测试用例`、`复现排查xxx bug`、`验证xxx发版功能`；
   - 产品/需求改用：`梳理xxx需求`、`编写/更新xxx需求方案与原型`、`组织xxx需求评审`、`跟进xxx开发答疑与验收`。
   - 不要把 `feat:` / `fix:`、commit hash 或禅道 `#9329` 编号写进 `task` 正文（短 hash 放入 `commit_refs`，Bug 编号放入 `zentao_refs`）。
5. **无直接记录日（`source_type="inferred"`）**：
   - 同样严格 **12 ~ 32 字单行**，紧扣前后文、同仓库团队动态和当月绩效自评/目标，按槽位角色视角推测；相邻无记录日措辞自然错开，不要重复雷同。
6. **纯 JSON 输出且无需调用工具**：所有真实素材已附在下方，请勿调用任何外部工具或读取本地文件；你必须**只输出一个合法 JSON 对象**，不要包含任何解释性文字或 Markdown 代码块包裹，并严格满足下方 JSON Schema。"""

    role_extra = _build_role_guidance_section(roles_present, has_dynamic_slots)
    role_extra_block = f"\n\n{role_extra}" if role_extra else ""
    prev_tail_block = _format_prev_batch_tail(prev_batch_entries)
    prev_tail_section = f"\n\n---\n\n{prev_tail_block}" if prev_tail_block else ""

    if roles_present == {"qa"}:
        persona = "测试工程师"
    elif roles_present == {"pm"}:
        persona = "产品/需求人员"
    elif len(roles_present) > 1:
        persona = "技术骨干（兼顾研发/需求/测试）"
    else:
        persona = "研发工程师"

    return f"""你是公司信息技术部的工作日志整理助手，请为{persona}「{employee_name or persona}」撰写 **{period_label}**（第 {batch_index}/{total_batches} 批）每日工作日志的「拆解任务」内容。

{style_section}{role_extra_block}

---

## 一、对应月份绩效考核目标与实际自评（作为模块名称与月度大盘的权威参考）
{goals_block}

---

## 二、手动补充备注（notes.md）
{notes_block}{prev_tail_section}

---

## 三、待填写的日志槽位清单（共 {len(slots)} 条，请逐一生成）
{chr(10).join(slot_blocks)}

---

## 四、输出 JSON Schema（严格遵守）
```json
{schema_str}
```
"""


def _fallback_task_for_slot(
    slot: WorklogSlot,
) -> tuple[str, WorklogSourceType, list[str], list[str]]:
    refs = [c.short_hash for c in slot.day_commits[:8]]
    zt_refs = [ev.bug_id for ev in slot.day_zentao_events if ev.bug_id][:10]

    if slot.day_zentao_events and not slot.day_commits:
        mods: list[str] = []
        for ev in slot.day_zentao_events:
            m = ev.module_name or ev.project_name
            if m and m not in mods:
                mods.append(m)
        mod_str = "、".join(mods[:3]) if mods else slot.project
        has_created = any(ev.action == "created" for ev in slot.day_zentao_events)
        has_closed = any(ev.action == "closed" for ev in slot.day_zentao_events)
        if has_created and has_closed:
            return f"测试并回归验证{mod_str}相关功能，提报并跟进异常bug", "zentao", [], zt_refs
        if has_closed:
            return f"回归验证并关闭{mod_str}相关bug修复项", "zentao", [], zt_refs
        return f"测试{mod_str}相关功能，提报并跟踪异常bug", "zentao", [], zt_refs

    if slot.day_commits:
        unique_subjects: list[str] = []
        for c in slot.day_commits:
            cleaned = _clean_commit_subject(c.subject)
            if cleaned and cleaned not in unique_subjects:
                unique_subjects.append(cleaned)
        src_type: WorklogSourceType = (
            "mixed"
            if slot.day_zentao_events
            else ("doc" if (slot.slot_role in ("qa", "pm") and all(is_doc_commit(c) for c in slot.day_commits)) else "git")
        )
        if len(unique_subjects) == 1:
            return unique_subjects[0], src_type, refs, zt_refs
        lines = [f"{i}. {subj}" for i, subj in enumerate(unique_subjects[:4], start=1)]
        return "\n".join(lines), src_type, refs, zt_refs

    if slot.slot_role == "qa":
        return f"推进 {slot.project} 模块测试用例整理与功能回归验证（待核对）", "inferred", [], []
    if slot.slot_role == "pm":
        return f"推进 {slot.project} 模块需求方案梳理、评审与验收跟进（待核对）", "inferred", [], []
    return f"推进 {slot.project} 模块需求梳理、代码调试与联调测试（待核对）", "inferred", [], []


def generate_worklog_draft(
    config: AppConfig,
    *,
    api_client: PerfApiClient,
    start_date: date,
    end_date: date,
    attendance_file: Path | None = None,
    attendance_source_override: AttendanceSource | None = None,
    attendance_user_override: str = "",
    employee_name_override: str = "",
    project_override: str = "",
    role_override: WorklogRole | None = None,
    zentao_file: Path | None = None,
    zentao_user_override: str = "",
    ai_runner: BaseCliRunner | None = None,
    provider_override: AiProvider | None = None,
    progress_callback: Any | None = None,
    checklist: TaskChecklist | None = None,
) -> tuple[WorklogDraft, GitCollectionResult]:
    """端到端编排工作日志生成（采集 Git + 禅道 + 团队动态 + 考勤 + 绩效目标/自评 -> 排期 -> 分批 AI 生成 -> 校验拼装）。"""
    period_label = (
        start_date.strftime("%Y-%m")
        if (
            start_date.day == 1
            and end_date.year == start_date.year
            and end_date.month == start_date.month
            and (end_date + timedelta(days=1)).month != end_date.month
        )
        else f"{start_date.isoformat()}_to_{end_date.isoformat()}"
    )

    def _notify(msg: str) -> None:
        if progress_callback is not None:
            progress_callback(msg)

    default_role, project_roles = resolve_project_roles(config, role_override=role_override)
    default_project = resolve_default_project(config, project_override=project_override)
    if default_project not in project_roles:
        project_roles[default_project] = default_role
    role_summary = format_role_summary(default_role, project_roles)

    # 1. 扫描本人 Git 提交记录（多扫前后 5 天用于无提交日衔接）
    if checklist is not None:
        checklist.start("git")
    _notify("正在扫描 Git 仓库提交记录...")
    ctx_start = start_date - timedelta(days=5)
    ctx_end = end_date + timedelta(days=5)
    collector = GitCollector(config)
    git_result_with_ctx = collector.collect_for_date_range(
        ctx_start,
        ctx_end,
        period_label=f"{start_date.isoformat()} ~ {end_date.isoformat()}",
        max_commits_override=max(config.git.max_commits_per_repo, 1000),
    )
    commits_by_date = group_commits_by_date(git_result_with_ctx)
    personal_hashes = {
        c.short_hash for rep in git_result_with_ctx.repos for c in rep.commits if c.short_hash
    }

    # 若存在 qa / pm 角色的仓库，额外对这些仓库扫一遍团队动态（用于无个人提交日的时间线镜像推导）
    needs_team_scan = any(
        repo.effective_role(default_role) in ("qa", "pm") for repo in config.git.repos
    )
    team_commits_by_date: dict[str, list[CommitRecord]] = {}
    team_total = 0
    if needs_team_scan:
        _notify("正在扫描同仓库团队提交动态（供测试/需求角色时间线参考）...")
        team_ctx_start = start_date - timedelta(days=5)
        team_ctx_end = end_date + timedelta(days=7)
        team_res = collector.collect_for_date_range(
            team_ctx_start,
            team_ctx_end,
            period_label=f"团队动态 {start_date.isoformat()} ~ {end_date.isoformat()}",
            max_commits_override=max(config.git.max_commits_per_repo, 1500),
            ignore_authors=True,
            repo_filter=lambda r: r.effective_role(default_role) in ("qa", "pm"),
            skip_fetch=True,
        )
        raw_team_by_date = group_commits_by_date(team_res)
        for day_k, clist in raw_team_by_date.items():
            others = [c for c in clist if c.short_hash not in personal_hashes]
            if others:
                team_commits_by_date[day_k] = others
                team_total += len(others)

    if checklist is not None:
        detail_txt = f"{len(git_result_with_ctx.repos)} 个仓库，本人 {git_result_with_ctx.total_commits} 条"
        if needs_team_scan:
            detail_txt += f" / 团队参考 {team_total} 条"
        checklist.complete("git", detail=detail_txt)

    # 2. 可选拉取对应月份的绩效考核目标与历史月自评（提前拉取便于同步识别员工姓名用于禅道匹配）
    if checklist is not None:
        checklist.start("goals")
    perf_forms: list[PerfForm] = []
    months = get_months_between(start_date, end_date)
    _notify("正在拉取参考月度绩效目标与自评...")
    for mon in months:
        try:
            form = api_client.get_form_by_month(mon)
            if form is not None:
                perf_forms.append(form)
        except ApiClientError:
            continue
    if checklist is not None:
        if perf_forms:
            self_eval_cnt = sum(1 for f in perf_forms if f.staff_self_evaluate.strip())
            extra_eval = f"（含 {self_eval_cnt} 份实际自评）" if self_eval_cnt else ""
            checklist.complete("goals", detail=f"已加载 {len(perf_forms)} 份月度绩效{extra_eval}")
        else:
            checklist.skip("goals", detail="无对应月度绩效表，仅依提交/禅道与备注生成")

    # 3. 可选加载禅道 Bug 导出文件（支持单文件或目录，多扫前后 5 天用于上下文衔接）
    is_mock_api = getattr(api_client, "mode_name", "") == "mock"
    effective_zentao_path = zentao_file
    if effective_zentao_path is None and config.worklog.zentao_file.strip():
        effective_zentao_path = config.resolve_path(config.worklog.zentao_file)

    zentao_result: ZentaoCollectionResult | None = None
    zentao_by_date: dict[str, list[ZentaoBugEvent]] = {}
    zentao_summary = ""
    if effective_zentao_path is not None:
        _notify(f"正在解析禅道 Bug 导出记录（{effective_zentao_path.name}）...")
        real_form_name = (
            ""
            if is_mock_api
            else next((f.employee_name.strip() for f in perf_forms if f.employee_name.strip()), "")
        )
        zt_target_user = (
            zentao_user_override.strip()
            or config.worklog.zentao_user.strip()
            or employee_name_override.strip()
            or config.worklog.employee_name.strip()
            or real_form_name
        )
        zentao_result = load_zentao_events(
            effective_zentao_path,
            start_date=ctx_start,
            end_date=ctx_end,
            target_user=zt_target_user,
            default_project=default_project,
        )
        zentao_by_date = zentao_result.events_by_date
        in_range_events = [
            ev
            for ev in zentao_result.events
            if start_date.isoformat() <= ev.event_date <= end_date.isoformat()
        ]
        in_range_days = len({ev.event_date for ev in in_range_events})
        user_part = f"，人员：{zentao_result.matched_user}" if zentao_result.matched_user else ""
        zentao_summary = (
            f"{zentao_result.source_label}（命中 {len(in_range_events)} 条事件 / 覆盖 {in_range_days} 天{user_part}）"
        )

    # 4. 采集考勤打卡记录（按配置的 api / file 模式加载，周末禅道活动也纳入推断）
    if checklist is not None:
        checklist.start("attendance")
    _notify("正在加载个人考勤打卡数据...")
    extra_activity_dates = set(zentao_by_date.keys()) if zentao_by_date else None
    real_form_name_for_att = (
        ""
        if is_mock_api
        else next((f.employee_name.strip() for f in perf_forms if f.employee_name.strip()), "")
    )
    att_target_user = (
        attendance_user_override.strip()
        or config.worklog.attendance_user.strip()
        or employee_name_override.strip()
        or config.worklog.employee_name.strip()
        or real_form_name_for_att
    )
    attendance_records, attendance_summary = collect_attendance_for_range(
        config,
        api_client=api_client,
        start_date=start_date,
        end_date=end_date,
        commits_by_date=commits_by_date,
        attendance_file=attendance_file,
        attendance_source_override=attendance_source_override,
        attendance_user=att_target_user,
        extra_activity_dates=extra_activity_dates,
    )
    working_days_cnt = sum(1 for a in attendance_records if a.is_working_day)
    if checklist is not None:
        att_detail = f"{working_days_cnt} 个出勤日"
        if zentao_summary:
            att_detail += f" · 禅道 {len({d for d in zentao_by_date if start_date.isoformat() <= d <= end_date.isoformat()})} 天"
        checklist.complete("attendance", detail=att_detail)

    employee_name = resolve_employee_name(
        config,
        name_override=employee_name_override,
        perf_forms=perf_forms,
        attendance_records=attendance_records,
        zentao_result=zentao_result,
        git_result=git_result_with_ctx,
        allow_perf_form_name=not is_mock_api,
    )

    # 5. 确定性槽位排期（方案 A + 禅道/团队双轨）
    if checklist is not None:
        checklist.start("slots")
    slots = build_worklog_slots(
        attendance_records,
        commits_by_date,
        config,
        default_project=default_project,
        zentao_by_date=zentao_by_date,
        team_commits_by_date=team_commits_by_date,
        project_roles=project_roles,
        default_role=default_role,
    )
    if checklist is not None:
        ot_slots = sum(1 for s in slots if s.is_overtime)
        checklist.complete("slots", detail=f"共 {len(slots)} 条，其中加班 {ot_slots} 条")

    if not slots:
        if checklist is not None:
            checklist.skip("ai", detail="无出勤槽位")
            checklist.skip("export", detail="无内容可导出")
        return (
            WorklogDraft(
                period_label=period_label,
                start_date=start_date.isoformat(),
                end_date=end_date.isoformat(),
                employee_name=employee_name,
                attendance_summary=attendance_summary,
                role_summary=role_summary,
                zentao_summary=zentao_summary,
                summary="所选日期范围内无出勤记录，未生成工作日志。",
                entries=[],
            ),
            git_result_with_ctx,
        )

    # 6. 分批调用本地 AI CLI 生成拆解任务（串行传递上一批最后 3 天日志保持 3 个月跨批连贯）
    notes_text = load_notes(config.notes_file_path)
    out_log_dir = config.output_dir_path / "worklog" / period_label / "logs"
    runner = ai_runner or create_ai_runner(
        config.ai,
        provider_override=provider_override,
        log_dir=out_log_dir,
    )
    provider_label = get_provider_label(runner.provider)

    batch_size = max(5, config.worklog.max_days_per_ai_batch)
    batches = [slots[i : i + batch_size] for i in range(0, len(slots), batch_size)]
    if checklist is not None:
        if len(batches) == 1:
            checklist.replace_step(
                "ai",
                [("ai_1", f"调用 {provider_label} 生成拆解任务（{len(slots)} 条）")],
            )
        else:
            checklist.replace_step(
                "ai",
                [
                    (
                        f"ai_{idx}",
                        f"调用 {provider_label} 生成拆解任务（第 {idx}/{len(batches)} 批，{len(b_slots)} 条）",
                    )
                    for idx, b_slots in enumerate(batches, start=1)
                ],
            )

    final_entries: list[WorklogEntry] = []
    batch_summaries: list[str] = []

    for b_idx, batch_slots in enumerate(batches, start=1):
        step_key = f"ai_{b_idx}"
        if checklist is not None:
            checklist.start(step_key)
        _notify(
            f"正在调用 {provider_label} 生成拆解任务（第 {b_idx}/{len(batches)} 批，共 {len(batch_slots)} 条）..."
        )
        prompt = build_worklog_batch_prompt(
            batch_slots,
            employee_name=employee_name,
            period_label=f"{start_date.isoformat()} ~ {end_date.isoformat()}",
            perf_forms=perf_forms,
            notes_text=notes_text,
            batch_index=b_idx,
            total_batches=len(batches),
            style=config.worklog.style,
            prev_batch_entries=final_entries[-3:] if final_entries else None,
            default_role=default_role,
        )
        batch_res = runner.generate_structured(prompt, WorklogAiBatchResult)
        if batch_res.summary.strip():
            batch_summaries.append(batch_res.summary.strip())

        ai_by_slot = {item.slot_id.strip(): item for item in batch_res.entries}
        for sl in batch_slots:
            ai_item = ai_by_slot.get(sl.slot_id)
            chosen_project = sl.project
            chosen_role = sl.slot_role

            if ai_item is not None and ai_item.task.strip():
                task_text = ai_item.task.strip()
                if (
                    sl.allow_project_override
                    and ai_item.project.strip()
                    and ai_item.project.strip() in sl.candidate_projects
                ):
                    chosen_project = ai_item.project.strip()
                    chosen_role = sl.candidate_project_roles.get(chosen_project, sl.slot_role)

                # 按实际存在的硬证据强制规范 source_type，方便核对
                has_commits = bool(sl.day_commits)
                has_zentao = bool(sl.day_zentao_events)
                if has_commits and has_zentao:
                    src_type: WorklogSourceType = "mixed"
                elif has_zentao:
                    src_type = "zentao"
                elif has_commits:
                    if chosen_role in ("qa", "pm") and all(is_doc_commit(c) for c in sl.day_commits):
                        src_type = "doc"
                    elif ai_item.source_type == "mixed":
                        src_type = "mixed"
                    else:
                        src_type = "git"
                else:
                    src_type = "inferred"

                refs = ai_item.commit_refs or [c.short_hash for c in sl.day_commits[:8]]
                zt_refs = ai_item.zentao_refs or [ev.bug_id for ev in sl.day_zentao_events if ev.bug_id][:10]
            else:
                task_text, src_type, refs, zt_refs = _fallback_task_for_slot(sl)

            hours, days_frac = calc_work_duration(sl.start_hhmm, sl.end_hhmm)
            final_entries.append(
                WorklogEntry(
                    slot_id=sl.slot_id,
                    work_date=sl.work_date,
                    weekday=sl.weekday,
                    project=chosen_project,
                    role=chosen_role,
                    task=task_text,
                    start_time=sl.start_time_display,
                    end_time=sl.end_time_display,
                    person=employee_name,
                    hours=hours,
                    days_fraction=days_frac,
                    raw_clock_in=sl.raw_clock_in,
                    raw_clock_out=sl.raw_clock_out,
                    is_overtime=sl.is_overtime,
                    attendance_source=sl.attendance_source,
                    attendance_note=sl.attendance_note,
                    source_type=src_type,
                    commit_refs=refs,
                    zentao_refs=zt_refs,
                )
            )

        if checklist is not None:
            checklist.complete(step_key, detail=f"完成 {len(batch_slots)} 条")

    draft = WorklogDraft(
        period_label=period_label,
        start_date=start_date.isoformat(),
        end_date=end_date.isoformat(),
        employee_name=employee_name,
        attendance_summary=attendance_summary,
        role_summary=role_summary,
        zentao_summary=zentao_summary,
        summary="；".join(batch_summaries) if batch_summaries else f"共生成 {len(final_entries)} 条每日工作日志。",
        entries=final_entries,
    )
    return draft, git_result_with_ctx


# ============================================================
# 本地导出：Excel (.xlsx) + Markdown 预览 + TSV + JSON
# ============================================================


def export_worklog_xlsx(draft: WorklogDraft, output_path: Path) -> Path:
    """导出标准「工作日志表」（项目 / 拆解任务 / 开始时间 / 结束时间 / 人员 / 工时），可直接框选前 5 列粘贴进在线表。"""
    main_cols = [
        SheetColumn("项目", width=16.0, align="center"),
        SheetColumn("拆解任务", width=56.0, align="left"),
        SheetColumn("开始时间", width=21.0, align="center"),
        SheetColumn("结束时间", width=21.0, align="center"),
        SheetColumn("人员", width=11.0, align="center"),
        SheetColumn("工时", width=11.0, align="right", is_number=True),
    ]
    main_rows = [
        [e.project, e.task, e.start_time, e.end_time, e.person, e.days_fraction]
        for e in draft.entries
    ]
    return write_xlsx_workbook(
        output_path,
        [SheetSpec(name="工作日志表", columns=main_cols, rows=main_rows)],
    )


def render_worklog_preview_md(draft: WorklogDraft) -> str:
    """渲染便于人工快速核对的 Markdown 预览文件。"""
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    total_hours = round(sum(e.hours for e in draft.entries), 2)
    stats_parts = [f"Git/文档依据 {draft.git_backed_count} 条"]
    if draft.zentao_backed_count:
        stats_parts.append(f"禅道依据 {draft.zentao_backed_count} 条")
    stats_parts.append(f"上下文推测 {draft.inferred_count} 条")
    stats_parts.append(f"加班 {draft.overtime_count} 条")

    lines: list[str] = [
        f"# {draft.period_label} 每日工作日志预览",
        "",
        f"- **生成时间**：{now_str}",
        f"- **周期范围**：{draft.start_date} ～ {draft.end_date}",
        f"- **填报人员**：{draft.employee_name or '（未设置，请在表格中补全）'}",
    ]
    if draft.role_summary:
        lines.append(f"- **岗位角色**：{draft.role_summary}")
    lines.append(f"- **考勤来源**：{draft.attendance_summary}")
    if draft.zentao_summary:
        lines.append(f"- **禅道来源**：{draft.zentao_summary}")
    lines.extend(
        [
            f"- **统计汇总**：共 **{len(draft.entries)}** 条日志（{' / '.join(stats_parts)}），合计 **{total_hours:g} 小时**",
            "",
            "> 提示：带「推测」标记的日期为当天无本人代码提交或禅道记录，已结合前后文、团队动态与当月绩效目标/自评自动补全，请重点核对后再粘贴进在线表格。",
            "",
            "## 工作日志明细",
            "",
            "| 日期 | 星期 | 项目 | 开始时间 | 结束时间 | 时长(h) | 依据 | 拆解任务 |",
            "|---|---|---|---|---|---:|---|---|",
        ]
    )
    src_badge = {
        "git": "Git",
        "zentao": "禅道",
        "doc": "文档",
        "mixed": "多源合并",
        "inferred": "**推测**",
    }
    for e in draft.entries:
        task_md = e.task.replace("|", "\\|").replace("\n", "<br>")
        ot = " (加班)" if e.is_overtime else ""
        lines.append(
            f"| {e.work_date} | {e.weekday} | {e.project} | {e.start_time} | {e.end_time}{ot} "
            f"| {e.hours:g} | {src_badge.get(e.source_type, e.source_type)} | {task_md} |"
        )
    lines.append("")
    return "\n".join(lines)


def export_worklog_tsv(draft: WorklogDraft, output_path: Path) -> Path:
    """导出 5 列 TSV（项目 / 拆解任务 / 开始时间 / 结束时间 / 人员），支持含换行单元格直接粘贴进在线多维表格。"""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter="\t", quoting=csv.QUOTE_MINIMAL, lineterminator="\n")
    writer.writerow(["项目", "拆解任务", "开始时间", "结束时间", "人员"])
    for e in draft.entries:
        writer.writerow([e.project, e.task, e.start_time, e.end_time, e.person])
    output_path.write_text(buf.getvalue(), encoding="utf-8-sig")
    return output_path


def save_worklog_artifacts(
    output_root: Path,
    draft: WorklogDraft,
) -> dict[str, Path]:
    """将工作日志统一落盘为 .xlsx / .md / .tsv / .json 四个文件。"""
    slug = draft.period_label
    target_dir = output_root / "worklog" / slug
    target_dir.mkdir(parents=True, exist_ok=True)

    xlsx_path = target_dir / f"工作日志_{slug}.xlsx"
    md_path = target_dir / f"worklog_{slug}.md"
    tsv_path = target_dir / f"worklog_{slug}.tsv"
    json_path = target_dir / f"worklog_{slug}.json"

    export_worklog_xlsx(draft, xlsx_path)
    md_path.write_text(render_worklog_preview_md(draft), encoding="utf-8")
    export_worklog_tsv(draft, tsv_path)
    json_path.write_text(
        json.dumps(draft.model_dump(mode="json"), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return {
        "xlsx": xlsx_path,
        "md": md_path,
        "tsv": tsv_path,
        "json": json_path,
    }
