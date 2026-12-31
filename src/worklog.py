"""每日工作日志补写/生成核心模块（对齐信息技术部项目管理「工作日志表」）。

核心设计：
1. 确定性排期（零时间幻觉）：先由考勤打卡记录 + 规整取整规则 + 仓库项目映射，按「天 + 项目」策略（方案 A）
   确定每天精确的项目、开始时间、结束时间与人员；同一天仅涉及 1 个项目时无论加班与否统一合并为 1 条，
   仅当同一天跨多个项目时才按提交工作量自动拆分成首尾相连的整点/半点时段。
2. 上下文感知 AI 撰写：仅由 AI 负责生成每条的「拆解任务」正文：
   - 有代码提交的日子：将当天 Git 提交提炼为 1~4 点简洁务实的工程日志；
   - 无代码提交的工作日：结合前后 5 天 Git 提交上下文 + 当月绩效目标 + notes.md 合理推测，连贯自然、不重复套话。
   - 长周期自动分批调用（默认每批最多 15 条），防止单次上下文过长或截断。
3. 多格式交付：输出可直接框选粘贴进企业微信智能表格的 `.xlsx`（含「工作日志表」与「核对明细」两张表），
   同步落盘 `.md` 预览、`.tsv`（5 列纯文本方便快速复制）与 `.json` 归档。
"""

from __future__ import annotations

import csv
import io
import json
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Literal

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
from src.config import AiProvider, AppConfig, get_months_between
from src.git_collector import CommitRecord, GitCollectionResult, GitCollector
from src.prompt_builder import load_notes
from src.task_progress import TaskChecklist
from src.xlsx_writer import SheetColumn, SheetSpec, write_xlsx_workbook

WEEKDAY_CN = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")


# ============================================================
# 领域模型
# ============================================================


class WorklogSlot(BaseModel):
    """预规划好的单条日志槽位（日期、项目、起止时间完全由规则确定，AI 只需填写拆解任务）。"""

    slot_id: str
    work_date: str  # YYYY-MM-DD
    weekday: str
    project: str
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


class WorklogAiEntry(BaseModel):
    """AI 返回的单条拆解任务结果。"""

    slot_id: str = Field(description="必须与输入清单中的 slot_id 完全一致")
    task: str = Field(
        description="极简干练的拆解任务正文（默认 12~40 字单行，只说模块级做了什么/修了什么，不写底层实现细节）"
    )
    source_type: Literal["git", "inferred", "mixed"] = Field(
        default="git",
        description="git（有当天提交）| inferred（无提交日根据上下文推测）| mixed（提交+补充）",
    )
    commit_refs: list[str] = Field(default_factory=list, description="关联的短 commit hash 列表")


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
    source_type: Literal["git", "inferred", "mixed"] = "git"
    commit_refs: list[str] = Field(default_factory=list)


class WorklogDraft(BaseModel):
    """完整周期的工作日志草稿归档。"""

    period_label: str
    start_date: str
    end_date: str
    employee_name: str
    attendance_summary: str
    summary: str = ""
    entries: list[WorklogEntry] = Field(default_factory=list)

    @property
    def git_backed_count(self) -> int:
        return sum(1 for e in self.entries if e.source_type in ("git", "mixed"))

    @property
    def inferred_count(self) -> int:
        return sum(1 for e in self.entries if e.source_type == "inferred")

    @property
    def overtime_count(self) -> int:
        return sum(1 for e in self.entries if e.is_overtime)


# ============================================================
# 时间格式与工时计算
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


def resolve_employee_name(
    config: AppConfig,
    *,
    name_override: str = "",
    perf_forms: list[PerfForm] | None = None,
    git_result: GitCollectionResult | None = None,
) -> str:
    if name_override.strip():
        return name_override.strip()
    if config.worklog.employee_name.strip():
        return config.worklog.employee_name.strip()
    for form in perf_forms or []:
        if form.employee_name.strip():
            return form.employee_name.strip()
    if git_result:
        for rep in git_result.repos:
            for c in rep.commits:
                if c.author_name.strip():
                    return c.author_name.strip()
    return ""


# ============================================================
# 确定性槽位排期（方案 A：按天+项目聚合）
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
            # 往前找时优先保留离当天最近的提交
            collected.extend(reversed(day_list))
        else:
            collected.extend(day_list)
        if len(collected) >= limit:
            break
    result = collected[:limit]
    if direction < 0:
        result.reverse()
    return result


def build_worklog_slots(
    attendance_records: list[DailyAttendance],
    commits_by_date: dict[str, list[CommitRecord]],
    config: AppConfig,
    *,
    default_project: str,
) -> list[WorklogSlot]:
    """根据出勤日 + 规整工时 + Git 提交生成确定性的日志槽位清单。"""
    working_days = sorted(
        [a for a in attendance_records if a.is_working_day],
        key=lambda a: a.work_date,
    )
    strategy = config.worklog.split_strategy
    slots: list[WorklogSlot] = []

    for att in working_days:
        norm = normalize_work_times(att, config.worklog)
        dt = date.fromisoformat(att.work_date)
        weekday = WEEKDAY_CN[dt.weekday()]
        day_commits = list(commits_by_date.get(att.work_date, []))
        prev_ctx = _find_neighbor_commits(dt, commits_by_date, direction=-1)
        next_ctx = _find_neighbor_commits(dt, commits_by_date, direction=1)

        if not day_commits:
            # 无提交日：默认用主项目；若前后紧邻提交全部属于同一个项目，则继承该项目保持连贯
            neighbor_projs = {
                c.project_name.strip()
                for c in (*prev_ctx[-2:], *next_ctx[:2])
                if c.project_name.strip()
            }
            inferred_proj = next(iter(neighbor_projs)) if len(neighbor_projs) == 1 else default_project
            slots.append(
                WorklogSlot(
                    slot_id=f"{att.work_date}#1",
                    work_date=att.work_date,
                    weekday=weekday,
                    project=inferred_proj,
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
                )
            )
            continue

        # 按项目归组当天提交（保持首次提交出现顺序）
        by_project: dict[str, list[CommitRecord]] = {}
        for c in day_commits:
            proj = c.project_name.strip() or default_project
            by_project.setdefault(proj, []).append(c)

        if strategy == "single_per_day" or len(by_project) == 1:
            # 合并为 1 条：取提交数最多的项目作为主项目
            primary_proj = max(by_project.items(), key=lambda kv: len(kv[1]))[0]
            slots.append(
                WorklogSlot(
                    slot_id=f"{att.work_date}#1",
                    work_date=att.work_date,
                    weekday=weekday,
                    project=primary_proj,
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
                )
            )
        else:
            # 方案 A：同天跨多项目 -> 按项目拆条并首尾相连分配时段
            weights = [(proj, len(clist)) for proj, clist in by_project.items()]
            allocated = allocate_project_slots(norm.start_hhmm, norm.end_hhmm, weights)
            for idx, (proj, s_hhmm, e_hhmm) in enumerate(allocated, start=1):
                slots.append(
                    WorklogSlot(
                        slot_id=f"{att.work_date}#{idx}",
                        work_date=att.work_date,
                        weekday=weekday,
                        project=proj,
                        start_hhmm=s_hhmm,
                        end_hhmm=e_hhmm,
                        start_time_display=format_worklog_datetime(att.work_date, s_hhmm),
                        end_time_display=format_worklog_datetime(att.work_date, e_hhmm),
                        raw_clock_in=norm.raw_clock_in if idx == 1 else "",
                        raw_clock_out=norm.raw_clock_out if idx == len(allocated) else "",
                        is_overtime=norm.is_overtime,
                        attendance_source=norm.source,
                        attendance_note=norm.note,
                        day_commits=by_project[proj],
                        prev_context_commits=prev_ctx,
                        next_context_commits=next_ctx,
                    )
                )

    return slots


# ============================================================
# 提示词组装与分批生成
# ============================================================


def _format_commit_compact(c: CommitRecord, *, include_body: bool = True) -> str:
    time_part = c.committed_at[11:16] if len(c.committed_at) >= 16 else c.committed_at[:10]
    day_part = c.committed_at[:10]
    if not include_body:
        return f"`{day_part} {time_part}` `{c.short_hash}` {c.subject}"
    stat = ""
    if c.insertions or c.deletions:
        stat = f" (+{c.insertions}/-{c.deletions}, {len(c.files)}文件)"
    elif c.files:
        stat = f" ({len(c.files)}文件)"
    body_hint = ""
    if c.body:
        compact_body = " ".join(c.body.split())[:100]
        body_hint = f" | 说明: {compact_body}"
    return f"`{day_part} {time_part}` `{c.short_hash}` [{c.repo_name}] {c.subject}{stat}{body_hint}"


def _format_perf_goals_brief(perf_forms: list[PerfForm]) -> str:
    if not perf_forms:
        return "（未提供当月绩效目标，仅依据 Git 提交与备注生成）"
    lines: list[str] = []
    for f in perf_forms:
        lines.append(f"### {f.month} 绩效目标（{f.title}）")
        for item in f.items:
            if item.item_type == "veto":
                continue
            lines.append(f"- [{item.title}]（权重 {item.weight:g}%）")
            if item.target_metric:
                for sub in item.target_metric.splitlines()[:6]:
                    if sub.strip():
                        lines.append(f"  {sub.strip()}")
        if f.staff_self_evaluate:
            lines.append("- 当月自评参考：")
            for sub in f.staff_self_evaluate.splitlines()[:5]:
                if sub.strip():
                    lines.append(f"  {sub.strip()}")
    return "\n".join(lines).strip()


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
) -> str:
    """为一批日志槽位构建高信噪比提示词，严格要求只填拆解任务、贴合部门真实日志文风。"""
    schema_str = json.dumps(WorklogAiBatchResult.model_json_schema(), ensure_ascii=False, indent=2)
    notes_block = notes_text if notes_text else "（无额外手动补充备注）"
    goals_block = _format_perf_goals_brief(perf_forms)
    include_body = style != "concise"

    slot_blocks: list[str] = []
    for sl in slots:
        ot_tag = "【加班】" if sl.is_overtime else ""
        hours, _ = calc_work_duration(sl.start_hhmm, sl.end_hhmm)
        header = (
            f"### slot_id: `{sl.slot_id}` | {sl.work_date}（{sl.weekday}）"
            f"{sl.start_hhmm}-{sl.end_hhmm}（{hours:g}h）{ot_tag} | 项目：{sl.project}"
        )
        lines = [header]
        if sl.day_commits:
            lines.append(f"- 当天 Git 提交（共 {len(sl.day_commits)} 条，请高度浓缩为当天主线任务）：")
            for c in sl.day_commits[:18]:
                lines.append(f"  - {_format_commit_compact(c, include_body=include_body)}")
            if len(sl.day_commits) > 18:
                lines.append(f"  - ...（其余 {len(sl.day_commits) - 18} 条已省略）")
        else:
            lines.append("- 当天 Git 提交：**无代码提交**（请设 source_type='inferred'，结合前后文与月度目标合理推测）")
            if sl.prev_context_commits:
                lines.append("  - 前几日最近提交参考：")
                for c in sl.prev_context_commits[-4:]:
                    lines.append(f"    - {_format_commit_compact(c, include_body=False)}")
            if sl.next_context_commits:
                lines.append("  - 后几日后续提交参考：")
                for c in sl.next_context_commits[:4]:
                    lines.append(f"    - {_format_commit_compact(c, include_body=False)}")
        slot_blocks.append("\n".join(lines))

    if style == "balanced":
        style_section = """## 部门真实工作日志写法参考（精炼 25~60 字，1~2 短点）
- 单行精炼型：`完善产线送检推送QMS与单据编号规则，对齐ERP返包接口`
- 2短点型（适合多事项/加班日）：
  `1. 重构线边仓发料单与退料逻辑，优化库存查询`
  `2. 修复PDA扫码领料异常并配合测试联调`
- 无代码提交日：`梳理储运协同与品质协同接口口径，配合测试排查联调问题`

## 严格要求
1. **逐槽位 100% 覆盖**：返回的 `entries` 必须与下方待填清单中的每一个 `slot_id` 严格一一对应，**不得遗漏、不得合并、不得新增 `slot_id`**。
2. **字数与行数控制**：每条 `task` 控制在 **20 ~ 60 字**；正常班 1 行或最多 2 行短点，只有加班日事项很多时最多 3 短点。
3. **只写模块级“做了什么”，砍掉底层代码词与官话**：
   - 严禁堆砌“数据库迁移脚本、表结构迁移、唯一键、事务处理、字段透传、单测、弹窗样式/布局、跟踪缺陷闭环、交付清单”等过细的实现词或汇报套话。
   - 不要照抄 `feat:`、`fix:` 或 commit hash 到 `task` 正文（短 hash 放入 `commit_refs`）。
4. **无代码提交日（`source_type="inferred"`）**：控制在 **18 ~ 38 字**，紧扣前后几天提交脉络和当月绩效目标，写需求梳理、接口确认、方案设计、配合测试、问题排查等，相邻天自然错开、不套话。
5. **纯 JSON 输出且无需调用工具**：所有真实素材已附在下方，请勿调用任何外部工具或读取本地文件；必须**只输出一个合法 JSON 对象**，不要 Markdown 包裹，严格满足下方 JSON Schema。"""
    else:
        style_section = """## 部门真实工作日志写法参考（极简干练，贴近全组中位数 18~30 字单行画风）
- 正常开发日：`开发自动化装珠机上报协议及模拟采集界面`（19字）
- 多提交合并日：`完善送检推送QMS与单据编号规则，对齐ERP返包接口`（26字）
- 修 Bug / 联调日：`修复完工入库与退仓领出bug，配合测试环境联调`（23字）
- 加班/大改版日（尽量 1 行概括，最多拆 2 短行）：
  `重构线边仓账本与发料领出退仓单据，联调PDA端流程`（25字）
- 无代码提交日：`配合测试验证储运与品质模块修复项，跟进联调问题`（23字）

## 严格要求（务必遵守，宁简勿繁！）
1. **逐槽位 100% 覆盖**：返回的 `entries` 必须与下方待填清单中的每一个 `slot_id` 严格一一对应，**不得遗漏、不得合并、不得新增 `slot_id`**。
2. **字数硬红线**：
   - 绝大多数日子严格控制在 **12 ~ 38 字**（像真人下班花 20 秒顺手填的一句话）；
   - 即便是加班或当天提交很多的日子，**绝对不超过 50 字**！把多个碎 commit 高度浓缩为 1~2 个业务模块动作，**千万不要逐条把每个 commit 都写进去**。
3. **默认单行、不强行编号**：
   - **80% 以上日期写单行**（用逗号/顿号连接，不加 `1. 2.` 编号，末尾不加句号）；
   - 仅当某天确实同时干了 2 件完全不相关的模块时，最多拆成 **2 行短句**（每行 ≤ 22 字），严禁出现 3 行、4 行长列表！
4. **说人话，严禁堆砌底层代码词与官话**：
   - **严禁出现**：表结构迁移、迁移脚本、唯一键、事务处理、幂等接口、字段透传、单元测试/单测、弹窗布局/样式微调、跟踪缺陷闭环、整理交付清单、圆满完成、显著提升等。
   - 改用部门日常真实措辞：`开发xxx功能`、`完善xxx逻辑`、`重构xxx单据`、`修复xxx bug`、`对接xxx接口`、`配合测试联调xxx`、`排查xxx问题`、`梳理xxx需求`。
   - 不要把 `feat:` / `fix:` 或 commit hash 写进 `task` 正文（短 hash 放入 `commit_refs`）。
5. **无代码提交日（`source_type="inferred"`）**：
   - 同样严格 **12 ~ 32 字单行**，紧扣前后几天提交正在做的具体模块，推测需求梳理、接口口径确认、方案调研、配合测试回归或问题排查；相邻无提交日措辞自然错开，不要重复雷同。
6. **纯 JSON 输出且无需调用工具**：所有真实素材已附在下方，请勿调用任何外部工具或读取本地文件；你必须**只输出一个合法 JSON 对象**，不要包含任何解释性文字或 Markdown 代码块包裹，并严格满足下方 JSON Schema。"""

    return f"""你是公司信息技术部研发工程师的工作日志整理助手，请为工程师「{employee_name or '研发工程师'}」撰写 **{period_label}**（第 {batch_index}/{total_batches} 批）每日工作日志的「拆解任务」内容。

{style_section}

---

## 一、当月绩效考核目标（作为无提交日推测与模块名称的权威参考）
{goals_block}

---

## 二、手动补充备注（notes.md）
{notes_block}

---

## 三、待填写的日志槽位清单（共 {len(slots)} 条，请逐一生成）
{chr(10).join(slot_blocks)}

---

## 四、输出 JSON Schema（严格遵守）
```json
{schema_str}
```
"""


def _fallback_task_for_slot(slot: WorklogSlot) -> tuple[str, Literal["git", "inferred", "mixed"], list[str]]:
    if slot.day_commits:
        unique_subjects: list[str] = []
        refs: list[str] = []
        for c in slot.day_commits:
            refs.append(c.short_hash)
            cleaned = c.subject.strip()
            for prefix in ("feat:", "fix:", "refactor:", "chore:", "docs:", "perf:", "style:", "test:"):
                if cleaned.lower().startswith(prefix):
                    cleaned = cleaned[len(prefix) :].strip()
                    break
            if cleaned and cleaned not in unique_subjects:
                unique_subjects.append(cleaned)
        if len(unique_subjects) == 1:
            return unique_subjects[0], "git", refs[:8]
        lines = [f"{i}. {subj}" for i, subj in enumerate(unique_subjects[:4], start=1)]
        return "\n".join(lines), "git", refs[:8]
    return f"推进 {slot.project} 模块需求梳理、代码调试与联调测试（待核对）", "inferred", []


def generate_worklog_draft(
    config: AppConfig,
    *,
    api_client: PerfApiClient,
    start_date: date,
    end_date: date,
    attendance_file: Path | None = None,
    employee_name_override: str = "",
    project_override: str = "",
    ai_runner: BaseCliRunner | None = None,
    provider_override: AiProvider | None = None,
    progress_callback: Any | None = None,
    checklist: TaskChecklist | None = None,
) -> tuple[WorklogDraft, GitCollectionResult]:
    """端到端编排工作日志生成（采集 Git + 考勤 + 绩效目标 -> 排期 -> 分批 AI 生成 -> 校验拼装）。"""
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

    # 1. 多扫前后 5 天用于无提交日上下文衔接
    if checklist is not None:
        checklist.start("git")
    _notify("正在扫描 Git 仓库提交记录...")
    ctx_start = start_date - timedelta(days=5)
    ctx_end = end_date + timedelta(days=5)
    git_result_with_ctx = GitCollector(config).collect_for_date_range(
        ctx_start,
        ctx_end,
        period_label=f"{start_date.isoformat()} ~ {end_date.isoformat()}",
        max_commits_override=max(config.git.max_commits_per_repo, 1000),
    )
    commits_by_date = group_commits_by_date(git_result_with_ctx)
    if checklist is not None:
        checklist.complete(
            "git",
            detail=f"{len(git_result_with_ctx.repos)} 个仓库，{git_result_with_ctx.total_commits} 条提交",
        )

    # 2. 采集考勤打卡记录（优先文件 -> 小程序接口 -> Mock -> 回退推断）
    if checklist is not None:
        checklist.start("attendance")
    _notify("正在加载个人考勤打卡数据...")
    attendance_records, attendance_summary = collect_attendance_for_range(
        config,
        api_client=api_client,
        start_date=start_date,
        end_date=end_date,
        commits_by_date=commits_by_date,
        attendance_file=attendance_file,
    )
    working_days_cnt = sum(1 for a in attendance_records if a.is_working_day)
    if checklist is not None:
        checklist.complete("attendance", detail=f"{working_days_cnt} 个出勤日")

    # 3. 可选拉取对应月份的绩效考核目标（作为无提交日推测依据与员工姓名来源，失败不影响主流程）
    if checklist is not None:
        checklist.start("goals")
    perf_forms: list[PerfForm] = []
    months = get_months_between(start_date, end_date)
    _notify("正在拉取参考月度绩效目标...")
    for mon in months:
        try:
            form = api_client.get_form_by_month(mon)
            if form is not None:
                perf_forms.append(form)
        except ApiClientError:
            continue
    if checklist is not None:
        if perf_forms:
            checklist.complete("goals", detail=f"已加载 {len(perf_forms)} 份月度目标")
        else:
            checklist.skip("goals", detail="无对应月度绩效表，仅依 Git 与备注生成")

    default_project = resolve_default_project(config, project_override=project_override)
    employee_name = resolve_employee_name(
        config,
        name_override=employee_name_override,
        perf_forms=perf_forms,
        git_result=git_result_with_ctx,
    )

    # 4. 确定性槽位排期（方案 A）
    if checklist is not None:
        checklist.start("slots")
    slots = build_worklog_slots(
        attendance_records,
        commits_by_date,
        config,
        default_project=default_project,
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
                summary="所选日期范围内无出勤记录，未生成工作日志。",
                entries=[],
            ),
            git_result_with_ctx,
        )

    # 5. 分批调用本地 AI CLI 生成拆解任务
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

    ai_by_slot: dict[str, WorklogAiEntry] = {}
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
        )
        batch_res = runner.generate_structured(prompt, WorklogAiBatchResult)
        if batch_res.summary.strip():
            batch_summaries.append(batch_res.summary.strip())
        for item in batch_res.entries:
            ai_by_slot[item.slot_id.strip()] = item
        if checklist is not None:
            checklist.complete(step_key, detail=f"完成 {len(batch_slots)} 条")

    # 6. 合并生成最终 WorklogEntry 列表
    final_entries: list[WorklogEntry] = []
    for sl in slots:
        ai_item = ai_by_slot.get(sl.slot_id)
        if ai_item is not None and ai_item.task.strip():
            task_text = ai_item.task.strip()
            src_type = ai_item.source_type
            # 若当天确实无提交，强制标记为 inferred 方便核对；有提交则至少为 git/mixed
            if not sl.day_commits:
                src_type = "inferred"
            elif src_type == "inferred":
                src_type = "git"
            refs = ai_item.commit_refs or [c.short_hash for c in sl.day_commits[:8]]
        else:
            task_text, src_type, refs = _fallback_task_for_slot(sl)

        hours, days_frac = calc_work_duration(sl.start_hhmm, sl.end_hhmm)
        final_entries.append(
            WorklogEntry(
                slot_id=sl.slot_id,
                work_date=sl.work_date,
                weekday=sl.weekday,
                project=sl.project,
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
            )
        )

    draft = WorklogDraft(
        period_label=period_label,
        start_date=start_date.isoformat(),
        end_date=end_date.isoformat(),
        employee_name=employee_name,
        attendance_summary=attendance_summary,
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
    lines: list[str] = [
        f"# {draft.period_label} 每日工作日志预览",
        "",
        f"- **生成时间**：{now_str}",
        f"- **周期范围**：{draft.start_date} ～ {draft.end_date}",
        f"- **填报人员**：{draft.employee_name or '（未设置，请在表格中补全）'}",
        f"- **考勤来源**：{draft.attendance_summary}",
        f"- **统计汇总**：共 **{len(draft.entries)}** 条日志（Git 依据 {draft.git_backed_count} 条 / 上下文推测 {draft.inferred_count} 条 / 加班 {draft.overtime_count} 条），合计 **{total_hours:g} 小时**",
        "",
        "> 提示：带「推测」标记的日期为当天无 Git 提交，已结合前后提交与当月绩效目标自动补全，请重点核对后再粘贴进在线表格。",
        "",
        "## 工作日志明细",
        "",
        "| 日期 | 星期 | 项目 | 开始时间 | 结束时间 | 时长(h) | 依据 | 拆解任务 |",
        "|---|---|---|---|---|---:|---|---|",
    ]
    src_badge = {"git": "Git", "mixed": "Git+补充", "inferred": "**推测**"}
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
