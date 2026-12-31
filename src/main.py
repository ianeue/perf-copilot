"""perf-copilot 主入口：交互式菜单 + CLI 参数模式。

支持：
- Windows 双击 `点我启动助手.bat` / macOS 双击 `点我启动助手.command` 启动简洁交互菜单
- 命令行模式：`python -m src.main --mode review|plan|both [--month YYYY-MM] [--dry-run] [--mock|--real]`

【安全红线】
1. 仅调用“保存草稿”接口，绝不调用正式提交/发起审批接口。
2. 写入接口前必先在本地生成 preview.md 并展示摘要，等待终端输入 y 二次确认。
3. `--dry-run` 仅生成本地归档文件，不发起任何写请求。
"""

from __future__ import annotations

import argparse
import calendar
import io
import json
import sys
from datetime import date
from pathlib import Path
from typing import Literal

from rich import box
from rich.console import Console
from rich.panel import Panel
from rich.prompt import Confirm, Prompt
from rich.table import Table

from src.ai_runner import (
    AiRunnerError,
    BaseCliRunner,
    create_ai_runner,
    detect_all_providers,
    detect_provider,
    get_provider_label,
    get_provider_spec,
    install_provider_interactive,
    login_provider_interactive,
)
from src.api_client import (
    ApiClientError,
    PerfApiClient,
    PlanDraft,
    ReviewDraft,
    UnsafeEndpointError,
    create_api_client,
)
from src.capture_importer import import_capture_interactive
from src.config import (
    ATTENDANCE_SOURCE_LABELS,
    WORKLOG_ROLE_LABELS,
    AiProvider,
    AppConfig,
    AttendanceSource,
    WorklogRole,
    clean_path_input,
    get_current_month,
    get_next_month,
    load_config,
    save_config,
    validate_date_str,
    validate_month_str,
)
from src.git_collector import GitCollector, GitCollectionResult, RepoAuthorsReport
from src.live_capture import run_live_capture_and_import
from src.prompt_builder import (
    build_plan_prompt,
    build_review_prompt,
    load_notes,
    render_plan_preview_md,
    render_review_preview_md,
)
from src.setup_wizard import (
    configure_api_and_login_interactive,
    configure_attendance_source_interactive,
    configure_employee_name_interactive,
    configure_wecom_smartsheet_interactive,
    run_ai_provider_menu,
    run_initial_setup_wizard,
    run_settings_menu,
)
from src.task_progress import TaskChecklist
from src.wecom_smartsheet import (
    WecomApiError,
    WecomUnsafeOperationError,
    WecomValidationError,
    WecomWebhookClient,
    build_add_records_request_body,
    filter_unsynced_entries,
    find_worklog_draft_files,
    load_sync_state,
    load_worklog_draft,
    mask_webhook_url,
    push_worklog_entries,
    resolve_worklog_draft_path,
    validate_entries_for_wecom,
)
from src.worklog import (
    WorklogDraft,
    WorklogEntry,
    generate_worklog_draft,
    save_worklog_artifacts,
)


def _configure_windows_utf8() -> None:
    """确保 Windows 终端与管道使用 UTF-8 编码，避免中文乱码。"""
    for stream_name in ("stdout", "stderr", "stdin"):
        stream = getattr(sys, stream_name, None)
        if stream is not None and hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except (OSError, ValueError, io.UnsupportedOperation):
                pass


def create_console() -> Console:
    return Console(highlight=False)


# ============================================================
# 本地归档与终端预览渲染
# ============================================================


def _save_local_artifacts(
    output_root: Path,
    month: str,
    kind: Literal["review", "plan"],
    draft_model: ReviewDraft | PlanDraft,
    preview_md: str,
) -> tuple[Path, Path, Path]:
    """将草稿 JSON 与 Markdown 预览保存到 output/<YYYY-MM>/ 目录。"""
    month_dir = output_root / month
    month_dir.mkdir(parents=True, exist_ok=True)

    json_path = month_dir / f"{kind}_draft.json"
    kind_preview_path = month_dir / f"{kind}_preview.md"
    latest_preview_path = month_dir / "preview.md"

    json_path.write_text(
        json.dumps(draft_model.model_dump(mode="json"), ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    kind_preview_path.write_text(preview_md, encoding="utf-8")
    latest_preview_path.write_text(preview_md, encoding="utf-8")
    return json_path, kind_preview_path, latest_preview_path


def _print_git_summary(console: Console, git_result: GitCollectionResult) -> None:
    table = Table(title=f"Git 提交扫描结果（{git_result.period_label}）", box=box.ROUNDED, show_lines=False)
    table.add_column("仓库", style="cyan", no_wrap=True)
    table.add_column("来源", style="dim", no_wrap=True)
    table.add_column("提交数", justify="right", style="green")
    table.add_column("代码变更", justify="right")
    table.add_column("状态 / 主要模块", style="white")

    for r in git_result.repos:
        src_label = "远程" if r.source_type == "remote" else "本地"
        if r.warning and not r.commits:
            table.add_row(r.repo_name, src_label, "0", "-", f"[yellow]{r.warning}[/yellow]")
        else:
            mods = ", ".join(m for m, _ in r.top_modules[:4]) if r.top_modules else "-"
            if r.warning:
                mods = f"{mods} [yellow]({r.warning})[/yellow]"
            change_col = (
                f"+{r.total_insertions}/-{r.total_deletions}"
                if r.has_line_stats
                else f"{sum(len(c.files) for c in r.commits)} 文件次"
            )
            table.add_row(
                r.repo_name,
                src_label,
                str(len(r.commits)),
                change_col,
                mods,
            )

    console.print(table)


def _print_authors_report(console: Console, reports: list[RepoAuthorsReport], period_desc: str) -> None:
    table = Table(
        title=f"仓库提交作者核对表（{period_desc}）",
        box=box.ROUNDED,
        show_lines=True,
    )
    table.add_column("仓库", style="cyan")
    table.add_column("来源", style="dim", no_wrap=True)
    table.add_column("作者姓名", style="bold")
    table.add_column("邮箱")
    table.add_column("提交数", justify="right")
    table.add_column("是否命中当前过滤", no_wrap=True)

    for rep in reports:
        src_label = "远程" if rep.source_type == "remote" else "本地"
        if rep.warning and not rep.authors:
            table.add_row(rep.repo_name, src_label, "-", "-", "0", f"[yellow]{rep.warning}[/yellow]")
            continue
        if not rep.authors:
            table.add_row(rep.repo_name, src_label, "(无提交)", "-", "0", "[dim]-[/dim]")
            continue
        for st in rep.authors:
            badge = "[green]✓ 命中（会统计）[/green]" if st.matched_by_filter else "[dim]未命中（已排除）[/dim]"
            table.add_row(
                rep.repo_name,
                src_label,
                st.author_name,
                st.author_email,
                str(st.commit_count),
                badge,
            )

    console.print(table)
    console.print(
        "[dim]提示：如发现自己的某个姓名或邮箱显示「未命中」，请把它添加到 config.yaml 的 git.authors 列表中。[/dim]"
    )


def _print_review_summary(
    console: Console,
    draft: ReviewDraft,
    json_path: Path,
    preview_path: Path,
) -> None:
    console.print(
        Panel(
            f"[bold]本月总结[/bold]：{draft.summary}\n"
            f"[bold]加权建议自评分[/bold]：[green]{draft.weighted_self_score:.1f}[/green]\n"
            f"[bold]本地预览文件[/bold]：{preview_path}\n"
            f"[bold]本地 JSON 文件[/bold]：{json_path}",
            title=f"[bold cyan]{draft.month} 当月绩效自评草稿摘要[/bold cyan]",
            border_style="cyan",
        )
    )

    table = Table(box=box.ROUNDED, show_lines=True)
    table.add_column("目标ID", style="dim", no_wrap=True)
    table.add_column("目标标题", style="bold")
    table.add_column("权重", justify="right", no_wrap=True)
    table.add_column("完成度", no_wrap=True)
    table.add_column("自评分", justify="right", style="green", no_wrap=True)
    table.add_column("完成情况摘要")

    for item in draft.items:
        short_res = item.actual_result if len(item.actual_result) <= 80 else item.actual_result[:77] + "..."
        table.add_row(
            item.item_id,
            item.title,
            f"{item.weight:g}%",
            item.completion_rate,
            f"{item.self_score:g}",
            short_res,
        )
    console.print(table)

    if draft.unmatched_work:
        console.print("[yellow]提示 - 检测到原目标之外的额外产出（详见 preview.md）：[/yellow]")
        for u in draft.unmatched_work[:5]:
            console.print(f"  • {u}")


def _print_plan_summary(
    console: Console,
    draft: PlanDraft,
    json_path: Path,
    preview_path: Path,
) -> None:
    total_weight = sum(item.weight for item in draft.items)
    console.print(
        Panel(
            f"[bold]下月工作重心[/bold]：{draft.summary}\n"
            f"[bold]目标条目数[/bold]：{len(draft.items)} 项 | [bold]总权重[/bold]：[green]{total_weight:g}%[/green]\n"
            f"[bold]本地预览文件[/bold]：{preview_path}\n"
            f"[bold]本地 JSON 文件[/bold]：{json_path}",
            title=f"[bold magenta]{draft.month} 下月绩效目标草稿摘要[/bold magenta]",
            border_style="magenta",
        )
    )

    table = Table(box=box.ROUNDED, show_lines=True)
    table.add_column("#", justify="right", style="dim", no_wrap=True)
    table.add_column("分类", style="cyan", no_wrap=True)
    table.add_column("目标标题", style="bold")
    table.add_column("权重", justify="right", style="green", no_wrap=True)
    table.add_column("预计节点", no_wrap=True)
    table.add_column("验收标准")

    for idx, item in enumerate(draft.items, start=1):
        metric = item.target_metric if len(item.target_metric) <= 70 else item.target_metric[:67] + "..."
        table.add_row(
            str(idx),
            item.category,
            item.title,
            f"{item.weight:g}%",
            item.planned_deadline,
            metric,
        )
    console.print(table)


def _print_worklog_summary(
    console: Console,
    draft: WorklogDraft,
    artifacts: dict[str, Path],
) -> None:
    total_hours = round(sum(e.hours for e in draft.entries), 2)
    stats_bits = [f"Git依据 {draft.git_backed_count}"]
    if draft.zentao_backed_count:
        stats_bits.append(f"禅道依据 {draft.zentao_backed_count}")
    stats_bits.append(f"上下文推测 {draft.inferred_count}")
    stats_bits.append(f"加班 {draft.overtime_count}")

    panel_lines = [
        f"[bold]周期范围[/bold]：{draft.start_date} ～ {draft.end_date}  |  "
        f"[bold]人员[/bold]：{draft.employee_name or '[yellow]未设置[/yellow]'}"
        + (f"  |  [bold]角色[/bold]：[cyan]{draft.role_summary}[/cyan]" if draft.role_summary else ""),
        f"[bold]考勤来源[/bold]：{draft.attendance_summary}",
    ]
    if draft.zentao_summary:
        panel_lines.append(f"[bold]禅道来源[/bold]：{draft.zentao_summary}")
    panel_lines.extend(
        [
            f"[bold]日志统计[/bold]：共 [green]{len(draft.entries)}[/green] 条（{' / '.join(stats_bits)}），"
            f"合计 [green]{total_hours:g}h[/green]",
            f"[bold]Excel文件[/bold]：{artifacts['xlsx']}",
        ]
    )
    console.print(
        Panel(
            "\n".join(panel_lines),
            title=f"[bold green]{draft.period_label} 每日工作日志生成完成[/bold green]",
            border_style="green",
        )
    )

    table = Table(box=box.ROUNDED, show_lines=True)
    table.add_column("人员", style="bold magenta", no_wrap=True)
    table.add_column("日期", style="cyan", no_wrap=True)
    table.add_column("项目", style="bold", no_wrap=True)
    table.add_column("起止时间", no_wrap=True)
    table.add_column("依据", no_wrap=True)
    table.add_column("拆解任务摘要")

    badge_map = {
        "git": "[green]Git[/green]",
        "zentao": "[bright_cyan]禅道[/bright_cyan]",
        "doc": "[bright_magenta]文档[/bright_magenta]",
        "mixed": "[green]多源[/green]",
        "inferred": "[yellow]推测[/yellow]",
    }
    preview_limit = 25
    for e in draft.entries[:preview_limit]:
        person_disp = (e.person or draft.employee_name or "").strip() or "[yellow]未设置[/yellow]"
        time_span = f"{e.start_time.split(' ')[-1]}-{e.end_time.split(' ')[-1]}"
        if e.is_overtime:
            time_span += " [yellow](加班)[/yellow]"
        src_badge = badge_map.get(e.source_type, "[yellow]推测[/yellow]")
        compact_task = e.task.replace("\n", " / ")
        if len(compact_task) > 76:
            compact_task = compact_task[:73] + "..."
        table.add_row(person_disp, f"{e.work_date} {e.weekday}", e.project, time_span, src_badge, compact_task)

    console.print(table)
    if len(draft.entries) > preview_limit:
        console.print(
            f"[dim]... 终端仅展示前 {preview_limit} 条，完整 {len(draft.entries)} 条请打开 Excel 或 Markdown 预览文件查看。[/dim]"
        )


def _month_to_dates(month: str) -> tuple[date, date]:
    year, mon = map(int, month.split("-"))
    last_day = calendar.monthrange(year, mon)[1]
    return date(year, mon, 1), date(year, mon, last_day)


def _get_suspicious_person_warning(person_names: list[str], config: AppConfig) -> str:
    """检测推送企微前的人员姓名是否疑似英文/拼音 Git 用户名或未配置的占位名“张三”。"""
    configured_name = config.worklog.employee_name.strip()
    for name in person_names:
        cleaned = name.strip()
        if not cleaned:
            continue
        if cleaned == "张三" and configured_name != "张三":
            return "当前人员姓名为示例占位名「张三」，推送到企微表格后可能匹配不到本人，建议先修改为真实中文姓名！"
        if not any("\u4e00" <= ch <= "\u9fff" for ch in cleaned):
            return (
                f"当前人员姓名「{cleaned}」不含中文（疑似 Git 英文/拼音用户名），"
                "企微「工作日志表」人员列需要通讯录真实中文姓名，建议先修改后再推送！"
            )
    return ""


def _prompt_push_worklog_after_generate(
    config: AppConfig,
    console: Console,
    draft: WorklogDraft,
    artifacts: dict[str, Path],
    *,
    wecom_client: WecomWebhookClient | None = None,
) -> None:
    """生成工作日志并展示预览后，顺手询问是否立即推送到企业微信「工作日志表」（与绩效存草稿体验对齐）。"""
    json_path = artifacts.get("json")
    if json_path is None:
        return
    draft_dir = json_path.parent

    if not config.wecom_secrets.has_webhook_url():
        if not Confirm.ask(
            "尚未配置企微 Webhook 地址，是否现在配置并推送到「工作日志表」？",
            default=False,
        ):
            console.print("[dim]已保留本地文件（稍后可在菜单 [4] 推送到企微工作日志表）。[/dim]")
            return
        prev_emp_name = config.worklog.employee_name.strip()
        configure_wecom_smartsheet_interactive(console, config)
        if not config.wecom_secrets.has_webhook_url():
            return
        new_emp_name = config.worklog.employee_name.strip()
        if new_emp_name and new_emp_name != prev_emp_name:
            draft.employee_name = new_emp_name
            for e in draft.entries:
                e.person = new_emp_name
            save_worklog_artifacts(config.output_dir_path, draft)

    state = load_sync_state(draft_dir)
    pending_all, skipped_all = filter_unsynced_entries(draft.entries, state)
    if not pending_all:
        console.print("[dim]本次生成的日志条目均已同步到企微工作日志表，无需重复推送。[/dim]")
        return

    val_errors = validate_entries_for_wecom(pending_all, config)
    if val_errors:
        console.print(
            Panel(
                "\n".join(f"• {e}" for e in val_errors),
                title="企微推送前置校验未通过（本地 Excel 已正常生成）",
                border_style="yellow",
            )
        )
        return

    while True:
        preview_res = push_worklog_entries(
            draft,
            draft_dir,
            config,
            client=wecom_client,
            selected_entries=pending_all,
            dry_run=True,
        )

        skip_hint = f"（已自动跳过 {len(skipped_all)} 条已同步）" if skipped_all else ""
        persons = list(
            dict.fromkeys(
                (e.person or config.worklog.employee_name or draft.employee_name or "").strip()
                for e in pending_all
                if (e.person or config.worklog.employee_name or draft.employee_name or "").strip()
            )
        )
        person_disp = " / ".join(persons) if persons else "[yellow]未设置[/yellow]"
        warn_msg = _get_suspicious_person_warning(persons, config)
        warn_line = f"\n[bold red]⚠ {warn_msg}[/bold red]" if warn_msg else ""

        console.print(
            Panel(
                "即将通过企业微信智能表格 Webhook 执行：[bold yellow]仅新增记录（add_records，绝不修改/删除已有行）[/bold yellow]\n"
                f"写入人员：[bold magenta]{person_disp}[/bold magenta]  |  "
                f"本次待推送：[bold green]{len(pending_all)}[/bold green] 条{skip_hint}  |  "
                f"Webhook：[cyan]{mask_webhook_url(config.wecom_secrets.webhook_url)}[/cyan]\n"
                f"请先核对上方表格或完整文件：[underline]{artifacts.get('xlsx', json_path)}[/underline]{warn_line}",
                title="安全确认（核对无误后可直接推送到企微「工作日志表」）",
                border_style="yellow",
            )
        )
        answer = (
            console.input(
                f"[bold yellow]确认推送？输入 y 推送全部 {len(pending_all)} 条 / 输入 1 先试写第 1 条 / 输入 n 修改姓名 / 直接回车跳过: [/bold yellow]"
            )
            .strip()
            .lower()
        )
        if answer == "n":
            new_person = Prompt.ask(
                "请输入企微通讯录中的真实中文姓名",
                default=config.worklog.employee_name.strip(),
            ).strip()
            if new_person:
                draft.employee_name = new_person
                for e in draft.entries:
                    e.person = new_person
                config.worklog.employee_name = new_person
                save_config(config)
                artifacts.update(save_worklog_artifacts(config.output_dir_path, draft))
                console.print(f"[green]✓[/green] 已将本次草稿与默认配置人员更新为：[bold magenta]{new_person}[/bold magenta]")
            continue
        if answer not in ("y", "1"):
            console.print("[dim]已跳过推送，本地草稿与 Excel 已保留（稍后仍可在菜单 [4] 推送）。[/dim]")
            return
        break

    chosen = pending_all[:1] if answer == "1" else pending_all
    try:
        with console.status("[cyan]正在通过 Webhook 写入企业微信「工作日志表」...[/cyan]") as status_ui:
            res = push_worklog_entries(
                draft,
                draft_dir,
                config,
                client=wecom_client,
                selected_entries=chosen,
                dry_run=False,
                confirmed=True,
                progress_callback=lambda msg: status_ui.update(f"[cyan]{msg}[/cyan]"),
            )
    except (WecomUnsafeOperationError, WecomApiError, WecomValidationError, PermissionError, ValueError) as exc:
        console.print(Panel(str(exc), title="企微写入失败（本地草稿已保留）", border_style="red"))
        return

    shown_ids = ", ".join(res.returned_record_ids[:5])
    more = f" 等共 {len(res.returned_record_ids)} 条" if len(res.returned_record_ids) > 5 else ""
    id_line = f"\n[dim]返回 record_id：{shown_ids}{more} | 预览：{preview_res.preview_path}[/dim]" if shown_ids else ""
    console.print(f"[bold green]✓ {res.message}[/bold green]{id_line}")


def run_worklog_flow(
    config: AppConfig,
    api_client: PerfApiClient,
    console: Console,
    *,
    start_date: date,
    end_date: date,
    attendance_file: Path | None = None,
    attendance_source_override: AttendanceSource | None = None,
    attendance_user: str = "",
    employee_name: str = "",
    project_override: str = "",
    role_override: WorklogRole | None = None,
    zentao_file: Path | None = None,
    zentao_user: str = "",
    dry_run: bool = False,
    offer_wecom_push: bool = False,
    ai_runner: BaseCliRunner | None = None,
    provider_override: AiProvider | None = None,
) -> WorklogDraft:
    """执行「每日工作日志补写/生成」完整流程（实时任务清单 + 本地导出 + 可选核对后一键推送企微）。"""
    console.rule(
        f"[bold green]开始生成每日工作日志（{start_date.isoformat()} ～ {end_date.isoformat()}）[/bold green]"
    )

    checklist = TaskChecklist(
        console,
        title=f"每日工作日志生成任务（{start_date.isoformat()} ～ {end_date.isoformat()}）",
        border_style="green",
        steps=[
            ("git", "扫描 Git 仓库提交记录"),
            ("goals", "拉取参考月度绩效目标与自评"),
            ("attendance", "拉取个人考勤打卡与禅道数据"),
            ("slots", "按天与项目排期规划日志槽位"),
            ("ai", "调用 AI CLI 生成每日拆解任务"),
            ("export", "导出 Excel 工作日志"),
        ],
    )
    artifacts: dict[str, Path] = {}
    with checklist:
        draft, git_result = generate_worklog_draft(
            config,
            api_client=api_client,
            start_date=start_date,
            end_date=end_date,
            attendance_file=attendance_file,
            attendance_source_override=attendance_source_override,
            attendance_user_override=attendance_user,
            employee_name_override=employee_name,
            project_override=project_override,
            role_override=role_override,
            zentao_file=zentao_file,
            zentao_user_override=zentao_user,
            ai_runner=ai_runner,
            provider_override=provider_override,
            checklist=checklist,
        )
        if draft.entries:
            checklist.start("export")
            artifacts = save_worklog_artifacts(config.output_dir_path, draft)
            checklist.complete("export", detail=artifacts["xlsx"].name)

    _print_git_summary(console, git_result)
    if not draft.entries:
        console.print(
            Panel(
                f"所选周期 {start_date.isoformat()} ～ {end_date.isoformat()} 未检测到出勤工作日，未生成日志条目。\n"
                f"考勤来源：{draft.attendance_summary}",
                title="无出勤记录",
                border_style="yellow",
            )
        )
        return draft

    _print_worklog_summary(console, draft, artifacts)
    if dry_run:
        console.print("[bold blue]ℹ Dry-Run 模式：仅生成本地工作日志，已跳过推送企微「工作日志表」。[/bold blue]")
        return draft
    if offer_wecom_push:
        _prompt_push_worklog_after_generate(config, console, draft, artifacts)
    return draft


def _confirm_wecom_add_records(
    console: Console,
    *,
    webhook_masked: str,
    count: int,
    preview_path: Path,
    person_label: str = "",
    sample_json: str = "",
) -> bool:
    """调用企微 Webhook 新增记录前强二次确认：必须输入 y 才返回 True。"""
    body_lines = [
        "即将通过企业微信智能表格 Webhook 执行：[bold yellow]仅新增记录（add_records，绝不修改/删除已有行）[/bold yellow]",
    ]
    if person_label:
        body_lines.append(f"写入人员：[bold magenta]{person_label}[/bold magenta]")
    body_lines.extend(
        [
            f"目标 Webhook：[cyan]{webhook_masked}[/cyan]",
            f"本次写入条数：[bold green]{count}[/bold green] 条  |  完整请求体预览：[underline]{preview_path}[/underline]",
        ]
    )
    console.print(Panel("\n".join(body_lines), title="安全确认（输入 y 才执行新增记录）", border_style="yellow"))
    if sample_json:
        console.print(Panel(sample_json, title="即将发送的请求 JSON 示例（第 1 条）", border_style="dim"))
    answer = console.input("[bold yellow]确认新增到企业微信「工作日志表」？请输入 y 确认（其他任意键取消）: [/bold yellow]").strip().lower()
    return answer == "y"


def run_wecom_push_flow(
    config: AppConfig,
    console: Console,
    *,
    draft_path: Path,
    dry_run: bool = False,
    limit: int | None = None,
    interactive: bool = False,
) -> int:
    """将本地工作日志 JSON 草稿通过 Webhook 推送到企业微信「工作日志表」（仅 add_records，支持单条试写与 Dry-Run）。"""
    try:
        draft = load_worklog_draft(draft_path)
    except Exception as exc:
        console.print(Panel(f"加载工作日志草稿失败：{exc}", title="推送失败", border_style="red"))
        return 1

    draft_dir = draft_path.parent
    wcfg = config.worklog.wecom

    if interactive and (not config.wecom_secrets.is_ready() or not wcfg.project_record_map):
        console.print("[yellow]检测到企微 Webhook / 账号 / 项目映射尚未配置完整，先为你补齐：[/yellow]")
        configure_wecom_smartsheet_interactive(console, config)

    webhook_masked = mask_webhook_url(config.wecom_secrets.webhook_url)
    state = load_sync_state(draft_dir)
    pending_all, skipped_all = filter_unsynced_entries(draft.entries, state)

    def _collect_persons(entries: list[WorklogEntry]) -> str:
        names = list(
            dict.fromkeys(
                (e.person or config.worklog.employee_name or draft.employee_name or "").strip()
                for e in entries
                if (e.person or config.worklog.employee_name or draft.employee_name or "").strip()
            )
        )
        return " / ".join(names) if names else "未设置"

    def _render_wecom_pending_overview() -> None:
        persons_list = list(
            dict.fromkeys(
                (e.person or config.worklog.employee_name or draft.employee_name or "").strip()
                for e in (pending_all or draft.entries)
                if (e.person or config.worklog.employee_name or draft.employee_name or "").strip()
            )
        )
        person_disp = " / ".join(persons_list) if persons_list else "未设置"
        warn_msg = _get_suspicious_person_warning(persons_list, config)
        warn_line = f"\n[bold red]⚠ {warn_msg}[/bold red]" if warn_msg else ""
        console.rule(f"[bold green]推送工作日志到企业微信「工作日志表」（{draft.period_label}）[/bold green]")
        console.print(
            Panel(
                f"[bold]写入人员[/bold]：[bold magenta]{person_disp}[/bold magenta]  |  "
                f"[bold]总记录数[/bold]：{len(draft.entries)} 条  |  "
                f"[bold green]待同步[/bold green]：{len(pending_all)} 条  |  "
                f"[dim]已同步自动跳过[/dim]：{len(skipped_all)} 条\n"
                f"[bold]草稿文件[/bold]：{draft_path}\n"
                f"[bold]Webhook[/bold]：[cyan]{webhook_masked}[/cyan]{warn_line}",
                border_style="yellow" if warn_msg else "green",
            )
        )
        if not pending_all:
            return
        table = Table(title="待同步工作日志清单", box=box.ROUNDED, show_lines=False)
        table.add_column("#", justify="right", style="cyan", no_wrap=True)
        table.add_column("人员", style="bold magenta", no_wrap=True)
        table.add_column("项目", style="bold", no_wrap=True)
        table.add_column("起止时间", no_wrap=True)
        table.add_column("拆解任务摘要")
        for idx, e in enumerate(pending_all[:30], start=1):
            p_name = (e.person or config.worklog.employee_name or draft.employee_name or "").strip() or "[yellow]未设置[/yellow]"
            span = f"{e.start_time.split(' ')[-1]}-{e.end_time.split(' ')[-1]}"
            task_short = e.task.replace("\n", " / ")
            if len(task_short) > 68:
                task_short = task_short[:65] + "..."
            table.add_row(str(idx), p_name, e.project, f"{e.work_date} {span}", task_short)
        console.print(table)
        if len(pending_all) > 30:
            console.print(f"[dim]... 共 {len(pending_all)} 条待同步记录，终端仅预览前 30 条。[/dim]")

    _render_wecom_pending_overview()

    if not pending_all:
        console.print("[yellow]该周期所有工作日志均已同步到企微工作日志表（已记录在 wecom_sync_state.json），无需重复写入。[/yellow]")
        return 0

    selected_entries: list[WorklogEntry] = list(pending_all)
    effective_dry_run = dry_run

    if interactive:
        while True:
            cur_person_disp = _collect_persons(pending_all)
            console.print()
            console.print("  [bold cyan][1][/bold cyan] Dry-Run 预览请求 JSON（仅生成本地预览文件，零网络请求）")
            console.print("  [bold bright_green][2][/bold bright_green] 单条试写（任选 1 条预览 JSON 并确认 y 后写入，推荐首次测试）")
            console.print(f"  [bold yellow][3][/bold yellow] 批量写入全部未同步记录（共 {len(pending_all)} 条，每批 ≤ {wcfg.batch_size} 条）")
            console.print(f"  [bold magenta][4][/bold magenta] 修改本次写入的人员姓名（当前：{cur_person_disp}，同步更新本地草稿与配置）")
            console.print("  [dim][0] 取消返回[/dim]")

            mode_pick = Prompt.ask("请选择写入模式", choices=["1", "2", "3", "4", "0"], default="2")
            if mode_pick == "0":
                return 0
            if mode_pick == "4":
                new_person = Prompt.ask(
                    "请输入企微通讯录中的真实中文姓名",
                    default=config.worklog.employee_name or ("" if cur_person_disp == "未设置" else cur_person_disp),
                ).strip()
                if not new_person:
                    console.print("[yellow]未输入姓名，保持不变。[/yellow]")
                    continue
                draft.employee_name = new_person
                for e in draft.entries:
                    e.person = new_person
                config.worklog.employee_name = new_person
                save_config(config)
                save_worklog_artifacts(config.output_dir_path, draft)
                console.print(f"[green]✓[/green] 已将本次草稿与默认配置的人员姓名更新为：[bold magenta]{new_person}[/bold magenta]")
                _render_wecom_pending_overview()
                continue
            if mode_pick == "1":
                effective_dry_run = True
            elif mode_pick in ("2", "3"):
                suspect_persons = list(
                    dict.fromkeys(
                        (e.person or config.worklog.employee_name or draft.employee_name or "").strip()
                        for e in pending_all
                        if (e.person or config.worklog.employee_name or draft.employee_name or "").strip()
                    )
                )
                suspect_warn = _get_suspicious_person_warning(suspect_persons, config)
                if suspect_warn and Confirm.ask(
                    f"[yellow]{suspect_warn}[/yellow]\n是否先修改为你的真实中文姓名再推送？",
                    default=True,
                ):
                    new_person = Prompt.ask(
                        "请输入企微通讯录中的真实中文姓名",
                        default=config.worklog.employee_name.strip(),
                    ).strip()
                    if new_person:
                        draft.employee_name = new_person
                        for e in draft.entries:
                            e.person = new_person
                        config.worklog.employee_name = new_person
                        save_config(config)
                        save_worklog_artifacts(config.output_dir_path, draft)
                        console.print(f"[green]✓[/green] 已更新人员姓名为：[bold magenta]{new_person}[/bold magenta]")
                        _render_wecom_pending_overview()

                effective_dry_run = False
                if mode_pick == "2":
                    raw_idx = Prompt.ask(
                        f"请输入要试写的记录序号（1-{len(pending_all)}）",
                        default="1",
                    ).strip()
                    if not raw_idx.isdigit() or not (1 <= int(raw_idx) <= len(pending_all)):
                        console.print("[red]序号无效，已取消。[/red]")
                        return 1
                    selected_entries = [pending_all[int(raw_idx) - 1]]
            break
    else:
        if limit is not None and limit > 0:
            selected_entries = pending_all[:limit]

    val_errors = validate_entries_for_wecom(selected_entries, config)
    if val_errors:
        console.print(Panel("\n".join(f"• {e}" for e in val_errors), title="本地校验未通过（未发请求）", border_style="red"))
        return 1

    try:
        preview_res = push_worklog_entries(
            draft,
            draft_dir,
            config,
            selected_entries=selected_entries,
            dry_run=True,
        )
    except (WecomValidationError, ValueError) as exc:
        console.print(Panel(str(exc), title="请求体构建失败", border_style="red"))
        return 1

    sample_body, sample_readable = build_add_records_request_body(
        selected_entries[:1],
        config,
    )
    sample_json = json.dumps(
        {
            "request_body": sample_body,
            "readable_fields": sample_readable[0]["readable"] if sample_readable else {},
        },
        ensure_ascii=False,
        indent=2,
    )

    if effective_dry_run:
        console.print(Panel(sample_json, title="Dry-Run 请求体示例（第 1 条，未发网络请求）", border_style="blue"))
        console.print(f"[bold blue]ℹ {preview_res.message}[/bold blue]")
        console.print(f"[dim]完整请求体预览文件：{preview_res.preview_path}[/dim]")
        return 0

    if not config.wecom_secrets.has_webhook_url():
        console.print(
            Panel(
                "尚未配置企业微信智能表格 Webhook 地址（.env 中的 WECOM_WEBHOOK_URL）。\n"
                "请在「系统设置 → [6] 企微工作日志表配置」中粘贴 Webhook 地址。",
                title="缺少 Webhook 地址",
                border_style="yellow",
            )
        )
        return 1

    confirmed = _confirm_wecom_add_records(
        console,
        webhook_masked=webhook_masked,
        count=len(selected_entries),
        preview_path=Path(preview_res.preview_path),
        person_label=_collect_persons(selected_entries),
        sample_json=sample_json,
    )
    if not confirmed:
        console.print("[yellow]已取消写入企微表格。本地草稿与请求预览文件已保留。[/yellow]")
        return 0

    try:
        with console.status("[cyan]正在通过 Webhook 写入企业微信「工作日志表」...[/cyan]") as status_ui:
            res = push_worklog_entries(
                draft,
                draft_dir,
                config,
                selected_entries=selected_entries,
                dry_run=False,
                confirmed=True,
                progress_callback=lambda msg: status_ui.update(f"[cyan]{msg}[/cyan]"),
            )
    except (WecomUnsafeOperationError, WecomApiError, WecomValidationError, PermissionError, ValueError) as exc:
        console.print(Panel(str(exc), title="企微写入失败", border_style="red"))
        return 1

    summary_lines = [
        f"[bold green]✓ {res.message}[/bold green]",
        f"• 本次提交批数：{res.batch_count} 批",
        f"• 同步状态文件：{res.state_path}（后续批量推送会自动跳过已写记录）",
    ]
    if res.returned_record_ids:
        shown_ids = ", ".join(res.returned_record_ids[:5])
        more = f" 等共 {len(res.returned_record_ids)} 条" if len(res.returned_record_ids) > 5 else ""
        summary_lines.append(f"• 返回 record_id：{shown_ids}{more}")
    console.print(Panel("\n".join(summary_lines), title="企业微信工作日志表写入完成", border_style="green"))
    return 0


def _confirm_save_draft(
    console: Console,
    *,
    action_label: str,
    api_mode: str,
    endpoint_path: str,
    preview_path: Path,
) -> bool:
    """写接口前强交互二次确认：必须输入 y 才返回 True。"""
    console.print(
        Panel(
            f"即将执行：[bold yellow]{action_label}（仅保存草稿，绝不发起正式提交/审批）[/bold yellow]\n"
            f"当前 API 模式：[bold]{api_mode.upper()}[/bold] | 目标接口：[cyan]{endpoint_path}[/cyan]\n"
            f"请先核对完整预览文件：[underline]{preview_path}[/underline]",
            title="安全确认（输入 y 才调用保存草稿接口）",
            border_style="yellow",
        )
    )
    answer = console.input("[bold yellow]确认保存到草稿箱？请输入 y 确认（其他任意键取消）: [/bold yellow]").strip().lower()
    return answer == "y"


# ============================================================
# 核心业务编排流程
# ============================================================


def run_review_flow(
    config: AppConfig,
    api_client: PerfApiClient,
    console: Console,
    *,
    month: str,
    dry_run: bool,
    agy_runner: BaseCliRunner | None = None,
    ai_runner: BaseCliRunner | None = None,
    provider_override: AiProvider | None = None,
) -> ReviewDraft:
    """执行「当月绩效自评草稿」完整生成流程。"""
    console.rule(f"[bold cyan]开始生成 {month} 当月绩效自评草稿[/bold cyan]")

    runner = (
        ai_runner
        or agy_runner
        or create_ai_runner(
            config.ai,
            provider_override=provider_override,
            log_dir=config.output_dir_path / month / "logs",
        )
    )
    provider_label = get_provider_label(runner.provider)

    checklist = TaskChecklist(
        console,
        title=f"{month} 当月绩效自评草稿 · 执行进度",
        border_style="cyan",
        steps=[
            ("form", "拉取当月绩效考核表与历史写作范例"),
            ("git", f"扫描本地 Git 仓库 {month} 提交记录"),
            ("notes", "读取手动补充备注（notes.md）"),
            ("ai", f"调用 {provider_label} 生成当月自评草稿"),
            ("save", "保存本地 JSON 草稿与 preview.md"),
        ],
    )

    with checklist:
        checklist.start("form")
        form = api_client.get_form_by_month(month)
        history_examples = api_client.get_recent_history_forms(limit=2, exclude_month=month, max_month=month)
        if form is None:
            checklist.fail("form", detail=f"未找到 {month} 考核表")
            raise ApiClientError(f"未在绩效列表中找到 {month} 的考核表，请确认月份或小程序接口返回数据。")
        checklist.complete("form", detail=f"{len(form.items)} 项指标，{len(history_examples)} 份历史参考")

        checklist.start("git")
        git_result = GitCollector(config).collect_for_month(month)
        checklist.complete("git", detail=f"{len(git_result.repos)} 个仓库，{git_result.total_commits} 条提交")

        checklist.start("notes")
        notes_text = load_notes(config.notes_file_path)
        if notes_text:
            checklist.complete("notes", detail=f"{len(notes_text)} 字")
        else:
            checklist.skip("notes", detail="为空或未创建")

        prompt = build_review_prompt(
            form=form,
            git_result=git_result,
            notes_text=notes_text,
            history_examples=history_examples,
        )
        checklist.start("ai")
        draft = runner.generate_structured(prompt, ReviewDraft)
        checklist.complete("ai", detail="通过 JSON 结构校验")

        checklist.start("save")
        preview_md = render_review_preview_md(draft=draft, form=form, git_result=git_result)
        json_path, kind_preview_path, latest_preview_path = _save_local_artifacts(
            config.output_dir_path, month, "review", draft, preview_md
        )
        checklist.complete("save", detail=latest_preview_path.name)

    _print_git_summary(console, git_result)
    _print_review_summary(console, draft, json_path, latest_preview_path)
    console.print(f"[dim]已同步归档：{kind_preview_path}[/dim]")

    if dry_run:
        console.print("[bold blue]ℹ Dry-Run 模式：仅生成本地草稿与 preview.md，已跳过写接口调用。[/bold blue]")
        return draft

    ep = config.api.endpoints.save_review_draft
    confirmed = _confirm_save_draft(
        console,
        action_label=f"保存 {month} 当月绩效自评草稿",
        api_mode=api_client.mode_name,
        endpoint_path=f"{ep.method} {ep.path}",
        preview_path=latest_preview_path,
    )
    if not confirmed:
        console.print("[yellow]已取消调用保存草稿接口。本地草稿文件已保留。[/yellow]")
        return draft

    with console.status("[cyan]正在保存自评草稿...[/cyan]"):
        res = api_client.save_review_draft(
            draft,
            confirmed=True,
            output_month_dir=config.output_dir_path / month,
        )
    console.print(f"[bold green]✓ {res.message}[/bold green]（{res.endpoint}）")
    if res.saved_payload_path:
        console.print(f"[dim]模拟请求体已保存至：{res.saved_payload_path}[/dim]")
    return draft


def run_plan_flow(
    config: AppConfig,
    api_client: PerfApiClient,
    console: Console,
    *,
    base_month: str,
    dry_run: bool,
    current_review: ReviewDraft | None = None,
    agy_runner: BaseCliRunner | None = None,
    ai_runner: BaseCliRunner | None = None,
    provider_override: AiProvider | None = None,
) -> PlanDraft:
    """执行「下月绩效目标草稿」完整生成流程。

    base_month 为当前参考月份（例如 2026-12），生成的目标月份为下个月（2027-01）。
    """
    target_month = get_next_month(base_month)
    console.rule(f"[bold magenta]开始生成 {target_month} 下月绩效目标草稿（参考 {base_month} 模板）[/bold magenta]")

    runner = (
        ai_runner
        or agy_runner
        or create_ai_runner(
            config.ai,
            provider_override=provider_override,
            log_dir=config.output_dir_path / target_month / "logs",
        )
    )
    provider_label = get_provider_label(runner.provider)

    checklist = TaskChecklist(
        console,
        title=f"{target_month} 下月绩效目标草稿 · 执行进度",
        border_style="magenta",
        steps=[
            ("template", "拉取参考绩效表模板与历史范例"),
            ("git", f"扫描近 {config.git.plan_lookback_days} 天 Git 工作进展"),
            ("notes", "读取手动补充备注（notes.md）"),
            ("ai", f"调用 {provider_label} 生成下月目标草稿"),
            ("save", "保存本地 JSON 草稿与 preview.md"),
        ],
    )

    with checklist:
        checklist.start("template")
        template_form = api_client.get_latest_template_form(preferred_month=base_month)
        history_examples = api_client.get_recent_history_forms(
            limit=2,
            exclude_month=template_form.month,
            max_month=template_form.month,
        )
        checklist.complete(
            "template",
            detail=f"{template_form.month} 模板，{len(history_examples)} 份历史参考",
        )

        checklist.start("git")
        git_result = GitCollector(config).collect_recent()
        checklist.complete("git", detail=f"{len(git_result.repos)} 个仓库，{git_result.total_commits} 条提交")

        checklist.start("notes")
        notes_text = load_notes(config.notes_file_path)
        if notes_text:
            checklist.complete("notes", detail=f"{len(notes_text)} 字")
        else:
            checklist.skip("notes", detail="为空或未创建")

        prompt = build_plan_prompt(
            template_form=template_form,
            target_month=target_month,
            git_result=git_result,
            notes_text=notes_text,
            current_review=current_review,
            history_examples=history_examples,
        )
        checklist.start("ai")
        draft = runner.generate_structured(prompt, PlanDraft)
        checklist.complete("ai", detail="权重合计 100% 校验通过")

        checklist.start("save")
        preview_md = render_plan_preview_md(draft=draft, template_form=template_form, git_result=git_result)
        json_path, kind_preview_path, latest_preview_path = _save_local_artifacts(
            config.output_dir_path, target_month, "plan", draft, preview_md
        )
        checklist.complete("save", detail=latest_preview_path.name)

    _print_git_summary(console, git_result)
    _print_plan_summary(console, draft, json_path, latest_preview_path)
    console.print(f"[dim]已同步归档：{kind_preview_path}[/dim]")

    if dry_run:
        console.print("[bold blue]ℹ Dry-Run 模式：仅生成本地草稿与 preview.md，已跳过写接口调用。[/bold blue]")
        return draft

    # 写入前检查小程序中是否已存在同月记录（避免重复创建或误覆盖）
    try:
        existing_same_month = [f for f in api_client.list_forms() if f.month == target_month]
    except ApiClientError:
        existing_same_month = []
    if existing_same_month:
        ex = existing_same_month[0]
        console.print(
            Panel(
                f"检测到小程序中已存在 [bold]{target_month}[/bold] 的绩效表：\n"
                f"• ID：`{ex.form_id}` | 标题：{ex.title} | 状态：[yellow]{ex.status}[/yellow]\n"
                "如果这是你之前手动创建的测试草稿，建议先在小程序中删除后再写入，避免出现重复草稿。",
                title="重复月份提醒",
                border_style="yellow",
            )
        )

    ep = config.api.endpoints.save_plan_draft
    confirmed = _confirm_save_draft(
        console,
        action_label=f"保存 {target_month} 下月绩效目标草稿",
        api_mode=api_client.mode_name,
        endpoint_path=f"{ep.method} {ep.path}",
        preview_path=latest_preview_path,
    )
    if not confirmed:
        console.print("[yellow]已取消调用保存草稿接口。本地草稿文件已保留。[/yellow]")
        return draft

    with console.status("[cyan]正在保存下月目标草稿...[/cyan]"):
        res = api_client.save_plan_draft(
            draft,
            confirmed=True,
            output_month_dir=config.output_dir_path / target_month,
        )
    console.print(f"[bold green]✓ {res.message}[/bold green]（{res.endpoint}）")
    if res.saved_payload_path:
        console.print(f"[dim]模拟请求体已保存至：{res.saved_payload_path}[/dim]")
    return draft


def _ensure_ai_provider_ready_interactive(
    console: Console,
    config: AppConfig,
    provider: AiProvider,
) -> AiProvider | None:
    """交互模式运行前快速预检：若当前 AI CLI 缺失，当场提供一键安装或切换已装引擎。"""
    current: AiProvider = provider
    while True:
        status = detect_provider(current, config.ai)
        if status.installed:
            return current

        spec = get_provider_spec(current)
        installed_others = [
            st for st in detect_all_providers(config.ai) if st.installed and st.provider != current
        ]
        console.print(
            Panel(
                f"当前选定的 AI 引擎 [bold yellow]{spec.label}[/bold yellow] 尚未安装或不在 PATH 中。\n"
                f"原因：{status.hint}",
                title="AI CLI 环境预检未通过",
                border_style="yellow",
            )
        )
        choices = ["1", "0"]
        if spec.install_mode == "manual":
            console.print(f"  [1] 查看 {spec.short_name} 安装指引")
        else:
            console.print(f"  [1] 立即一键下载安装 {spec.label}")

        switch_map: dict[str, AiProvider] = {}
        next_num = 2
        for other in installed_others:
            key = str(next_num)
            switch_map[key] = other.provider
            choices.append(key)
            console.print(
                f"  [{key}] 切换为本机已安装的 [bold green]{other.label}[/bold green]（并保存为默认）"
            )
            next_num += 1

        menu_key = str(next_num)
        choices.append(menu_key)
        console.print(f"  [{menu_key}] 打开 AI 引擎配置菜单")
        console.print("  [0] 返回主菜单")

        default_choice = "2" if "2" in switch_map else "1"
        pick = Prompt.ask("请选择处理方式", choices=choices, default=default_choice)
        if pick == "0":
            return None
        if pick == "1":
            if install_provider_interactive(console, current, config.ai, prompt_login_after=True):
                return current
        elif pick in switch_map:
            current = switch_map[pick]
            config.ai.provider = current
            save_config(config)
            console.print(f"[green]✓[/green] 已切换并保存默认 AI 引擎为：{get_provider_label(current)}")
            return current
        elif pick == menu_key:
            current = run_ai_provider_menu(console, config)


def execute_mode(
    config: AppConfig,
    console: Console,
    *,
    mode: Literal["review", "plan", "both", "worklog"],
    month: str,
    dry_run: bool,
    api_mode_override: str | None = None,
    provider_override: AiProvider | None = None,
    interactive_recovery: bool = False,
    start_date: date | None = None,
    end_date: date | None = None,
    attendance_file: Path | None = None,
    attendance_source_override: AttendanceSource | None = None,
    attendance_user: str = "",
    employee_name: str = "",
    project_override: str = "",
    role_override: WorklogRole | None = None,
    zentao_file: Path | None = None,
    zentao_user: str = "",
) -> int:
    """按指定模式执行任务并返回退出码。"""
    active_provider: AiProvider = provider_override or config.ai.provider

    # 运行前提前预检 AI CLI 是否已安装（Fail Fast，避免先扫完 Git 才报错）
    if interactive_recovery:
        resolved_provider = _ensure_ai_provider_ready_interactive(console, config, active_provider)
        if resolved_provider is None:
            console.print("[dim]已取消本次生成。[/dim]")
            return 0
        active_provider = resolved_provider
    else:
        st = detect_provider(active_provider, config.ai)
        if not st.installed:
            spec = get_provider_spec(active_provider)
            console.print(
                Panel(
                    f"未检测到本地 {spec.label}（{st.hint}）。\n\n"
                    f"• 修复方式 1：执行安装命令 `{spec.install_display_cmd}`\n"
                    "• 修复方式 2：运行 `python -m src.main --setup` 交互式切换或一键安装\n"
                    "• 修复方式 3：使用 `--provider agy|cursor|codex` 指定其他已安装的引擎",
                    title="AI CLI 未就绪",
                    border_style="red",
                )
            )
            return 1

    api_client = create_api_client(config, force_mode=api_mode_override)
    auth_recovered_once = False

    while True:
        try:
            if mode == "review":
                run_review_flow(
                    config,
                    api_client,
                    console,
                    month=month,
                    dry_run=dry_run,
                    provider_override=active_provider,
                )
            elif mode == "plan":
                run_plan_flow(
                    config,
                    api_client,
                    console,
                    base_month=month,
                    dry_run=dry_run,
                    provider_override=active_provider,
                )
            elif mode == "both":
                review_draft = run_review_flow(
                    config,
                    api_client,
                    console,
                    month=month,
                    dry_run=dry_run,
                    provider_override=active_provider,
                )
                console.print()
                run_plan_flow(
                    config,
                    api_client,
                    console,
                    base_month=month,
                    dry_run=dry_run,
                    current_review=review_draft,
                    provider_override=active_provider,
                )
            elif mode == "worklog":
                eff_start, eff_end = (
                    (start_date, end_date)
                    if (start_date is not None and end_date is not None)
                    else _month_to_dates(month)
                )
                run_worklog_flow(
                    config,
                    api_client,
                    console,
                    start_date=eff_start,
                    end_date=eff_end,
                    attendance_file=attendance_file,
                    attendance_source_override=attendance_source_override,
                    attendance_user=attendance_user,
                    employee_name=employee_name,
                    project_override=project_override,
                    role_override=role_override,
                    zentao_file=zentao_file,
                    zentao_user=zentao_user,
                    dry_run=dry_run,
                    offer_wecom_push=not dry_run,
                    provider_override=active_provider,
                )
            else:
                raise ValueError(f"不支持的模式: {mode}")
            return 0
        except UnsafeEndpointError as exc:
            console.print(Panel(str(exc), title="安全红线拦截", border_style="bold red"))
            return 2
        except AiRunnerError as exc:
            if interactive_recovery and exc.is_auth_error and not auth_recovered_once:
                label = get_provider_label(exc.provider)
                console.print(Panel(str(exc), title=f"{label} 需要登录", border_style="yellow"))
                if Confirm.ask(f"是否立即启动 {label} 账号登录并重新执行本次生成？", default=True):
                    auth_recovered_once = True
                    if login_provider_interactive(console, exc.provider, config.ai):
                        continue
            console.print(Panel(str(exc), title="执行失败", border_style="red"))
            return 1
        except (ApiClientError, ValueError, FileNotFoundError) as exc:
            console.print(Panel(str(exc), title="执行失败", border_style="red"))
            return 1
        except KeyboardInterrupt:
            console.print("\n[yellow]已由用户中断操作。[/yellow]")
            return 130


# ============================================================
# 交互式菜单（双击 点我启动助手.bat 进入）
# ============================================================


def _run_perf_submenu(
    config: AppConfig,
    console: Console,
    *,
    month: str,
    dry_run: bool,
    api_mode: str,
    provider_override: AiProvider | None,
) -> tuple[str, bool]:
    """二级菜单：[1] 绩效管理。"""
    while True:
        next_month = get_next_month(month)
        dry_label = "[bold blue]开启（仅本地预览）[/bold blue]" if dry_run else "[dim]关闭（确认 y 后存草稿）[/dim]"
        console.print()
        console.print(
            Panel(
                f"考核月份：[bold cyan]{month}[/bold cyan]（下月目标对应：[bold magenta]{next_month}[/bold magenta]）  |  Dry-Run：{dry_label}\n"
                "[dim]安全承诺：仅保存草稿，绝不调用正式提交/审批接口；写入前必经 preview.md 预览与 y 确认。[/dim]",
                title="[bold cyan]绩效管理[/bold cyan]",
                border_style="cyan",
            )
        )
        console.print("  [bold cyan][1][/bold cyan] 生成当月绩效自评草稿")
        console.print("  [bold magenta][2][/bold magenta] 生成下月绩效目标草稿")
        console.print("  [bold green][3][/bold green] 一次性生成「当月自评 + 下月目标」")
        console.print(f"  [dim][4] 修改当前考核月份（当前：{month}）[/dim]")
        console.print(f"  [dim][5] 切换 Dry-Run 仅预览开关（当前：{'开启' if dry_run else '关闭'}）[/dim]")
        console.print("  [dim][0] 返回主菜单[/dim]")

        sub = Prompt.ask("请选择", choices=["1", "2", "3", "4", "5", "0"], default="1")
        if sub == "0":
            return month, dry_run
        if sub == "1":
            execute_mode(
                config,
                console,
                mode="review",
                month=month,
                dry_run=dry_run,
                api_mode_override=api_mode,
                provider_override=provider_override,
                interactive_recovery=True,
            )
        elif sub == "2":
            execute_mode(
                config,
                console,
                mode="plan",
                month=month,
                dry_run=dry_run,
                api_mode_override=api_mode,
                provider_override=provider_override,
                interactive_recovery=True,
            )
        elif sub == "3":
            execute_mode(
                config,
                console,
                mode="both",
                month=month,
                dry_run=dry_run,
                api_mode_override=api_mode,
                provider_override=provider_override,
                interactive_recovery=True,
            )
        elif sub == "4":
            raw_m = Prompt.ask("请输入考核月份（格式 YYYY-MM）", default=month)
            try:
                month = validate_month_str(raw_m)
                console.print(f"[green]✓[/green] 当前考核月份已更新为：{month}")
            except ValueError as exc:
                console.print(f"[red]{exc}[/red]")
        elif sub == "5":
            dry_run = not dry_run
            console.print(f"[green]✓[/green] Dry-Run 已{'开启（仅本地预览）' if dry_run else '关闭（确认 y 后保存草稿）'}。")


def _run_worklog_submenu(
    config: AppConfig,
    console: Console,
    *,
    month: str,
    dry_run: bool,
    api_mode: str,
    provider_override: AiProvider | None,
) -> None:
    """二级菜单：[2] 工作日志。"""
    while True:
        style_label = "极简单行（12~38字）" if config.worklog.style == "concise" else "精炼短点（20~60字）"
        role_label = WORKLOG_ROLE_LABELS.get(config.worklog.role, config.worklog.role)
        repo_role_overrides = [
            f"{r.effective_project_name()}={WORKLOG_ROLE_LABELS.get(r.role, r.role)}"
            for r in config.git.repos
            if r.role != "inherit"
        ]
        role_display = role_label + (f" [dim]({' / '.join(repo_role_overrides)})[/dim]" if repo_role_overrides else "")
        zt_display = (
            f"[green]{Path(config.worklog.zentao_file).name}[/green]"
            if config.worklog.zentao_file.strip()
            else "[dim]未配置（测试可选）[/dim]"
        )
        att_ep_ready = bool(config.api.endpoints.attendance_records.path.strip())
        if config.worklog.attendance_source == "file":
            if config.worklog.attendance_file.strip():
                att_label = f"[bold cyan]本地文件（{Path(config.worklog.attendance_file).name}）[/bold cyan]"
            else:
                att_label = "[yellow]本地文件（未配置路径）[/yellow]"
        elif att_ep_ready:
            att_label = "[green]公司小程序（默认）[/green]"
        else:
            att_label = "[yellow]公司小程序（未抓包，按提交推断）[/yellow]"
        att_short_mode = ATTENDANCE_SOURCE_LABELS.get(config.worklog.attendance_source, config.worklog.attendance_source)
        wecom_proj_cnt = len(config.worklog.wecom.project_record_map)
        if config.wecom_secrets.is_ready() and wecom_proj_cnt > 0:
            wecom_label = f"[green]已就绪[/green] [dim](项目映射 {wecom_proj_cnt} 个)[/dim]"
        elif config.wecom_secrets.is_ready():
            wecom_label = "[yellow]缺项目映射[/yellow]"
        else:
            wecom_label = "[dim]未配置（首次推送时引导填写）[/dim]"
        console.print()
        console.print(
            Panel(
                f"默认项目：[bold]{config.worklog.default_project or (config.git.repos[0].effective_project_name() if config.git.repos else 'MES')}[/bold]  |  "
                f"岗位角色：[bold magenta]{role_display}[/bold magenta]  |  日志风格：[bold cyan]{style_label}[/bold cyan]\n"
                f"考勤来源：{att_label}  |  禅道导出：{zt_display}  |  企微推送：{wecom_label}",
                title="[bold bright_green]工作日志[/bold bright_green]",
                border_style="green",
            )
        )
        console.print(f"  [bold bright_green][1][/bold bright_green] 生成整月工作日志（默认 {month}，可输入其他月份）")
        console.print("  [bold cyan][2][/bold cyan] 按自定义起止日期补写日志（支持跨月，如 2026-10-01 ～ 2026-12-31）")
        console.print(f"  [dim][3] 切换日志写作风格（当前：{style_label}）[/dim]")
        console.print("  [bold yellow][4][/bold yellow] 推送工作日志到企微「工作日志表」（仅新增，支持 Dry-Run / 单条试写）")
        console.print(f"  [dim][5] 切换默认岗位角色（当前：{role_label}）[/dim]")
        console.print("  [dim][6] 配置禅道 Bug 导出文件 / 文件夹（测试可选）[/dim]")
        console.print(f"  [dim][7] 配置考勤打卡来源（当前：{att_short_mode} / 可切本地 Excel 或导出模板）[/dim]")
        console.print("  [dim][0] 返回主菜单[/dim]")

        sub = Prompt.ask("请选择", choices=["1", "2", "3", "4", "5", "6", "7", "0"], default="1")
        if sub == "0":
            return
        if sub == "7":
            configure_attendance_source_interactive(console, config, month=month)
            continue
        if sub == "3":
            config.worklog.style = "balanced" if config.worklog.style == "concise" else "concise"
            save_config(config)
            new_label = "极简单行（12~38字）" if config.worklog.style == "concise" else "精炼短点（20~60字）"
            console.print(f"[green]✓[/green] 日志写作风格已切换为：{new_label}")
            continue
        if sub == "5":
            console.print("\n[bold cyan]选择默认岗位角色[/bold cyan]")
            console.print("  [1] 研发（dev）      — 以本人代码提交为主")
            console.print("  [2] 测试（qa）       — 禅道 Bug 导出 + 用例提交 + 同仓团队研发动态")
            console.print("  [3] 产品/需求（pm）  — 文档/原型提交 + 同仓团队文档与研发时间线推导")
            cur_r_num = {"dev": "1", "qa": "2", "pm": "3"}.get(config.worklog.role, "1")
            r_pick = Prompt.ask("请选择", choices=["1", "2", "3"], default=cur_r_num)
            config.worklog.role = {"1": "dev", "2": "qa", "3": "pm"}[r_pick]  # type: ignore[assignment]
            save_config(config)
            console.print(
                f"[green]✓[/green] 默认岗位角色已切换为：{WORKLOG_ROLE_LABELS[config.worklog.role]}"
                "（如需兼顾开发与需求，可在主菜单 [4] 系统设置 -> [2] 仓库管理 中按仓库单独设置角色）"
            )
            continue
        if sub == "6":
            console.print(
                "\n[dim]提示：可直接把禅道导出的 CSV（含无后缀 csv）/ XLSX 文件或存放多月导出的文件夹拖入下方；输入 clear 清空。[/dim]"
            )
            raw_zt = clean_path_input(
                Prompt.ask(
                    "禅道导出路径（回车保留当前）",
                    default=config.worklog.zentao_file,
                )
            )
            if raw_zt.lower() == "clear":
                config.worklog.zentao_file = ""
                config.worklog.zentao_user = ""
                save_config(config)
                console.print("[green]✓[/green] 已清空禅道导出配置。")
            elif raw_zt:
                config.worklog.zentao_file = raw_zt
                raw_zu = Prompt.ask(
                    "禅道人员姓名过滤（直接回车则自动复用员工姓名或单人导出自动识别）",
                    default=config.worklog.zentao_user,
                ).strip()
                config.worklog.zentao_user = raw_zu
                save_config(config)
                console.print(f"[green]✓[/green] 已保存禅道导出路径：{raw_zt}")
            continue
        if sub == "4":
            draft_files = find_worklog_draft_files(config.output_dir_path)
            if not draft_files:
                console.print(
                    "[yellow]当前尚未在 output/worklog/ 中找到已生成的工作日志 JSON 草稿，请先选 [1] 或 [2] 生成日志。[/yellow]"
                )
                continue
            console.print("\n[bold cyan]已生成的本地工作日志草稿：[/bold cyan]")
            for idx, fp in enumerate(draft_files[:15], start=1):
                console.print(f"  [{idx}] {fp.parent.name}  [dim]({fp})[/dim]")
            raw_pick = Prompt.ask(
                f"请选择要推送的草稿编号（1-{min(15, len(draft_files))}，或输入 q 取消）",
                default="1",
            ).strip()
            if raw_pick.lower() == "q":
                continue
            if not raw_pick.isdigit() or not (1 <= int(raw_pick) <= min(15, len(draft_files))):
                console.print("[red]编号无效。[/red]")
                continue
            chosen_draft = draft_files[int(raw_pick) - 1]
            run_wecom_push_flow(
                config,
                console,
                draft_path=chosen_draft,
                dry_run=dry_run,
                interactive=True,
            )
            continue

        m_start, m_end = _month_to_dates(month)
        wl_start, wl_end = m_start, m_end
        if sub == "1":
            try:
                target_m = validate_month_str(Prompt.ask("目标月份（YYYY-MM）", default=month))
                wl_start, wl_end = _month_to_dates(target_m)
            except ValueError as exc:
                console.print(f"[red]{exc}[/red]")
                continue
        elif sub == "2":
            try:
                raw_s = Prompt.ask("开始日期（YYYY-MM-DD）", default=m_start.isoformat())
                raw_e = Prompt.ask("结束日期（YYYY-MM-DD）", default=m_end.isoformat())
                wl_start = validate_date_str(raw_s)
                wl_end = validate_date_str(raw_e)
                if wl_end < wl_start:
                    console.print("[red]结束日期不能早于开始日期。[/red]")
                    continue
            except ValueError as exc:
                console.print(f"[red]{exc}[/red]")
                continue

        if not config.worklog.employee_name.strip() and api_mode != "real":
            configure_employee_name_interactive(console, config, is_initial=False)

        att_file_path: Path | None = None
        if config.worklog.attendance_source == "file" and not config.worklog.attendance_file.strip():
            console.print("[yellow]提示：当前考勤来源已设为「本地打卡文件」，但尚未配置路径，请先配置：[/yellow]")
            configure_attendance_source_interactive(console, config, month=month)
            if config.worklog.attendance_source == "file" and not config.worklog.attendance_file.strip():
                continue
        elif (
            config.worklog.attendance_source == "api"
            and api_mode == "real"
            and not config.api.endpoints.attendance_records.path.strip()
        ):
            console.print(
                "[yellow]提示：当前尚未抓包接入小程序考勤打卡接口，本次将按「工作日 08:40-17:30 + 晚间/周末 Git 提交」推断工时。[/yellow]"
            )
            console.print(
                "[dim]如需使用真实打卡时间，可回主菜单选 [3] 小程序登录与抓包，或把本地考勤 .xlsx/.csv/.json 拖入下方：[/dim]"
            )
            raw_att = clean_path_input(
                Prompt.ask("本地打卡文件路径（直接回车跳过并继续生成）", default="")
            )
            if raw_att:
                att_file_path = Path(raw_att).expanduser().resolve()

        zt_file_path: Path | None = None
        if config.worklog.role == "qa" and not config.worklog.zentao_file.strip():
            console.print(
                "[dim]提示：当前为测试角色且尚未配置禅道导出文件，可直接拖入禅道导出的 CSV/XLSX 文件或文件夹（直接回车跳过）：[/dim]"
            )
            raw_zt_once = clean_path_input(Prompt.ask("本次禅道导出路径（回车跳过）", default=""))
            if raw_zt_once:
                zt_file_path = Path(raw_zt_once).expanduser().resolve()

        execute_mode(
            config,
            console,
            mode="worklog",
            month=month,
            dry_run=dry_run,
            api_mode_override=api_mode,
            provider_override=provider_override,
            interactive_recovery=True,
            start_date=wl_start,
            end_date=wl_end,
            attendance_file=att_file_path,
            zentao_file=zt_file_path,
        )


def _run_miniapp_submenu(
    config: AppConfig,
    console: Console,
    *,
    api_mode: str,
    api_mode_forced: bool,
) -> str:
    """二级菜单：[3] 小程序登录与抓包。"""
    while True:
        mode_badge = "[bold yellow]MOCK（本地样本）[/bold yellow]" if api_mode == "mock" else "[bold green]REAL（真实接口）[/bold green]"
        att_ep_ready = bool(config.api.endpoints.attendance_records.path.strip())
        att_badge = "[green]已对接[/green]" if att_ep_ready else "[dim]未抓包[/dim]"
        console.print()
        console.print(
            Panel(
                f"当前模式：{mode_badge}  |  考勤打卡接口：{att_badge}\n"
                f"后端地址：{config.effective_api_base_url}",
                title="[bold yellow]小程序登录与抓包[/bold yellow]",
                border_style="yellow",
            )
        )
        console.print("  [bold yellow][1][/bold yellow] 一键启动内置抓包录制（刷新 Token / 接入绩效或考勤接口）")
        console.print("  [dim][2] 导入已有的 .har / .jsonl 抓包文件[/dim]")
        console.print("  [dim][3] 手动配置小程序模式（Mock / Real）与 Token / Cookie[/dim]")
        console.print("  [dim][0] 返回主菜单[/dim]")

        sub = Prompt.ask("请选择", choices=["1", "2", "3", "0"], default="1")
        if sub == "0":
            return api_mode
        if sub == "1":
            run_live_capture_and_import(console, config)
            if not api_mode_forced:
                api_mode = config.mode
        elif sub == "2":
            import_capture_interactive(console, config)
            if not api_mode_forced:
                api_mode = config.mode
        elif sub == "3":
            configure_api_and_login_interactive(console, config)
            config.configured = True
            save_config(config)
            if not api_mode_forced:
                api_mode = config.mode
            console.print("[green]✓[/green] 小程序配置与登录态已保存。")


def run_interactive_menu(
    config: AppConfig,
    console: Console,
    *,
    initial_month: str,
    initial_dry_run: bool,
    initial_api_mode: str,
    api_mode_forced: bool = False,
    provider_override: AiProvider | None = None,
) -> int:
    month = initial_month
    dry_run = initial_dry_run
    api_mode = initial_api_mode

    # 首次点击尚未配置时，自动提示并进入交互式配置/登录向导；配置完成后后续不再重复弹窗
    if config.needs_initial_setup:
        run_initial_setup_wizard(console, config)
        if not api_mode_forced:
            api_mode = config.mode
    elif api_mode == "real" and not config.secrets.has_credentials():
        console.print(
            Panel(
                "当前处于 [bold]REAL（真实接口）[/bold] 模式，但尚未检测到小程序登录凭证（Token / Cookie）。\n"
                "现在为你打开登录配置：",
                title="需要先登录小程序",
                border_style="yellow",
            )
        )
        configure_api_and_login_interactive(console, config)
        save_config(config)
        if not api_mode_forced:
            api_mode = config.mode

    def _view_authors_cb() -> None:
        with console.status(f"[cyan]正在扫描各仓库 {month} 提交作者列表...[/cyan]"):
            author_reports = GitCollector(config).list_authors(month=month)
        _print_authors_report(console, author_reports, period_desc=f"{month} 全月")

    while True:
        active_provider: AiProvider = provider_override or config.ai.provider
        ai_status = detect_provider(active_provider, config.ai)
        ai_short = get_provider_spec(active_provider).short_name
        ai_badge = (
            f"[bold green]{ai_short}（就绪）[/bold green]"
            if ai_status.installed
            else f"[bold yellow]{ai_short}（未安装）[/bold yellow]"
        )

        att_ep_ready = bool(config.api.endpoints.attendance_records.path.strip())
        if api_mode == "mock":
            miniapp_badge = "[bold yellow]Mock 本地样本[/bold yellow]"
        elif not config.secrets.has_credentials():
            miniapp_badge = "[bold yellow]未登录[/bold yellow]"
        else:
            att_part = "考勤 ✓" if att_ep_ready else "考勤未抓包"
            miniapp_badge = f"[bold green]已连接[/bold green] [dim]（绩效 ✓ · {att_part}）[/dim]"

        proj_names = list(dict.fromkeys(r.effective_project_name() for r in config.git.repos))
        if config.git.repos:
            proj_preview = " / ".join(proj_names[:3]) + (" 等" if len(proj_names) > 3 else "")
            repo_badge = f"[bold]{len(config.git.repos)} 个[/bold] [dim]（{proj_preview}）[/dim]"
        else:
            repo_badge = "[yellow]未配置[/yellow]"

        status_text = (
            f"小程序：{miniapp_badge}  |  AI 引擎：{ai_badge}\n"
            f"代码仓库：{repo_badge}  |  当前月份：[bold cyan]{month}[/bold cyan]"
        )

        console.print()
        console.print(Panel(status_text, title="[bold]perf-copilot · 绩效与工作日志助手[/bold]", border_style="bright_blue"))
        console.print("  [bold cyan][1][/bold cyan] 绩效管理          [dim]（当月自评 / 下月目标）[/dim]")
        console.print("  [bold bright_green][2][/bold bright_green] 工作日志          [dim]（按月 / 自定义日期补写导出 Excel）[/dim]")
        console.print("  [bold yellow][3][/bold yellow] 小程序登录与抓包  [dim]（刷新 Token / 接入绩效与考勤接口）[/dim]")
        console.print("  [dim][4] 系统设置          （仓库与项目映射 / Git 作者 / AI 引擎 / 偏好）[/dim]")
        console.print("  [dim][0] 退出[/dim]")
        console.print()

        choice = Prompt.ask("请选择模块", choices=["1", "2", "3", "4", "0"], default="1")
        if choice == "0":
            console.print("[dim]已退出 perf-copilot，再见。[/dim]")
            return 0
        if choice == "1":
            month, dry_run = _run_perf_submenu(
                config,
                console,
                month=month,
                dry_run=dry_run,
                api_mode=api_mode,
                provider_override=provider_override,
            )
        elif choice == "2":
            _run_worklog_submenu(
                config,
                console,
                month=month,
                dry_run=dry_run,
                api_mode=api_mode,
                provider_override=provider_override,
            )
        elif choice == "3":
            api_mode = _run_miniapp_submenu(
                config,
                console,
                api_mode=api_mode,
                api_mode_forced=api_mode_forced,
            )
        elif choice == "4":
            month, dry_run, api_mode = run_settings_menu(
                console,
                config,
                month=month,
                dry_run=dry_run,
                api_mode=api_mode,
                view_authors_cb=_view_authors_cb,
            )
            if api_mode_forced:
                api_mode = initial_api_mode


# ============================================================
# CLI 参数解析
# ============================================================


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="perf-copilot",
        description="手动触发的本地绩效草稿生成工具（仅保存草稿，绝不正式提交审批）",
    )
    parser.add_argument(
        "--mode",
        choices=["review", "plan", "both", "worklog"],
        default=None,
        help="生成模式：review（当月自评）| plan（下月目标）| both（两者连续）| worklog（每日工作日志）；省略则进入交互式菜单",
    )
    parser.add_argument(
        "--month",
        default=None,
        help="考核基准月份（YYYY-MM，默认当前月份；plan 模式将基于该月模板生成下月目标；worklog 模式默认生成该整月日志）",
    )
    parser.add_argument(
        "--start-date",
        default=None,
        help="worklog 模式自定义开始日期（YYYY-MM-DD，需与 --end-date 配合使用或仅指定开始日期截止至月底）",
    )
    parser.add_argument(
        "--end-date",
        default=None,
        help="worklog 模式自定义结束日期（YYYY-MM-DD）",
    )
    parser.add_argument(
        "--attendance-source",
        choices=["api", "file"],
        default=None,
        help="worklog 模式可选：临时覆盖考勤来源（api 公司小程序 | file 本地打卡文件）",
    )
    parser.add_argument(
        "--attendance-file",
        default=None,
        help="worklog 模式可选：指定本地考勤打卡文件或文件夹（支持 .xlsx / .csv / .json；指定后本次强制走本地文件）",
    )
    parser.add_argument(
        "--attendance-user",
        default="",
        help="worklog 模式可选：多人考勤汇总表中的本人姓名过滤（留空自动复用员工姓名）",
    )
    parser.add_argument(
        "--employee-name",
        default="",
        help="worklog 模式可选：覆盖工作日志表中的「人员」姓名",
    )
    parser.add_argument(
        "--project",
        default="",
        help="worklog 模式可选：覆盖默认「项目」名称（如 MES / WMS / 成都诊断ERP）",
    )
    parser.add_argument(
        "--role",
        choices=["dev", "qa", "pm"],
        default=None,
        help="worklog 模式可选：临时指定岗位角色（dev 研发 | qa 测试 | pm 产品/需求，覆盖 config.yaml）",
    )
    parser.add_argument(
        "--zentao-file",
        default=None,
        help="worklog 模式可选：指定禅道 Bug 导出文件（支持 .csv / 无后缀 csv / .xlsx）或存放多份导出的文件夹",
    )
    parser.add_argument(
        "--zentao-user",
        default="",
        help="worklog 模式可选：指定禅道人员姓名过滤（默认自动复用员工姓名或单人导出自动识别）",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="仅在本地生成 JSON 与 preview.md 预览，不调用任何保存草稿写接口",
    )
    mode_group = parser.add_mutually_exclusive_group()
    mode_group.add_argument(
        "--mock",
        action="store_true",
        help="强制使用 mock/ 本地样本模式（覆盖 config.yaml）",
    )
    mode_group.add_argument(
        "--real",
        action="store_true",
        help="强制使用真实小程序后端 API 模式（覆盖 config.yaml）",
    )
    parser.add_argument(
        "--provider",
        choices=["agy", "cursor", "codex"],
        default=None,
        help="临时指定本次使用的 AI CLI 引擎（agy | cursor | codex，覆盖 config.yaml）",
    )
    parser.add_argument(
        "--config",
        default=None,
        help="指定自定义 config.yaml 路径",
    )
    parser.add_argument(
        "--list-authors",
        action="store_true",
        help="仅扫描并列出各仓库的提交作者及过滤命中情况（方便核对多人协作 git.authors 配置）",
    )
    parser.add_argument(
        "--setup",
        action="store_true",
        help="立即启动交互式初始化配置与登录向导（保存后后续不再重复提示）",
    )
    parser.add_argument(
        "--capture",
        action="store_true",
        help="启动内置微信小程序抓包录制并自动导入接口与登录态（结束后自动恢复系统代理）",
    )
    parser.add_argument(
        "--import-har",
        default=None,
        help="导入抓包导出的 .har 或 .jsonl 文件，自动识别小程序接口并提取登录态到 .env",
    )
    parser.add_argument(
        "--wecom-push",
        default=None,
        help="通过 Webhook 将已生成的工作日志草稿新增到企微「工作日志表」（传 worklog_*.json 路径或周期名如 2026-12；可配合 --dry-run / --wecom-limit 1）",
    )
    parser.add_argument(
        "--wecom-limit",
        type=int,
        default=None,
        help="配合 --wecom-push 使用：限制本次最多写入条数（例如 --wecom-limit 1 用于单条首测）",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    _configure_windows_utf8()
    console = create_console()
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    try:
        config = load_config(args.config)
    except Exception as exc:
        console.print(Panel(f"配置文件加载失败：{exc}", title="启动失败", border_style="red"))
        return 1

    try:
        month = validate_month_str(args.month) if args.month else get_current_month()
    except ValueError as exc:
        console.print(Panel(str(exc), title="参数错误", border_style="red"))
        return 1

    if args.setup:
        run_initial_setup_wizard(console, config)
        return 0

    if args.capture:
        run_live_capture_and_import(console, config)
        return 0

    if args.import_har:
        import_capture_interactive(console, config, capture_file=Path(args.import_har).expanduser().resolve())
        return 0

    if args.wecom_push:
        try:
            draft_path = resolve_worklog_draft_path(config.output_dir_path, args.wecom_push)
        except FileNotFoundError as exc:
            console.print(Panel(str(exc), title="未找到工作日志草稿", border_style="red"))
            return 1
        return run_wecom_push_flow(
            config,
            console,
            draft_path=draft_path,
            dry_run=args.dry_run,
            limit=args.wecom_limit,
            interactive=False,
        )

    if args.list_authors:
        period_desc = f"{month} 全月" if args.month else "近 90 天"
        with console.status(f"[cyan]正在扫描各仓库（{period_desc}）提交作者...[/cyan]"):
            reports = GitCollector(config).list_authors(month=month if args.month else None)
        _print_authors_report(console, reports, period_desc=period_desc)
        return 0

    api_mode_forced = bool(args.mock or args.real)
    api_mode = config.mode
    if args.mock:
        api_mode = "mock"
    elif args.real:
        api_mode = "real"

    if args.mode is None:
        return run_interactive_menu(
            config,
            console,
            initial_month=month,
            initial_dry_run=args.dry_run,
            initial_api_mode=api_mode,
            api_mode_forced=api_mode_forced,
            provider_override=args.provider,
        )

    start_dt: date | None = None
    end_dt: date | None = None
    if args.start_date or args.end_date:
        try:
            m_start, m_end = _month_to_dates(month)
            start_dt = validate_date_str(args.start_date) if args.start_date else m_start
            end_dt = validate_date_str(args.end_date) if args.end_date else m_end
            if end_dt < start_dt:
                raise ValueError(f"结束日期 {end_dt.isoformat()} 不能早于开始日期 {start_dt.isoformat()}")
        except ValueError as exc:
            console.print(Panel(str(exc), title="日期参数错误", border_style="red"))
            return 1

    attendance_file = Path(args.attendance_file).expanduser().resolve() if args.attendance_file else None
    zentao_file = Path(args.zentao_file).expanduser().resolve() if args.zentao_file else None

    return execute_mode(
        config,
        console,
        mode=args.mode,
        month=month,
        dry_run=args.dry_run,
        api_mode_override=api_mode,
        provider_override=args.provider,
        interactive_recovery=False,
        start_date=start_dt,
        end_date=end_dt,
        attendance_file=attendance_file,
        attendance_source_override=args.attendance_source,
        attendance_user=args.attendance_user,
        employee_name=args.employee_name,
        project_override=args.project,
        role_override=args.role,
        zentao_file=zentao_file,
        zentao_user=args.zentao_user,
    )


if __name__ == "__main__":
    raise SystemExit(main())
