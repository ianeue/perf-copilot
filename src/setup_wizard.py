"""交互式首次配置向导与登录管理模块。

首次双击启动工具且尚未配置时自动引导完成：
1. 添加代码仓库（本地单仓 / 多子仓父目录 / 远程 HTTPS 或 SSH 仓库）
2. 自动探测并勾选「我自己的 Git 作者身份」（多人协作只统计本人提交）
3. 配置小程序模式与登录凭证（Mock 体验或 Real 真实接口登录）
4. 自动持久化到 config.yaml（非敏感）与 .env（敏感凭证），后续启动无需再配置。
"""

from __future__ import annotations

import subprocess
from collections.abc import Callable
from pathlib import Path

from pydantic import ValidationError
from rich import box
from rich.console import Console
from rich.panel import Panel
from rich.prompt import Confirm, Prompt
from rich.table import Table

from src.ai_runner import (
    PROVIDER_ORDER,
    detect_all_providers,
    detect_provider,
    get_provider_label,
    get_provider_spec,
    install_provider_interactive,
    login_provider_interactive,
    pick_recommended_provider,
    test_provider_connection,
)
from src.api_client import UnsafeEndpointError, assert_safe_draft_endpoint
from src.attendance import export_attendance_template_xlsx
from src.config import (
    ATTENDANCE_SOURCE_LABELS,
    WORKLOG_ROLE_LABELS,
    AiProvider,
    AppConfig,
    EndpointConfig,
    RepoConfig,
    RepoRole,
    clean_path_input,
    get_current_month,
    infer_project_name_from_repo,
    mask_secret,
    reload_secrets,
    save_config,
    update_env_file,
    validate_month_str,
)
from src.git_collector import GitCollector, _discover_child_git_repos, _is_git_repo
from src.wecom_smartsheet import (
    WecomApiError,
    WecomUnsafeOperationError,
    assert_safe_wecom_webhook_url,
    mask_webhook_url,
    parse_project_record_map_text,
)


def _clean_dragged_path(raw: str) -> str:
    """清理用户从 Windows 资源管理器 / macOS 访达拖入终端时自动带上的引号、空格或反斜杠转义。"""
    return clean_path_input(raw)


def _detect_global_git_identity() -> list[tuple[str, str]]:
    """读取本机全局 git config user.name / user.email 作为候选作者参考。"""
    name = ""
    email = ""
    for key in ("user.name", "user.email"):
        try:
            res = subprocess.run(
                ["git", "config", "--global", "--get", key],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=5,
                check=False,
            )
            if res.returncode == 0:
                if key == "user.name":
                    name = res.stdout.strip()
                else:
                    email = res.stdout.strip()
        except OSError:
            pass
    if name or email:
        return [(name, email)]
    return []


def _contains_cjk(text: str) -> bool:
    return any("\u4e00" <= ch <= "\u9fff" for ch in text)


def _suggest_chinese_employee_name(config: AppConfig) -> str:
    """仅当已配置姓名或检测到含中文的 Git 作者时作为默认建议（避免拿英文/拼音当默认姓名）。"""
    if config.worklog.employee_name.strip():
        return config.worklog.employee_name.strip()
    for author in config.git.authors:
        cleaned = author.strip()
        if cleaned and "@" not in cleaned and _contains_cjk(cleaned):
            return cleaned
    for name, _ in _detect_global_git_identity():
        if name.strip() and _contains_cjk(name):
            return name.strip()
    return ""


def configure_employee_name_interactive(
    console: Console,
    config: AppConfig,
    *,
    is_initial: bool = False,
) -> str:
    """交互式配置个人真实中文姓名（用于工作日志与企微表格「人员」列，仅需配置一次）。"""
    suggested = _suggest_chinese_employee_name(config)
    if is_initial:
        console.print()
        console.print("[bold cyan]步骤 2.5 / 4 · 设置个人中文姓名（用于工作日志与企微表格）[/bold cyan]")
        console.print(
            "[dim]提示：多数同事的 Git 用户名是英文/拼音，填写企微通讯录中的真实中文姓名可避免推送到「工作日志表」时人员匹配失败（仅需填一次）。[/dim]"
        )
    else:
        console.print(
            "[dim]提示：请填写你在企业微信通讯录中的真实中文姓名（将保存到 config.yaml，以后不再重复询问）。[/dim]"
        )

    raw_name = Prompt.ask(
        "请输入你的真实中文姓名（直接回车跳过）",
        default=suggested,
    ).strip()
    if raw_name and raw_name != config.worklog.employee_name.strip():
        config.worklog.employee_name = raw_name
        save_config(config)
        console.print(f"[green]✓[/green] 个人姓名已保存为：[bold magenta]{raw_name}[/bold magenta]")
    return config.worklog.employee_name.strip()


def print_config_overview(console: Console, config: AppConfig) -> None:
    """以脱敏方式打印当前所有配置与登录状态摘要。"""
    git_user, git_pass = config.get_git_credentials("GIT_HTTP_")
    ai_status = detect_provider(config.ai.provider, config.ai)
    ai_cfg = config.ai.get_provider_config(config.ai.provider)
    ai_badge = (
        f"[green]✓ 已就绪[/green]（{ai_status.executable}）"
        if ai_status.installed
        else f"[yellow]✗ 未安装[/yellow]（{ai_status.hint}）"
    )
    model_str = f" | 模型：{ai_cfg.model}" if ai_cfg.model.strip() else ""
    att_src_label = ATTENDANCE_SOURCE_LABELS.get(config.worklog.attendance_source, config.worklog.attendance_source)
    if config.worklog.attendance_source == "file":
        att_file_str = config.worklog.attendance_file.strip() or "[yellow]未配置文件路径[/yellow]"
        att_user_str = f" | 姓名过滤：{config.worklog.attendance_user}" if config.worklog.attendance_user.strip() else ""
        att_overview_line = f"[bold cyan]{att_src_label}[/bold cyan]（{att_file_str}{att_user_str}）"
    else:
        ep_desc = (
            f"[green]{config.api.endpoints.attendance_records.path}[/green]"
            if config.api.endpoints.attendance_records.path.strip()
            else "[dim]未抓包对接（日志将按工作日/提交时间推断，可在主菜单 [3] 抓包接入或切本地 Excel）[/dim]"
        )
        saved_local_hint = (
            f" [dim]| 备用本地文件：{Path(config.worklog.attendance_file).name}[/dim]"
            if config.worklog.attendance_file.strip()
            else ""
        )
        att_overview_line = f"{att_src_label}（默认）· {ep_desc}{saved_local_hint}"

    lines = [
        f"[bold]初始化状态[/bold]：{'[green]已完成[/green]' if config.configured else '[yellow]尚未初始化[/yellow]'}",
        f"[bold]AI CLI 引擎[/bold]：{ai_status.label} {ai_badge}{model_str}",
        f"[bold]小程序模式[/bold]：{'[green]REAL（真实接口）[/green]' if config.mode == 'real' else '[yellow]MOCK（本地样本）[/yellow]'}",
        f"[bold]小程序地址[/bold]：{config.effective_api_base_url}",
        f"[bold]小程序登录态[/bold]：Token={mask_secret(config.secrets.token)} | Cookie={mask_secret(config.secrets.cookie)}",
        f"[bold]Git HTTPS 登录[/bold]：账号={git_user or '未配置（默认用本机凭据管理器）'} | 密码={mask_secret(git_pass)}",
        f"[bold]Git 作者过滤[/bold]：{', '.join(config.git.authors) if config.git.authors else '未指定（自动读取仓库 git config）'}",
        f"[bold]考勤打卡来源[/bold]：{att_overview_line}",
        f"[bold]企微工作日志表[/bold]：Webhook={mask_webhook_url(config.wecom_secrets.webhook_url)} | 已映射项目 {len(config.worklog.wecom.project_record_map)} 个",
        f"[bold]工作日志角色[/bold]：{WORKLOG_ROLE_LABELS.get(config.worklog.role, config.worklog.role)} | 禅道导出：{config.worklog.zentao_file or '未配置'}",
        f"[bold]已配置仓库数[/bold]：{len(config.git.repos)} 个",
    ]
    console.print(Panel("\n".join(lines), title="当前配置与登录状态（敏感信息已脱敏）", border_style="cyan"))

    if config.git.repos:
        table = Table(box=box.ROUNDED, show_lines=False)
        table.add_column("#", justify="right", style="dim")
        table.add_column("名称", style="bold")
        table.add_column("所属项目", style="green")
        table.add_column("岗位角色", style="magenta")
        table.add_column("类型", style="cyan")
        table.add_column("路径 / URL")
        table.add_column("选项", style="dim")
        for idx, r in enumerate(config.git.repos, start=1):
            loc = r.url if r.type == "remote" else r.path
            opts = []
            if r.scan_all_branches:
                opts.append("全分支")
            if r.type == "local":
                opts.append(f"子仓:{r.discover_subrepos}")
                if r.auto_fetch:
                    opts.append("自动fetch")
            else:
                if not r.ssl_verify:
                    opts.append("跳过SSL校验")
            eff_role = r.effective_role(config.worklog.role)
            role_cell = (
                f"{WORKLOG_ROLE_LABELS.get(eff_role, eff_role)}(继承)"
                if r.role == "inherit"
                else WORKLOG_ROLE_LABELS.get(r.role, r.role)
            )
            table.add_row(
                str(idx),
                r.display_name(),
                r.effective_project_name(),
                role_cell,
                "远程" if r.type == "remote" else "本地",
                loc,
                ", ".join(opts),
            )
        console.print(table)


# ============================================================
# 分步交互配置函数
# ============================================================


def configure_git_http_credentials(
    console: Console,
    config: AppConfig,
    *,
    env_prefix: str = "GIT_HTTP_",
) -> bool:
    """交互式配置或更新 Git HTTPS 账号密码（仅写入 .env）。"""
    cur_user, cur_pass = config.get_git_credentials(env_prefix)
    console.print(
        Panel(
            "说明：HTTPS 远程仓库的账号密码（或 Personal Access Token）只会保存到本地 [bold].env[/bold]（已忽略不入库）。\n"
            "如果你的系统凭据管理器（Windows 凭据管理器 / macOS 钥匙串）已经记住密码，可直接留空跳过。",
            title=f"Git HTTPS 登录配置（前缀 {env_prefix}）",
            border_style="blue",
        )
    )
    if cur_user or cur_pass:
        console.print(
            f"[dim]当前已配置：账号={cur_user or '(空)'}，密码={mask_secret(cur_pass)}[/dim]"
        )

    username = Prompt.ask("Git 账号（直接回车保留当前/跳过）", default=cur_user).strip()
    password = Prompt.ask(
        "Git 密码或 Token（输入不回显；直接回车保留当前/跳过）",
        password=True,
        default="",
    ).strip()

    updates: dict[str, str] = {}
    if username != cur_user:
        updates[f"{env_prefix}USERNAME"] = username
    if password:
        updates[f"{env_prefix}PASSWORD"] = password

    if updates:
        update_env_file(config.env_file_path, updates)
        console.print(f"[green]✓[/green] Git 登录凭证已安全保存至 {config.env_file_path.name}")
        return True

    console.print("[dim]• 未变更 Git 登录凭证[/dim]")
    return False


def _prompt_repo_role(console: Console, current: RepoRole = "inherit") -> RepoRole:
    """选择单个仓库对应的工作日志岗位角色（适合同时负责某项目需求与其他系统开发的场景）。"""
    console.print(
        "[dim]该仓库角色（直接回车默认继承全局）：1=继承全局 | 2=研发(dev) | 3=测试(qa) | 4=产品/需求(pm)[/dim]"
    )
    default_num = {"inherit": "1", "dev": "2", "qa": "3", "pm": "4"}.get(current, "1")
    pick = Prompt.ask("仓库岗位角色", choices=["1", "2", "3", "4"], default=default_num)
    return {"1": "inherit", "2": "dev", "3": "qa", "4": "pm"}[pick]  # type: ignore[return-value]


def _prompt_add_local_repo(console: Console, config: AppConfig) -> RepoConfig | None:
    console.print(
        "[dim]提示：可直接把文件夹从资源管理器 / 访达（Finder）拖入此窗口，单仓库或多子仓库父目录都能自动识别。[/dim]"
    )
    while True:
        raw_path = Prompt.ask("请输入本地项目目录路径（输入 q 取消）").strip()
        if raw_path.lower() == "q" or not raw_path:
            return None
        cleaned = _clean_dragged_path(raw_path)
        resolved = config.resolve_path(cleaned)
        if not resolved.exists() or not resolved.is_dir():
            console.print(f"[red]目录不存在：{resolved}，请重新输入。[/red]")
            continue

        is_single = _is_git_repo(resolved)
        subrepos = _discover_child_git_repos(resolved, max_depth=2, include_root=False)
        discover_mode: str = "auto"

        if is_single and not subrepos:
            console.print(f"[green]✓[/green] 识别为单个 Git 仓库：{resolved}")
            discover_mode = "auto"
        elif not is_single and subrepos:
            preview_names = ", ".join(p.name for p in subrepos[:6])
            more = f" 等共 {len(subrepos)} 个" if len(subrepos) > 6 else f"（共 {len(subrepos)} 个）"
            console.print(f"[green]✓[/green] 识别为多子仓库父目录，已发现：{preview_names}{more}")
            discover_mode = "auto"
        elif is_single and subrepos:
            console.print(
                f"[green]✓[/green] 该目录本身是 Git 仓库，且下级还有 {len(subrepos)} 个子 Git 仓库。"
            )
            include_children = Confirm.ask("是否同时扫描下级子仓库？", default=True)
            discover_mode = "always" if include_children else "never"
        else:
            console.print(
                "[yellow]⚠ 未在该目录及其 2 层子目录内检测到 .git 仓库。[/yellow]"
            )
            if not Confirm.ask("仍要添加此目录吗？", default=False):
                continue

        default_name = resolved.name
        name = Prompt.ask("仓库显示名称", default=default_name).strip() or default_name
        inferred_proj = infer_project_name_from_repo(name, str(resolved))
        project_name = (
            Prompt.ask(
                "所属工作日志项目名称（如 MES / WMS / 成都诊断ERP）",
                default=inferred_proj,
            ).strip()
            or inferred_proj
        )
        scan_all = Confirm.ask("扫描全部分支并去重？（推荐，防切分支漏统计）", default=True)
        auto_fetch = Confirm.ask("每次扫描前自动执行只读 git fetch？（不改动工作区代码）", default=False)
        return RepoConfig(
            type="local",
            name=name,
            project_name=project_name,
            role="inherit",
            path=cleaned,
            scan_all_branches=scan_all,
            auto_fetch=auto_fetch,
            discover_subrepos=discover_mode,
            max_depth=2,
            include_merges=False,
        )


def _prompt_add_remote_repo(console: Console, config: AppConfig) -> RepoConfig | None:
    console.print("[dim]提示：支持 HTTPS（如 https://git.company.com/team/repo.git）或 SSH 地址；请勿在 URL 中写密码。[/dim]")
    while True:
        raw_url = Prompt.ask("请输入远程 Git 仓库 URL（输入 q 取消）").strip()
        if raw_url.lower() == "q" or not raw_url:
            return None

        default_name = raw_url.rstrip("/").rsplit("/", 1)[-1].rsplit(":", 1)[-1]
        if default_name.endswith(".git"):
            default_name = default_name[:-4]
        name = Prompt.ask("仓库显示名称", default=default_name or "remote-repo").strip()
        inferred_proj = infer_project_name_from_repo(name or default_name, raw_url)
        project_name = (
            Prompt.ask(
                "所属工作日志项目名称（如 MES / WMS / 成都诊断ERP）",
                default=inferred_proj,
            ).strip()
            or inferred_proj
        )
        ssl_verify = True
        if raw_url.lower().startswith("https://"):
            ssl_verify = Confirm.ask("是否校验 HTTPS 证书？（公司内网自签名证书请选 n）", default=True)

        try:
            repo = RepoConfig(
                type="remote",
                name=name or default_name,
                project_name=project_name,
                role="inherit",
                url=raw_url,
                scan_all_branches=True,
                ssl_verify=ssl_verify,
                include_merges=False,
            )
        except ValidationError as exc:
            console.print(f"[red]配置校验失败：{exc}[/red]")
            continue

        # 如果是 HTTPS 远程仓库且还没配过 Git 账号密码，顺手引导登录一次
        if raw_url.lower().startswith(("http://", "https://")):
            cur_u, cur_p = config.get_git_credentials(repo.auth_env_prefix)
            if not cur_u and not cur_p:
                if Confirm.ask("现在配置该 HTTPS 仓库的登录账号密码吗？（若系统已记住密码可选 n）", default=True):
                    configure_git_http_credentials(console, config, env_prefix=repo.auth_env_prefix)

        return repo


def configure_repos_interactive(
    console: Console,
    config: AppConfig,
    *,
    is_initial: bool = False,
) -> None:
    """交互式添加/删除代码仓库（本地与远程混合支持）。"""
    if is_initial:
        # 首次初始化时清空默认占位项 path: "."，避免干扰用户真实项目
        if len(config.git.repos) == 1 and config.git.repos[0].type == "local" and config.git.repos[0].path == ".":
            config.git.repos = []

    while True:
        console.print()
        console.print(f"[bold cyan]当前已配置仓库（{len(config.git.repos)} 个）[/bold cyan]")
        if config.git.repos:
            for idx, r in enumerate(config.git.repos, start=1):
                tag = "[远程]" if r.type == "remote" else "[本地]"
                loc = r.url if r.type == "remote" else r.path
                role_tag = (
                    f" [magenta]({WORKLOG_ROLE_LABELS.get(r.role, r.role)})[/magenta]"
                    if r.role != "inherit"
                    else ""
                )
                console.print(
                    f"  {idx}. {tag} [bold]{r.display_name()}[/bold] "
                    f"[green][{r.effective_project_name()}][/green]{role_tag} -> {loc}"
                )
        else:
            console.print("  [dim]（暂未添加任何仓库）[/dim]")

        console.print()
        console.print("  [1] 添加本地项目目录（支持单仓库 或 多子仓库父目录）")
        console.print("  [2] 添加远程 Git 仓库（HTTPS 账号密码 / SSH）")
        if config.git.repos:
            console.print("  [3] 删除已添加的仓库")
            console.print("  [4] 修改已有仓库的项目名或岗位角色（适合兼顾开发与需求）")
        console.print("  [0] 完成仓库配置，进入下一步")

        valid_choices = ["1", "2", "3", "4", "0"] if config.git.repos else ["1", "2", "0"]
        default_choice = "1" if not config.git.repos else "0"
        action = Prompt.ask("请选择", choices=valid_choices, default=default_choice)

        if action == "0":
            if not config.git.repos:
                if not Confirm.ask("尚未添加任何仓库（将仅依靠 notes.md 生成绩效），确定继续吗？", default=False):
                    continue
            break
        if action == "1":
            repo = _prompt_add_local_repo(console, config)
            if repo is not None:
                config.git.repos.append(repo)
                console.print(f"[green]✓[/green] 已添加本地仓库：{repo.display_name()}")
        elif action == "2":
            repo = _prompt_add_remote_repo(console, config)
            if repo is not None:
                config.git.repos.append(repo)
                console.print(f"[green]✓[/green] 已添加远程仓库：{repo.display_name()}")
        elif action == "3" and config.git.repos:
            raw_idx = Prompt.ask(f"请输入要删除的仓库编号（1-{len(config.git.repos)}，q 取消）").strip()
            if raw_idx.isdigit():
                idx = int(raw_idx)
                if 1 <= idx <= len(config.git.repos):
                    removed = config.git.repos.pop(idx - 1)
                    console.print(f"[yellow]已移除仓库：{removed.display_name()}[/yellow]")
        elif action == "4" and config.git.repos:
            raw_idx = Prompt.ask(f"请输入要修改的仓库编号（1-{len(config.git.repos)}，q 取消）").strip()
            if raw_idx.isdigit():
                idx = int(raw_idx)
                if 1 <= idx <= len(config.git.repos):
                    target_repo = config.git.repos[idx - 1]
                    new_proj = Prompt.ask(
                        "所属工作日志项目名称",
                        default=target_repo.effective_project_name(),
                    ).strip()
                    if new_proj:
                        target_repo.project_name = new_proj
                    target_repo.role = _prompt_repo_role(console, current=target_repo.role)
                    console.print(
                        f"[green]✓[/green] 已更新 {target_repo.display_name()}："
                        f"项目={target_repo.effective_project_name()}，角色={WORKLOG_ROLE_LABELS.get(target_repo.role, target_repo.role)}"
                    )


def configure_authors_interactive(console: Console, config: AppConfig) -> None:
    """自动探测仓库作者，让用户直接按编号勾选自己的身份（无需手敲）。"""
    console.print()
    console.print("[bold cyan]步骤：确认「我自己的 Git 作者身份」（多人协作时只统计你的提交）[/bold cyan]")

    candidates: dict[tuple[str, str], int] = {}
    if config.git.repos:
        with console.status("[cyan]正在从已添加仓库自动探测近 90 天提交作者...[/cyan]"):
            reports = GitCollector(config).list_authors(days=90)
        for rep in reports:
            for st in rep.authors:
                key = (st.author_name, st.author_email)
                candidates[key] = candidates.get(key, 0) + st.commit_count

    for g_name, g_email in _detect_global_git_identity():
        key = (g_name, g_email)
        if key not in candidates and (g_name or g_email):
            candidates[key] = 0

    sorted_cands = sorted(candidates.items(), key=lambda kv: kv[1], reverse=True)
    selected_tokens: list[str] = []

    if sorted_cands:
        table = Table(title="探测到的 Git 作者列表（按提交数排序）", box=box.ROUNDED)
        table.add_column("编号", justify="right", style="cyan")
        table.add_column("作者姓名", style="bold")
        table.add_column("邮箱")
        table.add_column("近90天提交数", justify="right", style="green")

        for idx, ((name, email), cnt) in enumerate(sorted_cands[:20], start=1):
            cnt_str = str(cnt) if cnt > 0 else "本机全局配置"
            table.add_row(str(idx), name or "-", email or "-", cnt_str)
        console.print(table)

        console.print(
            "[dim]输入你的编号（多选请用英文逗号分隔，如 1,2）；输入 m 手动填写；直接回车保持自动探测。[/dim]"
        )
        raw_pick = Prompt.ask("请选择属于你自己的作者编号", default="1" if len(sorted_cands) == 1 else "").strip()
        if raw_pick.lower() == "m":
            raw_manual = Prompt.ask("请输入你的姓名或邮箱（多个用英文逗号分隔）", default=",".join(config.git.authors))
            selected_tokens = [x.strip() for x in raw_manual.split(",") if x.strip()]
        elif raw_pick:
            for part in raw_pick.split(","):
                part = part.strip()
                if part.isdigit():
                    i = int(part)
                    if 1 <= i <= min(20, len(sorted_cands)):
                        name, email = sorted_cands[i - 1][0]
                        if email and email not in selected_tokens:
                            selected_tokens.append(email)
                        elif name and name not in selected_tokens:
                            selected_tokens.append(name)
        else:
            # 保留原有配置；若原有为空则留空由 git config 自动探测
            selected_tokens = list(config.git.authors)
    else:
        console.print("[dim]暂未探测到历史提交作者，可手动输入你的 Git 姓名或邮箱（留空则自动读取本机 git config）。[/dim]")
        raw_manual = Prompt.ask(
            "你的 Git 姓名或邮箱（多个用英文逗号分隔，直接回车留空）",
            default=",".join(config.git.authors),
        ).strip()
        selected_tokens = [x.strip() for x in raw_manual.split(",") if x.strip()]

    config.git.authors = selected_tokens
    if selected_tokens:
        console.print(f"[green]✓[/green] 已设置作者过滤：{', '.join(selected_tokens)}")
    else:
        console.print("[green]✓[/green] 作者过滤留空（运行时自动读取本机 git config user.name/email）")


def configure_api_and_login_interactive(console: Console, config: AppConfig) -> None:
    """交互式配置小程序接入模式（Mock / Real）与登录凭证（Token / Cookie 写入 .env）。"""
    console.print()
    console.print("[bold cyan]步骤：公司小程序接口与登录设置[/bold cyan]")
    console.print("  [1] Mock 本地样本模式（无需抓包登录，先体验完整生成与预览流程）")
    console.print("  [2] Real 真实小程序后端（配置接口地址与 Token / Cookie 登录态）")

    default_mode = "2" if config.mode == "real" else "1"
    choice = Prompt.ask("请选择接入模式", choices=["1", "2"], default=default_mode)

    if choice == "1":
        config.mode = "mock"
        console.print("[green]✓[/green] 已设置为 Mock 本地样本模式（后续随时可在菜单 [4] 切换并登录真实接口）。")
        return

    config.mode = "real"
    base_url = Prompt.ask(
        "小程序后端 Base URL（如 https://perf.company.internal）",
        default=config.effective_api_base_url,
    ).strip().rstrip("/")
    if base_url:
        config.api.base_url = base_url

    console.print(
        "[dim]提示：登录凭证（Token / Cookie）仅保存到本地 .env，绝不会写入 config.yaml。[/dim]"
    )
    if config.secrets.has_credentials():
        console.print(
            f"[dim]当前已登录：Token={mask_secret(config.secrets.token)} | Cookie={mask_secret(config.secrets.cookie)}[/dim]"
        )

    token = Prompt.ask(
        "小程序 Token（输入不回显；直接回车保留当前/跳过）",
        password=True,
        default="",
    ).strip()
    cookie = Prompt.ask(
        "小程序 Cookie（如接口依赖 Cookie 鉴权，输入不回显；不需要直接回车跳过）",
        password=True,
        default="",
    ).strip()

    env_updates: dict[str, str] = {"PERF_API_BASE_URL": config.api.base_url}
    if token:
        env_updates["PERF_API_TOKEN"] = token
        default_hdr = config.secrets.token_header or config.api.token_header or "Authorization"
        header_name = Prompt.ask("Token 请求头名称", default=default_hdr).strip()
        cur_prefix = config.secrets.token_prefix
        prefix_default = cur_prefix if cur_prefix else "none"
        prefix = Prompt.ask("Token 前缀（不需要请输 none）", default=prefix_default)
        env_updates["PERF_API_TOKEN_HEADER"] = header_name or default_hdr
        env_updates["PERF_API_TOKEN_PREFIX"] = "" if prefix.strip().lower() == "none" else prefix
    if cookie:
        env_updates["PERF_API_COOKIE"] = cookie

    if Confirm.ask("是否现在自定义小程序接口路径？（默认已预置公司接口，可直接跳过）", default=False):
        eps = config.api.endpoints
        eps.list_forms.path = Prompt.ask(
            f"绩效列表查询路径 ({eps.list_forms.method})", default=eps.list_forms.path
        ).strip()
        eps.get_form_detail.path = Prompt.ask(
            f"绩效详情查询路径 ({eps.get_form_detail.method})", default=eps.get_form_detail.path
        ).strip()

        for label, attr in (("保存自评草稿路径 (POST)", "save_review_draft"), ("保存下月目标草稿路径 (POST)", "save_plan_draft")):
            current_ep: EndpointConfig = getattr(eps, attr)
            while True:
                new_path = Prompt.ask(label, default=current_ep.path).strip()
                candidate = EndpointConfig(method=current_ep.method, path=new_path)
                try:
                    assert_safe_draft_endpoint(candidate, config.api.forbidden_path_keywords)
                    current_ep.path = new_path
                    break
                except UnsafeEndpointError as exc:
                    console.print(f"[bold red]{exc}[/bold red]")

    update_env_file(config.env_file_path, env_updates)
    reload_secrets(config)
    console.print(f"[green]✓[/green] 小程序真实接口配置与登录凭证已安全保存至 {config.env_file_path.name}")


def import_wecom_project_map_interactive(console: Console, config: AppConfig) -> None:
    """粘贴大圆输出的「项目管理」record_id 映射（YAML/JSON/Markdown 表格均可）并保存到 config.yaml。"""
    wcfg = config.worklog.wecom
    if wcfg.project_record_map:
        table = Table(title=f"当前已保存的项目映射（{len(wcfg.project_record_map)} 项）", box=box.ROUNDED)
        table.add_column("项目名 / 别名", style="bold green")
        table.add_column("record_id", style="cyan")
        for k, v in sorted(wcfg.project_record_map.items()):
            table.add_row(k, v)
        console.print(table)

    console.print(
        "[dim]请粘贴大圆给的「项目名: record_id」映射（支持 YAML / JSON / 表格；粘完按空行回车保存，直接回车跳过）：[/dim]"
    )
    lines: list[str] = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if not line.strip():
            if not lines:
                return
            break
        lines.append(line)

    parsed = parse_project_record_map_text("\n".join(lines))
    if not parsed:
        console.print("[yellow]未识别出有效的 `项目名: record_id` 映射，请检查格式后重试。[/yellow]")
        return

    wcfg.project_record_map.update(parsed)
    save_config(config)
    console.print(f"[green]✓[/green] 已解析并保存 {len(parsed)} 项项目映射到 {config.config_path.name}。")


def configure_wecom_smartsheet_interactive(console: Console, config: AppConfig) -> None:
    """配置企业微信工作日志表 Webhook（仅需 Webhook 地址；人员列自动使用工作日志姓名）。"""
    ws = config.wecom_secrets
    wcfg = config.worklog.wecom

    console.print()
    console.print(
        Panel(
            "说明（免管理员，写操作仅允许 add_records 新增行，人员列自动用工作日志姓名写入）：\n"
            "1. [bold]Webhook 地址[/bold]：表格左侧「工作日志表」`...` →「接收外部数据」复制（仅存本地 .env）\n"
            "2. [bold]项目 record_id 映射[/bold]：已预置公司全部有效项目，后续有新项目可随时追加",
            title="[bold green]企微工作日志表配置[/bold green]",
            border_style="green",
        )
    )
    console.print(
        f"[dim]当前：Webhook={mask_webhook_url(ws.webhook_url)} | "
        f"人员姓名={config.worklog.employee_name or '未设置（默认取小程序/Git用户名）'} | "
        f"已映射项目 {len(wcfg.project_record_map)} 个[/dim]"
    )

    while True:
        raw_wh = Prompt.ask(
            "1) Webhook 地址（直接粘贴完整 URL；回车保留当前）",
            default="",
        ).strip()
        if not raw_wh:
            break
        try:
            cleaned_wh = assert_safe_wecom_webhook_url(raw_wh)
            update_env_file(config.env_file_path, {"WECOM_WEBHOOK_URL": cleaned_wh})
            reload_secrets(config)
            console.print(f"[green]✓[/green] Webhook 地址已安全保存至 {config.env_file_path.name}")
            break
        except (WecomUnsafeOperationError, WecomApiError) as exc:
            console.print(f"[red]{exc}[/red]")

    suggested_name = _suggest_chinese_employee_name(config)
    raw_name = Prompt.ask(
        "2) 企微「人员」姓名（请填企微通讯录中文姓名；回车保留当前）",
        default=suggested_name,
    ).strip()
    if raw_name and raw_name != config.worklog.employee_name.strip():
        config.worklog.employee_name = raw_name
        save_config(config)
        console.print(f"[green]✓[/green] 工作日志默认人员姓名已保存为：{raw_name}")

    if Confirm.ask(
        "3) 是否现在粘贴/更新项目 record_id 映射？",
        default=not bool(wcfg.project_record_map),
    ):
        import_wecom_project_map_interactive(console, config)


def configure_attendance_source_interactive(
    console: Console,
    config: AppConfig,
    *,
    month: str = "",
) -> None:
    """交互式切换考勤打卡来源（公司小程序 / 本地打卡 Excel 文件或文件夹），并支持导出空白模板。"""
    while True:
        cur_src = config.worklog.attendance_source
        cur_file = config.worklog.attendance_file.strip()
        cur_user = config.worklog.attendance_user.strip()
        eff_user_hint = cur_user or (
            f"自动复用 {config.worklog.employee_name}" if config.worklog.employee_name.strip() else "单人表自动识别"
        )
        src_badge = (
            "[bold cyan]本地打卡文件（Excel / CSV / JSON）[/bold cyan]"
            if cur_src == "file"
            else "[bold green]公司小程序（默认）[/bold green]"
        )
        file_badge = f"[cyan]{cur_file}[/cyan]" if cur_file else "[dim]未配置[/dim]"

        console.print()
        console.print(
            Panel(
                f"当前考勤来源：{src_badge}\n"
                f"本地打卡路径：{file_badge}\n"
                f"多人姓名过滤：{eff_user_hint}\n"
                "[dim]说明：本地文件支持 .xlsx / .csv / .json 及存放多月考勤表的文件夹；切回小程序时已填路径会自动保留。[/dim]",
                title="[bold cyan]考勤打卡来源设置[/bold cyan]",
                border_style="cyan",
            )
        )
        console.print("  [bold green][1][/bold green] 使用公司小程序打卡数据（默认，保留已有本地文件路径）")
        console.print("  [bold cyan][2][/bold cyan] 切换为本地打卡文件 / 文件夹（支持 .xlsx / .csv / .json）")
        console.print(f"  [dim][3] 设置多人考勤表姓名过滤（当前：{eff_user_hint}）[/dim]")
        console.print("  [dim][4] 导出标准空白打卡 Excel 模板（.xlsx）[/dim]")
        console.print("  [dim][0] 返回工作日志菜单[/dim]")

        pick = Prompt.ask("请选择", choices=["1", "2", "3", "4", "0"], default="0")
        if pick == "0":
            return
        if pick == "1":
            config.worklog.attendance_source = "api"
            save_config(config)
            keep_hint = "（原有本地文件路径已保留，随时可切回）" if cur_file else ""
            console.print(f"[green]✓[/green] 考勤来源已切换为：[bold green]公司小程序（默认）[/bold green]{keep_hint}")
        elif pick == "2":
            console.print(
                "\n[dim]提示：可直接把打卡 Excel (.xlsx) / CSV / JSON 文件或存放多月打卡表的文件夹拖入下方（输入 q 取消）。[/dim]"
            )
            raw_path = clean_path_input(
                Prompt.ask("本地打卡文件或文件夹路径", default=cur_file)
            )
            if not raw_path or raw_path.lower() == "q":
                continue
            if raw_path.lower().endswith(".xls"):
                console.print("[yellow]⚠ 暂不支持老式 .xls 二进制格式，请先用 Excel/WPS「另存为 .xlsx」后再导入。[/yellow]")
                continue
            resolved = config.resolve_path(raw_path)
            if not resolved.exists():
                console.print(f"[yellow]⚠ 路径当前不存在：{resolved}[/yellow]")
                if not Confirm.ask("仍要保存该路径吗？（选 n 重新输入）", default=False):
                    continue
            config.worklog.attendance_file = raw_path
            config.worklog.attendance_source = "file"
            save_config(config)
            console.print(f"[green]✓[/green] 已切换为[bold cyan]本地打卡文件[/bold cyan]模式：{raw_path}")
        elif pick == "3":
            console.print(
                "[dim]提示：若本地 Excel 为部门多人汇总表，可填写本人姓名用于精准过滤；输入 clear 清空（恢复自动复用员工姓名）。[/dim]"
            )
            raw_u = Prompt.ask("考勤表本人姓名过滤（回车保留当前）", default=cur_user).strip()
            if raw_u.lower() == "clear":
                config.worklog.attendance_user = ""
                save_config(config)
                console.print("[green]✓[/green] 已清空独立姓名过滤（将自动复用员工姓名或单人表自动识别）。")
            elif raw_u != cur_user:
                config.worklog.attendance_user = raw_u
                save_config(config)
                console.print(f"[green]✓[/green] 已保存考勤表姓名过滤：{raw_u}")
        elif pick == "4":
            target_m = month.strip() or get_current_month()
            tpl_path = config.output_dir_path / "worklog" / f"考勤打卡模板_{target_m}.xlsx"
            export_attendance_template_xlsx(
                tpl_path,
                employee_name=config.worklog.employee_name,
                month=target_m,
            )
            console.print(f"[bold green]✓[/bold green] 已导出标准空白打卡模板：[underline]{tpl_path}[/underline]")
            console.print("[dim]填好真实打卡记录后，选 [2] 将该文件拖入即可切换为本地打卡模式。[/dim]")


# ============================================================
# 完整首次初始化向导 & 日常配置管理子菜单
# ============================================================


def print_ai_providers_table(console: Console, config: AppConfig) -> list:
    """实时扫描并以表格形式展示 3 个 AI CLI 引擎的本机安装状态。"""
    statuses = detect_all_providers(config.ai)
    table = Table(title="本机 AI CLI 引擎探测结果", box=box.ROUNDED, show_lines=False)
    table.add_column("编号", justify="right", style="cyan", no_wrap=True)
    table.add_column("AI 引擎", style="bold")
    table.add_column("当前", justify="center", no_wrap=True)
    table.add_column("环境状态", no_wrap=True)
    table.add_column("可执行路径 / 说明")

    for idx, st in enumerate(statuses, start=1):
        cur_mark = "[bold green]★ 当前[/bold green]" if st.provider == config.ai.provider else "[dim]-[/dim]"
        state_badge = "[green]✓ 已安装[/green]" if st.installed else "[yellow]✗ 未安装[/yellow]"
        detail = st.executable if st.installed else f"[dim]{st.hint}[/dim]"
        table.add_row(str(idx), st.label, cur_mark, state_badge, detail)

    console.print(table)
    return statuses


def configure_ai_provider_interactive(
    console: Console,
    config: AppConfig,
    *,
    is_initial: bool = False,
) -> AiProvider:
    """交互式选择 AI CLI 引擎；若未检测到对应 CLI，引导一键下载安装与账号登录。"""
    console.print()
    console.print("[bold cyan]步骤：选择用于生成绩效的本地 AI CLI 引擎（支持 agy / Cursor / Codex）[/bold cyan]")

    while True:
        statuses = print_ai_providers_table(console, config)
        recommended = pick_recommended_provider(config.ai)
        default_idx = str(PROVIDER_ORDER.index(recommended) + 1)

        console.print(
            "[dim]提示：选中未安装的引擎可一键自动下载安装；所有引擎均使用各自的官方账号登录。[/dim]"
        )
        pick = Prompt.ask("请选择 AI 引擎编号", choices=["1", "2", "3"], default=default_idx)
        chosen: AiProvider = PROVIDER_ORDER[int(pick) - 1]
        status = statuses[int(pick) - 1]
        spec = get_provider_spec(chosen)

        if status.installed:
            config.ai.provider = chosen
            console.print(
                f"[green]✓[/green] 已选择 AI 引擎：[bold]{spec.label}[/bold]（{status.executable}）"
            )
            if not is_initial:
                if Confirm.ask(f"是否立即测试 {spec.label} 连通性（验证已登录可用）？", default=False):
                    _run_connection_test_with_login_prompt(console, config, chosen)
            return chosen

        # 未安装该引擎
        console.print(f"[yellow]⚠ 未检测到本地 {spec.label}（{status.hint}）[/yellow]")
        if status.has_cursor_ide_only:
            console.print(
                "[dim]说明：你电脑上的 `cursor` 命令是桌面编辑器入口，绩效生成需要独立的 Cursor CLI (`agent`)。[/dim]"
            )

        if spec.install_mode == "manual":
            install_provider_interactive(console, chosen, config.ai, prompt_login_after=True)
            if Confirm.ask(f"仍要将默认引擎设为 {spec.label} 吗？（选 n 重新选择其他引擎）", default=False):
                config.ai.provider = chosen
                return chosen
            continue

        if Confirm.ask(f"是否立即为你下载并安装 {spec.label}？", default=True):
            installed = install_provider_interactive(console, chosen, config.ai, prompt_login_after=True)
            if installed:
                config.ai.provider = chosen
                console.print(f"[green]✓[/green] 已切换默认 AI 引擎为：[bold]{spec.label}[/bold]")
                return chosen

        if Confirm.ask(f"未完成安装，仍要保存为 {spec.label} 并稍后手动安装吗？（选 n 重新选择其他引擎）", default=False):
            config.ai.provider = chosen
            return chosen


def _run_connection_test_with_login_prompt(
    console: Console,
    config: AppConfig,
    provider: AiProvider,
) -> bool:
    """运行轻量连通性自检；若检测到未登录则当场引导账号登录并可重试。"""
    label = get_provider_label(provider)
    with console.status(f"[cyan]正在测试 {label} 连通性与登录状态...[/cyan]"):
        ok, msg, is_auth = test_provider_connection(provider, config.ai)
    if ok:
        console.print(f"[bold green]✓ {msg}[/bold green]")
        return True

    console.print(Panel(msg, title=f"{label} 连通性测试未通过", border_style="yellow" if is_auth else "red"))
    if is_auth and Confirm.ask(f"检测到尚未登录或授权已过期，是否立即执行 {label} 账号登录？", default=True):
        if login_provider_interactive(console, provider, config.ai):
            with console.status(f"[cyan]正在重新测试 {label} 连通性...[/cyan]"):
                ok2, msg2, _ = test_provider_connection(provider, config.ai)
            if ok2:
                console.print(f"[bold green]✓ {msg2}[/bold green]")
                return True
            console.print(Panel(msg2, title="重试连通性测试仍未通过", border_style="red"))
    return False


def _configure_ai_provider_advanced(console: Console, config: AppConfig) -> None:
    """调整当前 AI 引擎的高级参数（模型、超时、自定义命令路径、Schema 开关）。"""
    provider = config.ai.provider
    spec = get_provider_spec(provider)
    p_cfg = config.ai.get_provider_config(provider)

    console.print()
    console.print(f"[bold cyan]{spec.label} 高级参数设置（直接回车保留当前值）[/bold cyan]")
    new_cmd = Prompt.ask(
        "可执行命令或完整路径（Cursor 留空表示自动探测 cursor-agent/agent）",
        default=p_cfg.command,
    ).strip()
    new_model = Prompt.ask("指定模型名（留空使用 CLI 默认模型）", default=p_cfg.model).strip()
    raw_timeout = Prompt.ask("单次调用超时秒数（10-900）", default=str(p_cfg.timeout_seconds)).strip()

    p_cfg.command = new_cmd
    p_cfg.model = new_model
    if raw_timeout.isdigit():
        t = int(raw_timeout)
        if 10 <= t <= 900:
            p_cfg.timeout_seconds = t
        else:
            console.print("[yellow]超时秒数超出 10-900 范围，已保留原值。[/yellow]")

    if provider == "agy":
        p_cfg.effort = Prompt.ask("推理强度 --effort（留空使用默认）", default=p_cfg.effort).strip()
        p_cfg.use_json_schema = Confirm.ask("启用 --json-schema 严格输出约束？", default=p_cfg.use_json_schema)
    elif provider == "codex":
        p_cfg.reasoning_effort = Prompt.ask(
            "推理强度 model_reasoning_effort（如 low/medium/high，留空默认）",
            default=p_cfg.reasoning_effort,
        ).strip()
        p_cfg.use_output_schema = Confirm.ask(
            "启用 --output-schema 严格结构化约束？（推荐）",
            default=p_cfg.use_output_schema,
        )

    save_config(config)
    console.print(f"[green]✓[/green] {spec.label} 高级参数已保存。")


def run_ai_provider_menu(console: Console, config: AppConfig) -> AiProvider:
    """AI CLI 引擎专属管理菜单：切换、一键安装、账号登录、连通性测试、高级参数。"""
    while True:
        console.print()
        print_ai_providers_table(console, config)
        cur_provider = config.ai.provider
        cur_spec = get_provider_spec(cur_provider)
        cur_cfg = config.ai.get_provider_config(cur_provider)
        console.print(
            f"[dim]当前生效：{cur_spec.label} | 命令：{cur_cfg.command or '(自动探测)'} "
            f"| 模型：{cur_cfg.model or '(默认)'} | 超时：{cur_cfg.timeout_seconds}s[/dim]"
        )
        console.print()
        console.print("  [1] 切换 AI CLI 引擎（agy / Cursor / Codex，未安装可一键下载）")
        console.print(f"  [2] 下载 / 安装当前引擎 CLI（{cur_spec.short_name}）")
        console.print(f"  [3] 登录当前引擎账号（{cur_spec.login_display_cmd}）")
        console.print(f"  [4] 测试当前引擎连通性（验证已安装且已登录）")
        console.print(f"  [5] 当前引擎高级设置（模型 / 超时 / 自定义路径 / Schema）")
        console.print("  [0] 返回上一级")

        sub = Prompt.ask("请选择", choices=["1", "2", "3", "4", "5", "0"], default="0")
        if sub == "0":
            return config.ai.provider
        if sub == "1":
            configure_ai_provider_interactive(console, config, is_initial=False)
            config.configured = True
            save_config(config)
            console.print("[green]✓[/green] AI 引擎配置已保存。")
        elif sub == "2":
            install_provider_interactive(console, config.ai.provider, config.ai, prompt_login_after=True)
        elif sub == "3":
            login_provider_interactive(console, config.ai.provider, config.ai)
        elif sub == "4":
            _run_connection_test_with_login_prompt(console, config, config.ai.provider)
        elif sub == "5":
            _configure_ai_provider_advanced(console, config)


def run_initial_setup_wizard(console: Console, config: AppConfig) -> AppConfig:
    """运行完整的首次交互式配置与登录向导，完成后自动持久化保存。"""
    console.print()
    console.print(
        Panel(
            "欢迎使用 [bold]perf-copilot[/bold]！\n"
            "检测到这是你第一次运行（尚未完成初始化配置）。\n"
            "接下来只需 4 步交互引导，配置好后会自动保存，[bold green]以后每次双击直接生成绩效，无需重复配置[/bold green]。\n"
            "[dim]• 仓库路径 / 作者过滤 / AI CLI 引擎保存在 config.yaml\n"
            "• 账号密码 / Token / Cookie 全部隔离保存在 .env（已加入 .gitignore）[/dim]",
            title="[bold cyan]首次使用 · 交互式配置与登录向导[/bold cyan]",
            border_style="cyan",
        )
    )

    configure_repos_interactive(console, config, is_initial=True)
    configure_authors_interactive(console, config)
    configure_employee_name_interactive(console, config, is_initial=True)
    configure_ai_provider_interactive(console, config, is_initial=True)
    configure_api_and_login_interactive(console, config)

    config.configured = True
    save_config(config)
    reload_secrets(config)

    console.print()
    print_config_overview(console, config)
    console.print(
        Panel(
            f"[bold green]✓ 初始化配置已全部保存！[/bold green]\n"
            f"• 配置文件：{config.config_path}\n"
            f"• 凭证文件：{config.env_file_path}（若配置了密码/Token）\n"
            "后续如需修改仓库或切换 AI 引擎，随时在主菜单选 [bold][4] 系统设置[/bold]；刷新小程序登录态选 [bold][3] 小程序登录与抓包[/bold]。",
            border_style="green",
        )
    )
    return config


def run_settings_menu(
    console: Console,
    config: AppConfig,
    *,
    month: str,
    dry_run: bool,
    api_mode: str,
    view_authors_cb: Callable[[], None] | None = None,
) -> tuple[str, bool, str]:
    """二级菜单：[4] 系统设置（修改后立即持久化，下次生效）。"""
    while True:
        ai_status = detect_provider(config.ai.provider, config.ai)
        ai_state = "已就绪" if ai_status.installed else "未安装"
        console.print()
        console.print("[bold cyan]系统设置（所有更改自动保存）[/bold cyan]")
        console.print("  [1] 查看当前配置与登录状态（脱敏总览）")
        console.print("  [2] 代码仓库与项目映射管理（新增/删除仓库，配置 MES/WMS/ERP）")
        console.print("  [3] Git 作者配置与核对（勾选本人身份 / 查看各仓库作者列表）")
        console.print("  [4] Git HTTPS 登录账号密码配置")
        console.print(
            f"  [5] AI CLI 引擎管理（当前：{ai_status.label} · {ai_state}）"
        )
        console.print("  [6] 企微工作日志表配置（Webhook 地址 / 项目映射）")
        console.print("  [7] 重新运行首次初始化向导")
        console.print("  [0] 返回主菜单")

        sub = Prompt.ask(
            "请选择",
            choices=["1", "2", "3", "4", "5", "6", "7", "0"],
            default="0",
        )
        if sub == "0":
            return month, dry_run, api_mode
        if sub == "1":
            print_config_overview(console, config)
        elif sub == "2":
            configure_repos_interactive(console, config, is_initial=False)
            config.configured = True
            save_config(config)
            console.print("[green]✓[/green] 仓库配置已保存。")
        elif sub == "3":
            if view_authors_cb is not None:
                console.print("\n[bold cyan]Git 作者配置与核对[/bold cyan]")
                console.print("  [1] 自动探测 / 修改我的 Git 作者过滤")
                console.print("  [2] 查看各仓库提交作者列表（核对命中情况）")
                console.print("  [0] 返回系统设置")
                a_pick = Prompt.ask("请选择", choices=["1", "2", "0"], default="1")
                if a_pick == "2":
                    view_authors_cb()
                    continue
                if a_pick == "0":
                    continue
            configure_authors_interactive(console, config)
            config.configured = True
            save_config(config)
            console.print("[green]✓[/green] 作者过滤配置已保存。")
        elif sub == "4":
            configure_git_http_credentials(console, config)
        elif sub == "5":
            run_ai_provider_menu(console, config)
        elif sub == "6":
            configure_wecom_smartsheet_interactive(console, config)
        elif sub == "7":
            run_initial_setup_wizard(console, config)
            api_mode = config.mode
