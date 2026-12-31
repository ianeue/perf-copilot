"""多仓库 Git 提交记录提取器（同时支持本地单仓、多子仓父目录与远程 Git 仓库）。

特点：
1. Windows UTF-8 编码安全（规避中文路径与中文提交信息乱码）。
2. 多人协作按作者（--author）精确过滤，默认 --no-merges 防止合并别人提交导致误统计。
3. 支持 scan_all_branches（--all 全分支扫描并天然按 Commit 去重，避免切分支漏统计）。
4. 本地目录支持 discover_subrepos（auto/always/never），兼容单仓库与多子仓库父目录。
5. 远程仓库在 .cache/repos/ 维护轻量只读裸仓缓存（优先 --bare --filter=blob:none），
   HTTPS 账号密码仅通过临时 GIT_ASKPASS 从 .env 注入，绝不落盘到 .git/config 或日志。
"""

from __future__ import annotations

import hashlib
import os
import re
import shlex
import shutil
import stat
import subprocess
import sys
import tempfile
from collections import Counter
from contextlib import contextmanager
from datetime import date, timedelta
from pathlib import Path
from typing import Callable, Iterator

from pydantic import BaseModel, Field

from src.config import AppConfig, RepoConfig, get_month_date_range

_RECORD_SEP = "\x1e"
_FIELD_SEP = "\x1f"
_SKIP_DISCOVERY_DIRS = {
    ".git",
    ".cache",
    ".venv",
    "venv",
    "env",
    "node_modules",
    "__pycache__",
    "bin",
    "obj",
    "dist",
    "build",
    "target",
    ".vs",
    ".idea",
    ".vscode",
    "packages",
}
_NAME_STATUS_RE = re.compile(r"^[ACDMRTUXB]\d*$")


class CommitRecord(BaseModel):
    """单条 Git 提交记录。"""

    repo_name: str
    project_name: str = ""
    short_hash: str
    committed_at: str
    author_name: str
    author_email: str
    subject: str
    body: str = ""
    files: list[str] = Field(default_factory=list)
    insertions: int = 0
    deletions: int = 0


class RepoGitReport(BaseModel):
    """单个仓库的扫描统计结果。"""

    repo_name: str
    project_name: str = ""
    repo_path: str
    source_type: str = "local"
    branch: str = ""
    authors_used: list[str] = Field(default_factory=list)
    commits: list[CommitRecord] = Field(default_factory=list)
    top_modules: list[tuple[str, int]] = Field(default_factory=list)
    total_insertions: int = 0
    total_deletions: int = 0
    has_line_stats: bool = True
    warning: str = ""


class AuthorStat(BaseModel):
    """单个作者在某仓库的提交统计（用于 --list-authors 核对作者配置）。"""

    author_name: str
    author_email: str
    commit_count: int
    matched_by_filter: bool = False


class RepoAuthorsReport(BaseModel):
    """单个仓库的作者统计汇总。"""

    repo_name: str
    source_type: str = "local"
    repo_location: str
    authors_filter: list[str] = Field(default_factory=list)
    authors: list[AuthorStat] = Field(default_factory=list)
    warning: str = ""


class GitCollectionResult(BaseModel):
    """多仓库扫描汇总结果。"""

    period_label: str
    since: str
    until: str
    repos: list[RepoGitReport] = Field(default_factory=list)

    @property
    def total_commits(self) -> int:
        return sum(len(r.commits) for r in self.repos)

    @property
    def total_insertions(self) -> int:
        return sum(r.total_insertions for r in self.repos)

    @property
    def total_deletions(self) -> int:
        return sum(r.total_deletions for r in self.repos)

    def format_for_prompt(self, max_commits_display: int = 120) -> str:
        """将扫描结果格式化为紧凑、高信息密度的文本供提示词使用。"""
        if not self.repos:
            return "（未配置任何 Git 仓库）"

        lines: list[str] = [
            f"统计周期：{self.period_label}（{self.since} ~ {self.until}）",
            f"总计：{len(self.repos)} 个仓库，{self.total_commits} 条提交，"
            f"+{self.total_insertions} / -{self.total_deletions} 行变更",
            "",
        ]

        remaining_budget = max_commits_display
        for report in self.repos:
            source_tag = "远程" if report.source_type == "remote" else "本地"
            lines.append(f"### 仓库：{report.repo_name}（{source_tag}）")
            if report.warning and not report.commits:
                lines.append(f"- 注意：{report.warning}")
                lines.append("")
                continue

            if report.warning:
                lines.append(f"- 提示：{report.warning}")

            if not report.commits:
                lines.append("- 该周期内无符合条件的提交记录。")
                lines.append("")
                continue

            author_info = ", ".join(report.authors_used) if report.authors_used else "全部作者"
            change_info = (
                f"代码变更：+{report.total_insertions} / -{report.total_deletions}"
                if report.has_line_stats
                else "文件变动统计（远程轻量缓存模式）"
            )
            lines.append(
                f"- 提交数：{len(report.commits)} 条 | 作者过滤：{author_info} | {change_info}"
            )
            if report.top_modules:
                modules_str = ", ".join(f"{mod}({cnt}次)" for mod, cnt in report.top_modules[:8])
                lines.append(f"- 主要涉及模块/目录：{modules_str}")

            shown = 0
            for c in report.commits:
                if remaining_budget <= 0:
                    break
                date_part = c.committed_at[:10]
                stat_part = ""
                if c.insertions or c.deletions:
                    stat_part = f" [文件:{len(c.files)}, +{c.insertions}/-{c.deletions}]"
                elif c.files:
                    stat_part = f" [改动文件:{len(c.files)}]"
                lines.append(f"  - `{date_part}` `{c.short_hash}` {c.subject}{stat_part}")
                if c.body:
                    compact_body = " ".join(c.body.split())[:160]
                    lines.append(f"    说明：{compact_body}")
                shown += 1
                remaining_budget -= 1

            if shown < len(report.commits):
                lines.append(f"  - ...（其余 {len(report.commits) - shown} 条提交已省略）")
            lines.append("")

        return "\n".join(lines).strip()


# ============================================================
# 安全 Git 子进程执行与凭据注入工具
# ============================================================


def _base_utf8_env() -> dict[str, str]:
    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    if sys.platform == "darwin":
        # macOS（Darwin）无 C.UTF-8 locale，设置 en_US.UTF-8 避免 git/子进程报 setlocale 警告
        cur_locale = env.get("LC_ALL") or env.get("LANG") or ""
        env["LC_ALL"] = cur_locale if "UTF-8" in cur_locale.upper() else "en_US.UTF-8"
    else:
        env["LC_ALL"] = "C.UTF-8"
    return env


def _create_askpass_script(py_code: str, *, is_windows: bool | None = None) -> tuple[Path, dict[str, str]]:
    """生成跨平台临时 GIT_ASKPASS 脚本（Windows 用 .cmd，macOS/Linux 用可执行 .sh）。"""
    win = (os.name == "nt") if is_windows is None else is_windows
    extra_env: dict[str, str] = {}
    if win:
        # 通过环境变量传入 Python 路径，避免中文路径在 .cmd 脚本中受代码页影响
        extra_env["PERF_GIT_PYTHON"] = sys.executable
        with tempfile.NamedTemporaryFile(
            mode="w",
            suffix=".cmd",
            encoding="ascii",
            newline="\r\n",
            delete=False,
        ) as f:
            f.write(f'@echo off\n"%PERF_GIT_PYTHON%" -c "{py_code}" %*\n')
            script_path = Path(f.name)
    else:
        with tempfile.NamedTemporaryFile(
            mode="w",
            suffix=".sh",
            encoding="utf-8",
            newline="\n",
            delete=False,
        ) as f:
            f.write(f'#!/bin/sh\nexec {shlex.quote(sys.executable)} -c {shlex.quote(py_code)} "$@"\n')
            script_path = Path(f.name)
        try:
            os.chmod(script_path, 0o700)
        except OSError:
            pass
    return script_path, extra_env


@contextmanager
def _git_auth_context(
    username: str,
    password: str,
) -> Iterator[tuple[dict[str, str], list[str]]]:
    """当 .env 提供了 HTTPS 账号密码时，通过临时 GIT_ASKPASS 安全注入，绝不落盘到 .git/config。

    若未在 .env 配置账号密码，则不覆盖系统凭据机制（自动复用 Windows 凭据管理器 / macOS 钥匙串或 SSH Key）。
    """
    env = _base_utf8_env()
    extra_git_opts: list[str] = []

    if not username and not password:
        yield env, extra_git_opts
        return

    askpass_script: Path | None = None
    try:
        # 使用当前 Python 解释器作为 askpass 处理器，跨 Windows / macOS / Linux 稳定输出 UTF-8
        py_code = (
            "import os, sys; "
            "p = (sys.argv[1] if len(sys.argv) > 1 else '').lower(); "
            "print(os.environ.get('PERF_GIT_AUTH_USER', '') if 'user' in p else os.environ.get('PERF_GIT_AUTH_PASS', ''))"
        )
        askpass_script, script_env = _create_askpass_script(py_code)
        env.update(script_env)

        env["GIT_ASKPASS"] = str(askpass_script)
        env["GIT_TERMINAL_PROMPT"] = "0"
        env["GCM_INTERACTIVE"] = "never"
        env["PERF_GIT_AUTH_USER"] = username
        env["PERF_GIT_AUTH_PASS"] = password
        # 禁用系统 credential.helper，确保优先使用 .env 中的显式账号密码
        extra_git_opts.extend(["-c", "credential.helper="])
        yield env, extra_git_opts
    finally:
        if askpass_script is not None and askpass_script.exists():
            try:
                askpass_script.unlink()
            except OSError:
                pass


def _sanitize_error_text(text: str, password: str = "") -> str:
    """清理错误文本中可能出现的敏感密码。"""
    cleaned = text.strip()
    if password:
        cleaned = cleaned.replace(password, "***")
    return cleaned


def _run_git(
    args: list[str],
    *,
    repo_path: Path | None = None,
    timeout: int = 60,
    ssl_verify: bool = True,
    username: str = "",
    password: str = "",
) -> subprocess.CompletedProcess[str]:
    with _git_auth_context(username, password) as (env, auth_opts):
        cmd: list[str] = ["git"]
        if repo_path is not None:
            cmd.extend(["-C", str(repo_path)])
        cmd.extend(
            [
                "-c",
                "core.quotepath=false",
                "-c",
                "i18n.logOutputEncoding=utf-8",
            ]
        )
        if not ssl_verify:
            cmd.extend(["-c", "http.sslVerify=false"])
        cmd.extend(auth_opts)
        cmd.extend(args)

        return subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            env=env,
            check=False,
        )


def _is_git_repo(repo_path: Path) -> bool:
    if not repo_path.exists() or not repo_path.is_dir():
        return False
    res = _run_git(["rev-parse", "--git-dir"], repo_path=repo_path, timeout=15)
    return res.returncode == 0 and bool(res.stdout.strip())


def _is_blobless_promisor_repo(repo_path: Path) -> bool:
    res = _run_git(["config", "--get", "remote.origin.promisor"], repo_path=repo_path, timeout=10)
    return res.returncode == 0 and res.stdout.strip().lower() == "true"


def _has_any_commits(repo_path: Path) -> bool:
    res = _run_git(["rev-list", "-n", "1", "--all"], repo_path=repo_path, timeout=15)
    return res.returncode == 0 and bool(res.stdout.strip())


def _detect_local_authors(repo_path: Path) -> list[str]:
    authors: list[str] = []
    for key in ("user.name", "user.email"):
        res = _run_git(["config", "--get", key], repo_path=repo_path, timeout=10)
        val = res.stdout.strip()
        if res.returncode == 0 and val and val not in authors:
            authors.append(val)
    return authors


def _extract_module_name(file_path: str) -> str:
    cleaned = file_path.replace("\\", "/").strip()
    if " => " in cleaned:
        cleaned = cleaned.split(" => ")[-1].replace("}", "").replace("{", "")
    parts = [p for p in cleaned.split("/") if p]
    if len(parts) >= 2:
        return f"{parts[0]}/{parts[1]}"
    if parts:
        return parts[0]
    return "root"


def _discover_child_git_repos(root_dir: Path, max_depth: int, include_root: bool = False) -> list[Path]:
    """在父目录下自动发现子 Git 仓库（支持 .git 目录或子模块 .git 文件）。"""
    found: list[Path] = []
    seen: set[Path] = set()

    def _walk(current: Path, depth: int) -> None:
        if depth > max_depth:
            return
        try:
            entries = sorted(current.iterdir(), key=lambda p: p.name.lower())
        except OSError:
            return

        for entry in entries:
            if not entry.is_dir() or entry.is_symlink():
                continue
            if entry.name in _SKIP_DISCOVERY_DIRS:
                continue

            git_marker = entry / ".git"
            if git_marker.exists():
                resolved = entry.resolve()
                if resolved not in seen:
                    seen.add(resolved)
                    found.append(resolved)
                # 已命中子仓库时默认不再深入其内部，避免扫描到依赖目录
                continue

            if depth < max_depth:
                _walk(entry, depth + 1)

    if include_root and (root_dir / ".git").exists():
        resolved_root = root_dir.resolve()
        seen.add(resolved_root)
        found.append(resolved_root)

    _walk(root_dir, depth=1)
    return found


def _rmtree_force(path: Path) -> None:
    """Windows 安全删除目录（清除 Git 对象文件的只读属性）。"""
    if not path.exists():
        return

    def _onexc(func, target_path, _exc) -> None:
        try:
            os.chmod(target_path, stat.S_IWRITE)
            func(target_path)
        except OSError:
            pass

    shutil.rmtree(path, onexc=_onexc)


def _remote_cache_path(cache_root: Path, repo_cfg: RepoConfig) -> Path:
    base_name = repo_cfg.display_name()
    safe_slug = re.sub(r"[^A-Za-z0-9._-]+", "_", base_name).strip("._-") or "repo"
    url_hash = hashlib.sha1(repo_cfg.url.strip().encode("utf-8")).hexdigest()[:8]
    return cache_root / f"{safe_slug}_{url_hash}.git"


def _parse_git_log_output(
    raw_stdout: str,
    repo_name: str,
    stat_mode: str,
    project_name: str = "",
) -> list[CommitRecord]:
    """解析 git log 输出，同时兼容 --numstat（含增删行）与 --name-status（无 blob 轻量文件列表）。"""
    commits: list[CommitRecord] = []
    records = raw_stdout.split(_RECORD_SEP)
    for rec in records:
        chunk = rec.strip()
        if not chunk:
            continue
        lines = chunk.splitlines()
        header = lines[0]
        fields = header.split(_FIELD_SEP)
        if len(fields) < 5:
            continue

        short_hash = fields[0].strip()
        committed_at = fields[1].strip()
        author_name = fields[2].strip()
        author_email = fields[3].strip()
        subject = fields[4].strip()

        raw_rest = _FIELD_SEP.join(fields[5:]) if len(fields) > 5 else ""
        trailing_lines = lines[1:]
        body_lines: list[str] = [raw_rest] if raw_rest.strip() else []
        files: list[str] = []
        insertions = 0
        deletions = 0

        for line in trailing_lines:
            stripped = line.strip()
            if not stripped:
                continue

            if stat_mode == "numstat" and "\t" in line:
                parts = line.split("\t")
                if len(parts) >= 3 and (parts[0].isdigit() or parts[0] == "-") and (
                    parts[1].isdigit() or parts[1] == "-"
                ):
                    if parts[0].isdigit():
                        insertions += int(parts[0])
                    if parts[1].isdigit():
                        deletions += int(parts[1])
                    files.append(parts[2].strip())
                    continue

            if stat_mode == "name-status" and "\t" in line:
                parts = line.split("\t")
                if len(parts) >= 2 and _NAME_STATUS_RE.match(parts[0].strip()):
                    # 重命名格式如 R100\told\tnew，取最新文件路径
                    files.append(parts[-1].strip())
                    continue

            body_lines.append(stripped)

        commits.append(
            CommitRecord(
                repo_name=repo_name,
                project_name=project_name,
                short_hash=short_hash,
                committed_at=committed_at,
                author_name=author_name,
                author_email=author_email,
                subject=subject,
                body="\n".join(body_lines).strip(),
                files=files,
                insertions=insertions,
                deletions=deletions,
            )
        )
    return commits


class _ResolvedRepoTarget(BaseModel):
    """展开后的单个待扫描仓库目标（支持本地单仓、发现的子仓、远程缓存裸仓）。"""

    repo_name: str
    project_name: str = ""
    repo_path: Path | None = None
    source_type: str = "local"
    repo_location: str = ""
    cfg: RepoConfig
    warning: str = ""


class GitCollector:
    """多仓库 Git 提交记录采集器（本地单仓 / 多子仓父目录 / 远程仓库）。"""

    def __init__(self, config: AppConfig) -> None:
        self.config = config

    def collect_for_month(self, month: str) -> GitCollectionResult:
        """采集指定自然月（YYYY-MM）的所有已配置仓库提交记录。"""
        since, until = get_month_date_range(month)
        return self._collect_range(period_label=f"{month} 全月", since=since, until=until)

    def collect_for_date_range(
        self,
        start_date: date,
        end_date: date,
        *,
        period_label: str | None = None,
        max_commits_override: int | None = None,
        ignore_authors: bool = False,
        repo_filter: Callable[[RepoConfig], bool] | None = None,
        skip_fetch: bool = False,
    ) -> GitCollectionResult:
        """采集指定起止日期范围 [start_date, end_date] 内的全部提交记录（供每日工作日志使用）。"""
        since = f"{start_date.isoformat()} 00:00:00"
        until = f"{end_date.isoformat()} 23:59:59"
        label = period_label or f"{start_date.isoformat()} ~ {end_date.isoformat()}"
        return self._collect_range(
            period_label=label,
            since=since,
            until=until,
            max_commits_override=max_commits_override,
            ignore_authors=ignore_authors,
            repo_filter=repo_filter,
            skip_fetch=skip_fetch,
        )

    def collect_recent(self, days: int | None = None, end_date: date | None = None) -> GitCollectionResult:
        """采集最近 N 天的提交记录（用于下月目标规划参考）。"""
        lookback = days if days is not None else self.config.git.plan_lookback_days
        end = end_date or date.today()
        start = end - timedelta(days=lookback)
        since = f"{start.isoformat()} 00:00:00"
        until = f"{end.isoformat()} 23:59:59"
        return self._collect_range(period_label=f"近 {lookback} 天", since=since, until=until)

    def list_authors(self, month: str | None = None, days: int = 90) -> list[RepoAuthorsReport]:
        """列出所有已配置仓库在统计周期内的提交作者列表，方便核对 git.authors 过滤配置。"""
        if month:
            since, until = get_month_date_range(month)
        else:
            end = date.today()
            start = end - timedelta(days=days)
            since = f"{start.isoformat()} 00:00:00"
            until = f"{end.isoformat()} 23:59:59"

        reports: list[RepoAuthorsReport] = []
        for target in self._expand_all_targets():
            reports.append(self._list_authors_for_target(target, since=since, until=until))
        return reports

    def _collect_range(
        self,
        period_label: str,
        since: str,
        until: str,
        *,
        max_commits_override: int | None = None,
        ignore_authors: bool = False,
        repo_filter: Callable[[RepoConfig], bool] | None = None,
        skip_fetch: bool = False,
    ) -> GitCollectionResult:
        reports: list[RepoGitReport] = []
        for target in self._expand_all_targets(repo_filter=repo_filter):
            reports.append(
                self._collect_target(
                    target,
                    since=since,
                    until=until,
                    max_commits_override=max_commits_override,
                    ignore_authors=ignore_authors,
                    skip_fetch=skip_fetch,
                )
            )
        return GitCollectionResult(
            period_label=period_label,
            since=since,
            until=until,
            repos=reports,
        )

    def _expand_all_targets(
        self,
        *,
        repo_filter: Callable[[RepoConfig], bool] | None = None,
    ) -> list[_ResolvedRepoTarget]:
        targets: list[_ResolvedRepoTarget] = []
        for repo_cfg in self.config.git.repos:
            if repo_filter is not None and not repo_filter(repo_cfg):
                continue
            if repo_cfg.type == "remote":
                targets.append(self._prepare_remote_target(repo_cfg))
            else:
                targets.extend(self._expand_local_targets(repo_cfg))
        return targets

    def _expand_local_targets(self, repo_cfg: RepoConfig) -> list[_ResolvedRepoTarget]:
        resolved = self.config.resolve_path(repo_cfg.path)
        parent_name = repo_cfg.display_name(resolved)
        parent_project = repo_cfg.effective_project_name(resolved)

        if not resolved.exists() or not resolved.is_dir():
            return [
                _ResolvedRepoTarget(
                    repo_name=parent_name,
                    project_name=parent_project,
                    source_type="local",
                    repo_location=str(resolved),
                    cfg=repo_cfg,
                    warning=f"本地目录不存在：{resolved}",
                )
            ]

        is_repo = _is_git_repo(resolved)
        discover_mode = repo_cfg.discover_subrepos

        if discover_mode == "never":
            if not is_repo:
                return [
                    _ResolvedRepoTarget(
                        repo_name=parent_name,
                        project_name=parent_project,
                        source_type="local",
                        repo_location=str(resolved),
                        cfg=repo_cfg,
                        warning=f"路径不是有效的 Git 仓库：{resolved}",
                    )
                ]
            return [
                _ResolvedRepoTarget(
                    repo_name=parent_name,
                    project_name=parent_project,
                    repo_path=resolved,
                    source_type="local",
                    repo_location=str(resolved),
                    cfg=repo_cfg,
                )
            ]

        if discover_mode == "auto" and is_repo:
            return [
                _ResolvedRepoTarget(
                    repo_name=parent_name,
                    project_name=parent_project,
                    repo_path=resolved,
                    source_type="local",
                    repo_location=str(resolved),
                    cfg=repo_cfg,
                )
            ]

        # discover_mode == "always"，或 "auto" 且当前目录是多仓库父目录
        discovered = _discover_child_git_repos(
            resolved,
            max_depth=repo_cfg.max_depth,
            include_root=is_repo,
        )
        if not discovered:
            return [
                _ResolvedRepoTarget(
                    repo_name=parent_name,
                    project_name=parent_project,
                    source_type="local",
                    repo_location=str(resolved),
                    cfg=repo_cfg,
                    warning=f"目录 {resolved} 本身不是 Git 仓库，且在 {repo_cfg.max_depth} 层子目录内未发现任何子 Git 仓库",
                )
            ]

        results: list[_ResolvedRepoTarget] = []
        for sub_path in discovered:
            if sub_path == resolved:
                sub_name = parent_name
            else:
                rel = sub_path.relative_to(resolved).as_posix()
                sub_name = f"{parent_name}/{rel}"
            sub_project = (
                repo_cfg.project_name.strip()
                if repo_cfg.project_name.strip()
                else repo_cfg.effective_project_name(sub_path)
            )
            results.append(
                _ResolvedRepoTarget(
                    repo_name=sub_name,
                    project_name=sub_project,
                    repo_path=sub_path,
                    source_type="local",
                    repo_location=str(sub_path),
                    cfg=repo_cfg,
                )
            )
        return results

    def _prepare_remote_target(self, repo_cfg: RepoConfig) -> _ResolvedRepoTarget:
        display_name = repo_cfg.display_name()
        project_name = repo_cfg.effective_project_name()
        cache_root = self.config.git_cache_dir_path
        cache_root.mkdir(parents=True, exist_ok=True)
        cache_path = _remote_cache_path(cache_root, repo_cfg)
        username, password = self.config.get_git_credentials(repo_cfg.auth_env_prefix)

        if not _is_git_repo(cache_path):
            # 清理可能残留的不完整缓存目录
            if cache_path.exists():
                _rmtree_force(cache_path)
            # 优先使用 --bare --filter=blob:none（只拉 commit 与目录树，不拉大文件实体）
            clone_res = _run_git(
                ["clone", "--bare", "--filter=blob:none", repo_cfg.url.strip(), str(cache_path)],
                timeout=180,
                ssl_verify=repo_cfg.ssl_verify,
                username=username,
                password=password,
            )
            if clone_res.returncode != 0:
                if cache_path.exists():
                    _rmtree_force(cache_path)
                # 若旧版 Git 服务端不支持 partial clone，自动回退普通 --bare 克隆
                fallback_res = _run_git(
                    ["clone", "--bare", repo_cfg.url.strip(), str(cache_path)],
                    timeout=180,
                    ssl_verify=repo_cfg.ssl_verify,
                    username=username,
                    password=password,
                )
                if fallback_res.returncode != 0:
                    if cache_path.exists():
                        _rmtree_force(cache_path)
                    err_detail = _sanitize_error_text(
                        fallback_res.stderr or fallback_res.stdout or clone_res.stderr,
                        password=password,
                    )
                    return _ResolvedRepoTarget(
                        repo_name=display_name,
                        project_name=project_name,
                        source_type="remote",
                        repo_location=repo_cfg.url.strip(),
                        cfg=repo_cfg,
                        warning=f"远程仓库同步失败（请检查 URL 及 .env 账号密码）：{err_detail[:240]}",
                    )
            return _ResolvedRepoTarget(
                repo_name=display_name,
                project_name=project_name,
                repo_path=cache_path,
                source_type="remote",
                repo_location=repo_cfg.url.strip(),
                cfg=repo_cfg,
            )

        # 已有裸仓缓存：只读同步全部分支引用
        fetch_res = _run_git(
            ["fetch", "origin", "+refs/heads/*:refs/heads/*", "--prune"],
            repo_path=cache_path,
            timeout=120,
            ssl_verify=repo_cfg.ssl_verify,
            username=username,
            password=password,
        )
        fetch_warning = ""
        if fetch_res.returncode != 0:
            err_detail = _sanitize_error_text(fetch_res.stderr or fetch_res.stdout, password=password)
            fetch_warning = f"远程增量同步失败，已回退使用本地缓存日志：{err_detail[:180]}"

        return _ResolvedRepoTarget(
            repo_name=display_name,
            project_name=project_name,
            repo_path=cache_path,
            source_type="remote",
            repo_location=repo_cfg.url.strip(),
            cfg=repo_cfg,
            warning=fetch_warning,
        )

    def _maybe_fetch_local_repo(self, target: _ResolvedRepoTarget) -> str:
        """本地仓库开启 auto_fetch 时，仅执行只读 git fetch（绝不改动工作区和当前分支）。"""
        if target.source_type != "local" or not target.cfg.auto_fetch or target.repo_path is None:
            return ""
        username, password = self.config.get_git_credentials(target.cfg.auth_env_prefix)
        res = _run_git(
            ["fetch", "--all", "--prune"],
            repo_path=target.repo_path,
            timeout=90,
            ssl_verify=target.cfg.ssl_verify,
            username=username,
            password=password,
        )
        if res.returncode != 0:
            err = _sanitize_error_text(res.stderr or res.stdout, password=password)
            return f"auto_fetch 失败（仍继续扫描本地已有提交）：{err[:160]}"
        return ""

    def _build_ref_args(self, cfg: RepoConfig) -> list[str]:
        if cfg.branch.strip():
            return [cfg.branch.strip()]
        if cfg.scan_all_branches:
            return ["--all"]
        return []

    def _collect_target(
        self,
        target: _ResolvedRepoTarget,
        since: str,
        until: str,
        *,
        max_commits_override: int | None = None,
        ignore_authors: bool = False,
        skip_fetch: bool = False,
    ) -> RepoGitReport:
        if target.repo_path is None:
            return RepoGitReport(
                repo_name=target.repo_name,
                project_name=target.project_name,
                repo_path=target.repo_location,
                source_type=target.source_type,
                branch=target.cfg.branch,
                warning=target.warning,
            )

        warnings: list[str] = [target.warning] if target.warning else []
        if not skip_fetch:
            fetch_warn = self._maybe_fetch_local_repo(target)
            if fetch_warn:
                warnings.append(fetch_warn)

        if not _has_any_commits(target.repo_path):
            return RepoGitReport(
                repo_name=target.repo_name,
                project_name=target.project_name,
                repo_path=target.repo_location,
                source_type=target.source_type,
                branch=target.cfg.branch,
                warning="仓库尚无任何提交记录（空仓库）",
            )

        if ignore_authors:
            authors: list[str] = []
        else:
            authors = [a.strip() for a in self.config.git.authors if a.strip()]
            if not authors:
                authors = _detect_local_authors(target.repo_path)

        # 判断统计方式：本地仓/完整裸仓用 --numstat，远程无 blob 裸仓用 --name-status 避免触发网络懒拉取
        stat_mode = "none"
        has_line_stats = False
        if self.config.git.include_diff_stat:
            if target.source_type == "remote" and _is_blobless_promisor_repo(target.repo_path):
                stat_mode = "name-status"
                has_line_stats = False
            else:
                stat_mode = "numstat"
                has_line_stats = True

        max_commits = max_commits_override or self.config.git.max_commits_per_repo
        pretty_fmt = f"{_RECORD_SEP}%h{_FIELD_SEP}%ai{_FIELD_SEP}%an{_FIELD_SEP}%ae{_FIELD_SEP}%s{_FIELD_SEP}%b"
        args: list[str] = ["log", *self._build_ref_args(target.cfg)]
        args.extend(
            [
                f"--since={since}",
                f"--until={until}",
                f"--max-count={max_commits}",
                "--regexp-ignore-case",
                f"--format={pretty_fmt}",
            ]
        )
        if not target.cfg.include_merges:
            args.append("--no-merges")
        for author in authors:
            args.append(f"--author={author}")
        if stat_mode == "numstat":
            args.append("--numstat")
        elif stat_mode == "name-status":
            args.append("--name-status")

        authors_display = ["(全部成员)"] if ignore_authors else authors

        res = _run_git(args, repo_path=target.repo_path, timeout=60)
        if res.returncode != 0:
            warnings.append(f"git log 执行失败: {(res.stderr or res.stdout).strip()[:200]}")
            return RepoGitReport(
                repo_name=target.repo_name,
                project_name=target.project_name,
                repo_path=target.repo_location,
                source_type=target.source_type,
                branch=target.cfg.branch or ("--all" if target.cfg.scan_all_branches else "HEAD"),
                authors_used=authors_display,
                warning="；".join(warnings),
            )

        commits = _parse_git_log_output(
            res.stdout,
            repo_name=target.repo_name,
            stat_mode=stat_mode,
            project_name=target.project_name,
        )

        module_counter: Counter[str] = Counter()
        total_ins = 0
        total_del = 0
        for c in commits:
            total_ins += c.insertions
            total_del += c.deletions
            touched_modules = {_extract_module_name(f) for f in c.files}
            for mod in touched_modules:
                module_counter[mod] += 1

        return RepoGitReport(
            repo_name=target.repo_name,
            project_name=target.project_name,
            repo_path=target.repo_location,
            source_type=target.source_type,
            branch=target.cfg.branch or ("--all" if target.cfg.scan_all_branches else "HEAD"),
            authors_used=authors_display,
            commits=commits,
            top_modules=module_counter.most_common(10),
            total_insertions=total_ins,
            total_deletions=total_del,
            has_line_stats=has_line_stats,
            warning="；".join(warnings),
        )

    def _list_authors_for_target(
        self,
        target: _ResolvedRepoTarget,
        *,
        since: str,
        until: str,
    ) -> RepoAuthorsReport:
        if target.repo_path is None:
            return RepoAuthorsReport(
                repo_name=target.repo_name,
                source_type=target.source_type,
                repo_location=target.repo_location,
                warning=target.warning,
            )

        if not _has_any_commits(target.repo_path):
            return RepoAuthorsReport(
                repo_name=target.repo_name,
                source_type=target.source_type,
                repo_location=target.repo_location,
                warning="仓库尚无提交记录",
            )

        authors_filter = [a.strip() for a in self.config.git.authors if a.strip()]
        if not authors_filter:
            authors_filter = _detect_local_authors(target.repo_path)

        args = [
            "log",
            *self._build_ref_args(target.cfg),
            f"--since={since}",
            f"--until={until}",
            "--no-merges",
            f"--format=%an{_FIELD_SEP}%ae",
        ]
        res = _run_git(args, repo_path=target.repo_path, timeout=45)
        if res.returncode != 0:
            return RepoAuthorsReport(
                repo_name=target.repo_name,
                source_type=target.source_type,
                repo_location=target.repo_location,
                authors_filter=authors_filter,
                warning=f"读取作者列表失败: {(res.stderr or res.stdout).strip()[:160]}",
            )

        counts: Counter[tuple[str, str]] = Counter()
        for line in res.stdout.splitlines():
            if _FIELD_SEP not in line:
                continue
            name, email = line.split(_FIELD_SEP, 1)
            counts[(name.strip(), email.strip())] += 1

        lower_filters = [f.lower() for f in authors_filter]
        author_stats: list[AuthorStat] = []
        for (name, email), cnt in counts.most_common():
            combined = f"{name} <{email}>".lower()
            matched = any(flt in combined for flt in lower_filters) if lower_filters else True
            author_stats.append(
                AuthorStat(
                    author_name=name,
                    author_email=email,
                    commit_count=cnt,
                    matched_by_filter=matched,
                )
            )

        return RepoAuthorsReport(
            repo_name=target.repo_name,
            source_type=target.source_type,
            repo_location=target.repo_location,
            authors_filter=authors_filter,
            authors=author_stats,
            warning=target.warning,
        )
