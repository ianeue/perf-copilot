"""终端实时任务清单交互组件（基于 Rich Live + Spinner）。

在扫描 Git、拉取接口、调用本地 AI CLI（含多批次生成）与导出文件期间，
以实时刷新的 checklist 展示全部步骤状态：
- 已完成：绿色 ✓ + 摘要 + 耗时
- 进行中：青色动态 Spinner + 高亮标题 + 实时已耗时
- 待执行：灰色 ○
- 已跳过：灰色 –
- 失败：红色 ✗
"""

from __future__ import annotations

import time
from dataclasses import dataclass
from typing import Literal

from rich.console import Console, RenderableType
from rich.live import Live
from rich.panel import Panel
from rich.spinner import Spinner
from rich.table import Table
from rich.text import Text

StepStatus = Literal["pending", "in_progress", "done", "skipped", "failed"]


@dataclass
class ChecklistStep:
    key: str
    title: str
    status: StepStatus = "pending"
    detail: str = ""
    started_at: float | None = None
    elapsed_seconds: float | None = None


class TaskChecklist:
    """支持上下文管理器与动态插步的实时任务清单面板。"""

    def __init__(
        self,
        console: Console,
        *,
        title: str,
        steps: list[tuple[str, str]],
        border_style: str = "cyan",
    ) -> None:
        self.console = console
        self.title = title
        self.border_style = border_style
        self.steps: list[ChecklistStep] = [ChecklistStep(key=k, title=t) for k, t in steps]
        self._spinner = Spinner("dots", style="bold cyan")
        self._live: Live | None = None

    def _find(self, key: str) -> ChecklistStep | None:
        for st in self.steps:
            if st.key == key:
                return st
        return None

    def start(self, key: str, *, title: str | None = None, detail: str = "") -> None:
        st = self._find(key)
        if st is None:
            return
        if title is not None:
            st.title = title
        st.status = "in_progress"
        st.detail = detail
        st.started_at = time.monotonic()
        st.elapsed_seconds = None
        self.refresh()

    def complete(self, key: str, *, detail: str = "", title: str | None = None) -> None:
        st = self._find(key)
        if st is None:
            return
        if title is not None:
            st.title = title
        st.status = "done"
        if detail:
            st.detail = detail
        if st.started_at is not None:
            st.elapsed_seconds = max(0.0, time.monotonic() - st.started_at)
        self.refresh()

    def skip(self, key: str, *, detail: str = "") -> None:
        st = self._find(key)
        if st is None:
            return
        st.status = "skipped"
        st.detail = detail
        self.refresh()

    def fail(self, key: str, *, detail: str = "") -> None:
        st = self._find(key)
        if st is None:
            return
        st.status = "failed"
        if detail:
            st.detail = detail
        if st.started_at is not None:
            st.elapsed_seconds = max(0.0, time.monotonic() - st.started_at)
        self.refresh()

    def replace_step(self, key: str, new_steps: list[tuple[str, str]]) -> None:
        """将一个占位步骤替换为 1 个或多个具体子步骤（例如动态展开多批次 AI 任务）。"""
        for idx, st in enumerate(self.steps):
            if st.key == key:
                replacements = [ChecklistStep(key=k, title=t) for k, t in new_steps]
                self.steps[idx : idx + 1] = replacements
                self.refresh()
                return

    def _render_panel(self) -> Panel:
        grid = Table.grid(expand=True, padding=(0, 1))
        grid.add_column("icon", width=2, no_wrap=True)
        grid.add_column("label", ratio=1)
        grid.add_column("time", justify="right", width=7, no_wrap=True)

        now = time.monotonic()
        done_cnt = sum(1 for s in self.steps if s.status in ("done", "skipped"))
        total_cnt = len(self.steps)

        for st in self.steps:
            detail_part = f"（{st.detail}）" if st.detail else ""
            if st.status == "done":
                icon: RenderableType = Text("✓", style="bold green")
                label = Text()
                label.append(st.title, style="white")
                if detail_part:
                    label.append(detail_part, style="dim green")
                elapsed = f"{st.elapsed_seconds:.1f}s" if st.elapsed_seconds is not None else ""
                time_txt = Text(elapsed, style="dim")
            elif st.status == "in_progress":
                icon = self._spinner
                label = Text()
                label.append(st.title, style="bold cyan")
                if detail_part:
                    label.append(detail_part, style="cyan")
                running_s = (now - st.started_at) if st.started_at is not None else 0.0
                time_txt = Text(f"{running_s:.1f}s", style="cyan")
            elif st.status == "skipped":
                icon = Text("–", style="dim")
                label = Text(f"{st.title}{detail_part}", style="dim")
                time_txt = Text("", style="dim")
            elif st.status == "failed":
                icon = Text("✗", style="bold red")
                label = Text()
                label.append(st.title, style="bold red")
                if detail_part:
                    label.append(detail_part, style="red")
                elapsed = f"{st.elapsed_seconds:.1f}s" if st.elapsed_seconds is not None else ""
                time_txt = Text(elapsed, style="red")
            else:
                icon = Text("○", style="dim")
                label = Text(f"{st.title}{detail_part}", style="dim")
                time_txt = Text("", style="dim")

            grid.add_row(icon, label, time_txt)

        header = f"[bold]{self.title}[/bold] [dim]({done_cnt}/{total_cnt})[/dim]"
        return Panel(grid, title=header, border_style=self.border_style, padding=(0, 1))

    def __rich__(self) -> Panel:
        return self._render_panel()

    def refresh(self) -> None:
        if self._live is not None:
            self._live.update(self, refresh=True)

    def __enter__(self) -> "TaskChecklist":
        self._live = Live(
            self,
            console=self.console,
            refresh_per_second=8,
            transient=False,
        )
        self._live.__enter__()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        if exc_type is not None:
            for st in self.steps:
                if st.status == "in_progress":
                    st.status = "failed"
                    if st.started_at is not None:
                        st.elapsed_seconds = max(0.0, time.monotonic() - st.started_at)
                    break
            self.refresh()
        if self._live is not None:
            self._live.__exit__(exc_type, exc_val, exc_tb)
            self._live = None
            self.console.print()
