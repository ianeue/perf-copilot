"""perf-copilot 核心模块单元测试与安全红线验证。"""

from __future__ import annotations

import json
import subprocess
from pathlib import Path
from types import SimpleNamespace

import pytest
from pydantic import ValidationError
from rich.console import Console

from src.agy_runner import AgyRunner, AgyRunnerError, extract_json_payload
from src.api_client import (
    ApiClientError,
    MockPerfApiClient,
    PlanDraft,
    RealPerfApiClient,
    ReviewDraft,
    UnsafeEndpointError,
    assert_safe_draft_endpoint,
)
from src.config import (
    AgyConfig,
    EndpointConfig,
    GitConfig,
    RepoConfig,
    get_next_month,
    get_prev_month,
    load_config,
    validate_month_str,
)
from src.git_collector import GitCollector
from src.main import run_plan_flow, run_review_flow
from src.prompt_builder import build_plan_prompt, build_review_prompt


# ============================================================
# 1. Config & Month Utilities
# ============================================================


def test_month_helpers() -> None:
    assert validate_month_str("2026-12") == "2026-12"
    assert get_next_month("2026-12") == "2027-01"
    assert get_next_month("2026-06") == "2026-07"
    assert get_prev_month("2026-01") == "2025-12"

    with pytest.raises(ValueError):
        validate_month_str("2026-13")
    with pytest.raises(ValueError):
        validate_month_str("2026/12")


def test_load_project_config_and_env(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    # 清理潜在环境变量干扰
    for key in (
        "PERF_API_BASE_URL",
        "PERF_API_TOKEN",
        "PERF_API_COOKIE",
        "PERF_API_EXTRA_HEADERS_JSON",
    ):
        monkeypatch.delenv(key, raising=False)

    cfg_file = tmp_path / "config.yaml"
    cfg_file.write_text(
        "mode: mock\napi:\n  base_url: https://default.internal\n",
        encoding="utf-8",
    )
    env_file = tmp_path / ".env"
    env_file.write_text(
        'PERF_API_BASE_URL=https://override.internal\n'
        'PERF_API_TOKEN=secret_tok_123\n'
        'PERF_API_COOKIE=sid=abc\n'
        'PERF_API_EXTRA_HEADERS_JSON={"X-Tenant": "t1"}\n',
        encoding="utf-8",
    )

    cfg = load_config(cfg_file)
    assert cfg.mode == "mock"
    assert cfg.effective_api_base_url == "https://override.internal"
    assert cfg.secrets.has_credentials() is True
    headers = cfg.secrets.build_headers()
    assert headers["Authorization"] == "Bearer secret_tok_123"
    assert headers["Cookie"] == "sid=abc"
    assert headers["X-Tenant"] == "t1"


def test_config_example_preconfigures_company_endpoints_and_headers(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """同事拉取仓库后，仅在 .env 填自己的 PERF_API_TOKEN 即可复用所有预置接口路径与公共头。"""
    for key in (
        "PERF_API_BASE_URL",
        "PERF_API_TOKEN",
        "PERF_API_TOKEN_HEADER",
        "PERF_API_TOKEN_PREFIX",
        "PERF_API_COOKIE",
        "PERF_API_EXTRA_HEADERS_JSON",
    ):
        monkeypatch.delenv(key, raising=False)

    example_src = Path(__file__).resolve().parent.parent / "config.example.yaml"
    (tmp_path / "config.example.yaml").write_text(example_src.read_text(encoding="utf-8"), encoding="utf-8")
    (tmp_path / ".env").write_text("PERF_API_TOKEN=colleague_tok_xyz\n", encoding="utf-8")

    # 首次运行时自动从 config.example.yaml 初始化 config.yaml
    cfg = load_config(tmp_path / "config.yaml")
    assert cfg.effective_api_base_url == "https://miniapi.seamaty.net"
    assert cfg.api.endpoints.list_forms.method == "POST"
    assert "SearchOwnAchievementsList" in cfg.api.endpoints.list_forms.path
    assert "SeeAchDetails?achid={form_id}" in cfg.api.endpoints.get_form_detail.path
    assert "AddPerformancePlanning" in cfg.api.endpoints.save_plan_draft.path

    headers = cfg.secrets.build_headers()
    assert headers["token"] == "colleague_tok_xyz"
    assert "Authorization" not in headers
    assert headers["IsAchWx"] == "true"
    assert headers["xweb_xhr"] == "1"
    assert "servicewechat.com" in headers["Referer"]


# ============================================================
# 2. Git Collector (Chinese UTF-8 commits & filenames)
# ============================================================


def _git(repo: Path, *args: str, env_extra: dict[str, str] | None = None) -> None:
    import os

    env = os.environ.copy()
    if env_extra:
        env.update(env_extra)
    subprocess.run(
        ["git", "-C", str(repo), *args],
        check=True,
        capture_output=True,
        text=True,
        encoding="utf-8",
        env=env,
    )


def test_git_collector_utf8_and_month_filter(tmp_path: Path) -> None:
    repo = tmp_path / "demo-repo"
    repo.mkdir()
    _git(repo, "init")
    _git(repo, "config", "user.name", "张三")
    _git(repo, "config", "user.email", "zhangsan@example.com")

    sub_dir = repo / "核心模块"
    sub_dir.mkdir()
    target_file = sub_dir / "告警引擎.py"
    target_file.write_text("print('你好世界')\n", encoding="utf-8")
    _git(repo, "add", ".")
    _git(
        repo,
        "commit",
        "-m",
        "feat: 完成设备告警分级引擎二期开发",
        "-m",
        "支持高并发上报并优化延迟至 150ms 以内",
        env_extra={
            "GIT_AUTHOR_DATE": "2026-12-15T10:30:00+08:00",
            "GIT_COMMITTER_DATE": "2026-12-15T10:30:00+08:00",
        },
    )

    cfg = load_config(Path(__file__).resolve().parent.parent / "config.yaml")
    cfg.git = GitConfig(
        repos=[
            RepoConfig(path=str(repo), name="示例后端"),
            RepoConfig(path=str(tmp_path / "missing-repo"), name="不存在的仓库"),
        ],
        authors=["张三"],
        include_diff_stat=True,
    )

    result = GitCollector(cfg).collect_for_month("2026-12")
    assert result.total_commits == 1
    assert len(result.repos) == 2
    ok_report = result.repos[0]
    assert ok_report.repo_name == "示例后端"
    assert ok_report.commits[0].subject == "feat: 完成设备告警分级引擎二期开发"
    assert "告警引擎.py" in ok_report.commits[0].files[0]
    assert ok_report.total_insertions == 1

    missing_report = result.repos[1]
    assert missing_report.warning != ""

    prompt_text = result.format_for_prompt()
    assert "完成设备告警分级引擎二期开发" in prompt_text
    assert "示例后端" in prompt_text


# ============================================================
# 3. API Client & Security Guardrails
# ============================================================


def test_security_guardrails_block_forbidden_endpoints_and_unconfirmed_writes(tmp_path: Path) -> None:
    cfg = load_config(Path(__file__).resolve().parent.parent / "config.yaml")
    cfg.output.dir = str(tmp_path / "output")
    client = MockPerfApiClient(cfg)

    review_draft = ReviewDraft(
        month="2026-12",
        form_id="PERF-2026-12-001",
        summary="本月按期完成核心交付。",
        items=[
            {
                "item_id": "GOAL-12-01",
                "title": "完成设备数据采集与告警链路二期开发上线",
                "weight": 100,
                "completion_rate": "100%",
                "actual_result": "按期上线且无故障。",
                "evidence": ["commit abc123"],
                "self_score": 92,
                "self_comment": "达标交付。",
            }
        ],
    )

    # 1) 未确认（confirmed=False）必须拦截
    with pytest.raises(PermissionError):
        client.save_review_draft(review_draft, confirmed=False)

    # 2) 配置了疑似正式提交/审批接口路径必须触发 UnsafeEndpointError
    for bad_path in (
        "/api/perf/review/submit",
        "/api/perf/approve",
        "/api/perf/Approval/start",
        "/api/perf/confirm",
    ):
        with pytest.raises(UnsafeEndpointError):
            assert_safe_draft_endpoint(
                EndpointConfig(method="POST", path=bad_path),
                cfg.api.forbidden_path_keywords,
            )

    cfg.api.endpoints.save_review_draft = EndpointConfig(method="POST", path="/api/perf/review/submit")
    with pytest.raises(UnsafeEndpointError):
        client.save_review_draft(review_draft, confirmed=True)


def test_real_client_requires_credentials() -> None:
    cfg = load_config(Path(__file__).resolve().parent.parent / "config.yaml")
    cfg.secrets.token = ""
    cfg.secrets.cookie = ""
    real_client = RealPerfApiClient(cfg)
    with pytest.raises(ApiClientError, match="缺少鉴权凭证"):
        real_client.list_forms()


def test_plan_draft_weight_sum_must_equal_100() -> None:
    with pytest.raises(ValidationError, match="权重总和必须等于 100"):
        PlanDraft(
            month="2027-01",
            reference_month="2026-12",
            summary="下月计划",
            items=[
                {
                    "category": "核心交付",
                    "title": "目标一",
                    "description": "完成开发",
                    "target_metric": "按期上线",
                    "weight": 50,
                    "planned_deadline": "2027-01-20",
                },
                {
                    "category": "质量",
                    "title": "目标二",
                    "description": "补充单测",
                    "target_metric": "覆盖率80%",
                    "weight": 30,
                    "planned_deadline": "2027-01-28",
                },
            ],
        )


# ============================================================
# 4. agy_runner JSON Extraction & Retry
# ============================================================


def test_extract_json_payload_variants() -> None:
    # 纯 JSON
    assert extract_json_payload('{"month": "2026-12", "items": []}')["month"] == "2026-12"

    # Markdown 代码块 + ANSI 控制符
    fenced = "\x1b[32m以下是结果：\x1b[0m\n```json\n{\"month\": \"2026-12\", \"summary\": \"ok\"}\n```\n祝顺利！"
    assert extract_json_payload(fenced, expected_keys={"month"})["summary"] == "ok"

    # CLI JSON envelope 包装（含 structured_output）
    wrapped = json.dumps({"status": "ok", "result": '```json\n{"month": "2027-01", "summary": "plan"}\n```'})
    assert extract_json_payload(wrapped, expected_keys={"month"})["month"] == "2027-01"
    structured = json.dumps({"status": "SUCCESS", "structured_output": {"month": "2027-01", "summary": "ok"}})
    assert extract_json_payload(structured, expected_keys={"month"})["summary"] == "ok"

    # agy --output-format stream-json NDJSON 事件流
    ndjson_stream = "\n".join(
        [
            json.dumps({"event": "init", "conversation_id": "cid-1"}),
            json.dumps({"event": "step_update", "step_update": {"step_index": 1, "text_delta": '{"month": "old"}'}}),
            json.dumps(
                {
                    "event": "result",
                    "result": {
                        "status": "SUCCESS",
                        "response": '{"month": "2027-01", "summary": "final"}',
                        "structured_output": {"month": "2027-01", "summary": "final_structured"},
                    },
                }
            ),
        ]
    )
    assert extract_json_payload(ndjson_stream, expected_keys={"month"})["summary"] == "final_structured"

    # stream-json 返回错误状态时应显式报错
    err_stream = "\n".join(
        [
            json.dumps({"event": "init", "conversation_id": "cid-2"}),
            json.dumps({"event": "result", "result": {"status": "ERROR", "error": "quota exceeded"}}),
        ]
    )
    with pytest.raises(ValueError, match="quota exceeded"):
        extract_json_payload(err_stream, expected_keys={"month"})


def test_agy_runner_build_command_upgrades_legacy_p_to_stream_json(tmp_path: Path) -> None:
    """确保旧配置中的 -p / -p=<占位句> 自动升级为 stream-json，避免 agy CLI 忽略 stdin。"""
    schema_path = tmp_path / "schema.json"
    schema_path.write_text("{}", encoding="utf-8")
    runner = AgyRunner(
        AgyConfig(
            args_template=[
                "-p=请严格按照 stdin 执行",
                "--output-format",
                "json",
                "--disable-slash-commands",
                "--mode",
                "plan",
            ],
            use_json_schema=True,
            timeout_seconds=120,
        )
    )
    cmd, stdin_payload = runner._build_command("agy", "完整提示词", schema_file=schema_path, prompt_file=None)
    assert stdin_payload is not None
    parsed_stdin = json.loads(stdin_payload)
    assert parsed_stdin == {"event": "user", "message": {"content": "完整提示词"}}
    assert not any(a == "-p" or a.startswith("-p=") for a in cmd)
    assert "--mode" not in cmd
    in_idx = cmd.index("--input-format")
    assert cmd[in_idx + 1] == "stream-json"
    out_idx = cmd.index("--output-format")
    assert cmd[out_idx + 1] == "stream-json"
    assert "--json-schema" in cmd
    assert "--print-timeout" in cmd and "120s" in cmd


def test_agy_runner_auto_repair_retry(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    calls = {"count": 0}
    valid_plan = {
        "month": "2027-01",
        "reference_month": "2026-12",
        "summary": "聚焦三期交付与性能优化",
        "items": [
            {
                "category": "核心业务交付",
                "title": "完成三期核心能力上线",
                "description": "完成接口与联调",
                "target_metric": "1月25日前全量上线",
                "weight": 60,
                "planned_deadline": "2027-01-25",
            },
            {
                "category": "工程质量",
                "title": "自动化回归覆盖提升",
                "description": "完善核心接口回归测试",
                "target_metric": "核心模块覆盖率 >= 80%",
                "weight": 40,
                "planned_deadline": "2027-01-28",
            },
        ],
    }

    def fake_invoke(self: AgyRunner, prompt: str, schema_dict=None) -> str:
        calls["count"] += 1
        if calls["count"] == 1:
            # 第一次故意返回权重之和不为 100 的非法 JSON
            bad = dict(valid_plan)
            bad["items"] = [valid_plan["items"][0]]  # weight=60 != 100
            return json.dumps(bad, ensure_ascii=False)
        return json.dumps(valid_plan, ensure_ascii=False)

    monkeypatch.setattr(AgyRunner, "_invoke_once", fake_invoke)
    runner = AgyRunner(AgyConfig(max_retries=2), log_dir=tmp_path / "logs")
    draft = runner.generate_structured("test prompt", PlanDraft)
    assert calls["count"] == 2
    assert draft.month == "2027-01"
    assert sum(i.weight for i in draft.items) == 100

    # 重试耗尽应抛出 AgyRunnerError
    monkeypatch.setattr(AgyRunner, "_invoke_once", lambda self, p, schema_dict=None: "not json at all")
    runner_fail = AgyRunner(AgyConfig(max_retries=1), log_dir=tmp_path / "logs")
    with pytest.raises(AgyRunnerError):
        runner_fail.generate_structured("test prompt", PlanDraft)


# ============================================================
# 5. End-to-End Dry-Run & Confirmation Flow
# ============================================================


def test_end_to_end_review_and_plan_flows(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    cfg = load_config(Path(__file__).resolve().parent.parent / "config.yaml")
    cfg.output.dir = str(tmp_path / "output")
    client = MockPerfApiClient(cfg)
    console = Console(record=True)

    sample_review = ReviewDraft(
        month="2026-12",
        form_id="PERF-2026-12-001",
        summary="本月顺利推进采集二期与慢 SQL 优化，整体达成预期。",
        items=[
            {
                "item_id": "GOAL-12-01",
                "title": "完成设备数据采集与告警链路二期开发上线",
                "weight": 40,
                "completion_rate": "100%",
                "actual_result": "完成告警分级引擎与看板联调上线，无 P0/P1 故障。",
                "evidence": ["notes.md 架构评审记录"],
                "self_score": 94,
                "self_comment": "按期高质量交付。",
            },
            {
                "item_id": "GOAL-12-02",
                "title": "历史工单查询慢 SQL 治理与缓存重构",
                "weight": 30,
                "completion_rate": "100%",
                "actual_result": "完成核心慢查询治理，列表查询耗时明显下降。",
                "evidence": ["慢 SQL 治理记录"],
                "self_score": 90,
                "self_comment": "效果符合预期。",
            },
            {
                "item_id": "GOAL-12-03",
                "title": "提升核心模块单元测试覆盖率并完善开发规范",
                "weight": 30,
                "completion_rate": "95%",
                "actual_result": "补充自动化单元测试并参与 6 次核心 PR Review。",
                "evidence": ["notes.md Code Review 记录"],
                "self_score": 88,
                "self_comment": "覆盖率基本达标，持续完善中。",
            },
        ],
        highlights=["保障线上零 P0/P1 故障"],
        risks_and_improvements=["第三方联调顺延至下月初收尾"],
    )

    sample_plan = PlanDraft(
        month="2027-01",
        reference_month="2026-12",
        summary="聚焦二期收尾验收、自动化回归覆盖提升与慢查询持续治理。",
        items=[
            {
                "category": "核心业务交付",
                "title": "完成第三方联调收尾与二期全量验收",
                "description": "完成顺延联调项并保障核心链路稳定运行。",
                "target_metric": "1月15日前完成验收，核心链路可用性 >= 99.95%",
                "weight": 40,
                "planned_deadline": "2027-01-15",
            },
            {
                "category": "技术架构与性能优化",
                "title": "推进历史慢查询二阶段治理",
                "description": "优化剩余长尾慢 SQL 与索引策略。",
                "target_metric": "核心列表接口 P95 耗时再降 30%",
                "weight": 30,
                "planned_deadline": "2027-01-24",
            },
            {
                "category": "工程质量与团队协作",
                "title": "推进自动化回归测试覆盖率提升",
                "description": "补齐核心链路集成测试并接入 CI。",
                "target_metric": "自动化回归覆盖率 >= 80%",
                "weight": 30,
                "planned_deadline": "2027-01-29",
            },
        ],
    )

    class StubRunner(AgyRunner):
        def generate_structured(self, prompt: str, model_cls):
            assert prompt.strip() != ""
            if model_cls is ReviewDraft:
                return sample_review
            return sample_plan

    stub = StubRunner(cfg.agy)

    # 1) Dry-run：生成本地文件，不产生 mock_api_saved_*.json
    run_review_flow(cfg, client, console, month="2026-12", dry_run=True, agy_runner=stub)
    rev_dir = tmp_path / "output" / "2026-12"
    assert (rev_dir / "review_draft.json").is_file()
    assert (rev_dir / "review_preview.md").is_file()
    assert (rev_dir / "preview.md").is_file()
    assert not (rev_dir / "mock_api_saved_review_draft.json").exists()

    # 2) 非 Dry-run 且用户输入 n：取消保存草稿
    monkeypatch.setattr(console, "input", lambda *a, **kw: "n")
    run_plan_flow(cfg, client, console, base_month="2026-12", dry_run=False, current_review=sample_review, agy_runner=stub)
    plan_dir = tmp_path / "output" / "2027-01"
    assert (plan_dir / "plan_draft.json").is_file()
    assert (plan_dir / "preview.md").is_file()
    assert not (plan_dir / "mock_api_saved_plan_draft.json").exists()

    # 3) 非 Dry-run 且用户输入 y：执行 mock 保存草稿
    monkeypatch.setattr(console, "input", lambda *a, **kw: "y")
    run_plan_flow(cfg, client, console, base_month="2026-12", dry_run=False, current_review=sample_review, agy_runner=stub)
    assert (plan_dir / "mock_api_saved_plan_draft.json").is_file()

    # 4) 验证 Prompt Builder 正常组装
    form = client.get_form_by_month("2026-12")
    assert form is not None
    git_res = GitCollector(cfg).collect_for_month("2026-12")
    rev_prompt = build_review_prompt(form, git_res, "额外备注测试")
    assert "GOAL-12-01" in rev_prompt and "额外备注测试" in rev_prompt
    plan_prompt = build_plan_prompt(form, "2027-01", git_res, "下月重点方向", current_review=sample_review)
    assert "2027-01" in plan_prompt and "下月重点方向" in plan_prompt


# ============================================================
# 6. Multi-Person Filtering, Subrepo Discovery & Remote Mirror
# ============================================================


def test_multi_person_multi_branch_and_list_authors(tmp_path: Path) -> None:
    repo = tmp_path / "team-repo"
    repo.mkdir()
    _git(repo, "init")
    _git(repo, "config", "user.name", "张三")
    _git(repo, "config", "user.email", "zhangsan@company.com")

    # 1) 本人在主分支的提交
    (repo / "a.py").write_text("x = 1\n", encoding="utf-8")
    _git(repo, "add", ".")
    _git(
        repo,
        "commit",
        "-m",
        "feat: 本人主分支开发",
        env_extra={
            "GIT_AUTHOR_DATE": "2026-12-05T10:00:00+08:00",
            "GIT_COMMITTER_DATE": "2026-12-05T10:00:00+08:00",
        },
    )

    # 2) 同事的提交（必须被过滤掉）
    (repo / "teammate.py").write_text("y = 2\n", encoding="utf-8")
    _git(repo, "add", ".")
    _git(
        repo,
        "commit",
        "-m",
        "feat: 同事李四的功能开发",
        env_extra={
            "GIT_AUTHOR_NAME": "李四",
            "GIT_AUTHOR_EMAIL": "lisi@company.com",
            "GIT_AUTHOR_DATE": "2026-12-08T11:00:00+08:00",
            "GIT_COMMITTER_DATE": "2026-12-08T11:00:00+08:00",
        },
    )

    # 3) 本人在另一个 feature 分支上的提交（切回原分支后，scan_all_branches=True 仍应扫到）
    default_branch = subprocess.run(
        ["git", "-C", str(repo), "rev-parse", "--abbrev-ref", "HEAD"],
        check=True,
        capture_output=True,
        text=True,
    ).stdout.strip()
    _git(repo, "checkout", "-b", "feature/d1-upgrade")
    (repo / "feature.py").write_text("z = 3\n", encoding="utf-8")
    _git(repo, "add", ".")
    _git(
        repo,
        "commit",
        "-m",
        "feat: 本人在 feature 分支的提交",
        env_extra={
            "GIT_AUTHOR_DATE": "2026-12-12T15:00:00+08:00",
            "GIT_COMMITTER_DATE": "2026-12-12T15:00:00+08:00",
        },
    )
    _git(repo, "checkout", default_branch)

    cfg = load_config(Path(__file__).resolve().parent.parent / "config.yaml")
    cfg.git = GitConfig(
        repos=[RepoConfig(type="local", path=str(repo), name="多人协作仓库", scan_all_branches=True)],
        authors=["zhangsan@company.com"],
    )

    collector = GitCollector(cfg)
    result = collector.collect_for_month("2026-12")
    subjects = [c.subject for c in result.repos[0].commits]
    assert len(subjects) == 2
    assert "feat: 本人主分支开发" in subjects
    assert "feat: 本人在 feature 分支的提交" in subjects
    assert all("李四" not in s for s in subjects)

    # 核对 --list-authors 报告能准确区分命中与排除
    author_reports = collector.list_authors(month="2026-12")
    assert len(author_reports) == 1
    by_name = {a.author_name: a for a in author_reports[0].authors}
    assert by_name["张三"].matched_by_filter is True
    assert by_name["张三"].commit_count == 2
    assert by_name["李四"].matched_by_filter is False
    assert by_name["李四"].commit_count == 1


def test_discover_multiple_subrepos_under_parent_dir(tmp_path: Path) -> None:
    workspace = tmp_path / "MES-Workspace"
    workspace.mkdir()

    for sub_name, msg in (("service-a", "feat: 服务A接口开发"), ("service-b", "fix: 服务B性能优化")):
        sub = workspace / sub_name
        sub.mkdir()
        _git(sub, "init")
        _git(sub, "config", "user.name", "张三")
        _git(sub, "config", "user.email", "zhangsan@company.com")
        (sub / "app.py").write_text("ok = True\n", encoding="utf-8")
        _git(sub, "add", ".")
        _git(
            sub,
            "commit",
            "-m",
            msg,
            env_extra={
                "GIT_AUTHOR_DATE": "2026-12-18T10:00:00+08:00",
                "GIT_COMMITTER_DATE": "2026-12-18T10:00:00+08:00",
            },
        )

    cfg = load_config(Path(__file__).resolve().parent.parent / "config.yaml")
    cfg.git = GitConfig(
        repos=[
            RepoConfig(
                type="local",
                name="MES",
                path=str(workspace),
                discover_subrepos="auto",
                max_depth=2,
            )
        ],
        authors=["张三"],
    )

    result = GitCollector(cfg).collect_for_month("2026-12")
    assert len(result.repos) == 2
    assert {r.repo_name for r in result.repos} == {"MES/service-a", "MES/service-b"}
    assert result.total_commits == 2


def test_remote_repo_bare_cache_clone_and_incremental_fetch(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """验证远程仓库逻辑：首次 --bare --filter=blob:none 克隆、失败回退普通 --bare、二次增量 fetch 与真实 bare 仓日志扫描。"""
    import shutil
    from src import git_collector as gc_mod

    origin_work = tmp_path / "origin-work"
    origin_work.mkdir()
    _git(origin_work, "init")
    _git(origin_work, "config", "user.name", "张三")
    _git(origin_work, "config", "user.email", "zhangsan@company.com")
    (origin_work / "module.py").write_text("v = 1\n", encoding="utf-8")
    _git(origin_work, "add", ".")
    _git(
        origin_work,
        "commit",
        "-m",
        "feat: 远程仓第一次提交",
        env_extra={
            "GIT_AUTHOR_DATE": "2026-12-10T09:00:00+08:00",
            "GIT_COMMITTER_DATE": "2026-12-10T09:00:00+08:00",
        },
    )

    recorded_calls: list[dict[str, object]] = []
    real_run_git = gc_mod._run_git

    def _sync_bare_from_origin(dest_bare: Path) -> None:
        if dest_bare.exists():
            gc_mod._rmtree_force(dest_bare)
        shutil.copytree(origin_work / ".git", dest_bare)
        real_run_git(["config", "--bool", "core.bare", "true"], repo_path=dest_bare)

    def spy_run_git(args: list[str], **kwargs):
        if args and args[0] in ("clone", "fetch"):
            recorded_calls.append({"args": list(args), **kwargs})
            if args[0] == "clone" and "--filter=blob:none" in args:
                # 模拟旧版服务端不支持 --filter=blob:none，验证自动回退逻辑
                return subprocess.CompletedProcess(args, 128, "", "server does not support filter")
            if args[0] == "clone":
                _sync_bare_from_origin(Path(args[-1]))
                return subprocess.CompletedProcess(args, 0, "", "")
            if args[0] == "fetch":
                _sync_bare_from_origin(kwargs["repo_path"])
                return subprocess.CompletedProcess(args, 0, "", "")
        return real_run_git(args, **kwargs)

    monkeypatch.setattr(gc_mod, "_run_git", spy_run_git)
    monkeypatch.setenv("GIT_HTTP_USERNAME", "zhangsan")
    monkeypatch.setenv("GIT_HTTP_PASSWORD", "super_secret_pwd")

    remote_url = "https://git.company.internal/mes/backend.git"
    cfg = load_config(Path(__file__).resolve().parent.parent / "config.yaml")
    cfg.git = GitConfig(
        repos=[
            RepoConfig(
                type="remote",
                name="远程MES服务",
                url=remote_url,
                scan_all_branches=True,
                ssl_verify=False,
            )
        ],
        authors=["张三"],
        cache_dir=str(tmp_path / ".cache" / "repos"),
    )

    collector = GitCollector(cfg)
    first_res = collector.collect_for_month("2026-12")
    assert first_res.total_commits == 1
    assert first_res.repos[0].source_type == "remote"
    assert first_res.repos[0].commits[0].subject == "feat: 远程仓第一次提交"
    # 验证首次先尝试 --filter=blob:none，失败后自动回退 --bare，且透传了凭据与 ssl_verify=False
    assert "--filter=blob:none" in recorded_calls[0]["args"]
    assert recorded_calls[1]["args"][:2] == ["clone", "--bare"]
    assert recorded_calls[1]["username"] == "zhangsan"
    assert recorded_calls[1]["password"] == "super_secret_pwd"
    assert recorded_calls[1]["ssl_verify"] is False

    # 模拟远程仓有新提交，验证第二次扫描走增量 fetch 并扫到全部 2 条提交
    (origin_work / "module2.py").write_text("v = 2\n", encoding="utf-8")
    _git(origin_work, "add", ".")
    _git(
        origin_work,
        "commit",
        "-m",
        "feat: 远程仓增量新提交",
        env_extra={
            "GIT_AUTHOR_DATE": "2026-12-20T09:00:00+08:00",
            "GIT_COMMITTER_DATE": "2026-12-20T09:00:00+08:00",
        },
    )

    second_res = collector.collect_for_month("2026-12")
    assert second_res.total_commits == 2
    subjects = [c.subject for c in second_res.repos[0].commits]
    assert "feat: 远程仓增量新提交" in subjects
    assert recorded_calls[-1]["args"][:2] == ["fetch", "origin"]


def test_git_auth_context_askpass_and_cleanup() -> None:
    """验证 HTTPS 账号密码仅通过临时 GIT_ASKPASS 注入，退出上下文后立即删除临时脚本。"""
    from src.git_collector import _git_auth_context

    with _git_auth_context("alice", "p@ss#123") as (env, extra_opts):
        askpass = Path(env["GIT_ASKPASS"])
        assert askpass.is_file()
        assert env["GIT_TERMINAL_PROMPT"] == "0"
        assert "-c" in extra_opts and "credential.helper=" in extra_opts

        user_out = subprocess.run(
            [str(askpass), "Username for 'https://git.company.internal':"],
            capture_output=True,
            text=True,
            env=env,
            check=True,
        ).stdout.strip()
        pass_out = subprocess.run(
            [str(askpass), "Password for 'https://alice@git.company.internal':"],
            capture_output=True,
            text=True,
            env=env,
            check=True,
        ).stdout.strip()
        assert user_out == "alice"
        assert pass_out == "p@ss#123"

    assert not askpass.exists()


def test_remote_repo_rejects_plaintext_password_in_url() -> None:
    with pytest.raises(ValidationError, match="禁止在 config.yaml 的仓库 url 中硬编码明文密码"):
        RepoConfig(
            type="remote",
            name="不安全仓库",
            url="https://zhangsan:my_secret_pwd@git.company.internal/mes/app.git",
        )


# ============================================================
# 7. Interactive First-Run Setup Wizard & Safe Persistence
# ============================================================


def test_first_run_setup_wizard_persists_config_and_env_without_leaking_secrets(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """验证首次交互向导：自动识别本地仓库、勾选作者、配置真实登录、分别落盘且不把密码写入 config.yaml，二次启动不再弹窗。"""
    from rich.prompt import Confirm, Prompt
    from src.config import save_config
    from src.main import run_interactive_menu
    from src.setup_wizard import _clean_dragged_path, run_initial_setup_wizard

    # 清理环境干扰
    for k in (
        "PERF_API_BASE_URL",
        "PERF_API_TOKEN",
        "PERF_API_COOKIE",
        "PERF_API_TOKEN_HEADER",
        "PERF_API_TOKEN_PREFIX",
        "GIT_HTTP_USERNAME",
        "GIT_HTTP_PASSWORD",
    ):
        monkeypatch.delenv(k, raising=False)

    assert _clean_dragged_path('  "D:\\projects\\MES"  ') == "D:\\projects\\MES"

    # 准备一个本地 Git 仓库
    repo = tmp_path / "Demo.MES.App"
    repo.mkdir()
    _git(repo, "init")
    _git(repo, "config", "user.name", "张三")
    _git(repo, "config", "user.email", "zhangsan@company.com")
    (repo / "prd.md").write_text("# 需求\n", encoding="utf-8")
    _git(repo, "add", ".")
    _git(repo, "commit", "-m", "docs: 补充 PRD 需求文档")

    # 构造一份未初始化的 config.yaml（configured: false）
    cfg_file = tmp_path / "config.yaml"
    cfg_file.write_text("configured: false\nmode: mock\ngit:\n  repos:\n    - path: '.'\n", encoding="utf-8")
    cfg = load_config(cfg_file)
    assert cfg.needs_initial_setup is True

    # 模拟向导交互输入：
    # 1) 添加本地目录（带拖拽引号） -> 名称回车 -> 退出仓库步骤
    # 2) 选择作者编号 1
    # 3) 选择 AI CLI 引擎编号 3 (Codex CLI，已模拟为已安装)
    # 4) 选择 Real 模式 -> Base URL -> Token -> Cookie留空 -> Header -> Prefix
    from src.ai_runner import ProviderStatus

    monkeypatch.setattr(
        "src.setup_wizard.detect_all_providers",
        lambda _ai: [
            ProviderStatus("agy", "agy CLI (Antigravity)", False, "", "未安装"),
            ProviderStatus("cursor", "Cursor CLI (agent)", False, "", "未安装"),
            ProviderStatus("codex", "Codex CLI (OpenAI)", True, r"C:\npm\codex.cmd", "已就绪"),
        ],
    )
    monkeypatch.setattr("src.setup_wizard.pick_recommended_provider", lambda _ai: "codex")
    monkeypatch.setattr(
        "src.setup_wizard.detect_provider",
        lambda provider, _ai=None: ProviderStatus(
            provider,
            f"{provider} CLI",
            provider == "codex",
            r"C:\npm\codex.cmd" if provider == "codex" else "",
            "已就绪" if provider == "codex" else "未安装",
        ),
    )

    prompt_answers = iter(
        [
            "1",                              # 添加本地项目目录
            f'"{repo}"',                      # 模拟拖入带引号的路径
            "Demo.MES.App",                   # 仓库显示名
            "MES",                            # 所属工作日志项目名称
            "0",                              # 完成仓库配置
            "1",                              # 勾选自动探测到的第 1 位作者（张三）
            "张三",                           # 个人真实中文姓名（用于工作日志与企微表格）
            "3",                              # 选择 AI 引擎：Codex CLI
            "2",                              # 选择 Real 真实小程序后端
            "https://perf.company.internal",  # Base URL
            "tok_secret_987654",              # Token
            "",                               # Cookie 跳过
            "Authorization",                  # Token Header
            "Bearer ",                        # Token Prefix
        ]
    )
    confirm_answers = iter(
        [
            True,   # scan_all_branches
            False,  # auto_fetch
            False,  # 不自定义 4 个接口路径
        ]
    )
    monkeypatch.setattr(Prompt, "ask", classmethod(lambda cls, *a, **kw: next(prompt_answers)))
    monkeypatch.setattr(Confirm, "ask", classmethod(lambda cls, *a, **kw: next(confirm_answers)))

    console = Console(record=True)
    run_initial_setup_wizard(console, cfg)

    # 1) 重新从磁盘加载，验证 configured=True、ai.provider=codex 且无需再初始化
    reloaded = load_config(cfg_file)
    assert reloaded.configured is True
    assert reloaded.needs_initial_setup is False
    assert reloaded.ai.provider == "codex"
    assert reloaded.mode == "real"
    assert len(reloaded.git.repos) == 1
    assert reloaded.git.repos[0].name == "Demo.MES.App"
    assert reloaded.git.repos[0].project_name == "MES"
    assert "zhangsan@company.com" in reloaded.git.authors
    assert reloaded.secrets.token == "tok_secret_987654"
    assert reloaded.effective_api_base_url == "https://perf.company.internal"

    # 2) 安全检查：Token 绝不能出现在 config.yaml 中，只能出现在 .env 中
    yaml_text = cfg_file.read_text(encoding="utf-8")
    env_text = (tmp_path / ".env").read_text(encoding="utf-8")
    assert "tok_secret_987654" not in yaml_text
    assert "tok_secret_987654" in env_text

    # 3) 验证第二次启动直接进主菜单（不会再次触发向导），输入 0 正常退出
    wizard_called = {"flag": False}
    monkeypatch.setattr(
        "src.main.run_initial_setup_wizard",
        lambda *a, **kw: wizard_called.__setitem__("flag", True),
    )
    monkeypatch.setattr(Prompt, "ask", classmethod(lambda cls, *a, **kw: "0"))
    rc = run_interactive_menu(
        reloaded,
        console,
        initial_month="2026-12",
        initial_dry_run=True,
        initial_api_mode=reloaded.mode,
    )
    assert rc == 0
    assert wizard_called["flag"] is False


# ============================================================
# 8. HAR Capture Importer & Sanitization
# ============================================================


def test_har_capture_importer_filters_noise_extracts_auth_and_sanitizes(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """验证 HAR 抓包导入器：过滤微信/静态噪声、提取 Token/Cookie 写入 .env、生成脱敏样本且拦截高危 submit 接口。"""
    from rich.prompt import Confirm, Prompt
    from src.capture_importer import import_capture_interactive, parse_har_file

    for k in (
        "PERF_API_BASE_URL",
        "PERF_API_TOKEN",
        "PERF_API_COOKIE",
        "PERF_API_TOKEN_HEADER",
        "PERF_API_TOKEN_PREFIX",
        "PERF_API_EXTRA_HEADERS_JSON",
    ):
        monkeypatch.delenv(k, raising=False)

    har_data = {
        "log": {
            "entries": [
                # 噪声 1：静态图片
                {
                    "request": {"method": "GET", "url": "https://perf.company.com/logo.png", "headers": []},
                    "response": {"status": 200, "content": {"mimeType": "image/png", "text": ""}},
                },
                # 噪声 2：微信官方域名
                {
                    "request": {"method": "POST", "url": "https://report.weixin.qq.com/log", "headers": []},
                    "response": {"status": 200, "content": {"mimeType": "application/json", "text": '{"ok":1}'}},
                },
                # 业务接口 1：绩效列表
                {
                    "request": {
                        "method": "GET",
                        "url": "https://perf.company.com/api/v1/kpi/my-list?year=2026",
                        "headers": [
                            {"name": "Authorization", "value": "Bearer jwt_secret_token_xyz"},
                            {"name": "Cookie", "value": "JSESSIONID=secret_cookie"},
                            {"name": "X-Tenant-Id", "value": "mes-prod"},
                        ],
                    },
                    "response": {
                        "status": 200,
                        "content": {
                            "mimeType": "application/json",
                            "text": json.dumps({"code": 0, "data": [{"id": "K202612", "month": "2026-12"}]}),
                        },
                    },
                },
                # 业务接口 2：单月绩效详情
                {
                    "request": {
                        "method": "GET",
                        "url": "https://perf.company.com/api/v1/kpi/detail?id=K202612",
                        "headers": [{"name": "Authorization", "value": "Bearer jwt_secret_token_xyz"}],
                    },
                    "response": {
                        "status": 200,
                        "content": {
                            "mimeType": "application/json",
                            "text": json.dumps({"code": 0, "data": {"id": "K202612", "rows": []}}),
                        },
                    },
                },
                # 高危接口 3：正式提交（必须被安全红线拦截）
                {
                    "request": {
                        "method": "POST",
                        "url": "https://perf.company.com/api/v1/kpi/submit",
                        "headers": [{"name": "Authorization", "value": "Bearer jwt_secret_token_xyz"}],
                    },
                    "response": {
                        "status": 200,
                        "content": {"mimeType": "application/json", "text": '{"code":0}'},
                    },
                },
            ]
        }
    }
    har_file = tmp_path / "miniapp.har"
    har_file.write_text(json.dumps(har_data, ensure_ascii=False), encoding="utf-8")

    parsed = parse_har_file(har_file)
    assert len(parsed) == 3  # 已自动过滤 png 与 weixin.qq.com

    cfg_file = tmp_path / "config.yaml"
    cfg_file.write_text("configured: true\nmode: mock\noutput:\n  dir: output\n", encoding="utf-8")
    cfg = load_config(cfg_file)

    # 依次选：1=列表，2=详情，3=故意误选 submit（应被安全红线拦截忽略），空=跳过下月草稿，空=跳过考勤打卡
    answers = iter(["1", "2", "3", "", ""])
    monkeypatch.setattr(Prompt, "ask", classmethod(lambda cls, *a, **kw: next(answers)))
    monkeypatch.setattr(Confirm, "ask", classmethod(lambda cls, *a, **kw: False))

    console = Console(record=True)
    spec_path = import_capture_interactive(console, cfg, capture_file=har_file)
    assert spec_path is not None and spec_path.is_file()

    # 验证脱敏样本绝不含明文 Token / Cookie，且未包含被拦截的 submit
    spec_text = spec_path.read_text(encoding="utf-8")
    assert "jwt_secret_token_xyz" not in spec_text
    assert "secret_cookie" not in spec_text
    assert "<REDACTED_IN_ENV>" in spec_text
    spec_obj = json.loads(spec_text)
    assert "list_forms" in spec_obj["endpoints"]
    assert "get_form_detail" in spec_obj["endpoints"]
    assert "save_review_draft" not in spec_obj["endpoints"]

    # 验证凭证已写入 .env 且接口路径已写入 config.yaml
    reloaded = load_config(cfg_file)
    assert reloaded.secrets.token == "jwt_secret_token_xyz"
    assert reloaded.secrets.cookie == "JSESSIONID=secret_cookie"
    assert reloaded.secrets.extra_headers.get("X-Tenant-Id") == "mes-prod"
    assert reloaded.api.endpoints.list_forms.path == "/api/v1/kpi/my-list"
    assert reloaded.api.endpoints.get_form_detail.path == "/api/v1/kpi/detail"


def test_mitm_addon_captures_business_json_and_skips_noise(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """验证内置 mitmproxy 录制插件能实时过滤噪声并落盘为可被导入器读取的 JSONL。"""
    from src.capture_importer import parse_jsonl_capture_file
    from src.mitm_addon import PerfApiCaptureAddon

    out_jsonl = tmp_path / "live_capture.jsonl"
    monkeypatch.setenv("PERF_CAPTURE_OUT", str(out_jsonl))
    addon = PerfApiCaptureAddon()

    def _make_flow(method: str, url: str, resp_text: str, status: int = 200, req_headers=None):
        req = SimpleNamespace(
            pretty_url=url,
            method=method,
            headers=req_headers or {},
            get_text=lambda strict=False: "",
        )
        resp = SimpleNamespace(
            status_code=status,
            headers={"content-type": "application/json"},
            get_text=lambda strict=False: resp_text,
        )
        return SimpleNamespace(request=req, response=resp)

    # 微信域名噪声（应忽略）
    addon.response(_make_flow("POST", "https://report.weixin.qq.com/log", '{"ok":1}'))
    # 图片噪声（应忽略）
    addon.response(_make_flow("GET", "https://perf.company.com/a.png", ""))
    # 真实公司绩效列表接口（应记录）
    addon.response(
        _make_flow(
            "GET",
            "https://perf.company.com/api/perf/my-list?year=2026",
            json.dumps({"code": 0, "data": [{"id": "P001"}]}),
            req_headers={"Authorization": "Bearer abc123"},
        )
    )

    records = parse_jsonl_capture_file(out_jsonl)
    assert len(records) == 1
    assert records[0].path == "/api/perf/my-list"
    assert records[0].query_params == {"year": "2026"}
    assert records[0].response_json["data"][0]["id"] == "P001"


# ============================================================
# 9. Seamaty Mini-Program Real Schema Adapter
# ============================================================


def test_seamaty_response_parser_and_weight_capped_scoring() -> None:
    """验证 Seamaty 小程序 PascalCase 响应体、KpiIndex/OtherIndex/VetoIndex JSON 字符串解析及权重满分制计算。"""
    from src.api_client import _unwrap_data, parse_form_detail, parse_form_summary

    raw_list_resp = {
        "Code": 0,
        "BusCode": 0,
        "Msg": None,
        "Data": [
            {
                "ID": 10001,
                "UserID": 20001,
                "AchName": "2026-12员工月度绩效考核表",
                "AchMonth": "0001-01-01 00:00:00",
                "DepName": "研发中心-软件研发部",
                "Job": "软件工程师",
                "SubmitStatus": 6,
                "CreaterName": "张三",
            }
        ],
    }
    summaries = [parse_form_summary(x) for x in _unwrap_data(raw_list_resp)]
    assert len(summaries) == 1
    assert summaries[0].form_id == "10001"
    assert summaries[0].month == "2026-12"
    assert summaries[0].status == "已完成(6)"

    raw_detail_resp = {
        "Code": 0,
        "BusCode": 0,
        "Msg": None,
        "Data": {
            "ID": 10001,
            "UserID": 20001,
            "AchName": "2026-12员工月度绩效考核表",
            "AchMonth": "2026-12-01T00:00:00",
            "SubmitStatus": 6,
            "DirectSuperiorApproverName": "王经理",
            "KpiIndex": json.dumps(
                [
                    {
                        "IndexName": "MES系统开发",
                        "AssessmentCriteria": "1、完成接口清单 预计完成时间 12月5日 未达成扣5分",
                        "IndexWeight": "90",
                        "No": 1,
                        "StaffScore": "75",
                        "RatingsApprover": "77",
                    }
                ],
                ensure_ascii=False,
            ),
            "OtherIndex": json.dumps(
                [
                    {
                        "IndexName": "上级交办工作及其他事项完成情况",
                        "AssessmentCriteria": "上级交办的其他事项。",
                        "IndexWeight": "10",
                        "No": 1,
                        "StaffScore": "10",
                        "RatingsApprover": "7",
                    }
                ],
                ensure_ascii=False,
            ),
            "VetoIndex": json.dumps(
                [
                    {
                        "IndexName": "工作失职造成公司损失",
                        "AssessmentCriteria": "因个人开发问题,造成项目延迟完成。",
                        "IndexWeight": "100",
                        "No": 1,
                        "StaffScore": "0",
                        "RatingsApprover": "0",
                    }
                ],
                ensure_ascii=False,
            ),
            "StaffSelfEvaluate": "1. 重构线边仓账本底座   \n2. 完成 PDA 联调   ",
            "AchUpgradeEvaluate": "1. 加强异常场景验证   ",
        },
    }
    detail = parse_form_detail(_unwrap_data(raw_detail_resp))
    assert detail.form_id == "10001"
    assert detail.month == "2026-12"
    assert len(detail.items) == 2
    assert detail.items[0].item_id == "KPI-1"
    assert detail.items[0].weight == 90.0
    assert detail.items[0].self_score == 75.0
    assert detail.items[1].item_id == "OTHER-1"
    assert detail.items[1].weight == 10.0
    assert len(detail.veto_items) == 1
    assert detail.staff_self_evaluate == "1. 重构线边仓账本底座\n2. 完成 PDA 联调"

    # 验证权重满分制总自评分（75/90 + 10/10 = 85.0）
    draft = ReviewDraft(
        month="2026-12",
        form_id="14468",
        summary="本月顺利完成交付",
        staff_self_evaluate="1. 完成开发",
        ach_upgrade_evaluate="1. 持续优化",
        items=[
            {
                "item_id": "KPI-1",
                "title": "MES系统开发",
                "weight": 90,
                "completion_rate": "95%",
                "actual_result": "按期完成核心模块",
                "self_score": 75,
                "self_comment": "符合预期",
            },
            {
                "item_id": "OTHER-1",
                "title": "上级交办工作及其他事项完成情况",
                "weight": 10,
                "completion_rate": "100%",
                "actual_result": "及时响应交办事项",
                "self_score": 10,
                "self_comment": "达成",
            },
        ],
    )
    assert draft.weighted_self_score == 85.0


def test_load_notes_ignores_empty_template_and_comments(tmp_path: Path) -> None:
    from src.prompt_builder import load_notes

    empty_template = tmp_path / "empty_notes.md"
    empty_template.write_text(
        "# 备忘录\n<!-- 注释 -->\n> 引用\n## 本月补充\n- 示例：不要带入\n",
        encoding="utf-8",
    )
    assert load_notes(empty_template) == ""

    real_notes = tmp_path / "real_notes.md"
    real_notes.write_text(
        "# 备忘录\n<!-- 注释 -->\n## 下月重点\n- 完成 WMS 真接口联调验收\n",
        encoding="utf-8",
    )
    loaded = load_notes(real_notes)
    assert "完成 WMS 真接口联调验收" in loaded
    assert "注释" not in loaded


def test_build_seamaty_plan_draft_payload_hardcodes_draft_status() -> None:
    """验证 Seamaty 下月目标草稿请求体严格对齐抓包格式，且硬编码 submitStatus=1 与 ApproverID=0（绝不提交审批）。"""
    from src.api_client import build_seamaty_plan_draft_payload

    draft = PlanDraft(
        month="2027-01",
        reference_month="2026-12",
        summary="1月工作重心",
        items=[
            {
                "category": "KPI核心指标",
                "title": "MES系统开发",
                "description": "推进联调与测试",
                "target_metric": "1、储运协同联调 预计完成时间 1月20日 未达成扣15分\n2、PDA优化 预计完成时间 1月31日 未达成扣15分",
                "weight": 90,
                "planned_deadline": "2027-01-31",
            },
            {
                "category": "其他事项",
                "title": "上级交办工作及其他事项完成情况",
                "description": "响应上级交办",
                "target_metric": "上级交办的其他事项。",
                "weight": 10,
                "planned_deadline": "2027-01-31",
            },
        ],
    )
    payload = build_seamaty_plan_draft_payload(draft, user_id="20001")
    assert payload["addType"] == 1
    assert payload["userID"] == "20001"
    assert payload["submitStatus"] == 1
    assert payload["DirectSuperiorApproverID"] == 0
    assert payload["DirectSuperiorApproverName"] == ""
    assert payload["achMonth"] == "2027-01"

    kpi_arr = json.loads(payload["kpiIndex"])
    other_arr = json.loads(payload["otherIndex"])
    veto_arr = json.loads(payload["vetoIndex"])
    assert len(kpi_arr) == 1 and kpi_arr[0]["IndexName"] == "MES系统开发" and kpi_arr[0]["IndexWeight"] == "90"
    assert kpi_arr[0]["placeholder"] == "不得低于10%"
    assert len(other_arr) == 1 and other_arr[0]["IndexWeight"] == "10"
    assert len(veto_arr) == 1 and veto_arr[0]["IndexWeight"] == "100"


# ============================================================
# 10. Multi-Provider AI CLI (agy / Cursor / Codex) & Recovery
# ============================================================


def test_legacy_agy_config_migrates_cleanly_to_ai_config(tmp_path: Path) -> None:
    """验证旧版 config.yaml 中顶层 `agy:` 配置自动兼容并映射到 `ai.agy`，且 `cfg.agy` 仍可用。"""
    cfg_file = tmp_path / "config.yaml"
    cfg_file.write_text(
        "configured: true\n"
        "mode: mock\n"
        "agy:\n"
        "  command: C:/custom/agy.exe\n"
        "  model: gemini-pro\n"
        "  timeout_seconds: 240\n",
        encoding="utf-8",
    )
    cfg = load_config(cfg_file)
    assert cfg.ai.provider == "agy"
    assert cfg.ai.agy.command == "C:/custom/agy.exe"
    assert cfg.ai.agy.model == "gemini-pro"
    assert cfg.ai.agy.timeout_seconds == 240
    assert cfg.agy.model == "gemini-pro"


def test_cursor_and_codex_command_builders_and_strict_schema(tmp_path: Path) -> None:
    """验证 Cursor CLI 与 Codex CLI 的命令构造、stdin 透传以及 OpenAI strict schema 规整。"""
    from src.ai_runner import (
        CodexCliRunner,
        CursorCliRunner,
        extract_json_payload,
        normalize_openai_strict_schema,
        wrap_executable_command,
    )
    from src.config import CodexConfig, CursorConfig

    # 1) Cursor CLI: 走 stdin 传长 prompt + -p --output-format json --model
    cursor_runner = CursorCliRunner(CursorConfig(model="claude-4-sonnet"))
    cmd, stdin_payload = cursor_runner._build_command("agent.cmd", "完整绩效提示词")
    assert cmd[0] == "agent.cmd"
    assert "-p" in cmd
    assert "--output-format" in cmd and "json" in cmd
    assert "--model" in cmd and "claude-4-sonnet" in cmd
    assert stdin_payload == "完整绩效提示词"

    # Cursor JSON envelope 错误与正常结果解析
    cursor_ok = json.dumps(
        {"type": "result", "subtype": "success", "is_error": False, "result": '{"month": "2026-12", "summary": "done"}'}
    )
    assert extract_json_payload(cursor_ok, expected_keys={"month"})["summary"] == "done"
    cursor_err = json.dumps({"type": "result", "is_error": True, "result": "Not logged in. Please run agent login."})
    with pytest.raises(ValueError, match="Not logged in"):
        extract_json_payload(cursor_err, expected_keys={"month"})

    # 2) Codex CLI: exec - --skip-git-repo-check --output-schema -o -m -c
    schema_file = tmp_path / "plan.schema.json"
    out_file = tmp_path / "codex_out.txt"
    codex_runner = CodexCliRunner(CodexConfig(model="gpt-5.3-codex", reasoning_effort="medium"))
    c_cmd, c_stdin = codex_runner._build_command(
        "codex.cmd",
        "下月目标提示词",
        schema_file=schema_file,
        output_file=out_file,
    )
    assert c_cmd[:3] == ["codex.cmd", "exec", "-"]
    assert "--skip-git-repo-check" in c_cmd
    assert "-m" in c_cmd and "gpt-5.3-codex" in c_cmd
    assert "-c" in c_cmd and "model_reasoning_effort=medium" in c_cmd
    assert "--output-schema" in c_cmd and str(schema_file) in c_cmd
    assert "-o" in c_cmd and str(out_file) in c_cmd
    assert c_stdin == "下月目标提示词"

    # 3) OpenAI strict schema 规整：所有 object 均有 additionalProperties=False 且 required 覆盖所有 properties
    strict_plan_schema = normalize_openai_strict_schema(PlanDraft.model_json_schema())
    assert strict_plan_schema["additionalProperties"] is False
    assert set(strict_plan_schema["required"]) == set(strict_plan_schema["properties"].keys())
    for def_obj in strict_plan_schema.get("$defs", {}).values():
        if def_obj.get("type") == "object" or "properties" in def_obj:
            assert def_obj["additionalProperties"] is False
            assert set(def_obj["required"]) == set(def_obj["properties"].keys())

    # 4) Windows .ps1 脚本自动包装为 powershell -File 调用
    wrapped_ps1 = wrap_executable_command(r"C:\nvm4w\nodejs\codex.ps1", ["exec", "-"])
    if Path("C:/").exists():
        assert wrapped_ps1[1:5] == ["-NoProfile", "-ExecutionPolicy", "Bypass", "-File"]
        assert wrapped_ps1[5].endswith("codex.ps1")


def test_detect_cursor_distinguishes_desktop_ide_from_cursor_cli(monkeypatch: pytest.MonkeyPatch) -> None:
    """验证 Cursor 探测绝不把桌面编辑器 `cursor` 当成 Cursor CLI，并给出清晰提示。"""
    from src.ai_runner import detect_provider
    from src.config import AiConfig

    def fake_resolve(cmd_name: str, extra_dirs=None):
        if cmd_name == "cursor":
            return r"D:\Cursor\resources\app\bin\cursor.cmd"
        return None

    monkeypatch.setattr("src.ai_runner.resolve_command_executable", fake_resolve)
    st = detect_provider("cursor", AiConfig())
    assert st.installed is False
    assert st.has_cursor_ide_only is True
    assert "桌面端" in st.hint


def test_execute_mode_precheck_and_interactive_recovery(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """验证运行前 CLI 缺失预检（非交互直接失败，交互可切换已装引擎）及执行期未登录自动恢复。"""
    from rich.prompt import Confirm, Prompt
    from src.ai_runner import AiRunnerError, ProviderStatus
    from src.main import execute_mode

    cfg_file = tmp_path / "config.yaml"
    cfg_file.write_text("configured: true\nmode: mock\nai:\n  provider: cursor\n", encoding="utf-8")
    cfg = load_config(cfg_file)
    console = Console(record=True)

    # 1) 非交互 CLI 模式：Cursor 未安装，应直接 Fail Fast 返回退出码 1（不进入业务流程）
    monkeypatch.setattr(
        "src.main.detect_provider",
        lambda provider, _ai=None: ProviderStatus(provider, f"{provider} CLI", False, "", "未安装"),
    )
    rc_non_interactive = execute_mode(
        cfg,
        console,
        mode="review",
        month="2026-12",
        dry_run=True,
        interactive_recovery=False,
    )
    assert rc_non_interactive == 1

    # 2) 交互模式：Cursor 未安装但 Codex 已安装 -> 选 [2] 一键切换为 Codex 并执行
    monkeypatch.setattr(
        "src.main.detect_provider",
        lambda provider, _ai=None: ProviderStatus(
            provider,
            f"{provider} CLI",
            provider == "codex",
            r"C:\npm\codex.cmd" if provider == "codex" else "",
            "已就绪" if provider == "codex" else "未安装",
        ),
    )
    monkeypatch.setattr(
        "src.main.detect_all_providers",
        lambda _ai=None: [
            ProviderStatus("agy", "agy CLI (Antigravity)", False, "", "未安装"),
            ProviderStatus("cursor", "Cursor CLI (agent)", False, "", "未安装"),
            ProviderStatus("codex", "Codex CLI (OpenAI)", True, r"C:\npm\codex.cmd", "已就绪"),
        ],
    )
    monkeypatch.setattr(Prompt, "ask", classmethod(lambda cls, *a, **kw: "2"))

    # 模拟第一次调用报未登录 -> 用户确认登录 -> 登录成功 -> 第二次调用成功
    attempts = {"n": 0, "provider_seen": None}

    def fake_review_flow(*args, **kwargs):
        attempts["n"] += 1
        attempts["provider_seen"] = kwargs.get("provider_override")
        if attempts["n"] == 1:
            raise AiRunnerError("Please run codex login", provider="codex", is_auth_error=True)
        return None

    login_called = {"count": 0}
    monkeypatch.setattr("src.main.run_review_flow", fake_review_flow)
    monkeypatch.setattr(Confirm, "ask", classmethod(lambda cls, *a, **kw: True))
    monkeypatch.setattr(
        "src.main.login_provider_interactive",
        lambda _c, provider, _ai: (login_called.__setitem__("count", login_called["count"] + 1) or True),
    )

    rc_interactive = execute_mode(
        cfg,
        console,
        mode="review",
        month="2026-12",
        dry_run=True,
        interactive_recovery=True,
    )
    assert rc_interactive == 0
    assert cfg.ai.provider == "codex"
    assert attempts["provider_seen"] == "codex"
    assert attempts["n"] == 2
    assert login_called["count"] == 1


# ============================================================
# 11. Live Capture Diagnostics, PAC Guard & Quick Token Import
# ============================================================


def test_mitm_addon_diagnostics_tls_failure_and_target_auth_fallback(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """验证 mitm_addon 记录连接数、TLS 握手失败诊断，并对目标域名带 token 的非 JSON 响应做兜底捕获。"""
    from src.capture_importer import parse_jsonl_capture_file
    from src.mitm_addon import PerfApiCaptureAddon

    out_jsonl = tmp_path / "live.jsonl"
    stats_json = tmp_path / "stats.json"
    monkeypatch.setenv("PERF_CAPTURE_OUT", str(out_jsonl))
    monkeypatch.setenv("PERF_CAPTURE_STATS", str(stats_json))
    monkeypatch.setenv("PERF_CAPTURE_TARGET_HOST", "miniapi.seamaty.net")

    addon = PerfApiCaptureAddon()
    addon.http_connect(SimpleNamespace())
    addon.tls_failed_client(
        SimpleNamespace(
            context=SimpleNamespace(
                client=SimpleNamespace(sni="miniapi.seamaty.net"),
                server=SimpleNamespace(address=("miniapi.seamaty.net", 443)),
            )
        )
    )

    # 命中目标域名且带 token，即使响应是空字符串也应捕获以便提取登录态
    flow = SimpleNamespace(
        request=SimpleNamespace(
            pretty_url="https://miniapi.seamaty.net/Performance/Ping",
            method="POST",
            headers={"token": "tok_from_target_123"},
            get_text=lambda strict=False: "",
        ),
        response=SimpleNamespace(
            status_code=200,
            headers={"content-type": "text/plain"},
            get_text=lambda strict=False: "OK",
        ),
    )
    addon.response(flow)

    stats = json.loads(stats_json.read_text(encoding="utf-8"))
    assert stats["connect_count"] == 1
    assert stats["tls_failed_count"] == 1
    assert "miniapi.seamaty.net" in stats["tls_failed_hosts"]
    assert stats["captured_count"] == 1

    records = parse_jsonl_capture_file(out_jsonl)
    assert len(records) == 1
    assert records[0].request_headers["token"] == "tok_from_target_123"


def test_live_capture_empty_diagnosis_messages() -> None:
    """验证 0 捕获时的 4 类精准诊断文案。"""
    from src.live_capture import format_empty_capture_diagnosis

    # 1) 代理被抢占
    msg_hijacked = format_empty_capture_diagnosis(
        {},
        proxy_still_active=False,
        proxy_issue="系统代理地址已变为 127.0.0.1:7890",
        port=8899,
        newly_installed_cert=False,
    )
    assert "系统代理被抢占" in msg_hijacked and "7890" in msg_hijacked

    # 2) TLS 证书握手失败
    msg_tls = format_empty_capture_diagnosis(
        {"connect_count": 5, "response_count": 0, "tls_failed_count": 3, "tls_failed_hosts": ["miniapi.seamaty.net"]},
        proxy_still_active=True,
        proxy_issue="",
        port=8899,
        newly_installed_cert=True,
    )
    assert "证书握手失败 3 次" in msg_tls and "miniapi.seamaty.net" in msg_tls

    # 3) 完全 0 连接
    msg_zero = format_empty_capture_diagnosis(
        {"connect_count": 0, "response_count": 0, "tls_failed_count": 0},
        proxy_still_active=True,
        proxy_issue="",
        port=8899,
        newly_installed_cert=False,
    )
    assert "收到 0 个连接" in msg_zero and "TUN" in msg_zero

    # 4) 有响应但未命中业务接口
    msg_filtered = format_empty_capture_diagnosis(
        {"connect_count": 10, "response_count": 8, "tls_failed_count": 0, "seen_business_hosts": ["other.example.com"]},
        proxy_still_active=True,
        proxy_issue="",
        port=8899,
        newly_installed_cert=False,
    )
    assert "代理与证书均已生效" in msg_filtered and "other.example.com" in msg_filtered


def test_capture_importer_quick_token_only_mode(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """验证公司预置接口存在时，抓包导入提供一键仅提取登录态路径且不覆盖预置接口路径。"""
    from rich.prompt import Prompt
    from src.capture_importer import import_capture_interactive

    for k in (
        "PERF_API_BASE_URL",
        "PERF_API_TOKEN",
        "PERF_API_COOKIE",
        "PERF_API_TOKEN_HEADER",
        "PERF_API_TOKEN_PREFIX",
        "PERF_API_EXTRA_HEADERS_JSON",
    ):
        monkeypatch.delenv(k, raising=False)

    example_src = Path(__file__).resolve().parent.parent / "config.example.yaml"
    (tmp_path / "config.example.yaml").write_text(example_src.read_text(encoding="utf-8"), encoding="utf-8")
    cfg = load_config(tmp_path / "config.yaml")

    jsonl_file = tmp_path / "live_capture.jsonl"
    jsonl_file.write_text(
        json.dumps(
            {
                "method": "POST",
                "url": "https://miniapi.seamaty.net/Performance/AchievementApplets/AchievementsAppletsMethod/SearchOwnAchievementsList",
                "base_url": "https://miniapi.seamaty.net",
                "path": "/Performance/AchievementApplets/AchievementsAppletsMethod/SearchOwnAchievementsList",
                "query_params": {},
                "request_headers": {"token": "colleague_live_tok_999", "IsAchWx": "true"},
                "request_body": {},
                "status_code": 200,
                "response_content_type": "application/json",
                "response_json": {"Code": 0, "Data": []},
            },
            ensure_ascii=False,
        )
        + "\n",
        encoding="utf-8",
    )

    monkeypatch.setattr(Prompt, "ask", classmethod(lambda cls, *a, **kw: "1"))
    console = Console(record=True)
    spec_path = import_capture_interactive(console, cfg, capture_file=jsonl_file)
    assert spec_path is not None and spec_path.is_file()

    reloaded = load_config(tmp_path / "config.yaml")
    assert reloaded.mode == "real"
    assert reloaded.secrets.token == "colleague_live_tok_999"
    assert "AddPerformancePlanning" in reloaded.api.endpoints.save_plan_draft.path


def test_macos_network_service_order_and_proxy_guard_roundtrip(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """验证 macOS networksetup 网卡解析、系统代理接管/校验/原样还原（含 PAC）及 macOS 诊断文案。"""
    from src import live_capture as lc
    from src.live_capture import (
        MacOSSystemProxyGuard,
        format_empty_capture_diagnosis,
        parse_macos_network_service_order,
    )

    sample_order = (
        "An asterisk (*) denotes that a network service is disabled.\n"
        "(1) Wi-Fi\n"
        "(Hardware Port: Wi-Fi, Device: en0)\n\n"
        "(2) USB 10/100/1000 LAN\n"
        "(Hardware Port: USB 10/100/1000 LAN, Device: en5)\n"
    )
    mapping = parse_macos_network_service_order(sample_order)
    assert mapping == {"en0": "Wi-Fi", "en5": "USB 10/100/1000 LAN"}

    # 模拟 macOS 状态机：初始 Wi-Fi 开启了 PAC 自动代理，HTTPS 代理关闭
    state = {
        "web_enabled": "No",
        "web_server": "",
        "web_port": "0",
        "secure_enabled": "No",
        "secure_server": "",
        "secure_port": "0",
        "auto_enabled": "Yes",
        "auto_url": "http://127.0.0.1:7890/pac.js",
    }

    def fake_run_cmd_text(cmd: list[str], timeout: int = 10):
        if cmd[:2] == ["route", "-n"]:
            return 0, "   interface: en0\n", ""
        if cmd[:2] == ["networksetup", "-listnetworkserviceorder"]:
            return 0, sample_order, ""
        if cmd[:2] == ["networksetup", "-listallnetworkservices"]:
            return 0, "An asterisk (*) denotes that a network service is disabled.\nWi-Fi\n", ""
        if cmd[:2] == ["networksetup", "-getinfo"]:
            return 0, "IP address: 192.168.1.25\n", ""
        if cmd[:2] == ["networksetup", "-getwebproxy"]:
            return 0, f"Enabled: {state['web_enabled']}\nServer: {state['web_server']}\nPort: {state['web_port']}\n", ""
        if cmd[:2] == ["networksetup", "-getsecurewebproxy"]:
            return 0, f"Enabled: {state['secure_enabled']}\nServer: {state['secure_server']}\nPort: {state['secure_port']}\n", ""
        if cmd[:2] == ["networksetup", "-getautoproxyurl"]:
            return 0, f"URL: {state['auto_url']}\nEnabled: {state['auto_enabled']}\n", ""
        if cmd[:2] == ["networksetup", "-setwebproxy"]:
            state["web_server"], state["web_port"] = cmd[3], cmd[4]
            return 0, "", ""
        if cmd[:2] == ["networksetup", "-setsecurewebproxy"]:
            state["secure_server"], state["secure_port"] = cmd[3], cmd[4]
            return 0, "", ""
        if cmd[:2] == ["networksetup", "-setwebproxystate"]:
            state["web_enabled"] = "Yes" if cmd[3] == "on" else "No"
            return 0, "", ""
        if cmd[:2] == ["networksetup", "-setsecurewebproxystate"]:
            state["secure_enabled"] = "Yes" if cmd[3] == "on" else "No"
            return 0, "", ""
        if cmd[:2] == ["networksetup", "-setautoproxystate"]:
            state["auto_enabled"] = "Yes" if cmd[3] == "on" else "No"
            return 0, "", ""
        if cmd[:2] == ["networksetup", "-setautoproxyurl"]:
            state["auto_url"] = cmd[3]
            return 0, "", ""
        return 0, "", ""

    monkeypatch.setattr(lc.sys, "platform", "darwin")
    monkeypatch.setattr(lc, "_run_cmd_text", fake_run_cmd_text)

    guard = MacOSSystemProxyGuard(8899)
    with guard:
        ok, issue = guard.verify_active()
        assert ok is True and issue == ""
        assert state["web_enabled"] == "Yes"
        assert state["secure_enabled"] == "Yes"
        assert state["secure_server"] == "127.0.0.1"
        assert state["secure_port"] == "8899"
        assert state["auto_enabled"] == "No"

    # 退出上下文后应完整恢复为原状态（关闭 HTTP/HTTPS 代理，恢复 PAC）
    assert state["web_enabled"] == "No"
    assert state["secure_enabled"] == "No"
    assert state["auto_enabled"] == "Yes"
    assert state["auto_url"] == "http://127.0.0.1:7890/pac.js"

    mac_diag = format_empty_capture_diagnosis(
        {"connect_count": 2, "response_count": 0, "tls_failed_count": 1, "tls_failed_hosts": ["miniapi.seamaty.net"]},
        proxy_still_active=True,
        proxy_issue="",
        port=8899,
        newly_installed_cert=True,
        platform_name="darwin",
    )
    assert "⌘+Q" in mac_diag and "钥匙串访问" in mac_diag


def test_clean_path_input_windows_and_macos_drag_drop() -> None:
    """验证路径清理兼容 Windows 引号路径与 macOS 访达反斜杠转义路径。"""
    from src.config import clean_path_input

    # Windows 带引号与中文路径（保留反斜杠）
    assert clean_path_input('  "D:\\projects\\测试 目录"  ', posix=False) == "D:\\projects\\测试 目录"
    assert clean_path_input("D:\\projects\\MES", posix=False) == "D:\\projects\\MES"

    # macOS 访达拖入 Terminal（反斜杠转义空格与括号 + 末尾空格）
    assert (
        clean_path_input(r"/Users/ian/My\ Projects/测试\ 目录/bug\ \(1\).csv ", posix=True)
        == "/Users/ian/My Projects/测试 目录/bug (1).csv"
    )
    assert (
        clean_path_input(r"/Users/ian/ian\'s\ repo ", posix=True)
        == "/Users/ian/ian's repo"
    )
    # macOS 直接粘贴未转义的带空格路径也应保持原样
    assert (
        clean_path_input("  /Users/ian/My Projects/MES  ", posix=True)
        == "/Users/ian/My Projects/MES"
    )
    # macOS 单引号包裹路径
    assert (
        clean_path_input("'/Users/ian/My Projects/MES'", posix=True)
        == "/Users/ian/My Projects/MES"
    )


def test_git_askpass_and_locale_macos_compatibility(monkeypatch: pytest.MonkeyPatch) -> None:
    """验证 macOS 下 GIT_ASKPASS 生成可执行 .sh（LF）及合法 en_US.UTF-8 locale。"""
    import src.git_collector as gc

    monkeypatch.setattr(gc.sys, "platform", "darwin")
    monkeypatch.delenv("LC_ALL", raising=False)
    monkeypatch.delenv("LANG", raising=False)
    mac_env = gc._base_utf8_env()
    assert mac_env["LC_ALL"] == "en_US.UTF-8"

    sh_path, sh_env = gc._create_askpass_script("print('ok')", is_windows=False)
    try:
        assert sh_path.suffix == ".sh"
        assert sh_env == {}
        raw = sh_path.read_bytes()
        assert raw.startswith(b"#!/bin/sh\n")
        assert b"\r\n" not in raw
    finally:
        sh_path.unlink(missing_ok=True)

    cmd_path, cmd_env = gc._create_askpass_script("print('ok')", is_windows=True)
    try:
        assert cmd_path.suffix == ".cmd"
        assert cmd_env["PERF_GIT_PYTHON"] == gc.sys.executable
        text = cmd_path.read_text(encoding="ascii")
        assert "%PERF_GIT_PYTHON%" in text
    finally:
        cmd_path.unlink(missing_ok=True)


def test_locate_mitmdump_prefers_venv_dir_before_symlink_resolve(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """验证 macOS .venv/bin/python 软链接场景下，优先命中虚拟环境目录内的 mitmdump。"""
    import src.live_capture as lc

    real_bin = tmp_path / "homebrew" / "bin"
    real_bin.mkdir(parents=True)
    real_py = real_bin / "python3.12"
    real_py.write_text("", encoding="utf-8")

    venv_bin = tmp_path / ".venv" / "bin"
    venv_bin.mkdir(parents=True)
    venv_mitmdump = venv_bin / "mitmdump"
    venv_mitmdump.write_text("#!/bin/sh\n", encoding="utf-8")
    fake_venv_py = venv_bin / "python"

    class _FakePath(type(Path())):  # type: ignore[misc]
        pass

    orig_path = lc.Path

    def fake_path_factory(arg: Any) -> Path:
        p = orig_path(arg)
        if str(arg) == str(fake_venv_py):
            class _SymlinkLikePath(orig_path):  # type: ignore[misc]
                def resolve(self, strict: bool = False) -> Path:
                    return real_py

            return _SymlinkLikePath(arg)
        return p

    monkeypatch.setattr(lc.sys, "executable", str(fake_venv_py))
    monkeypatch.setattr(lc, "Path", fake_path_factory)
    monkeypatch.setattr(lc.shutil, "which", lambda _: None)

    assert lc.locate_mitmdump() == str(venv_mitmdump)


def test_macos_launcher_command_script_lf_and_syntax() -> None:
    """验证 macOS 启动脚本 点我启动助手.command 存在、使用 LF 换行且无 BOM。"""
    launcher = Path(__file__).resolve().parent.parent / "点我启动助手.command"
    assert launcher.is_file()
    raw = launcher.read_bytes()
    assert raw.startswith(b"#!/usr/bin/env bash\n")
    assert b"\r\n" not in raw
    text = raw.decode("utf-8")
    assert "/opt/homebrew/bin" in text
    assert "-m venv .venv" in text
    assert "-m src.main" in text











