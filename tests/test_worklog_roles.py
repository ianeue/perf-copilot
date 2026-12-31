"""测试 / 产品需求 / 研发兼需求混合角色与禅道 Bug 导出解析测试。"""

from __future__ import annotations

import json
import os
import subprocess
from datetime import date
from pathlib import Path

import pytest
from rich.console import Console

from src.agy_runner import AgyRunner
from src.api_client import MockPerfApiClient, PerfForm, PerfGoalItem
from src.attendance import DailyAttendance, infer_attendance_from_git
from src.config import AgyConfig, GitConfig, RepoConfig, WorklogConfig, load_config
from src.main import run_worklog_flow
from src.worklog import (
    WorklogAiBatchResult,
    WorklogAiEntry,
    build_worklog_slots,
    generate_worklog_draft,
)
from src.xlsx_writer import SheetColumn, SheetSpec, write_xlsx_workbook
from src.zentao import (
    clean_zentao_label,
    format_zentao_events_for_prompt,
    load_zentao_events,
    parse_zentao_date,
)


def _git(repo: Path, *args: str, env_extra: dict[str, str] | None = None) -> None:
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


def _commit_file(
    repo: Path,
    rel_path: str,
    content: str,
    *,
    author_name: str,
    author_email: str,
    commit_date: str,
    message: str,
) -> None:
    target = repo / rel_path
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(content, encoding="utf-8")
    _git(repo, "add", ".")
    _git(
        repo,
        "commit",
        "-m",
        message,
        env_extra={
            "GIT_AUTHOR_NAME": author_name,
            "GIT_AUTHOR_EMAIL": author_email,
            "GIT_COMMITTER_NAME": author_name,
            "GIT_COMMITTER_EMAIL": author_email,
            "GIT_AUTHOR_DATE": commit_date,
            "GIT_COMMITTER_DATE": commit_date,
        },
    )


# ============================================================
# 1. 禅道导出解析（真实格式无后缀 csv + xlsx + 多文件目录合并去重）
# ============================================================


_SAMPLE_ZENTAO_CSV = (
    '"Bug编号","所属产品","所属模块","所属项目","相关需求","相关任务","Bug标题","关键词","严重程度","优先级","Bug类型","操作系统","浏览器","重现步骤","Bug状态","激活次数","是否确认","抄送给","由谁创建","创建日期","影响版本","指派给","指派日期","解决者","解决方案","解决版本","解决日期","由谁关闭","关闭日期","重复ID","相关Bug","相关用例","最后修改者","修改日期","附件"\n'
    '"9329","MES管理(#28)","试剂物料(#783)","0","0","0","基础信息中的偏差要求限制输入 0 或正数","","3","3","代码错误","全部","全部","[步骤]\r\n进入基础物料信息，编辑偏差值\r\n[期望]\r\n输入 0 或正数\r\n","激活","0","未确认",",","曾光江","2026-12-30","Trunk(#trunk)","郑彬","2026-12-30","","","","0000-00-00","","0000-00-00","0","","0","","0000-00-00","",""\n'
    '"9324","MES管理(#28)","生产计划(#779)","0","0","0","生产计划创建时缺少最小生产量校验","","2","1","代码错误","全部","全部","[步骤]\r\n创建计划\r\n","激活","0","未确认",",","曾光江","2026-12-03","Trunk(#trunk)","王泽龙","2026-12-03","","","","0000-00-00","","0000-00-00","0","","0","","0000-00-00","",""\n'
    '"9323","MES管理(#28)","完工入库单（推 WMS）(#801)","0","0","0","完工入库单详情区域码和语言显示错误","","2","2","代码错误","全部","全部","操作步骤：\r\n入库后查看\r\n","已解决","0","已确认",",","曾光江","2026-12-26","Trunk(#trunk)","曾光江","2026-12-30","李正","已解决","Trunk(#trunk)","2026-12-30","","0000-00-00","0","","0","李正","2026-12-30","",""\n'
    '"9320","MES管理(#28)","0","0","0","0","通用提示文案优化","","3","3","代码错误","全部","全部","[步骤]\r\n查看提示\r\n","激活","0","未确认",",","曾光江","2026-12-30","Trunk(#trunk)","郑彬","2026-12-30","","","","0000-00-00","","0000-00-00","0","","0","","0000-00-00","",""\n'
)


def test_zentao_no_extension_csv_sample_parsing(tmp_path: Path) -> None:
    """验证禅道默认无后缀 `csv` 文件、多行重现步骤、(#ID) 清洗与 0000-00-00 过滤。"""
    sample_path = tmp_path / "csv"
    sample_path.write_text(_SAMPLE_ZENTAO_CSV, encoding="utf-8-sig")

    res = load_zentao_events(
        sample_path,
        start_date=date(2026, 12, 1),
        end_date=date(2026, 12, 31),
        default_project="MES",
    )
    assert res.files_loaded == 1
    assert res.total_rows == 4
    assert res.matched_user == "曾光江"
    assert res.covered_days == 3
    assert "2026-12-30" in res.events_by_date
    assert "2026-12-26" in res.events_by_date  # 周六加班测试记录

    dec30 = res.events_by_date["2026-12-30"]
    assert all(ev.project_name == "MES" for ev in dec30)
    assert any(ev.module_name == "试剂物料" for ev in dec30)
    assert all("(#" not in ev.module_name for ev in dec30)

    summary_lines = format_zentao_events_for_prompt(dec30)
    assert any("试剂物料" in ln for ln in summary_lines)
    assert clean_zentao_label("MES管理(#28)") == "MES管理"
    assert clean_zentao_label("0") == ""
    assert parse_zentao_date("0000-00-00") is None
    assert parse_zentao_date("2026-12-30") == "2026-12-30"


def test_zentao_local_real_csv_if_present() -> None:
    """若本地存在 docs/csv 真实导出文件，额外校验其全量解析。"""
    sample_path = Path(__file__).resolve().parent.parent / "docs" / "csv"
    if not sample_path.is_file():
        pytest.skip("docs/csv 为本地忽略的参考文件，未检出时跳过")

    res = load_zentao_events(
        sample_path,
        start_date=date(2026, 12, 1),
        end_date=date(2026, 12, 31),
        default_project="MES",
    )
    assert res.files_loaded == 1
    assert res.total_rows >= 1
    assert res.covered_days >= 1


def test_zentao_xlsx_and_directory_merge_with_closed_events(tmp_path: Path) -> None:
    zt_dir = tmp_path / "zentao_exports"
    zt_dir.mkdir()

    # 文件 1：xlsx 含创建、关闭与复测修改事件
    xlsx_path = zt_dir / "nov_bugs.xlsx"
    cols = [
        SheetColumn("Bug编号"),
        SheetColumn("所属产品"),
        SheetColumn("所属模块"),
        SheetColumn("Bug标题"),
        SheetColumn("Bug状态"),
        SheetColumn("由谁创建"),
        SheetColumn("创建日期"),
        SheetColumn("由谁关闭"),
        SheetColumn("关闭日期"),
        SheetColumn("最后修改者"),
        SheetColumn("修改日期"),
    ]
    rows = [
        ["9001", "MES管理(#28)", "派工(#777)", "装珠工序采集异常", "已关闭", "曾光江", "2026-11-10", "曾光江", "2026-11-12", "曾光江", "2026-11-12"],
        ["9002", "MES管理(#28)", "生产计划(#779)", "排产校验缺失", "激活", "曾光江", "2026-11-10", "", "0000-00-00", "曾光江", "2026-11-11"],
        ["9003", "MES管理(#28)", "派工(#777)", "其他人的Bug", "激活", "李四", "2026-11-10", "", "0000-00-00", "", "0000-00-00"],
    ]
    write_xlsx_workbook(xlsx_path, [SheetSpec(name="Bug列表", columns=cols, rows=rows)])

    # 文件 2：重复包含 9001 的 CSV，验证目录合并与自动去重
    csv_path = zt_dir / "dup_export"
    csv_path.write_text(
        '"Bug编号","所属产品","所属模块","Bug标题","Bug状态","由谁创建","创建日期","由谁关闭","关闭日期"\n'
        '"9001","MES管理(#28)","派工(#777)","装珠工序采集异常","已关闭","曾光江","2026-11-10","曾光江","2026-11-12"\n',
        encoding="utf-8-sig",
    )

    res = load_zentao_events(
        zt_dir,
        start_date=date(2026, 11, 1),
        end_date=date(2026, 11, 30),
        target_user="曾光江",
        default_project="MES",
    )
    assert res.files_loaded == 2
    assert set(res.events_by_date.keys()) == {"2026-11-10", "2026-11-11", "2026-11-12"}
    assert len(res.events_by_date["2026-11-10"]) == 2  # 9001 未重复，9003 已排除
    assert res.events_by_date["2026-11-11"][0].action == "edited"
    assert res.events_by_date["2026-11-12"][0].action == "closed"

    # 验证周末禅道日期在无考勤接口时能自动推断为周末加班日
    inferred_att = infer_attendance_from_git(
        date(2026, 12, 25),
        date(2026, 12, 27),
        {},
        WorklogConfig(),
        extra_activity_dates={"2026-12-26"},  # 周六
    )
    by_d = {a.work_date: a for a in inferred_att}
    assert "2026-12-26" in by_d and by_d["2026-12-26"].is_working_day is True
    assert "2026-12-27" not in by_d


# ============================================================
# 2. 测试（QA）端到端：真实禅道 CSV + 个人用例提交 + 同仓研发动态补空白日
# ============================================================


def test_qa_role_with_real_zentao_and_team_git_fallback(tmp_path: Path) -> None:
    repo = tmp_path / "SMT.MES.All.Manage"
    repo.mkdir()
    _git(repo, "init")

    # 研发在 12-03 提交代码，测试 曾光江 在 12-04 仅提交了测试用例文档，在 12-01/12-02/12-03 有真实禅道记录
    _commit_file(
        repo,
        "src/ProductionPlan.cs",
        "// dev work\n",
        author_name="王泽龙",
        author_email="wangzelong@example.com",
        commit_date="2026-12-03T15:00:00+08:00",
        message="feat: 新增生产计划最小产量校验与排产预检逻辑",
    )
    _commit_file(
        repo,
        "docs/测试/MES_生产计划测试用例_v2.xlsx",
        "placeholder\n",
        author_name="曾光江",
        author_email="zenggj@example.com",
        commit_date="2026-12-04T14:20:00+08:00",
        message="update",
    )

    att_file = tmp_path / "att.json"
    att_file.write_text(
        json.dumps(
            {
                "Data": [
                    {"WorkDate": "2026-12-03", "ClockIn": "08:36", "ClockOut": "17:38", "Status": "正常"},
                    {"WorkDate": "2026-12-04", "ClockIn": "08:37", "ClockOut": "17:35", "Status": "正常"},
                    {"WorkDate": "2026-12-05", "ClockIn": "08:40", "ClockOut": "17:30", "Status": "周末加班"},
                ]
            }
        ),
        encoding="utf-8",
    )

    sample_csv = tmp_path / "csv"
    sample_csv.write_text(_SAMPLE_ZENTAO_CSV, encoding="utf-8-sig")
    cfg = load_config(Path(__file__).resolve().parent.parent / "config.yaml")
    cfg.output.dir = str(tmp_path / "output")
    cfg.git = GitConfig(
        repos=[RepoConfig(type="local", path=str(repo), name="SMT.MES.All.Manage", project_name="MES")],
        authors=["zenggj@example.com"],
    )
    cfg.worklog.role = "qa"
    cfg.worklog.employee_name = "曾光江"
    cfg.worklog.default_project = "MES"

    class StubQaRunner(AgyRunner):
        def __init__(self) -> None:
            super().__init__(AgyConfig())
            self.prompts: list[str] = []

        def generate_structured(self, prompt: str, model_cls):
            self.prompts.append(prompt)
            return WorklogAiBatchResult(
                summary="推进 MES 功能测试与用例更新。",
                entries=[
                    WorklogAiEntry(
                        slot_id="2026-12-03#1",
                        task="测试生产计划与工单排程模块功能，提报相关bug",
                        source_type="zentao",
                        zentao_refs=["9101"],
                    ),
                    WorklogAiEntry(
                        slot_id="2026-12-04#1",
                        task="补充完善生产计划模块测试用例并梳理测试数据",
                        source_type="doc",
                    ),
                    WorklogAiEntry(
                        slot_id="2026-12-05#1",
                        task="跟进生产计划最小产量校验修复项回归验证",
                        source_type="inferred",
                    ),
                ],
            )

    runner = StubQaRunner()
    console = Console(record=True, width=160)
    draft = run_worklog_flow(
        cfg,
        MockPerfApiClient(cfg),
        console,
        start_date=date(2026, 12, 3),
        end_date=date(2026, 12, 5),
        attendance_file=att_file,
        role_override="qa",
        zentao_file=sample_csv,
        ai_runner=runner,
    )

    assert len(draft.entries) == 3
    assert draft.entries[0].source_type == "zentao"
    assert draft.entries[1].source_type == "doc"
    assert draft.entries[2].source_type == "inferred"
    assert draft.zentao_backed_count == 1

    # 校验 Prompt 透传了：禅道聚合模块、文档提交文件名、以及 12-05 空白日的团队研发动态
    p0 = runner.prompts[0]
    assert "当天禅道 Bug 记录" in p0
    assert "MES_生产计划测试用例_v2.xlsx" in p0
    assert "新增生产计划最小产量校验与排产预检逻辑" in p0
    assert "测试（QA）视角写作要点" in p0


# ============================================================
# 3. 混合角色（领导同时负责 MES 需求 pm + ERP 开发 dev）& 跨批衔接
# ============================================================


def test_hybrid_leader_repo_roles_and_dynamic_empty_day_and_batch_continuity(tmp_path: Path) -> None:
    erp_repo = tmp_path / "ERP.Service"
    mes_repo = tmp_path / "SMT.MES.Manage"
    erp_repo.mkdir()
    mes_repo.mkdir()
    _git(erp_repo, "init")
    _git(mes_repo, "init")

    # 领导在 ERP 写了代码，在 MES 仅 12-02 交了一份需求方案；MES 研发在 12-04/12-05 推进了品质协同开发
    _commit_file(
        erp_repo,
        "src/OrderApi.cs",
        "// erp1\n",
        author_name="领导",
        author_email="lead@example.com",
        commit_date="2026-12-01T10:30:00+08:00",
        message="feat: 优化ERP销售订单返包接口",
    )
    _commit_file(
        erp_repo,
        "src/OrderApi.cs",
        "// erp2\n",
        author_name="领导",
        author_email="lead@example.com",
        commit_date="2026-12-02T11:00:00+08:00",
        message="fix: 修复ERP出库单状态同步异常",
    )
    _commit_file(
        mes_repo,
        "docs/MES/品质协同需求方案_v2.docx",
        "spec\n",
        author_name="领导",
        author_email="lead@example.com",
        commit_date="2026-12-02T16:00:00+08:00",
        message="update",
    )
    _commit_file(
        mes_repo,
        "src/QualitySync.cs",
        "// mes dev\n",
        author_name="研发A",
        author_email="deva@example.com",
        commit_date="2026-12-04T14:00:00+08:00",
        message="feat: 实现品质协同送检推送QMS接口",
    )

    att_file = tmp_path / "lead_att.json"
    att_file.write_text(
        json.dumps(
            {
                "Data": [
                    {"WorkDate": f"2026-12-{d:02d}", "ClockIn": "08:35", "ClockOut": "17:35", "Status": "正常"}
                    for d in (1, 2, 3, 4, 7, 8)
                ]
            }
        ),
        encoding="utf-8",
    )

    cfg = load_config(Path(__file__).resolve().parent.parent / "config.yaml")
    cfg.output.dir = str(tmp_path / "output")
    cfg.git = GitConfig(
        repos=[
            RepoConfig(type="local", path=str(erp_repo), name="ERP.Service", project_name="成都诊断ERP", role="dev"),
            RepoConfig(type="local", path=str(mes_repo), name="SMT.MES.Manage", project_name="MES", role="pm"),
        ],
        authors=["lead@example.com"],
    )
    cfg.worklog.role = "dev"
    cfg.worklog.employee_name = "领导"
    cfg.worklog.default_project = "成都诊断ERP"
    cfg.worklog.max_days_per_ai_batch = 5  # 6 天共 7 槽位 -> 自动拆成 2 批以测试跨批衔接

    class StubSelfEvalApiClient(MockPerfApiClient):
        def get_form_by_month(self, month: str) -> PerfForm | None:
            return PerfForm(
                form_id="f-12",
                month=month,
                title=f"{month} 绩效考核表",
                employee_name="领导",
                items=[PerfGoalItem(item_id="i1", title="ERP开发与MES需求管理", weight=100, target_metric="1、MES需求方案\n2、ERP开发")],
                staff_self_evaluate="\n".join(f"{i}. 完成第{i}项核心交付" for i in range(1, 9)),
            )

    class StubHybridRunner(AgyRunner):
        def __init__(self) -> None:
            super().__init__(AgyConfig())
            self.prompts: list[str] = []

        def generate_structured(self, prompt: str, model_cls):
            self.prompts.append(prompt)
            if len(self.prompts) == 1:
                return WorklogAiBatchResult(
                    summary="批次1",
                    entries=[
                        WorklogAiEntry(slot_id="2026-12-01#1", task="优化ERP销售订单返包接口", source_type="git"),
                        WorklogAiEntry(slot_id="2026-12-02#1", task="修复ERP出库单状态同步异常", source_type="git"),
                        WorklogAiEntry(slot_id="2026-12-02#2", task="更新MES品质协同需求方案文档", source_type="doc"),
                        # 空白日动态选择 MES（合法候选项目）
                        WorklogAiEntry(
                            slot_id="2026-12-03#1",
                            project="MES",
                            task="组织MES品质协同送检需求评审并对齐QMS口径",
                            source_type="inferred",
                        ),
                        # 空白日若返回非法项目名应被安全忽略回退默认项目
                        WorklogAiEntry(
                            slot_id="2026-12-04#1",
                            project="不存在的项目",
                            task="跟进ERP联调问题排查与方案确认",
                            source_type="inferred",
                        ),
                    ],
                )
            return WorklogAiBatchResult(
                summary="批次2",
                entries=[
                    WorklogAiEntry(slot_id="2026-12-07#1", project="MES", task="跟进MES品质协同开发答疑与验收", source_type="inferred"),
                    WorklogAiEntry(slot_id="2026-12-08#1", project="成都诊断ERP", task="排查ERP接口联调异常", source_type="inferred"),
                ],
            )

    runner = StubHybridRunner()
    draft, _ = generate_worklog_draft(
        cfg,
        api_client=StubSelfEvalApiClient(cfg),
        start_date=date(2026, 12, 1),
        end_date=date(2026, 12, 8),
        attendance_file=att_file,
        ai_runner=runner,
    )

    assert len(runner.prompts) == 2
    by_id = {e.slot_id: e for e in draft.entries}

    # 12-01 ERP dev
    assert by_id["2026-12-01#1"].project == "成都诊断ERP"
    assert by_id["2026-12-01#1"].role == "dev"
    # 12-02 同天拆条：ERP(dev) + MES(pm/doc)
    assert by_id["2026-12-02#1"].project == "成都诊断ERP" and by_id["2026-12-02#1"].role == "dev"
    assert by_id["2026-12-02#2"].project == "MES" and by_id["2026-12-02#2"].role == "pm"
    assert by_id["2026-12-02#2"].source_type == "doc"
    # 12-03 空白日动态择优切换为 MES(pm)
    assert by_id["2026-12-03#1"].project == "MES" and by_id["2026-12-03#1"].role == "pm"
    # 12-04 非法项目名被拦截，保持候选默认项目
    assert by_id["2026-12-04#1"].project in ("成都诊断ERP", "MES")

    # 校验：批次 1 包含完整 8 行自评（不再截断前 5 行）、MES 文档文件名、MES 团队动态与动态择优标记
    assert "完成第8项核心交付" in runner.prompts[0]
    assert "品质协同需求方案_v2.docx" in runner.prompts[0]
    assert "实现品质协同送检推送QMS接口" in runner.prompts[0]
    assert "可多项目动态择优" in runner.prompts[0]

    # 校验：批次 2 自动携带批次 1 末尾 3 天日志做跨批连贯衔接
    assert "上一批次末尾日志衔接" in runner.prompts[1]
    assert "组织MES品质协同送检需求评审并对齐QMS口径" in runner.prompts[1]
