"""每日工作日志、考勤解析与 Excel 导出模块单元测试与端到端测试。"""

from __future__ import annotations

import json
import subprocess
import xml.etree.ElementTree as ET
import zipfile
from datetime import date
from pathlib import Path

from rich.console import Console

from src.agy_runner import AgyRunner
from src.api_client import MockPerfApiClient
from src.attendance import (
    DailyAttendance,
    allocate_project_slots,
    infer_attendance_from_git,
    load_attendance_file,
    normalize_work_times,
    parse_attendance_payload,
    render_attendance_endpoint_request,
)
from src.capture_importer import CapturedRequest, build_attendance_endpoint_from_capture
from src.config import (
    AgyConfig,
    EndpointConfig,
    GitConfig,
    RepoConfig,
    WorklogConfig,
    infer_project_name_from_repo,
    load_config,
)
from src.git_collector import CommitRecord
from src.main import run_worklog_flow
from src.worklog import (
    WorklogAiBatchResult,
    WorklogAiEntry,
    build_worklog_slots,
    calc_work_duration,
    format_worklog_datetime,
)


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


# ============================================================
# 1. 项目名推断 & 打卡时间规整规则
# ============================================================


def test_infer_project_name_from_repo() -> None:
    assert infer_project_name_from_repo("SMT.MES.All.Manage", r"D:\projects\MES\SMT.MES.All.Manage") == "MES"
    assert infer_project_name_from_repo("SMT.WMS.Service") == "WMS"
    assert infer_project_name_from_repo("Seamaty.QMS.Web") == "QMS"
    assert infer_project_name_from_repo("Diag.ERP.Backend") == "成都诊断ERP"
    assert infer_project_name_from_repo("Intl.ERP.Api") == "国际ERP系统"
    repo = RepoConfig(type="local", path=".", name="SMT.MES.All.Manage", project_name="MES")
    assert repo.effective_project_name() == "MES"


def test_normalize_work_times_rules() -> None:
    cfg = WorklogConfig()

    # 1) 正常班：08:35 ~ 17:38 -> 08:40 ~ 17:30
    n1 = normalize_work_times(
        DailyAttendance(work_date="2026-12-01", clock_in="08:35", clock_out="17:38", source="api"),
        cfg,
    )
    assert (n1.start_hhmm, n1.end_hhmm, n1.is_overtime) == ("08:40", "17:30", False)

    # 2) 晚走未超宽限期（18:10）仍算正常班 17:30
    n2 = normalize_work_times(
        DailyAttendance(work_date="2026-12-02", clock_in="08:44", clock_out="18:10", source="api"),
        cfg,
    )
    assert (n2.start_hhmm, n2.end_hhmm, n2.is_overtime) == ("08:40", "17:30", False)

    # 3) 典型加班：20:52 / 21:14 -> 21:00
    n3 = normalize_work_times(
        DailyAttendance(work_date="2026-12-03", clock_in="08:38", clock_out="20:52", source="api"),
        cfg,
    )
    assert (n3.start_hhmm, n3.end_hhmm, n3.is_overtime) == ("08:40", "21:00", True)

    n4 = normalize_work_times(
        DailyAttendance(work_date="2026-12-04", clock_in="08:40", clock_out="21:14", source="api"),
        cfg,
    )
    assert (n4.start_hhmm, n4.end_hhmm, n4.is_overtime) == ("08:40", "21:00", True)

    # 4) 上午请假：13:18 上班 -> 13:15 ~ 17:30
    n5 = normalize_work_times(
        DailyAttendance(work_date="2026-12-07", clock_in="13:18", clock_out="17:35", source="api"),
        cfg,
    )
    assert (n5.start_hhmm, n5.end_hhmm, n5.is_overtime) == ("13:15", "17:30", False)

    # 5) 下午请假：12:04 下班 -> 08:40 ~ 12:00
    n6 = normalize_work_times(
        DailyAttendance(work_date="2026-12-08", clock_in="08:39", clock_out="12:04", source="api"),
        cfg,
    )
    assert (n6.start_hhmm, n6.end_hhmm, n6.is_overtime) == ("08:40", "12:00", False)

    # 6) 周末加班打卡：2026-12-05 (周六)
    n7 = normalize_work_times(
        DailyAttendance(work_date="2026-12-05", clock_in="08:55", clock_out="17:40", source="api"),
        cfg,
    )
    assert (n7.start_hhmm, n7.end_hhmm, n7.is_overtime) == ("09:00", "17:30", True)


def test_allocate_project_slots_and_duration_format() -> None:
    single = allocate_project_slots("08:40", "21:00", [("MES", 5)])
    assert single == [("MES", "08:40", "21:00")]

    multi = allocate_project_slots("08:40", "17:30", [("WMS", 2), ("成都诊断ERP", 4)])
    assert len(multi) == 2
    assert multi[0][0] == "WMS" and multi[0][1] == "08:40"
    assert multi[1][0] == "成都诊断ERP" and multi[1][2] == "17:30"
    assert multi[0][2] == multi[1][1]  # 首尾相连无空隙

    assert format_worklog_datetime("2026-05-06", "08:40") == "2026年5月6日 08:40"
    hours, frac = calc_work_duration("08:40", "17:30")
    assert hours == 8.83
    assert abs(frac - 530 / 1440) < 1e-6


# ============================================================
# 2. 考勤接口抓包模板化、解析与 CSV 导入
# ============================================================


def test_attendance_capture_templatize_and_render() -> None:
    cap = CapturedRequest(
        method="POST",
        url="https://miniapi.seamaty.net/Attendance/Clock/GetMonthRecords?month=2026-12&userID=10001",
        base_url="https://miniapi.seamaty.net",
        path="/Attendance/Clock/GetMonthRecords",
        query_params={"month": "2026-12", "userID": "10001"},
        request_body={"StartDate": "2026-12-01", "EndDate": "2026-12-31", "Year": "2026", "Month": "12"},
        status_code=200,
        response_json={"Code": 0, "Data": []},
    )
    ep = build_attendance_endpoint_from_capture(cap)
    assert ep.query_template == {"month": "{month}", "userID": "{user_id}"}
    assert ep.body_template == {
        "StartDate": "{start_date}",
        "EndDate": "{end_date}",
        "Year": "{year}",
        "Month": "{month_no_zero}",
    }

    rendered_path, body = render_attendance_endpoint_request(ep, month="2026-11", user_id="99999")
    assert "month=2026-11" in rendered_path
    assert "userID=99999" in rendered_path
    assert body == {
        "StartDate": "2026-11-01",
        "EndDate": "2026-11-30",
        "Year": "2026",
        "Month": "11",
    }


def test_parse_attendance_payload_and_csv(tmp_path: Path) -> None:
    payload = {
        "Code": 0,
        "Data": [
            {"KQDate": "2026-12-01", "FirstTime": "2026-12-01 08:36:12", "LastTime": "2026-12-01 17:39:00", "Status": "正常"},
            {"KQDate": "2026-12-02", "FirstTime": "", "LastTime": "", "Status": "年假"},
            {"KQDate": "2026-12-05", "PunchTimes": ["08:42", "18:55"], "Status": "周末加班"},
            {"KQDate": "2026-12-06", "Status": "休息", "IsRest": True},
        ],
    }
    recs = parse_attendance_payload(
        payload,
        start_date=date(2026, 12, 1),
        end_date=date(2026, 12, 6),
        source="api",
    )
    by_d = {r.work_date: r for r in recs}
    assert by_d["2026-12-01"].is_working_day is True
    assert by_d["2026-12-01"].clock_in == "08:36"
    assert by_d["2026-12-01"].clock_out == "17:39"
    assert by_d["2026-12-02"].is_working_day is False
    assert by_d["2026-12-05"].is_working_day is True
    assert by_d["2026-12-05"].clock_out == "18:55"
    assert by_d["2026-12-06"].is_working_day is False

    csv_file = tmp_path / "att.csv"
    csv_file.write_text(
        "日期,上班打卡,下班打卡,状态\n"
        "2026-12-01,08:34,17:42,正常\n"
        "2026-12-02,08:39,20:58,加班\n"
        "2026-12-03,,,调休\n",
        encoding="utf-8-sig",
    )
    csv_recs = load_attendance_file(csv_file, start_date=date(2026, 12, 1), end_date=date(2026, 12, 5))
    assert len(csv_recs) == 3
    assert [r.work_date for r in csv_recs if r.is_working_day] == ["2026-12-01", "2026-12-02"]


def test_parse_seamaty_real_attendance_stream_format() -> None:
    """验证公司真实接口 GetAttendancestatebaseDataList（按单次打卡流水平铺 + null 休息日）的精确解析。"""
    payload = {
        "Code": 0,
        "BusCode": 0,
        "Msg": None,
        "Data": [
            {"DateTime": "2026-12-27 00:00:00", "Name": "张三", "AttendanceTime": None},
            {"DateTime": "2026-12-26 00:00:00", "Name": "张三", "AttendanceTime": "2026-12-26 09:01:34"},
            {"DateTime": "2026-12-26 00:00:00", "Name": "张三", "AttendanceTime": "2026-12-26 11:55:35"},
            {"DateTime": "2026-12-26 00:00:00", "Name": "张三", "AttendanceTime": "2026-12-26 17:30:59"},
            {"DateTime": "2026-12-24 00:00:00", "Name": "张三", "AttendanceTime": "2026-12-24 08:31:02"},
            {"DateTime": "2026-12-24 00:00:00", "Name": "张三", "AttendanceTime": "2026-12-24 17:31:32"},
            {"DateTime": "2026-12-24 00:00:00", "Name": "张三", "AttendanceTime": "2026-12-24 20:05:44"},
            {"DateTime": "2026-12-31 00:00:00", "Name": "张三", "AttendanceTime": "2026-12-31 08:33:00"},
        ],
    }
    recs = parse_attendance_payload(
        payload,
        start_date=date(2026, 12, 24),
        end_date=date(2026, 12, 31),
        source="api",
    )
    by_d = {r.work_date: r for r in recs}
    assert by_d["2026-12-27"].is_working_day is False
    assert by_d["2026-12-26"].is_working_day is True
    assert (by_d["2026-12-26"].clock_in, by_d["2026-12-26"].clock_out) == ("09:01", "17:30")
    assert (by_d["2026-12-24"].clock_in, by_d["2026-12-24"].clock_out) == ("08:31", "20:05")
    assert (by_d["2026-12-31"].clock_in, by_d["2026-12-31"].clock_out) == ("08:33", "")

    cfg = WorklogConfig()
    n24 = normalize_work_times(by_d["2026-12-24"], cfg)
    assert (n24.start_hhmm, n24.end_hhmm, n24.is_overtime) == ("08:40", "20:00", True)
    n26 = normalize_work_times(by_d["2026-12-26"], cfg)
    assert (n26.start_hhmm, n26.end_hhmm, n26.is_overtime) == ("09:00", "17:30", True)
    n31 = normalize_work_times(by_d["2026-12-31"], cfg)
    assert (n31.start_hhmm, n31.end_hhmm) == ("08:40", "17:30")

    # 验证请求体 UserID 自动转为整型
    ep = EndpointConfig(
        method="POST",
        path="/Performance/EnterpriseWeChatRelatedMethod/GetAttendancestatebaseDataList",
        body_template={"Month": "{month}", "UserID": "{user_id}"},
    )
    _path, body = render_attendance_endpoint_request(ep, month="2026-12", user_id="10001")
    assert body == {"Month": "2026-12", "UserID": 10001}


def test_infer_attendance_from_git_handles_overtime_and_weekend() -> None:
    cfg = WorklogConfig()
    commits_by_date = {
        "2026-12-01": [
            CommitRecord(
                repo_name="MES",
                project_name="MES",
                short_hash="aaa111",
                committed_at="2026-12-01 20:50:00 +0800",
                author_name="张三",
                author_email="test@example.com",
                subject="feat: 晚间修复联调问题",
            )
        ],
        "2026-12-05": [  # 周六
            CommitRecord(
                repo_name="MES",
                project_name="MES",
                short_hash="bbb222",
                committed_at="2026-12-05 16:30:00 +0800",
                author_name="张三",
                author_email="test@example.com",
                subject="fix: 周末紧急修复发料单 bug",
            )
        ],
    }
    inferred = infer_attendance_from_git(date(2026, 12, 1), date(2026, 12, 6), commits_by_date, cfg)
    by_d = {r.work_date: r for r in inferred}
    assert by_d["2026-12-01"].clock_out == "20:50"
    assert "2026-12-05" in by_d and by_d["2026-12-05"].is_working_day is True
    assert "2026-12-06" not in by_d  # 周日无提交不计入


# ============================================================
# 3. 方案 A 槽位排期（单项目1条 / 跨项目拆条 / 无提交带上下文）
# ============================================================


def test_option_a_slot_planning(tmp_path: Path) -> None:
    cfg = load_config(Path(__file__).resolve().parent.parent / "config.yaml")
    cfg.worklog.split_strategy = "by_day_project"

    attendance = [
        DailyAttendance(work_date="2026-12-01", clock_in="08:35", clock_out="21:02", source="api"),
        DailyAttendance(work_date="2026-12-02", clock_in="08:38", clock_out="17:35", source="api"),
        DailyAttendance(work_date="2026-12-03", clock_in="08:39", clock_out="17:32", source="api"),
    ]
    commits_by_date = {
        # Day 1: 仅 MES（虽加班到 21:00，方案 A 仍合并为 1 条）
        "2026-12-01": [
            CommitRecord(
                repo_name="MES", project_name="MES", short_hash="c1",
                committed_at="2026-12-01 10:00:00 +0800", author_name="张三", author_email="a@b.c", subject="feat: 发料单"
            ),
            CommitRecord(
                repo_name="MES", project_name="MES", short_hash="c2",
                committed_at="2026-12-01 20:30:00 +0800", author_name="张三", author_email="a@b.c", subject="fix: 领料校验"
            ),
        ],
        # Day 2: 无提交（应携带 Day 1 和 Day 3 的上下文）
        # Day 3: 同时提交了 WMS 和 成都诊断ERP（方案 A 自动拆为 2 条且时间衔接）
        "2026-12-03": [
            CommitRecord(
                repo_name="WMS", project_name="WMS", short_hash="c3",
                committed_at="2026-12-03 10:30:00 +0800", author_name="张三", author_email="a@b.c", subject="feat: WMS入库"
            ),
            CommitRecord(
                repo_name="ERP", project_name="成都诊断ERP", short_hash="c4",
                committed_at="2026-12-03 15:00:00 +0800", author_name="张三", author_email="a@b.c", subject="fix: ERP出库单"
            ),
            CommitRecord(
                repo_name="ERP", project_name="成都诊断ERP", short_hash="c5",
                committed_at="2026-12-03 16:40:00 +0800", author_name="张三", author_email="a@b.c", subject="fix: ERP箱唛"
            ),
        ],
    }

    slots = build_worklog_slots(attendance, commits_by_date, cfg, default_project="MES")
    assert len(slots) == 4
    # Day 1: 1 条加班 08:40 -> 21:00
    assert slots[0].work_date == "2026-12-01"
    assert slots[0].project == "MES"
    assert (slots[0].start_hhmm, slots[0].end_hhmm) == ("08:40", "21:00")
    assert slots[0].is_overtime is True

    # Day 2: 无提交，携带前后文
    assert slots[1].work_date == "2026-12-02"
    assert slots[1].day_commits == []
    assert len(slots[1].prev_context_commits) == 2
    assert len(slots[1].next_context_commits) == 3

    # Day 3: 跨项目拆成 2 条，首尾相连
    assert slots[2].work_date == "2026-12-03" and slots[2].project == "WMS"
    assert slots[3].work_date == "2026-12-03" and slots[3].project == "成都诊断ERP"
    assert slots[2].start_hhmm == "08:40"
    assert slots[2].end_hhmm == slots[3].start_hhmm
    assert slots[3].end_hhmm == "17:30"


# ============================================================
# 4. 端到端生成与 Excel (.xlsx) / MD / TSV / JSON 校验
# ============================================================


def test_end_to_end_worklog_flow_and_xlsx_export(tmp_path: Path) -> None:
    repo = tmp_path / "SMT.MES.All.Manage"
    repo.mkdir()
    _git(repo, "init")
    _git(repo, "config", "user.name", "张三")
    _git(repo, "config", "user.email", "zhangsan@example.com")

    (repo / "module.cs").write_text("// v1\n", encoding="utf-8")
    _git(repo, "add", ".")
    _git(
        repo,
        "commit",
        "-m",
        "feat: 重构线边仓发料单核对与退料逻辑",
        env_extra={
            "GIT_AUTHOR_DATE": "2026-12-01T11:20:00+08:00",
            "GIT_COMMITTER_DATE": "2026-12-01T11:20:00+08:00",
        },
    )
    (repo / "module.cs").write_text("// v2\n", encoding="utf-8")
    _git(repo, "add", ".")
    _git(
        repo,
        "commit",
        "-m",
        "fix: 修复 PDA 扫码领料批次校验异常",
        env_extra={
            "GIT_AUTHOR_DATE": "2026-12-03T19:45:00+08:00",
            "GIT_COMMITTER_DATE": "2026-12-03T19:45:00+08:00",
        },
    )

    att_file = tmp_path / "dec_attendance.json"
    att_file.write_text(
        json.dumps(
            {
                "Code": 0,
                "Data": [
                    {"WorkDate": "2026-12-01", "ClockIn": "08:36", "ClockOut": "17:38", "Status": "正常"},
                    {"WorkDate": "2026-12-02", "ClockIn": "08:39", "ClockOut": "17:35", "Status": "正常"},
                    {"WorkDate": "2026-12-03", "ClockIn": "08:35", "ClockOut": "21:05", "Status": "加班"},
                    {"WorkDate": "2026-12-04", "ClockIn": "", "ClockOut": "", "Status": "年假"},
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    cfg = load_config(Path(__file__).resolve().parent.parent / "config.yaml")
    cfg.output.dir = str(tmp_path / "output")
    cfg.git = GitConfig(
        repos=[RepoConfig(type="local", path=str(repo), name="SMT.MES.All.Manage", project_name="MES")],
        authors=["zhangsan@example.com"],
    )
    cfg.worklog.employee_name = "张三"
    cfg.worklog.default_project = "MES"
    cfg.worklog.max_days_per_ai_batch = 5

    class StubWorklogRunner(AgyRunner):
        def __init__(self) -> None:
            super().__init__(AgyConfig())
            self.prompts: list[str] = []

        def generate_structured(self, prompt: str, model_cls):
            self.prompts.append(prompt)
            assert model_cls is WorklogAiBatchResult
            return WorklogAiBatchResult(
                summary="12月初推进 MES 储运协同与 PDA 联调。",
                entries=[
                    WorklogAiEntry(
                        slot_id="2026-12-01#1",
                        task="1. 重构线边仓发料单核对与退料逻辑\n2. 补充单元测试并自测通过",
                        source_type="git",
                        commit_refs=["abc123"],
                    ),
                    WorklogAiEntry(
                        slot_id="2026-12-02#1",
                        task="梳理 PDA 扫码领料批次校验规则并与测试对齐接口口径",
                        source_type="inferred",
                        commit_refs=[],
                    ),
                    WorklogAiEntry(
                        slot_id="2026-12-03#1",
                        task="1. 修复 PDA 扫码领料批次校验异常\n2. 完成测试环境联调回归与问题收口",
                        source_type="git",
                        commit_refs=["def456"],
                    ),
                ],
            )

    runner = StubWorklogRunner()
    client = MockPerfApiClient(cfg)
    console = Console(record=True, width=160)

    draft = run_worklog_flow(
        cfg,
        client,
        console,
        start_date=date(2026, 12, 1),
        end_date=date(2026, 12, 4),
        attendance_file=att_file,
        ai_runner=runner,
    )

    assert len(draft.entries) == 3  # 12-04 年假自动跳过
    assert draft.git_backed_count == 2
    assert draft.inferred_count == 1
    assert draft.overtime_count == 1
    assert draft.entries[0].start_time == "2026年12月1日 08:40"
    assert draft.entries[0].end_time == "2026年12月1日 17:30"
    assert draft.entries[2].end_time == "2026年12月3日 21:00"
    assert "重构线边仓发料单核对与退料逻辑" in runner.prompts[0]

    out_dir = tmp_path / "output" / "worklog" / "2026-12-01_to_2026-12-04"
    xlsx_path = out_dir / "工作日志_2026-12-01_to_2026-12-04.xlsx"
    md_path = out_dir / "worklog_2026-12-01_to_2026-12-04.md"
    tsv_path = out_dir / "worklog_2026-12-01_to_2026-12-04.tsv"
    json_path = out_dir / "worklog_2026-12-01_to_2026-12-04.json"

    for p in (xlsx_path, md_path, tsv_path, json_path):
        assert p.is_file(), f"缺少导出文件: {p}"

    # 校验生成的 .xlsx 结构与单元格内容完全合法（仅含「工作日志表」，不含「核对明细」）
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        names = set(zf.namelist())
        assert {"[Content_Types].xml", "xl/workbook.xml", "xl/styles.xml", "xl/worksheets/sheet1.xml"}.issubset(names)
        assert "xl/worksheets/sheet2.xml" not in names

        wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
        ns = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        sheet_names = [el.attrib["name"] for el in wb_xml.findall(".//s:sheet", ns)]
        assert sheet_names == ["工作日志表"]

        s1 = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
        rows = s1.findall(".//s:sheetData/s:row", ns)
        assert len(rows) == 4  # 1 header + 3 data rows

        def _row_values(row_el: ET.Element) -> list[str]:
            vals: list[str] = []
            for c in row_el.findall("s:c", ns):
                t = c.attrib.get("t")
                if t == "inlineStr":
                    vals.append("".join(el.text or "" for el in c.iter() if el.tag.endswith("}t")))
                else:
                    v = c.find("s:v", ns)
                    vals.append(v.text if (v is not None and v.text is not None) else "")
            return vals

        assert _row_values(rows[0]) == ["项目", "拆解任务", "开始时间", "结束时间", "人员", "工时"]
        row1 = _row_values(rows[1])
        assert row1[0] == "MES"
        assert "\n" in row1[1]  # 换行符完整保留
        assert row1[2] == "2026年12月1日 08:40"
        assert row1[3] == "2026年12月1日 17:30"
        assert row1[4] == "张三"
        assert abs(float(row1[5]) - 530 / 1440) < 1e-6

        row3 = _row_values(rows[3])
        assert row3[3] == "2026年12月3日 21:00"
        assert abs(float(row3[5]) - 740 / 1440) < 1e-6

    # 校验终端实时任务清单包含勾选标记，且完成摘要仅展示 Excel 路径、不刷屏展示 Markdown/TSV/JSON
    exported_console = console.export_text()
    compact_console = "".join(exported_console.split())
    assert "✓" in exported_console
    assert "扫描 Git 仓库提交记录" in exported_console
    assert "导出 Excel" in exported_console
    assert "Excel文件：" in compact_console
    assert "工作日志_2026-12-01_to_2026-12-04.xlsx" in compact_console
    assert "Markdown 预览" not in exported_console
    assert "TSV 文本" not in exported_console


def test_task_checklist_dynamic_replace_and_failure_marking() -> None:
    """验证实时任务清单组件：动态展开批次、打勾状态与异常自动标红失败。"""
    import pytest
    from src.task_progress import TaskChecklist

    console = Console(record=True)
    cl = TaskChecklist(
        console,
        title="测试任务清单",
        steps=[("s1", "步骤一"), ("ai", "调用 AI"), ("s3", "导出文件")],
    )
    with pytest.raises(RuntimeError, match="boom"):
        with cl:
            cl.start("s1")
            cl.complete("s1", detail="ok")
            cl.replace_step("ai", [("ai_1", "调用 AI 第 1/2 批"), ("ai_2", "调用 AI 第 2/2 批")])
            cl.start("ai_1")
            cl.complete("ai_1")
            cl.start("ai_2")
            raise RuntimeError("boom")

    statuses = {s.key: s.status for s in cl.steps}
    assert statuses == {"s1": "done", "ai_1": "done", "ai_2": "failed", "s3": "pending"}
    out = console.export_text()
    assert "✓" in out and "✗" in out and "调用 AI 第 1/2 批" in out


def test_two_level_interactive_menu_navigation(tmp_path: Path, monkeypatch) -> None:
    """验证新的一二级主菜单（绩效管理 / 工作日志 / 小程序登录与抓包 / 系统设置）切换与返回无误。"""
    from rich.prompt import Prompt
    from src.main import run_interactive_menu

    cfg_file = tmp_path / "config.yaml"
    cfg_file.write_text("configured: true\nmode: mock\noutput:\n  dir: output\n", encoding="utf-8")
    cfg = load_config(cfg_file)

    # 依次进入 [1]绩效管理(切Dry-Run并返) -> [2]工作日志(切风格并返) -> [3]小程序登录与抓包(返) -> [4]系统设置(返) -> [0]退出
    answers = iter(["1", "5", "0", "2", "3", "0", "3", "0", "4", "0", "0"])
    monkeypatch.setattr(Prompt, "ask", classmethod(lambda cls, *a, **kw: next(answers)))

    console = Console(record=True)
    rc = run_interactive_menu(
        cfg,
        console,
        initial_month="2026-12",
        initial_dry_run=False,
        initial_api_mode="mock",
    )
    assert rc == 0
    assert cfg.worklog.style == "balanced"
    rendered = console.export_text()
    for label in ("绩效管理", "工作日志", "小程序登录与抓包", "系统设置"):
        assert label in rendered


def test_resolve_employee_name_ignores_mock_form_and_falls_back_to_git(
    tmp_path: Path,
    monkeypatch,
) -> None:
    """验证 Mock 模式下不采用样本中的“张三”，优先取真实 Git 提交作者 / authors / 全局 git user.name。"""
    from src.api_client import PerfForm
    from src.git_collector import CommitRecord, GitCollectionResult, RepoGitReport
    import src.worklog as wl

    cfg_file = tmp_path / "config.yaml"
    cfg_file.write_text("configured: true\nmode: mock\ngit:\n  authors: ['ian@company.com', '李四']\n", encoding="utf-8")
    cfg = load_config(cfg_file)
    mock_form = PerfForm(form_id="f1", month="2026-12", title="测试绩效表", employee_name="张三")

    git_res = GitCollectionResult(
        period_label="2026-12",
        since="2026-12-01 00:00:00",
        until="2026-12-31 23:59:59",
        repos=[
            RepoGitReport(
                repo_name="MES",
                repo_path=str(tmp_path),
                commits=[
                    CommitRecord(
                        repo_name="MES",
                        short_hash="a1",
                        committed_at="2026-12-01 10:00:00 +0800",
                        author_name="王五",
                        author_email="w5@company.com",
                        subject="feat: init",
                    ),
                ],
            )
        ],
    )

    # 1. Mock 模式下忽略 perf_forms 中的“张三”，命中 Git 提交作者
    assert (
        wl.resolve_employee_name(cfg, perf_forms=[mock_form], git_result=git_res, allow_perf_form_name=False)
        == "王五"
    )
    # 2. Real 模式下正常使用小程序返回的真实姓名
    assert (
        wl.resolve_employee_name(cfg, perf_forms=[mock_form], git_result=git_res, allow_perf_form_name=True)
        == "张三"
    )
    # 3. 无提交记录时跳过邮箱型 authors，命中非邮箱作者
    assert wl.resolve_employee_name(cfg, perf_forms=[mock_form], git_result=None, allow_perf_form_name=False) == "李四"
    # 4. 连 config.git.authors 也为空时回退全局 git user.name
    cfg.git.authors = []
    monkeypatch.setattr(wl, "_detect_git_global_user_name", lambda: "赵六")
    assert wl.resolve_employee_name(cfg, perf_forms=[mock_form], git_result=None, allow_perf_form_name=False) == "赵六"

    # 5. Real 模式下考勤接口返回的 Name 字段也可自动识别为真实姓名（Mock 考勤记录不采用）
    from src.attendance import DailyAttendance

    real_att = [DailyAttendance(work_date="2026-12-01", clock_in="08:35", clock_out="17:35", source="api", employee_name="李政")]
    mock_att = [DailyAttendance(work_date="2026-12-01", clock_in="08:35", clock_out="17:35", source="mock", employee_name="张三")]
    assert wl.resolve_employee_name(cfg, perf_forms=[], attendance_records=real_att, allow_perf_form_name=True) == "李政"
    assert wl.resolve_employee_name(cfg, perf_forms=[], attendance_records=mock_att, allow_perf_form_name=True) == "赵六"


def test_suspicious_wecom_person_warning(tmp_path: Path) -> None:
    """验证企微推送前能识别英文/拼音 Git 用户名与未配置的占位名“张三”并给出提醒。"""
    from src.main import _get_suspicious_person_warning

    cfg_file = tmp_path / "config.yaml"
    cfg_file.write_text("configured: true\nmode: mock\n", encoding="utf-8")
    cfg = load_config(cfg_file)

    assert "不含中文" in _get_suspicious_person_warning(["lizheng"], cfg)
    assert "张三" in _get_suspicious_person_warning(["张三"], cfg)
    assert _get_suspicious_person_warning(["李政"], cfg) == ""
    # 若用户在 config.yaml 显式配置了“张三”，则不误报
    cfg.worklog.employee_name = "张三"
    assert _get_suspicious_person_warning(["张三"], cfg) == ""


def test_worklog_summary_preview_shows_person_column_first(tmp_path: Path) -> None:
    """验证工作日志生成预览表格把「人员」列放在最前面，方便核对。"""
    from src.main import _print_worklog_summary
    from src.worklog import WorklogDraft, WorklogEntry

    draft = WorklogDraft(
        period_label="2026-12",
        start_date="2026-12-01",
        end_date="2026-12-01",
        employee_name="王五",
        attendance_summary="本地测试",
        entries=[
            WorklogEntry(
                slot_id="2026-12-01#1",
                work_date="2026-12-01",
                weekday="周二",
                project="MES",
                task="完善发料单校验",
                start_time="2026年12月1日 08:40",
                end_time="2026年12月1日 17:30",
                person="王五",
                hours=8.83,
                days_fraction=0.368,
            )
        ],
    )
    console = Console(record=True, width=120)
    _print_worklog_summary(console, draft, {"xlsx": tmp_path / "out.xlsx"})
    out = console.export_text()
    header_line = next(line for line in out.splitlines() if "人员" in line and "日期" in line and "项目" in line)
    assert header_line.index("人员") < header_line.index("日期") < header_line.index("项目")
    assert "王五" in out
