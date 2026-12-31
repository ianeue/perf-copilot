"""企业微信智能表格（Smartsheet）「工作日志表」纯 Webhook 离线单元测试（全程 Mock，绝不发真实请求）。"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import httpx
import pytest

from src.config import AppConfig, load_config, save_config
from src.wecom_smartsheet import (
    WecomApiError,
    WecomUnsafeOperationError,
    WecomWebhookClient,
    assert_add_only_webhook_payload,
    assert_safe_wecom_webhook_url,
    build_add_records_request_body,
    load_sync_state,
    mask_webhook_url,
    parse_project_record_map_text,
    parse_worklog_datetime_to_ms,
    push_worklog_entries,
    validate_entries_for_wecom,
)
from src.worklog import WorklogDraft, WorklogEntry

SECRET_KEY = "SECRET_WEBHOOK_KEY_1234567890"
WEBHOOK_URL = f"https://qyapi.weixin.qq.com/cgi-bin/wedoc/smartsheet/webhook?key={SECRET_KEY}"


def _make_test_config(tmp_path: Path) -> AppConfig:
    cfg_path = tmp_path / "config.yaml"
    cfg_path.write_text("configured: true\nmode: mock\n", encoding="utf-8")
    (tmp_path / ".env").write_text(f"WECOM_WEBHOOK_URL={WEBHOOK_URL}\n", encoding="utf-8")
    cfg = load_config(cfg_path)
    cfg.worklog.wecom.project_record_map = {
        "MES": "rMes001",
        "WMS": "rWms002",
        "成都诊断ERP": "rCdErp003",
    }
    return cfg


def _make_sample_entries(count: int = 5) -> list[WorklogEntry]:
    entries: list[WorklogEntry] = []
    for i in range(1, count + 1):
        day = f"2026-12-{i:02d}"
        entries.append(
            WorklogEntry(
                slot_id=f"{day}#1",
                work_date=day,
                weekday="周四",
                project="MES" if i % 2 == 1 else "WMS",
                task=f"完善产线送检推送逻辑\n修复第 {i} 项扫码异常",
                start_time=f"2026年12月{i}日 08:40",
                end_time=f"2026年12月{i}日 17:30",
                person="张三",
                hours=8.83,
                days_fraction=0.368055556,
            )
        )
    return entries


def test_wecom_config_and_secret_isolation(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv("WECOM_WEBHOOK_URL", raising=False)

    cfg = _make_test_config(tmp_path)
    assert cfg.wecom_secrets.is_ready() is True
    assert cfg.worklog.wecom.fields.project_field_id == "fQs2hW"
    assert cfg.worklog.wecom.fields.person_field_id == "fmNv5O"
    assert SECRET_KEY not in mask_webhook_url(WEBHOOK_URL)

    # save_config 绝不把 Webhook 地址写入 config.yaml
    save_config(cfg)
    yaml_text = cfg.config_path.read_text(encoding="utf-8")
    assert SECRET_KEY not in yaml_text


def test_parse_worklog_datetime_to_ms_shanghai() -> None:
    assert parse_worklog_datetime_to_ms("2026年12月31日 08:40") == 1798677600000
    assert parse_worklog_datetime_to_ms("2026年12月31日 17:30") == 1798709400000
    assert parse_worklog_datetime_to_ms("2026-12-31 08:40:00") == 1798677600000
    assert parse_worklog_datetime_to_ms("08:40", fallback_date="2026-12-31") == 1798677600000

    with pytest.raises(ValueError):
        parse_worklog_datetime_to_ms("invalid-date")


def test_build_webhook_payload_matches_smartsheet_schema(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv("WECOM_WEBHOOK_URL", raising=False)
    monkeypatch.delenv("WECOM_USER_ID", raising=False)
    cfg = _make_test_config(tmp_path)

    entry = WorklogEntry(
        slot_id="2026-12-31#1",
        work_date="2026-12-31",
        weekday="周四",
        project="MES",
        task="完善产线送检推送逻辑\n修复扫码bug",
        start_time="2026年12月31日 08:40",
        end_time="2026年12月31日 17:30",
        person="张三",
        hours=8.83,
        days_fraction=0.368055556,
    )

    body, readable = build_add_records_request_body([entry], cfg)
    assert set(body.keys()) == {"add_records"}
    vals = body["add_records"][0]["values"]
    assert set(vals.keys()) == {"fQs2hW", "fwsQGy", "fuYBzw", "fYJEgc", "fmNv5O"}
    assert "fnTv6j" not in vals and "f4hJ9e" not in vals
    assert vals["fQs2hW"] == [{"record_id": "rMes001"}]
    assert vals["fwsQGy"] == "完善产线送检推送逻辑\n修复扫码bug"
    assert vals["fuYBzw"] == "1798677600000"
    assert vals["fYJEgc"] == "1798709400000"
    assert vals["fmNv5O"] == ["张三"]
    assert readable[0]["readable"]["项目"] == "MES (record_id=rMes001)"
    assert readable[0]["readable"]["人员"] == "张三"


def test_webhook_safety_guards_and_validation(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv("WECOM_WEBHOOK_URL", raising=False)
    monkeypatch.delenv("WECOM_USER_ID", raising=False)
    cfg = _make_test_config(tmp_path)

    with pytest.raises(WecomUnsafeOperationError):
        assert_safe_wecom_webhook_url("https://qyapi.weixin.qq.com/cgi-bin/wedoc/smartsheet/delete_records?key=abc")
    with pytest.raises(WecomUnsafeOperationError):
        assert_safe_wecom_webhook_url("https://qyapi.weixin.qq.com/cgi-bin/wedoc/smartsheet/webhook")
    # 防止不回显/手误重复粘贴两次导致 invalid webhook
    with pytest.raises(WecomUnsafeOperationError, match="重复粘贴"):
        assert_safe_wecom_webhook_url(
            "https://qyapi.weixin.qq.com/cgi-bin/wedoc/smartsheet/webhook?key=4PAJ1234Ujgn"
            "https://qyapi.weixin.qq.com/cgi-bin/wedoc/smartsheet/webhook?key=4PAJ1234Ujgn"
        )
    with pytest.raises(WecomUnsafeOperationError):
        assert_safe_wecom_webhook_url(
            "https://qyapi.weixin.qq.com/cgi-bin/wedoc/smartsheet/webhook?key=abc def"
        )
    with pytest.raises(WecomUnsafeOperationError):
        assert_add_only_webhook_payload({"update_records": []})
    with pytest.raises(WecomUnsafeOperationError):
        assert_add_only_webhook_payload({"add_records": [], "delete_records": []})

    # 未 confirmed=True 必须拦截，零网络调用
    called = False

    def fail_transport(_req: httpx.Request) -> httpx.Response:
        nonlocal called
        called = True
        raise AssertionError("未确认不应发起网络请求")

    client = WecomWebhookClient(cfg, transport=httpx.MockTransport(fail_transport))
    with pytest.raises(PermissionError):
        client.add_records([{"values": {"fwsQGy": "x"}}], confirmed=False)
    assert called is False

    # 本地前置校验拦截缺失人员姓名、缺失项目、倒挂时间
    cfg.worklog.employee_name = ""
    cfg.worklog.wecom.project_record_map = {}
    bad_entry = WorklogEntry(
        slot_id="2026-12-01#1",
        work_date="2026-12-01",
        weekday="周二",
        project="未知项目X",
        task="测试任务",
        start_time="2026年12月1日 17:30",
        end_time="2026年12月1日 08:40",
        person="",
        hours=0.0,
        days_fraction=0.0,
    )
    errs = "\n".join(validate_entries_for_wecom([bad_entry], cfg))
    assert "人员姓名为空" in errs
    assert "未知项目X" in errs
    assert "必须晚于开始时间" in errs


@pytest.mark.parametrize(
    ("errcode", "errmsg", "expected_kw"),
    [
        (40031, "invalid userid list", "中文姓名"),
        (60020, "not allow to access from your ip", "白名单"),
        (840001, "invalid webhook", "Webhook 地址无效"),
        (851003, "no authority", "无权写入"),
        (2022004, "field not found", "字段 ID"),
        (45033, "freq limit", "频率限制"),
    ],
)
def test_webhook_error_translation(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    errcode: int,
    errmsg: str,
    expected_kw: str,
) -> None:
    monkeypatch.delenv("WECOM_WEBHOOK_URL", raising=False)
    monkeypatch.delenv("WECOM_USER_ID", raising=False)
    cfg = _make_test_config(tmp_path)

    client = WecomWebhookClient(
        cfg,
        transport=httpx.MockTransport(lambda _r: httpx.Response(200, json={"errcode": errcode, "errmsg": errmsg})),
    )
    with pytest.raises(WecomApiError) as exc_info:
        client.add_records([{"values": {"fwsQGy": "x"}}], confirmed=True)
    assert exc_info.value.errcode == errcode
    assert expected_kw in str(exc_info.value)


def test_dry_run_single_test_and_batch_dedup(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv("WECOM_WEBHOOK_URL", raising=False)
    monkeypatch.delenv("WECOM_USER_ID", raising=False)
    cfg = _make_test_config(tmp_path)
    cfg.worklog.wecom.batch_size = 2
    cfg.worklog.wecom.batch_interval_seconds = 0.25

    entries = _make_sample_entries(5)
    draft = WorklogDraft(
        period_label="2026-12",
        start_date="2026-12-01",
        end_date="2026-12-05",
        employee_name="张三",
        attendance_summary="mock",
        entries=entries,
    )
    draft_dir = tmp_path / "output" / "worklog" / "2026-12"

    posts: list[dict[str, Any]] = []
    sleeps: list[float] = []
    seq = 0

    def handler(request: httpx.Request) -> httpx.Response:
        nonlocal seq
        assert request.url.path == "/cgi-bin/wedoc/smartsheet/webhook"
        assert request.url.params.get("key") == SECRET_KEY
        payload = json.loads(request.content.decode("utf-8"))
        posts.append(payload)
        out = []
        for rec in payload["add_records"]:
            seq += 1
            out.append({"record_id": f"rWH_{seq:03d}", "values": rec["values"]})
        return httpx.Response(200, json={"errcode": 0, "errmsg": "ok", "add_records": out})

    client = WecomWebhookClient(
        cfg,
        transport=httpx.MockTransport(handler),
        sleep_fn=lambda s: sleeps.append(s),
    )

    # 1) Dry-Run：零网络请求，且预览文件中绝不泄漏明文 key
    dry_res = push_worklog_entries(draft, draft_dir, cfg, client=client, dry_run=True)
    assert dry_res.dry_run is True
    assert dry_res.requested_count == 5
    assert len(posts) == 0
    preview_txt = Path(dry_res.preview_path).read_text(encoding="utf-8")
    assert SECRET_KEY not in preview_txt

    # 2) 单条首测
    r1 = push_worklog_entries(draft, draft_dir, cfg, client=client, limit=1, dry_run=False, confirmed=True)
    assert r1.pushed_count == 1
    assert r1.returned_record_ids == ["rWH_001"]
    assert len(posts) == 1
    assert "2026-12-01#1" in load_sync_state(draft_dir).synced_slots

    # 3) 批量推送剩余 4 条：自动跳过第 1 条，按 batch_size=2 分 2 批，批间 sleep 1 次
    r2 = push_worklog_entries(draft, draft_dir, cfg, client=client, dry_run=False, confirmed=True)
    assert r2.skipped_already_synced_count == 1
    assert r2.pushed_count == 4
    assert r2.batch_count == 2
    assert r2.returned_record_ids == ["rWH_002", "rWH_003", "rWH_004", "rWH_005"]
    assert sleeps == [0.25]

    # 4) 再次推送：全部已同步，0 网络请求
    before = len(posts)
    r3 = push_worklog_entries(draft, draft_dir, cfg, client=client, dry_run=False, confirmed=True)
    assert r3.pushed_count == 0
    assert r3.skipped_already_synced_count == 5
    assert len(posts) == before


def test_parse_project_record_map_text_formats() -> None:
    assert parse_project_record_map_text("```yaml\nMES: rMes001\n成都诊断ERP: rCd002\n```") == {
        "MES": "rMes001",
        "成都诊断ERP": "rCd002",
    }
    assert parse_project_record_map_text('{"WMS": "rWms003", "ERP项目": "rSz004"}') == {
        "WMS": "rWms003",
        "ERP项目": "rSz004",
    }
    md_table = (
        "| 项目名称 | 目标 | record_id |\n"
        "|---|---|---|\n"
        "| 深证诊断医疗ERP | ERP项目 | rSz004 |\n"
        "| MES | MES | rMes001 |\n"
    )
    parsed_md = parse_project_record_map_text(md_table)
    assert parsed_md["ERP项目"] == "rSz004"
    assert parsed_md["深证诊断医疗ERP"] == "rSz004"
    assert parsed_md["MES"] == "rMes001"


def test_inline_push_after_worklog_generate(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """验证生成工作日志并预览后，支持直接输入 1（试写1条）/ y（推全部）/ 回车跳过。"""
    from rich.console import Console
    from src.main import _prompt_push_worklog_after_generate
    from src.worklog import save_worklog_artifacts

    monkeypatch.delenv("WECOM_WEBHOOK_URL", raising=False)
    cfg = _make_test_config(tmp_path)
    entries = _make_sample_entries(3)
    draft = WorklogDraft(
        period_label="2026-12",
        start_date="2026-12-01",
        end_date="2026-12-03",
        employee_name="张三",
        attendance_summary="mock",
        entries=entries,
    )
    artifacts = save_worklog_artifacts(tmp_path / "output", draft)

    posts: list[dict[str, Any]] = []
    seq = 0

    def handler(request: httpx.Request) -> httpx.Response:
        nonlocal seq
        payload = json.loads(request.content.decode("utf-8"))
        posts.append(payload)
        out = []
        for rec in payload["add_records"]:
            seq += 1
            out.append({"record_id": f"rINL_{seq:03d}", "values": rec["values"]})
        return httpx.Response(200, json={"errcode": 0, "errmsg": "ok", "add_records": out})

    client = WecomWebhookClient(cfg, transport=httpx.MockTransport(handler))

    # 1) 直接回车跳过 -> 零网络请求
    c_skip = Console(record=True)
    monkeypatch.setattr(c_skip, "input", lambda _p="": "")
    _prompt_push_worklog_after_generate(cfg, c_skip, draft, artifacts, wecom_client=client)
    assert len(posts) == 0

    # 2) 输入 1 -> 只试写第 1 条
    c_one = Console(record=True)
    monkeypatch.setattr(c_one, "input", lambda _p="": "1")
    _prompt_push_worklog_after_generate(cfg, c_one, draft, artifacts, wecom_client=client)
    assert len(posts) == 1
    assert len(posts[0]["add_records"]) == 1

    # 3) 输入 y -> 自动跳过已写的第 1 条，只推剩余 2 条
    c_all = Console(record=True)
    monkeypatch.setattr(c_all, "input", lambda _p="": "y")
    _prompt_push_worklog_after_generate(cfg, c_all, draft, artifacts, wecom_client=client)
    assert len(posts) == 2
    assert len(posts[1]["add_records"]) == 2
