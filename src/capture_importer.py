"""小程序抓包解析与自动对接助手（支持 .har 文件 & 本地录制 JSONL 导入）。

工作流：
1. 用户通过抓包工具（Reqable / Fiddler / Charles / mitmproxy）录制 PC 微信小程序请求并导出 .har（或 JSONL）。
2. 本模块自动过滤静态资源与微信系统域名，只保留业务 JSON API。
3. 交互式勾选「绩效列表查询」「绩效详情查询」「保存草稿（可选）」接口：
   - 鉴权头（Token / Cookie / 自定义 Header）自动写入 .env（绝不写入 config.yaml）
   - 接口方法与路径自动写入 config.yaml（写接口同样经过安全红线校验，拦截 submit/approve）
   - 完整脱敏结构样本写入 output/captured_api_spec.json，方便按公司真实字段精确对齐。
"""

from __future__ import annotations

import base64
import json
import re
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import parse_qsl, urlparse

from pydantic import BaseModel, Field
from rich import box
from rich.console import Console
from rich.panel import Panel
from rich.prompt import Confirm, Prompt
from rich.table import Table

from src.api_client import UnsafeEndpointError, assert_safe_draft_endpoint
from src.config import (
    AppConfig,
    EndpointConfig,
    mask_secret,
    reload_secrets,
    save_config,
    update_env_file,
)

_IGNORED_HOST_SUFFIXES = (
    "qq.com",
    "wechat.com",
    "weixin.qq.com",
    "wxgateway.com",
    "qpic.cn",
    "qlogo.cn",
    "weixinbridge.com",
    "gtimg.cn",
    "tencent-cloud.com",
    "bdstatic.com",
    "ldstatic.com",
    "lenovomm.com",
    "chatgpt.com",
    "openai.com",
    "muse.ai",
    "google.com",
    "googleapis.com",
    "microsoft.com",
    "windowsupdate.com",
)

_IGNORED_EXTENSIONS = (
    ".js",
    ".css",
    ".png",
    ".jpg",
    ".jpeg",
    ".gif",
    ".webp",
    ".svg",
    ".ico",
    ".woff",
    ".woff2",
    ".ttf",
    ".map",
    ".mp4",
    ".mp3",
    ".html",
    ".htm",
)

_STANDARD_IGNORED_HEADERS = {
    "host",
    "connection",
    "content-length",
    "content-type",
    "accept",
    "accept-encoding",
    "accept-language",
    "sec-fetch-site",
    "sec-fetch-mode",
    "sec-fetch-dest",
    "sec-ch-ua",
    "sec-ch-ua-mobile",
    "sec-ch-ua-platform",
    "upgrade-insecure-requests",
    "cache-control",
    "pragma",
    "origin",
    "referer",
    "user-agent",
    ":authority",
    ":method",
    ":path",
    ":scheme",
}

_TOKEN_HEADER_CANDIDATES = (
    "authorization",
    "token",
    "x-token",
    "x-access-token",
    "access-token",
    "x-auth-token",
    "auth-token",
    "satoken",
)


class CapturedRequest(BaseModel):
    """单条解析后的业务 HTTP API 抓包记录。"""

    method: str
    url: str
    base_url: str
    path: str
    query_params: dict[str, str] = Field(default_factory=dict)
    request_headers: dict[str, str] = Field(default_factory=dict)
    request_body: Any = None
    status_code: int = 0
    response_content_type: str = ""
    response_json: Any = None

    @property
    def host(self) -> str:
        return urlparse(self.url).netloc

    @property
    def response_keys_preview(self) -> str:
        if isinstance(self.response_json, dict):
            keys = list(self.response_json.keys())[:5]
            extra = "..." if len(self.response_json) > 5 else ""
            return "{" + ", ".join(keys) + extra + "}"
        if isinstance(self.response_json, list):
            return f"list[{len(self.response_json)}]"
        return "-"


def _is_ignored_url(url: str) -> bool:
    parsed = urlparse(url)
    host = (parsed.hostname or "").lower()
    path = (parsed.path or "").lower()
    if any(host == s or host.endswith("." + s) for s in _IGNORED_HOST_SUFFIXES):
        return True
    if any(path.endswith(ext) for ext in _IGNORED_EXTENSIONS):
        return True
    return False


def _try_parse_json(text: str | None) -> Any:
    if not text:
        return None
    stripped = text.strip()
    if not stripped or stripped[0] not in ("{", "["):
        return None
    try:
        return json.loads(stripped)
    except json.JSONDecodeError:
        return None


def _headers_list_to_dict(headers: list[dict[str, Any]]) -> dict[str, str]:
    out: dict[str, str] = {}
    for item in headers:
        name = str(item.get("name", "")).strip()
        val = str(item.get("value", ""))
        if not name or name.startswith(":"):
            continue
        out[name] = val
    return out


def parse_har_file(har_path: Path, *, include_non_json: bool = False) -> list[CapturedRequest]:
    """解析 Reqable / Fiddler / Charles / 浏览器导出的 .har 文件，提取业务 JSON API。"""
    raw_text = har_path.read_text(encoding="utf-8-sig", errors="replace")
    data = json.loads(raw_text)
    entries = data.get("log", {}).get("entries", [])
    if not isinstance(entries, list):
        raise ValueError("HAR 文件格式异常：未找到 log.entries 数组。")

    results: list[CapturedRequest] = []
    for entry in entries:
        req = entry.get("request", {}) or {}
        resp = entry.get("response", {}) or {}
        url = str(req.get("url", "")).strip()
        if not url or not url.startswith(("http://", "https://")):
            continue
        if _is_ignored_url(url):
            continue

        method = str(req.get("method", "GET")).upper()
        if method == "OPTIONS":
            continue

        parsed = urlparse(url)
        base_url = f"{parsed.scheme}://{parsed.netloc}"
        path = parsed.path or "/"
        query_params = dict(parse_qsl(parsed.query, keep_blank_values=True))
        req_headers = _headers_list_to_dict(req.get("headers", []) or [])

        post_data = req.get("postData", {}) or {}
        req_text = post_data.get("text")
        req_body = _try_parse_json(req_text)
        if req_body is None and req_text:
            req_body = str(req_text)[:1000]

        content = resp.get("content", {}) or {}
        resp_mime = str(content.get("mimeType", ""))
        resp_text = content.get("text", "")
        if resp_text and content.get("encoding") == "base64":
            try:
                resp_text = base64.b64decode(resp_text).decode("utf-8", errors="replace")
            except Exception:
                resp_text = ""

        resp_json = _try_parse_json(resp_text)
        if resp_json is None and not include_non_json:
            continue

        results.append(
            CapturedRequest(
                method=method,
                url=url,
                base_url=base_url,
                path=path,
                query_params=query_params,
                request_headers=req_headers,
                request_body=req_body,
                status_code=int(resp.get("status", 0) or 0),
                response_content_type=resp_mime,
                response_json=resp_json,
            )
        )
    return results


def parse_jsonl_capture_file(jsonl_path: Path) -> list[CapturedRequest]:
    """解析由内置 mitmproxy 录制脚本保存的 JSONL 抓包文件。"""
    results: list[CapturedRequest] = []
    for line in jsonl_path.read_text(encoding="utf-8", errors="replace").splitlines():
        line = line.strip()
        if not line:
            continue
        try:
            obj = json.loads(line)
            results.append(CapturedRequest.model_validate(obj))
        except Exception:
            continue
    return results


def extract_auth_from_headers(headers: dict[str, str]) -> dict[str, str]:
    """从抓包请求头中识别 Token、Cookie 与自定义业务 Header，准备写入 .env。"""
    env_updates: dict[str, str] = {}
    extra_headers: dict[str, str] = {}

    lower_map = {k.lower(): (k, v) for k, v in headers.items()}

    # 1. 识别 Token 头
    token_header_used = ""
    for cand in _TOKEN_HEADER_CANDIDATES:
        if cand in lower_map and lower_map[cand][1].strip():
            orig_key, orig_val = lower_map[cand]
            token_header_used = cand
            cleaned_val = orig_val.strip()
            if cleaned_val.lower().startswith("bearer "):
                env_updates["PERF_API_TOKEN_HEADER"] = orig_key
                env_updates["PERF_API_TOKEN_PREFIX"] = "Bearer "
                env_updates["PERF_API_TOKEN"] = cleaned_val[7:].strip()
            else:
                env_updates["PERF_API_TOKEN_HEADER"] = orig_key
                env_updates["PERF_API_TOKEN_PREFIX"] = ""
                env_updates["PERF_API_TOKEN"] = cleaned_val
            break

    # 2. 识别 Cookie
    if "cookie" in lower_map and lower_map["cookie"][1].strip():
        env_updates["PERF_API_COOKIE"] = lower_map["cookie"][1].strip()

    # 3. 保留必要的自定义业务头（如 X-Tenant-Id / X-App-Id / User-Agent 等）
    for low_k, (orig_k, orig_v) in lower_map.items():
        if low_k in _STANDARD_IGNORED_HEADERS or low_k == "cookie" or low_k == token_header_used:
            continue
        if orig_v.strip():
            extra_headers[orig_k] = orig_v.strip()

    if extra_headers:
        env_updates["PERF_API_EXTRA_HEADERS_JSON"] = json.dumps(extra_headers, ensure_ascii=False)

    return env_updates


def sanitize_captured_request(req: CapturedRequest) -> dict[str, Any]:
    """将单条抓包记录脱敏后导出（所有 Token/Cookie 替换成占位符，保留完整结构与业务响应样本）。"""
    safe_headers: dict[str, str] = {}
    for k, v in req.request_headers.items():
        low = k.lower()
        if low == "cookie" or low in _TOKEN_HEADER_CANDIDATES or "token" in low or "auth" in low:
            safe_headers[k] = "<REDACTED_IN_ENV>"
        else:
            safe_headers[k] = v

    return {
        "method": req.method,
        "base_url": req.base_url,
        "path": req.path,
        "query_params": req.query_params,
        "request_headers": safe_headers,
        "request_body": req.request_body,
        "status_code": req.status_code,
        "response_json": req.response_json,
    }


def _templatize_attendance_value(key: str, value: Any) -> Any:
    """将抓包捕获到的具体月份/起止日期值自动替换为可复用占位符（{month}/{year}/{month_num}/{start_date}/{end_date}）。"""
    if isinstance(value, dict):
        return {k: _templatize_attendance_value(k, v) for k, v in value.items()}
    if isinstance(value, list):
        return [_templatize_attendance_value(key, v) for v in value]
    if value is None:
        return value

    low_k = key.lower()
    s = str(value).strip()
    if re.fullmatch(r"20\d{2}-(0[1-9]|1[0-2])", s):
        return "{month}"
    if re.fullmatch(r"20\d{2}/(0[1-9]|1[0-2])", s):
        return "{year}/{month_num}"
    if re.fullmatch(r"20\d{2}-(0[1-9]|1[0-2])-01(?:\s+00:00:00)?", s):
        return "{start_date}" + (" 00:00:00" if "00:00:00" in s else "")
    if re.fullmatch(r"20\d{2}-(0[1-9]|1[0-2])-(28|29|30|31)(?:\s+23:59:59)?", s):
        return "{end_date}" + (" 23:59:59" if "23:59:59" in s else "")
    if ("year" in low_k or low_k == "nf") and re.fullmatch(r"20\d{2}", s):
        return "{year}"
    if ("month" in low_k or low_k == "yf") and re.fullmatch(r"0?[1-9]|1[0-2]", s):
        return "{month_num}" if len(s) == 2 and s.startswith("0") else "{month_no_zero}"
    if "userid" in low_k or "user_id" in low_k:
        return "{user_id}"
    return value


def build_attendance_endpoint_from_capture(req: CapturedRequest) -> EndpointConfig:
    """将抓包捕获到的考勤打卡请求转换为带月份占位符的 EndpointConfig。"""
    method = req.method if req.method in ("GET", "POST", "PUT", "PATCH") else "POST"
    query_tpl = {
        k: str(_templatize_attendance_value(k, v))
        for k, v in (req.query_params or {}).items()
    }
    body_tpl: dict[str, Any] = {}
    if isinstance(req.request_body, dict):
        body_tpl = {
            k: _templatize_attendance_value(k, v)
            for k, v in req.request_body.items()
        }
    return EndpointConfig(
        method=method,
        path=req.path,
        query_template=query_tpl,
        body_template=body_tpl,
    )


def _clean_path_input(raw: str) -> str:
    s = raw.strip()
    if len(s) >= 2 and s[0] == s[-1] and s[0] in ('"', "'"):
        s = s[1:-1].strip()
    return s


def import_capture_interactive(
    console: Console,
    config: AppConfig,
    capture_file: Path | None = None,
) -> Path | None:
    """交互式导入抓包文件（.har 或 .jsonl），自动提取登录态与接口结构。"""
    if capture_file is None:
        console.print(
            Panel(
                "支持直接导入从 [bold]Reqable / Fiddler / Charles[/bold] 导出的 [bold].har[/bold] 文件，\n"
                "或由本工具内置抓包脚本生成的 [bold].jsonl[/bold] 文件。\n"
                "[dim]提示：直接把文件拖进窗口回车即可。[/dim]",
                title="导入小程序抓包文件（自动提取接口与登录态）",
                border_style="cyan",
            )
        )
        raw = Prompt.ask("请输入 .har / .jsonl 文件路径（输入 q 返回）").strip()
        if not raw or raw.lower() == "q":
            return None
        capture_file = Path(_clean_path_input(raw)).expanduser().resolve()

    if not capture_file.is_file():
        console.print(f"[red]文件不存在：{capture_file}[/red]")
        return None

    try:
        if capture_file.suffix.lower() == ".jsonl":
            requests_list = parse_jsonl_capture_file(capture_file)
        else:
            requests_list = parse_har_file(capture_file)
    except Exception as exc:
        console.print(f"[red]解析抓包文件失败：{exc}[/red]")
        return None

    if not requests_list:
        console.print(
            "[yellow]未在抓包文件中找到业务 JSON 接口（可能只录到了静态资源或尚未开启 HTTPS 解密/安装证书）。[/yellow]"
        )
        return None

    # 展示过滤后的业务接口列表
    table = Table(
        title=f"已识别 {len(requests_list)} 条业务 JSON 接口（已自动过滤图片/JS/微信系统域名）",
        box=box.ROUNDED,
        show_lines=False,
    )
    table.add_column("编号", justify="right", style="cyan")
    table.add_column("方法", style="bold", no_wrap=True)
    table.add_column("状态", justify="right", no_wrap=True)
    table.add_column("接口路径（Host + Path）")
    table.add_column("响应结构预览", style="dim")

    for idx, req in enumerate(requests_list, start=1):
        display_path = f"{req.host}{req.path}"
        if req.query_params:
            qs = "&".join(f"{k}={v}" for k, v in list(req.query_params.items())[:3])
            display_path += f"?{qs}"
        table.add_row(str(idx), req.method, str(req.status_code), display_path[:78], req.response_keys_preview)
    console.print(table)

    # 若当前配置已预置公司真实接口路径，且抓包命中了同域名带鉴权头的请求，提供「一键仅更新我的登录态」快捷路径
    configured_host = (urlparse(config.effective_api_base_url).hostname or "").strip().lower()
    has_preconfigured_endpoints = (
        config.api.endpoints.list_forms.path != "/api/perf/forms"
        and bool(configured_host)
    )
    auth_candidates = [
        r
        for r in requests_list
        if (urlparse(r.url).hostname or "").strip().lower() == configured_host
        and (
            "PERF_API_TOKEN" in extract_auth_from_headers(r.request_headers)
            or "PERF_API_COOKIE" in extract_auth_from_headers(r.request_headers)
        )
    ]
    if has_preconfigured_endpoints and auth_candidates:
        console.print()
        console.print("[bold green]检测到当前已预置公司小程序接口路径，且本次已抓到你的登录态：[/bold green]")
        console.print("  [1] 一键仅提取并更新我的登录态（Token / Cookie）并切换为 REAL 模式（保留预置接口路径）")
        console.print("  [2] 仅导入【月度考勤/打卡记录查询】接口（同时刷新登录态，保留预置绩效接口）")
        console.print("  [3] 完整映射接口路径（手动挑选列表 / 详情 / 保存草稿 / 考勤打卡接口）")
        quick_choice = Prompt.ask("请选择导入方式", choices=["1", "2", "3"], default="1")
        if quick_choice == "1":
            anchor_req = auth_candidates[-1]
            env_updates = extract_auth_from_headers(anchor_req.request_headers)
            env_updates["PERF_API_BASE_URL"] = anchor_req.base_url
            update_env_file(config.env_file_path, env_updates)
            reload_secrets(config)
            config.api.base_url = anchor_req.base_url
            config.mode = "real"
            config.configured = True
            save_config(config)

            spec_path = config.output_dir_path / "captured_api_spec.json"
            spec_path.parent.mkdir(parents=True, exist_ok=True)
            spec_payload = {
                "captured_at": datetime.now().isoformat(timespec="seconds"),
                "source_file": str(capture_file),
                "mode": "token_only",
                "endpoints": {"auth_sample": sanitize_captured_request(anchor_req)},
            }
            spec_path.write_text(json.dumps(spec_payload, ensure_ascii=False, indent=2), encoding="utf-8")
            console.print(
                Panel(
                    f"[bold green]✓ 已自动提取并保存你的小程序登录态！[/bold green]\n"
                    f"• 后端地址：{anchor_req.base_url}\n"
                    f"• 登录态（已写入 .env）：Token={mask_secret(config.secrets.token)} | Cookie={mask_secret(config.secrets.cookie)}\n"
                    "• 模式已切换为：[bold green]REAL（真实接口）[/bold green]，预置接口路径保持不变。\n"
                    "现在直接返回主菜单选 [1] 绩效管理 或 [2] 工作日志 即可使用！",
                    title="登录态一键更新成功",
                    border_style="green",
                )
            )
            return spec_path

        if quick_choice == "2":
            att_req: CapturedRequest | None = None
            while True:
                raw_idx = Prompt.ask(
                    f"请选择【月度考勤/打卡记录查询】接口编号（1-{len(requests_list)}，输入 q 取消）",
                    default="",
                ).strip()
                if not raw_idx or raw_idx.lower() == "q":
                    return None
                if raw_idx.isdigit() and 1 <= int(raw_idx) <= len(requests_list):
                    att_req = requests_list[int(raw_idx) - 1]
                    break
                console.print("[red]编号无效，请重新输入。[/red]")

            att_ep = build_attendance_endpoint_from_capture(att_req)
            config.api.endpoints.attendance_records = att_ep
            env_updates = extract_auth_from_headers(att_req.request_headers)
            if att_req.base_url == config.api.base_url or not config.secrets.has_credentials():
                env_updates["PERF_API_BASE_URL"] = att_req.base_url
            if env_updates:
                update_env_file(config.env_file_path, env_updates)
                reload_secrets(config)
            config.mode = "real"
            config.configured = True
            save_config(config)

            att_spec_path = config.output_dir_path / "captured_attendance_spec.json"
            att_spec_path.parent.mkdir(parents=True, exist_ok=True)
            att_spec_payload = {
                "captured_at": datetime.now().isoformat(timespec="seconds"),
                "source_file": str(capture_file),
                "templatized_endpoint": att_ep.model_dump(mode="json"),
                "raw_sample": sanitize_captured_request(att_req),
            }
            att_spec_path.write_text(json.dumps(att_spec_payload, ensure_ascii=False, indent=2), encoding="utf-8")
            console.print(
                Panel(
                    f"[bold green]✓ 已导入小程序考勤打卡接口！[/bold green]\n"
                    f"• 接口：{att_ep.method} {att_ep.path}\n"
                    f"• Query 模板：{att_ep.query_template or '无'}\n"
                    f"• Body 模板：{att_ep.body_template or '无'}\n"
                    f"• 脱敏考勤样本已保存至：[underline]{att_spec_path}[/underline]\n"
                    "[dim]提示：如果首次拉取考勤字段未能自动识别，把这个脱敏样本路径发给助手即可秒级对齐！[/dim]",
                    title="考勤打卡接口接入成功",
                    border_style="green",
                )
            )
            return att_spec_path

    def _pick(prompt_label: str, *, required: bool = False) -> CapturedRequest | None:
        while True:
            raw_idx = Prompt.ask(
                f"{prompt_label}（输入编号 1-{len(requests_list)}，直接回车跳过）",
                default="",
            ).strip()
            if not raw_idx:
                if required:
                    console.print("[yellow]请至少选择一个查询接口编号。[/yellow]")
                    continue
                return None
            if raw_idx.isdigit():
                i = int(raw_idx)
                if 1 <= i <= len(requests_list):
                    return requests_list[i - 1]
            console.print("[red]编号无效，请重新输入。[/red]")

    list_req = _pick("请选择【绩效列表查询】接口编号")
    detail_req = _pick("请选择【单月绩效详情查询】接口编号")
    review_draft_req = _pick("可选：请选择【保存自评草稿】接口编号（切勿选提交/审批接口）")
    plan_draft_req = _pick("可选：请选择【保存下月目标草稿】接口编号（切勿选提交/审批接口）")
    attendance_req = _pick("可选：请选择【月度考勤/打卡记录查询】接口编号")

    selected: dict[str, CapturedRequest] = {}
    if list_req:
        selected["list_forms"] = list_req
    if detail_req:
        selected["get_form_detail"] = detail_req
    if attendance_req:
        selected["attendance_records"] = attendance_req

    # 安全红线校验写接口
    for key, req in (("save_review_draft", review_draft_req), ("save_plan_draft", plan_draft_req)):
        if req is None:
            continue
        ep = EndpointConfig(method=req.method if req.method in ("GET", "POST", "PUT", "PATCH") else "POST", path=req.path)
        try:
            assert_safe_draft_endpoint(ep, config.api.forbidden_path_keywords)
            selected[key] = req
        except UnsafeEndpointError as exc:
            console.print(f"[bold red]{exc}[/bold red]")
            console.print("[yellow]已自动忽略该高危写接口。[/yellow]")

    if not selected:
        console.print("[yellow]未选择任何接口，已取消导入。[/yellow]")
        return None

    # 1. 保存脱敏后的完整接口与响应结构样本，方便精确适配真实字段
    spec_path = config.output_dir_path / "captured_api_spec.json"
    spec_path.parent.mkdir(parents=True, exist_ok=True)
    spec_payload = {
        "captured_at": datetime.now().isoformat(timespec="seconds"),
        "source_file": str(capture_file),
        "endpoints": {k: sanitize_captured_request(v) for k, v in selected.items()},
    }
    spec_path.write_text(json.dumps(spec_payload, ensure_ascii=False, indent=2), encoding="utf-8")

    # 2. 自动提取 Base URL 与鉴权头写入 .env
    anchor_req = next(iter(selected.values()))
    env_updates = extract_auth_from_headers(anchor_req.request_headers)
    env_updates["PERF_API_BASE_URL"] = anchor_req.base_url
    update_env_file(config.env_file_path, env_updates)
    reload_secrets(config)

    # 3. 更新 config.yaml 的接口地址与端点路径
    config.api.base_url = anchor_req.base_url
    for ep_name, req in selected.items():
        if ep_name == "attendance_records":
            config.api.endpoints.attendance_records = build_attendance_endpoint_from_capture(req)
            att_spec_path = config.output_dir_path / "captured_attendance_spec.json"
            att_spec_path.parent.mkdir(parents=True, exist_ok=True)
            att_spec_path.write_text(
                json.dumps(
                    {
                        "captured_at": datetime.now().isoformat(timespec="seconds"),
                        "source_file": str(capture_file),
                        "templatized_endpoint": config.api.endpoints.attendance_records.model_dump(mode="json"),
                        "raw_sample": sanitize_captured_request(req),
                    },
                    ensure_ascii=False,
                    indent=2,
                ),
                encoding="utf-8",
            )
        elif req.method in ("GET", "POST", "PUT", "PATCH"):
            setattr(config.api.endpoints, ep_name, EndpointConfig(method=req.method, path=req.path))

    if Confirm.ask("是否现在将默认模式切换为 REAL（真实接口）？", default=False):
        config.mode = "real"
    config.configured = True
    save_config(config)

    console.print(
        Panel(
            f"[bold green]✓ 抓包接口与登录态已自动导入！[/bold green]\n"
            f"• 后端地址：{anchor_req.base_url}\n"
            f"• 已提取登录态（存入 .env）：Token={mask_secret(config.secrets.token)} | Cookie={mask_secret(config.secrets.cookie)}\n"
            f"• 已更新接口数：{len(selected)} 个（{', '.join(selected.keys())}）\n"
            f"• 脱敏接口样本已保存至：[underline]{spec_path}[/underline]\n"
            "[dim]下一步：把这个脱敏样本文件路径告诉助手，即可按你们公司真实返回字段完成最终字段映射！[/dim]",
            title="导入成功",
            border_style="green",
        )
    )
    return spec_path
