"""mitmproxy 内置录制插件：实时过滤静态资源与微信系统域名，只落盘业务 JSON API。"""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path
from typing import Any
from urllib.parse import parse_qsl, urlparse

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


class PerfApiCaptureAddon:
    """捕获小程序业务 JSON API 请求与响应并追加到 JSONL。"""

    def __init__(self) -> None:
        out_env = os.environ.get("PERF_CAPTURE_OUT", "").strip()
        self.output_path = Path(out_env) if out_env else Path("output/live_capture.jsonl")
        self.output_path.parent.mkdir(parents=True, exist_ok=True)
        self.count = 0

    def response(self, flow: Any) -> None:
        req = flow.request
        resp = flow.response
        if resp is None:
            return

        url = req.pretty_url
        if not url.startswith(("http://", "https://")):
            return
        if _is_ignored_url(url):
            return

        method = str(req.method).upper()
        if method == "OPTIONS":
            return

        resp_ct = resp.headers.get("content-type", "")
        resp_text = resp.get_text(strict=False) or ""
        resp_json = _try_parse_json(resp_text)
        if resp_json is None:
            return

        parsed = urlparse(url)
        base_url = f"{parsed.scheme}://{parsed.netloc}"
        path = parsed.path or "/"
        query_params = dict(parse_qsl(parsed.query, keep_blank_values=True))

        req_headers = {str(k): str(v) for k, v in req.headers.items()}
        req_text = req.get_text(strict=False) or ""
        req_body = _try_parse_json(req_text)
        if req_body is None and req_text:
            req_body = req_text[:1000]

        record = {
            "method": method,
            "url": url,
            "base_url": base_url,
            "path": path,
            "query_params": query_params,
            "request_headers": req_headers,
            "request_body": req_body,
            "status_code": int(resp.status_code),
            "response_content_type": resp_ct,
            "response_json": resp_json,
        }

        with self.output_path.open("a", encoding="utf-8") as fh:
            fh.write(json.dumps(record, ensure_ascii=False) + "\n")
            fh.flush()

        self.count += 1
        print(
            f"[捕获 #{self.count}] {method} {parsed.netloc}{path} ({resp.status_code})",
            flush=True,
        )


addons = [PerfApiCaptureAddon()]
