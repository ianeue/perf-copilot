"""mitmproxy 内置录制插件：实时过滤静态资源与微信系统域名，只落盘业务 JSON API，并输出实时诊断统计。"""

from __future__ import annotations

import json
import os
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

_AUTH_HEADER_NAMES = {
    "authorization",
    "token",
    "x-token",
    "x-access-token",
    "access-token",
    "x-auth-token",
    "auth-token",
    "satoken",
    "cookie",
}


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


def _has_auth_header(headers: dict[str, str]) -> bool:
    for k, v in headers.items():
        if k.lower() in _AUTH_HEADER_NAMES and str(v).strip():
            return True
    return False


class PerfApiCaptureAddon:
    """捕获小程序业务 JSON API 请求与响应并追加到 JSONL，同时维护实时诊断统计。"""

    def __init__(self) -> None:
        out_env = os.environ.get("PERF_CAPTURE_OUT", "").strip()
        self.output_path = Path(out_env) if out_env else Path("output/live_capture.jsonl")
        self.output_path.parent.mkdir(parents=True, exist_ok=True)

        stats_env = os.environ.get("PERF_CAPTURE_STATS", "").strip()
        self.stats_path = Path(stats_env) if stats_env else None
        if self.stats_path is not None:
            self.stats_path.parent.mkdir(parents=True, exist_ok=True)

        self.target_host = os.environ.get("PERF_CAPTURE_TARGET_HOST", "").strip().lower()

        self.count = 0
        self.connect_count = 0
        self.response_count = 0
        self.tls_failed_count = 0
        self.tls_failed_hosts: list[str] = []
        self.seen_business_hosts: list[str] = []
        self._tls_warn_printed = 0
        self._flush_stats()

    def _flush_stats(self) -> None:
        if self.stats_path is None:
            return
        payload = {
            "connect_count": self.connect_count,
            "response_count": self.response_count,
            "captured_count": self.count,
            "tls_failed_count": self.tls_failed_count,
            "tls_failed_hosts": self.tls_failed_hosts[:10],
            "seen_business_hosts": self.seen_business_hosts[:10],
        }
        try:
            self.stats_path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        except OSError:
            pass

    def http_connect(self, flow: Any) -> None:
        """记录 HTTPS CONNECT 隧道建立，用于诊断流量是否进入本地代理。"""
        self.connect_count += 1
        self._flush_stats()

    def tls_failed_client(self, data: Any) -> None:
        """记录客户端（微信/浏览器）拒绝 mitmproxy 证书导致的 TLS 握手失败。"""
        self.tls_failed_count += 1
        host = ""
        try:
            ctx = getattr(data, "context", None)
            client = getattr(ctx, "client", None)
            server = getattr(ctx, "server", None)
            sni = getattr(client, "sni", None)
            if sni:
                host = str(sni)
            else:
                addr = getattr(server, "address", None)
                if isinstance(addr, (tuple, list)) and addr:
                    host = str(addr[0])
        except Exception:
            host = ""

        host_low = host.lower().strip()
        if host_low and host_low not in self.tls_failed_hosts and len(self.tls_failed_hosts) < 10:
            self.tls_failed_hosts.append(host_low)

        is_target = bool(self.target_host and host_low == self.target_host)
        if is_target or self._tls_warn_printed < 3:
            self._tls_warn_printed += 1
            host_label = host_low or "未知域名"
            print(
                f"[TLS警告] 客户端拒绝抓包证书（{host_label}），请确认已信任根证书并彻底重启电脑版微信",
                flush=True,
            )
        self._flush_stats()

    def response(self, flow: Any) -> None:
        req = flow.request
        resp = flow.response
        if resp is None:
            return

        self.response_count += 1
        url = req.pretty_url
        if not url.startswith(("http://", "https://")):
            self._flush_stats()
            return
        if _is_ignored_url(url):
            self._flush_stats()
            return

        method = str(req.method).upper()
        if method == "OPTIONS":
            self._flush_stats()
            return

        parsed = urlparse(url)
        host_low = (parsed.hostname or "").lower()
        if host_low and host_low not in self.seen_business_hosts and len(self.seen_business_hosts) < 10:
            self.seen_business_hosts.append(host_low)

        req_headers = {str(k): str(v) for k, v in req.headers.items()}
        resp_ct = resp.headers.get("content-type", "")
        resp_text = resp.get_text(strict=False) or ""
        resp_json = _try_parse_json(resp_text)

        # 默认只记录业务 JSON 接口；但如果命中已知目标后端域名且带有鉴权头，即使响应非 JSON 也保留用于提取 Token
        is_target_auth_hit = bool(
            self.target_host and host_low == self.target_host and _has_auth_header(req_headers)
        )
        if resp_json is None and not is_target_auth_hit:
            self._flush_stats()
            return

        base_url = f"{parsed.scheme}://{parsed.netloc}"
        path = parsed.path or "/"
        query_params = dict(parse_qsl(parsed.query, keep_blank_values=True))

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
        self._flush_stats()
        print(
            f"[捕获 #{self.count}] {method} {parsed.netloc}{path} ({resp.status_code})",
            flush=True,
        )


addons = [PerfApiCaptureAddon()]
