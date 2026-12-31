"""内置一键微信小程序抓包录制控制器（基于 mitmproxy + Windows / macOS 系统代理托管）。

无需安装 Reqable / Fiddler / Charles 等外部软件：
1. 首次自动生成并引导安装本机根证书（Windows CurrentUser\\Root / macOS Keychain）。
2. 自动接管系统 HTTP/HTTPS 代理指向本地 127.0.0.1:<port>（同步备份并临时屏蔽 PAC AutoConfigURL），
   录制结束/异常退出时 100% 恢复原系统代理。
3. 实时在终端打印捕获到的公司业务 JSON 接口与 TLS 证书告警；录制未捕获时自动输出精准根因诊断。
"""

from __future__ import annotations

import atexit
import ctypes
import json
import os
import re
import shutil
import socket
import subprocess
import sys
import threading
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

from rich.console import Console
from rich.panel import Panel
from rich.prompt import Confirm

from src.capture_importer import import_capture_interactive
from src.config import AppConfig

_INTERNET_SETTINGS_KEY = r"Software\Microsoft\Windows\CurrentVersion\Internet Settings"
_INTERNET_OPTION_SETTINGS_CHANGED = 39
_INTERNET_OPTION_REFRESH = 37
_MANAGED_PROXY_FIELDS = ("ProxyEnable", "ProxyServer", "ProxyOverride", "AutoConfigURL")


def find_free_local_port(preferred: int = 8899) -> int:
    """优先使用 8899 端口，若已被占用则自动分配一个空闲本地端口。"""
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        try:
            s.bind(("127.0.0.1", preferred))
            return preferred
        except OSError:
            pass
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def locate_mitmdump() -> str | None:
    """优先查找当前虚拟环境内的 mitmdump，其次查找 PATH。"""
    # 注意：macOS/Linux 下 .venv/bin/python 通常是软链接，必须先检查未解引用的 parent 目录
    candidate_dirs: list[Path] = []
    for d in (Path(sys.executable).parent, Path(sys.executable).resolve().parent):
        if d not in candidate_dirs:
            candidate_dirs.append(d)
    for scripts_dir in candidate_dirs:
        for name in ("mitmdump.exe", "mitmdump"):
            candidate = scripts_dir / name
            if candidate.is_file():
                return str(candidate)
    return shutil.which("mitmdump")


def _notify_windows_proxy_changed() -> None:
    if sys.platform != "win32":
        return
    try:
        wininet = ctypes.windll.wininet
        wininet.InternetSetOptionW(0, _INTERNET_OPTION_SETTINGS_CHANGED, 0, 0)
        wininet.InternetSetOptionW(0, _INTERNET_OPTION_REFRESH, 0, 0)
    except Exception:
        pass


class WindowsSystemProxyGuard:
    """安全接管并保证恢复 Windows 当前用户系统代理（含 PAC AutoConfigURL）的上下文管理器。"""

    def __init__(self, proxy_port: int, host: str = "127.0.0.1") -> None:
        self.proxy_addr = f"{host}:{proxy_port}"
        self._original: dict[str, tuple[Any, int] | None] = {}
        self._active = False
        self.previous_proxy_notice: str = ""

    def _read_value(self, reg_key: Any, name: str) -> tuple[Any, int] | None:
        import winreg

        try:
            return winreg.QueryValueEx(reg_key, name)
        except FileNotFoundError:
            return None

    def _write_or_delete(self, reg_key: Any, name: str, saved: tuple[Any, int] | None) -> None:
        import winreg

        if saved is None:
            try:
                winreg.DeleteValue(reg_key, name)
            except FileNotFoundError:
                pass
        else:
            val, reg_type = saved
            winreg.SetValueEx(reg_key, name, 0, reg_type, val)

    def _build_previous_proxy_notice(self) -> str:
        notes: list[str] = []
        orig_enable = self._original.get("ProxyEnable")
        orig_server = self._original.get("ProxyServer")
        orig_pac = self._original.get("AutoConfigURL")
        if orig_enable and orig_enable[0] == 1 and orig_server and str(orig_server[0]).strip():
            notes.append(f"原系统代理：{orig_server[0]}")
        if orig_pac and str(orig_pac[0]).strip():
            notes.append(f"原 PAC 自动代理脚本：{orig_pac[0]}（录制期间已临时屏蔽，结束自动恢复）")
        return "；".join(notes)

    def enable(self) -> None:
        if sys.platform != "win32" or self._active:
            return
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            _INTERNET_SETTINGS_KEY,
            0,
            winreg.KEY_READ | winreg.KEY_WRITE,
        ) as key:
            for field in _MANAGED_PROXY_FIELDS:
                self._original[field] = self._read_value(key, field)

            self.previous_proxy_notice = self._build_previous_proxy_notice()

            winreg.SetValueEx(key, "ProxyEnable", 0, winreg.REG_DWORD, 1)
            winreg.SetValueEx(key, "ProxyServer", 0, winreg.REG_SZ, self.proxy_addr)
            winreg.SetValueEx(
                key,
                "ProxyOverride",
                0,
                winreg.REG_SZ,
                "localhost;127.0.0.1",
            )
            # 临时移除 PAC 脚本，防止部分笔记本/公司网络环境优先走 AutoConfigURL 绕过本地代理
            if self._original.get("AutoConfigURL") is not None:
                try:
                    winreg.DeleteValue(key, "AutoConfigURL")
                except FileNotFoundError:
                    pass

        self._active = True
        atexit.register(self.restore)
        _notify_windows_proxy_changed()

    def verify_active(self) -> tuple[bool, str]:
        """回读 Windows 注册表，确认系统代理确实指向当前录制端口且未被其他软件篡改。"""
        if sys.platform != "win32":
            return True, ""
        import winreg

        try:
            with winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                _INTERNET_SETTINGS_KEY,
                0,
                winreg.KEY_READ,
            ) as key:
                enable = self._read_value(key, "ProxyEnable")
                server = self._read_value(key, "ProxyServer")
                pac = self._read_value(key, "AutoConfigURL")
        except OSError as exc:
            return False, f"读取系统代理注册表失败：{exc}"

        if pac and str(pac[0]).strip():
            return False, f"检测到 AutoConfigURL 被重新写入（{pac[0]}），可能被代理软件或公司策略抢占"
        if not enable or enable[0] != 1:
            return False, "系统代理开关（ProxyEnable）未处于开启状态，可能被安全软件或代理工具改回"
        cur_server = str(server[0]).strip() if server else ""
        if cur_server != self.proxy_addr:
            return (
                False,
                f"系统代理地址已变为 `{cur_server or '(空)'}`（预期 `{self.proxy_addr}`），可能被 Clash/v2rayN 等工具抢回",
            )
        return True, ""

    def restore(self) -> None:
        if sys.platform != "win32" or not self._active:
            return
        import winreg

        try:
            with winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                _INTERNET_SETTINGS_KEY,
                0,
                winreg.KEY_WRITE,
            ) as key:
                for field in _MANAGED_PROXY_FIELDS:
                    self._write_or_delete(key, field, self._original.get(field))
        finally:
            self._active = False
            _notify_windows_proxy_changed()

    def __enter__(self) -> "WindowsSystemProxyGuard":
        self.enable()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        self.restore()


# ============================================================
# macOS (networksetup) 系统代理托管
# ============================================================


@dataclass
class _MacProxySnapshot:
    web_enabled: bool = False
    web_server: str = ""
    web_port: str = ""
    secure_enabled: bool = False
    secure_server: str = ""
    secure_port: str = ""
    auto_enabled: bool = False
    auto_url: str = ""


def _parse_networksetup_kv(output: str) -> dict[str, str]:
    result: dict[str, str] = {}
    for line in output.splitlines():
        if ":" not in line:
            continue
        k, v = line.split(":", 1)
        result[k.strip().lower()] = v.strip()
    return result


def parse_macos_network_service_order(order_output: str) -> dict[str, str]:
    """解析 `networksetup -listnetworkserviceorder` 输出，返回 `{device: service_name}` 映射（如 `en0 -> Wi-Fi`）。"""
    mapping: dict[str, str] = {}
    current_service = ""
    service_re = re.compile(r"^\(\d+\)\s+(.+)$")
    device_re = re.compile(r"Device:\s*([^,\)]+)")

    for raw_line in order_output.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        m_svc = service_re.match(line)
        if m_svc:
            current_service = m_svc.group(1).strip()
            continue
        if current_service:
            m_dev = device_re.search(line)
            if m_dev:
                dev = m_dev.group(1).strip()
                if dev and dev not in mapping:
                    mapping[dev] = current_service
                current_service = ""
    return mapping


def _run_cmd_text(cmd: list[str], timeout: int = 10) -> tuple[int, str, str]:
    try:
        res = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            check=False,
        )
        return res.returncode, res.stdout or "", res.stderr or ""
    except OSError as exc:
        return 1, "", str(exc)


def detect_macos_active_network_services() -> list[str]:
    """探测 macOS 当前活跃网络服务列表（优先默认路由对应网卡如 Wi-Fi / 以太网）。"""
    services: list[str] = []

    # 1. 查找默认路由网卡（如 interface: en0）
    rc_route, out_route, _ = _run_cmd_text(["route", "-n", "get", "default"])
    default_dev = ""
    if rc_route == 0:
        for line in out_route.splitlines():
            if "interface:" in line:
                default_dev = line.split("interface:", 1)[1].strip()
                break

    # 2. 解析全部网络服务与设备映射
    rc_ord, out_ord, _ = _run_cmd_text(["networksetup", "-listnetworkserviceorder"])
    dev_to_svc = parse_macos_network_service_order(out_ord) if rc_ord == 0 else {}
    if default_dev and default_dev in dev_to_svc:
        services.append(dev_to_svc[default_dev])

    # 3. 补充其他常见且未禁用的网络服务（有 IP 地址说明已联网）
    rc_all, out_all, _ = _run_cmd_text(["networksetup", "-listallnetworkservices"])
    all_svcs: list[str] = []
    if rc_all == 0:
        for line in out_all.splitlines():
            s = line.strip()
            if not s or s.startswith("An asterisk") or s.startswith("*"):
                continue
            all_svcs.append(s)

    for svc in all_svcs:
        if svc in services:
            continue
        rc_info, out_info, _ = _run_cmd_text(["networksetup", "-getinfo", svc])
        if rc_info == 0:
            kv = _parse_networksetup_kv(out_info)
            ip = kv.get("ip address", "")
            if ip and ip.lower() != "none":
                services.append(svc)

    if not services:
        for fallback in ("Wi-Fi", "Ethernet", "USB 10/100/1000 LAN"):
            if fallback in all_svcs:
                services.append(fallback)
                break
        if not services and all_svcs:
            services.append(all_svcs[0])

    return services


class MacOSSystemProxyGuard:
    """安全接管并保证恢复 macOS 网络服务系统代理（HTTP / HTTPS / PAC）的上下文管理器。"""

    def __init__(self, proxy_port: int, host: str = "127.0.0.1") -> None:
        self.host = host
        self.port = proxy_port
        self.proxy_addr = f"{host}:{proxy_port}"
        self.services: list[str] = []
        self._snapshots: dict[str, _MacProxySnapshot] = {}
        self._active = False
        self.previous_proxy_notice: str = ""

    def _snapshot_service(self, service: str) -> _MacProxySnapshot:
        snap = _MacProxySnapshot()
        rc_w, out_w, _ = _run_cmd_text(["networksetup", "-getwebproxy", service])
        if rc_w == 0:
            kv = _parse_networksetup_kv(out_w)
            snap.web_enabled = kv.get("enabled", "").lower() == "yes"
            snap.web_server = kv.get("server", "")
            snap.web_port = kv.get("port", "")

        rc_s, out_s, _ = _run_cmd_text(["networksetup", "-getsecurewebproxy", service])
        if rc_s == 0:
            kv = _parse_networksetup_kv(out_s)
            snap.secure_enabled = kv.get("enabled", "").lower() == "yes"
            snap.secure_server = kv.get("server", "")
            snap.secure_port = kv.get("port", "")

        rc_a, out_a, _ = _run_cmd_text(["networksetup", "-getautoproxyurl", service])
        if rc_a == 0:
            kv = _parse_networksetup_kv(out_a)
            snap.auto_enabled = kv.get("enabled", "").lower() == "yes"
            url = kv.get("url", "")
            snap.auto_url = "" if url.lower() == "(null)" else url
        return snap

    def enable(self) -> None:
        if sys.platform != "darwin" or self._active:
            return
        self.services = detect_macos_active_network_services()
        if not self.services:
            return

        notices: list[str] = [f"已接管 macOS 网络服务：{', '.join(self.services)}"]
        for svc in self.services:
            snap = self._snapshot_service(svc)
            self._snapshots[svc] = snap
            if snap.secure_enabled and snap.secure_server:
                notices.append(f"{svc} 原代理：{snap.secure_server}:{snap.secure_port}")
            if snap.auto_enabled and snap.auto_url:
                notices.append(f"{svc} 原 PAC：{snap.auto_url}（已临时屏蔽）")

            _run_cmd_text(["networksetup", "-setwebproxy", svc, self.host, str(self.port)])
            _run_cmd_text(["networksetup", "-setsecurewebproxy", svc, self.host, str(self.port)])
            _run_cmd_text(["networksetup", "-setwebproxystate", svc, "on"])
            _run_cmd_text(["networksetup", "-setsecurewebproxystate", svc, "on"])
            if snap.auto_enabled:
                _run_cmd_text(["networksetup", "-setautoproxystate", svc, "off"])

        self.previous_proxy_notice = "；".join(notices)
        self._active = True
        atexit.register(self.restore)

    def verify_active(self) -> tuple[bool, str]:
        if sys.platform != "darwin":
            return True, ""
        if not self.services:
            return False, "未探测到可用的 macOS 网络服务（如 Wi-Fi / 以太网），无法自动设置系统代理"

        for svc in self.services:
            rc, out, err = _run_cmd_text(["networksetup", "-getsecurewebproxy", svc])
            if rc != 0:
                return False, f"查询 macOS 网络服务 `{svc}` 代理状态失败：{err.strip()}"
            kv = _parse_networksetup_kv(out)
            if kv.get("enabled", "").lower() != "yes":
                return False, f"macOS 网络服务 `{svc}` 的 HTTPS 代理未开启（可能被代理软件或权限拦截）"
            cur_server = kv.get("server", "")
            cur_port = kv.get("port", "")
            if cur_server != self.host or cur_port != str(self.port):
                return (
                    False,
                    f"macOS `{svc}` HTTPS 代理已变为 `{cur_server}:{cur_port}`（预期 `{self.proxy_addr}`），可能被 ClashX/Surge 等工具抢回",
                )
        return True, ""

    def restore(self) -> None:
        if sys.platform != "darwin" or not self._active:
            return
        try:
            for svc, snap in self._snapshots.items():
                if snap.web_enabled and snap.web_server and snap.web_port:
                    _run_cmd_text(["networksetup", "-setwebproxy", svc, snap.web_server, snap.web_port])
                    _run_cmd_text(["networksetup", "-setwebproxystate", svc, "on"])
                else:
                    _run_cmd_text(["networksetup", "-setwebproxystate", svc, "off"])

                if snap.secure_enabled and snap.secure_server and snap.secure_port:
                    _run_cmd_text(
                        ["networksetup", "-setsecurewebproxy", svc, snap.secure_server, snap.secure_port]
                    )
                    _run_cmd_text(["networksetup", "-setsecurewebproxystate", svc, "on"])
                else:
                    _run_cmd_text(["networksetup", "-setsecurewebproxystate", svc, "off"])

                if snap.auto_enabled and snap.auto_url:
                    _run_cmd_text(["networksetup", "-setautoproxyurl", svc, snap.auto_url])
                    _run_cmd_text(["networksetup", "-setautoproxystate", svc, "on"])
                elif snap.auto_enabled:
                    _run_cmd_text(["networksetup", "-setautoproxystate", svc, "on"])
        finally:
            self._active = False

    def __enter__(self) -> "MacOSSystemProxyGuard":
        self.enable()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        self.restore()


class _NoopSystemProxyGuard:
    """其他平台（如 Linux）的兜底占位代理守卫。"""

    def __init__(self, proxy_port: int, host: str = "127.0.0.1") -> None:
        self.proxy_addr = f"{host}:{proxy_port}"
        self.previous_proxy_notice = f"当前平台不支持自动接管系统代理，请手动配置 HTTP/HTTPS 代理为 {self.proxy_addr}"

    def verify_active(self) -> tuple[bool, str]:
        return True, ""

    def __enter__(self) -> "_NoopSystemProxyGuard":
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        return None


def create_system_proxy_guard(
    proxy_port: int,
    host: str = "127.0.0.1",
) -> WindowsSystemProxyGuard | MacOSSystemProxyGuard | _NoopSystemProxyGuard:
    if sys.platform == "win32":
        return WindowsSystemProxyGuard(proxy_port, host=host)
    if sys.platform == "darwin":
        return MacOSSystemProxyGuard(proxy_port, host=host)
    return _NoopSystemProxyGuard(proxy_port, host=host)


# ============================================================
# 跨平台根证书生成与信任安装（Windows & macOS）
# ============================================================


def _is_mitm_cert_trusted_windows() -> bool:
    try:
        res = subprocess.run(
            ["certutil", "-user", "-verifystore", "Root", "mitmproxy"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=15,
            check=False,
        )
        return res.returncode == 0
    except OSError:
        return False


def _is_mitm_cert_trusted_macos(cert_path: Path) -> bool:
    """检查 macOS 系统/登录钥匙串是否已信任 mitmproxy 根证书。"""
    rc, _, _ = _run_cmd_text(["security", "verify-cert", "-c", str(cert_path)], timeout=15)
    if rc == 0:
        return True
    # 兜底检查用户或系统信任设置中是否存在 mitmproxy
    for extra in ([], ["-d"]):
        rc2, out2, _ = _run_cmd_text(["security", "dump-trust-settings", *extra], timeout=15)
        if rc2 == 0 and "mitmproxy" in out2.lower():
            return True
    return False


def _ensure_cert_file_exists(mitmdump_exe: str) -> Path:
    cert_name = "mitmproxy-ca-cert.pem" if sys.platform == "darwin" else "mitmproxy-ca-cert.cer"
    cert_path = Path.home() / ".mitmproxy" / cert_name
    if cert_path.is_file():
        return cert_path

    # 短暂启动一次 mitmdump 让其自动生成 ~/.mitmproxy/ 根证书
    port = find_free_local_port(18899)
    proc = subprocess.Popen(
        [mitmdump_exe, "--listen-host", "127.0.0.1", "--listen-port", str(port), "--quiet"],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    try:
        deadline = time.time() + 10
        while time.time() < deadline:
            if cert_path.is_file():
                break
            time.sleep(0.25)
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()
    return cert_path


def _install_mitm_cert_macos(console: Console, cert_path: Path) -> bool:
    """在 macOS 上引导安装并始终信任 mitmproxy 根证书。"""
    console.print(
        Panel(
            "首次在 macOS 使用内置抓包录制，需要将本机生成的 [bold]mitmproxy 根证书[/bold] 添加到系统/登录钥匙串并设为「始终信任」，\n"
            "才能解密微信小程序的 HTTPS 请求（仅需安装一次，后续录制不再提示）。\n"
            f"证书路径：[dim]{cert_path}[/dim]\n"
            "接下来 macOS 会要求输入开机密码或触控 ID 授权。",
            title="首次抓包 · macOS 安装本机根证书",
            border_style="yellow",
        )
    )
    if not Confirm.ask("现在安装并信任本机抓包根证书吗？", default=True):
        return False

    # 优先写入当前用户登录钥匙串（免 sudo，macOS 会弹出系统授权窗）
    login_kc = str(Path.home() / "Library" / "Keychains" / "login.keychain-db")
    res = subprocess.run(
        ["security", "add-trusted-cert", "-r", "trustRoot", "-k", login_kc, str(cert_path)],
        check=False,
    )
    if res.returncode == 0 and _is_mitm_cert_trusted_macos(cert_path):
        console.print("[green]✓[/green] macOS 抓包根证书已添加到登录钥匙串并设为信任！")
        return True

    # 部分 macOS 版本/微信客户端要求写入 System.keychain 才完全信任
    console.print(
        "[yellow]登录钥匙串未生效，尝试使用管理员权限写入系统钥匙串（请在终端输入 Mac 开机密码，输入不回显）...[/yellow]"
    )
    res2 = subprocess.run(
        [
            "sudo",
            "security",
            "add-trusted-cert",
            "-d",
            "-r",
            "trustRoot",
            "-k",
            "/Library/Keychains/System.keychain",
            str(cert_path),
        ],
        check=False,
    )
    if res2.returncode == 0:
        console.print("[green]✓[/green] macOS 抓包根证书已成功写入系统钥匙串并设为始终信任！")
        return True

    console.print(
        Panel(
            "自动信任根证书未完成，你可以手动 10 秒完成：\n"
            f"1. 在终端运行：`open {cert_path}`（或双击该文件导入「钥匙串访问」）；\n"
            "2. 在「钥匙串访问」中找到 `mitmproxy` 证书并双击；\n"
            "3. 展开「信任」→ 将「使用此证书时」改为 [bold green]始终信任[/bold green]。",
            title="macOS 根证书手动信任指引",
            border_style="yellow",
        )
    )
    return False


def ensure_mitmproxy_cert_ready(console: Console, mitmdump_exe: str) -> tuple[bool, bool]:
    """确保 mitmproxy 本机根证书已生成并受当前操作系统信任（支持 Windows & macOS）。

    返回 `(ready, newly_installed)`。
    """
    cert_path = _ensure_cert_file_exists(mitmdump_exe)
    if not cert_path.is_file():
        console.print(f"[red]未能自动生成抓包根证书：{cert_path}[/red]")
        return False, False

    if sys.platform == "darwin":
        if _is_mitm_cert_trusted_macos(cert_path):
            console.print("[green]✓[/green] 本机抓包根证书（mitmproxy）已在 macOS 钥匙串中信任")
            return True, False
        ok = _install_mitm_cert_macos(console, cert_path)
        return ok, ok

    if sys.platform == "win32":
        if _is_mitm_cert_trusted_windows():
            console.print("[green]✓[/green] 本机抓包根证书（mitmproxy）已信任")
            return True, False

        console.print(
            Panel(
                "首次使用内置抓包录制，需要将本机生成的 [bold]mitmproxy 根证书[/bold] 信任到当前 Windows 用户证书库，\n"
                "才能解密微信小程序的 HTTPS 请求（仅需安装一次，后续录制不再提示）。\n"
                f"证书路径：[dim]{cert_path}[/dim]\n"
                "接下来 Windows 会弹出「安全警告」确认框，请点击 [bold green]是(Y)[/bold green]。",
                title="首次抓包 · 安装本机根证书",
                border_style="yellow",
            )
        )
        if not Confirm.ask("现在安装本机抓包根证书吗？", default=True):
            return False, False

        res = subprocess.run(
            ["certutil", "-user", "-addstore", "Root", str(cert_path)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=60,
            check=False,
        )
        if res.returncode != 0:
            console.print(f"[red]证书安装未完成：{res.stderr.strip() or res.stdout.strip()}[/red]")
            return False, False

        console.print("[green]✓[/green] 本机抓包根证书已成功安装！")
        return True, True

    return True, False


def _stream_process_output(proc: subprocess.Popen[str], console: Console, stop_event: threading.Event) -> None:
    if proc.stdout is None:
        return
    for line in proc.stdout:
        text = line.strip()
        if not text:
            continue
        if text.startswith("[捕获 #"):
            console.print(f"  [green]{text}[/green]")
        elif text.startswith("[TLS警告]"):
            console.print(f"  [yellow]{text}[/yellow]")
        if stop_event.is_set():
            break


def _read_capture_stats(stats_path: Path) -> dict[str, Any]:
    if not stats_path.is_file():
        return {}
    try:
        data = json.loads(stats_path.read_text(encoding="utf-8", errors="replace"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def format_empty_capture_diagnosis(
    stats: dict[str, Any],
    *,
    proxy_still_active: bool,
    proxy_issue: str,
    port: int,
    newly_installed_cert: bool,
    platform_name: str | None = None,
) -> str:
    """根据抓包期间统计信息与代理状态，生成精准的 0 捕获原因诊断报告（区分 Windows / macOS）。"""
    plat = platform_name or sys.platform
    is_mac = plat == "darwin"
    quit_wechat_tip = (
        "按 [bold]⌘+Q 彻底退出 Mac 版微信[/bold]后再重新打开（仅点左上角红叉不会退出进程）"
        if is_mac
        else "[bold]右键任务栏托盘 → 彻底退出电脑版微信 → 重新启动微信[/bold]"
    )
    proxy_apps = "ClashX / Surge / Mihomo / Shadowrocket" if is_mac else "Clash / v2rayN / 公司代理客户端"

    connect_count = int(stats.get("connect_count", 0) or 0)
    response_count = int(stats.get("response_count", 0) or 0)
    tls_failed_count = int(stats.get("tls_failed_count", 0) or 0)
    tls_hosts = [str(h) for h in (stats.get("tls_failed_hosts") or []) if h]
    seen_hosts = [str(h) for h in (stats.get("seen_business_hosts") or []) if h]

    lines: list[str] = ["本次录制未捕获到任何业务接口。"]

    if not proxy_still_active and proxy_issue:
        lines.extend(
            [
                "",
                f"[bold red]定位原因（系统代理被抢占/未生效）：[/bold red]{proxy_issue}",
                "排查建议：",
                f"  1. 请先临时关闭 {proxy_apps}，避免它们把系统代理改回原端口；",
                "  2. 确认当前账号具有修改网络代理的权限。",
            ]
        )
        return "\n".join(lines)

    if tls_failed_count > 0:
        host_hint = f"（涉及域名：{', '.join(tls_hosts[:5])}）" if tls_hosts else ""
        lines.extend(
            [
                "",
                f"[bold yellow]定位原因（HTTPS 证书握手失败 {tls_failed_count} 次）[/bold yellow]{host_hint}",
                "流量已经进入代理，但微信/浏览器拒绝了 mitmproxy 根证书。请按以下顺序处理：",
                f"  1. 请先 {quit_wechat_tip}（微信启动后会缓存旧证书列表，仅关小程序不够）；",
            ]
        )
        if is_mac:
            lines.append(
                "  2. 打开「钥匙串访问」搜索 `mitmproxy` → 双击证书 → 展开「信任」→ 确认已设为 [bold green]始终信任[/bold green]。"
            )
        else:
            lines.append("  2. 确认刚才安装根证书时在 Windows 弹窗里点了「是(Y)」，且未被安全软件拦截。")
        return "\n".join(lines)

    if connect_count == 0 and response_count == 0:
        lines.extend(
            [
                "",
                f"[bold yellow]定位原因（本地代理 127.0.0.1:{port} 收到 0 个连接）[/bold yellow]",
                "微信流量完全没有经过系统代理，常见原因：",
                f"  1. [bold]开启了 {proxy_apps} 的增强/TUN 虚拟网卡模式或公司 VPN[/bold]：请先临时关闭 TUN / 增强模式与 VPN 后重试；",
                f"  2. [bold]微信复用旧连接或未读取新代理[/bold]：请先启动本录制，再 {quit_wechat_tip}；",
                "  3. [bold]微信独立代理设置[/bold]：检查微信「设置 → 代理」，确保未启用独立代理。",
            ]
        )
        if newly_installed_cert:
            lines.append("  4. 刚刚首次安装了根证书，彻底重启一次微信即可同时刷新代理与证书。")
        return "\n".join(lines)

    lines.extend(
        [
            "",
            f"[bold cyan]诊断信息：[/bold cyan]代理与证书均已生效（共收到 {connect_count} 次连接、{response_count} 条响应），但未命中公司业务接口。",
        ]
    )
    if seen_hosts:
        lines.append(f"期间观测到的非微信域名：{', '.join(seen_hosts[:8])}")
    lines.extend(
        [
            "排查建议：",
            "  1. 微信小程序页面可能命中了本地缓存，请在小程序里下拉刷新、切换不同历史月份或关闭小程序重新进入；",
            "  2. 确认当前打开的是公司绩效小程序且能正常加载出数据。",
        ]
    )
    return "\n".join(lines)


def run_live_capture_and_import(console: Console, config: AppConfig) -> Path | None:
    """内置一键录制微信小程序请求（支持 Windows & macOS），结束后自动恢复代理并进入接口导入。"""
    mitmdump_exe = locate_mitmdump()
    if not mitmdump_exe:
        pip_hint = (
            ".venv/bin/python -m pip install mitmproxy"
            if sys.platform != "win32"
            else ".venv\\Scripts\\python.exe -m pip install mitmproxy"
        )
        console.print(
            Panel(
                "尚未检测到内置抓包引擎 [bold]mitmproxy[/bold]。\n"
                "请在项目根目录执行一次安装命令：\n"
                f"  [cyan]{pip_hint}[/cyan]\n"
                "安装完成后即可直接使用内置一键录制！",
                title="缺少内置抓包组件",
                border_style="yellow",
            )
        )
        return None

    cert_ready, newly_installed_cert = ensure_mitmproxy_cert_ready(console, mitmdump_exe)
    if not cert_ready:
        console.print("[yellow]已取消内置抓包录制。[/yellow]")
        return None

    port = find_free_local_port(8899)
    addon_path = Path(__file__).resolve().parent / "mitm_addon.py"
    capture_path = config.output_dir_path / "live_capture.jsonl"
    stats_path = config.output_dir_path / "live_capture_stats.json"
    capture_path.parent.mkdir(parents=True, exist_ok=True)
    for stale in (capture_path, stats_path):
        if stale.exists():
            try:
                stale.unlink()
            except OSError:
                pass

    target_host = (urlparse(config.effective_api_base_url).hostname or "").strip().lower()
    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    env["PERF_CAPTURE_OUT"] = str(capture_path)
    env["PERF_CAPTURE_STATS"] = str(stats_path)
    if target_host:
        env["PERF_CAPTURE_TARGET_HOST"] = target_host

    cmd = [
        mitmdump_exe,
        "--listen-host",
        "127.0.0.1",
        "--listen-port",
        str(port),
        "--set",
        "flow_detail=0",
        "--quiet",
        "-s",
        str(addon_path),
    ]

    proc = subprocess.Popen(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
    )

    time.sleep(1.0)
    if proc.poll() is not None:
        out = proc.stdout.read() if proc.stdout else ""
        console.print(f"[red]内置抓包引擎启动失败：{out[:400]}[/red]")
        return None

    stop_event = threading.Event()
    reader = threading.Thread(
        target=_stream_process_output,
        args=(proc, console, stop_event),
        daemon=True,
    )
    reader.start()

    is_mac = sys.platform == "darwin"
    os_label = "macOS" if is_mac else ("Windows" if sys.platform == "win32" else "当前系统")
    restart_wechat_tip = (
        "按 [bold]⌘+Q 彻底退出并重启 Mac 版微信[/bold]（不要只点关闭按钮）"
        if is_mac
        else "[bold]右键托盘彻底退出并重启电脑版微信[/bold]"
    )
    vpn_tip = (
        "ClashX / Surge / 代理增强模式(TUN) 或公司 VPN"
        if is_mac
        else "Clash / v2rayN（尤其 TUN 模式）或公司 VPN"
    )

    proxy_still_active = True
    proxy_issue = ""
    try:
        with create_system_proxy_guard(port) as guard:
            ok_start, start_issue = guard.verify_active()
            extra_notes: list[str] = []
            if guard.previous_proxy_notice:
                extra_notes.append(f"[dim]{guard.previous_proxy_notice}[/dim]")
            if not ok_start:
                extra_notes.append(f"[bold red]⚠ 系统代理校验异常：{start_issue}[/bold red]")
            if newly_installed_cert:
                extra_notes.append(
                    f"[bold yellow]⚠ 刚刚首次安装根证书：请务必先{restart_wechat_tip}！[/bold yellow]"
                )
            extra_block = ("\n" + "\n".join(extra_notes) + "\n") if extra_notes else "\n"

            console.print(
                Panel(
                    f"[bold green]✓ 内置抓包代理已启动（127.0.0.1:{port}）[/bold green]\n"
                    f"{os_label} 系统代理已自动接管（停止录制时会自动恢复原状，不影响上网）。"
                    f"{extra_block}"
                    f"[bold yellow]避坑提醒：[/bold yellow]如开着 {vpn_tip} 请先临时关闭；\n"
                    f"若点小程序无反应，请{restart_wechat_tip}。\n\n"
                    "[bold]现在请操作电脑版微信：[/bold]\n"
                    "  1. 打开公司绩效小程序 → 进入「历史绩效列表」\n"
                    "  2. 点开任意一个历史月份的「绩效详情」\n"
                    "  3. （可选）进草稿页改一个字点一次「保存草稿」（[bold red]切勿点正式提交/审批[/bold red]）\n\n"
                    "[bold yellow]看到下方出现你们公司域名的接口后，直接按回车键（Enter）结束录制并自动导入！[/bold yellow]",
                    title="正在录制微信小程序接口...",
                    border_style="bright_green",
                )
            )
            try:
                input()
            except (KeyboardInterrupt, EOFError):
                pass
            proxy_still_active, proxy_issue = guard.verify_active()
    finally:
        stop_event.set()
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()
        console.print(f"[green]✓[/green] 已停止录制并恢复 {os_label} 系统代理。")

    if not capture_path.is_file() or capture_path.stat().st_size == 0:
        stats = _read_capture_stats(stats_path)
        diagnosis = format_empty_capture_diagnosis(
            stats,
            proxy_still_active=proxy_still_active,
            proxy_issue=proxy_issue,
            port=port,
            newly_installed_cert=newly_installed_cert,
        )
        console.print(Panel(diagnosis, title="未捕获到接口 · 自动诊断", border_style="yellow"))
        return None

    return import_capture_interactive(console, config, capture_file=capture_path)
