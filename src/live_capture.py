"""内置一键微信小程序抓包录制控制器（基于 mitmproxy + Windows 系统代理托管）。

无需安装 Reqable / Fiddler / Charles 等外部软件：
1. 首次自动生成并引导安装本机用户级根证书（Windows CurrentUser\\Root，无需管理员权限）。
2. 自动接管 Windows 系统代理指向本地 127.0.0.1:<port>，录制结束/异常退出时 100% 恢复原系统代理。
3. 实时在终端打印捕获到的公司业务 JSON 接口；按回车停止录制并无缝进入自动解析导入。
"""

from __future__ import annotations

import atexit
import ctypes
import os
import shutil
import socket
import subprocess
import sys
import threading
import time
from pathlib import Path
from typing import Any

from rich.console import Console
from rich.panel import Panel
from rich.prompt import Confirm

from src.capture_importer import import_capture_interactive
from src.config import AppConfig

_INTERNET_SETTINGS_KEY = r"Software\Microsoft\Windows\CurrentVersion\Internet Settings"
_INTERNET_OPTION_SETTINGS_CHANGED = 39
_INTERNET_OPTION_REFRESH = 37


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
    """优先查找当前虚拟环境内的 mitmdump.exe，其次查找 PATH。"""
    scripts_dir = Path(sys.executable).resolve().parent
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
    """安全接管并保证恢复 Windows 当前用户系统代理的上下文管理器。"""

    def __init__(self, proxy_port: int, host: str = "127.0.0.1") -> None:
        self.proxy_addr = f"{host}:{proxy_port}"
        self._original: dict[str, tuple[Any, int] | None] = {}
        self._active = False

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
            for field in ("ProxyEnable", "ProxyServer", "ProxyOverride"):
                self._original[field] = self._read_value(key, field)

            winreg.SetValueEx(key, "ProxyEnable", 0, winreg.REG_DWORD, 1)
            winreg.SetValueEx(key, "ProxyServer", 0, winreg.REG_SZ, self.proxy_addr)
            winreg.SetValueEx(
                key,
                "ProxyOverride",
                0,
                winreg.REG_SZ,
                "localhost;127.0.0.1",
            )

        self._active = True
        atexit.register(self.restore)
        _notify_windows_proxy_changed()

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
                for field in ("ProxyEnable", "ProxyServer", "ProxyOverride"):
                    self._write_or_delete(key, field, self._original.get(field))
        finally:
            self._active = False
            _notify_windows_proxy_changed()

    def __enter__(self) -> "WindowsSystemProxyGuard":
        self.enable()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        self.restore()


def _is_mitm_cert_trusted_windows() -> bool:
    if sys.platform != "win32":
        return True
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


def _ensure_cert_file_exists(mitmdump_exe: str) -> Path:
    cert_path = Path.home() / ".mitmproxy" / "mitmproxy-ca-cert.cer"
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


def ensure_mitmproxy_cert_ready(console: Console, mitmdump_exe: str) -> bool:
    """确保 mitmproxy 本机根证书已生成并受当前 Windows 用户信任（仅首次需要弹窗确认一次）。"""
    cert_path = _ensure_cert_file_exists(mitmdump_exe)
    if not cert_path.is_file():
        console.print(f"[red]未能自动生成抓包根证书：{cert_path}[/red]")
        return False

    if _is_mitm_cert_trusted_windows():
        console.print("[green]✓[/green] 本机抓包根证书（mitmproxy）已信任")
        return True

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
        return False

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
        return False

    console.print("[green]✓[/green] 本机抓包根证书已成功安装！")
    return True


def _stream_process_output(proc: subprocess.Popen[str], console: Console, stop_event: threading.Event) -> None:
    if proc.stdout is None:
        return
    for line in proc.stdout:
        text = line.strip()
        if not text:
            continue
        if text.startswith("[捕获 #"):
            console.print(f"  [green]{text}[/green]")
        if stop_event.is_set():
            break


def run_live_capture_and_import(console: Console, config: AppConfig) -> Path | None:
    """内置一键录制微信小程序请求，结束后自动恢复代理并进入接口导入。"""
    mitmdump_exe = locate_mitmdump()
    if not mitmdump_exe:
        console.print(
            Panel(
                "尚未检测到内置抓包引擎 [bold]mitmproxy[/bold]。\n"
                "请在项目根目录执行一次安装命令：\n"
                "  [cyan].venv\\Scripts\\python.exe -m pip install mitmproxy[/cyan]\n"
                "安装完成后即可直接使用内置一键录制！",
                title="缺少内置抓包组件",
                border_style="yellow",
            )
        )
        return None

    if not ensure_mitmproxy_cert_ready(console, mitmdump_exe):
        console.print("[yellow]已取消内置抓包录制。[/yellow]")
        return None

    port = find_free_local_port(8899)
    addon_path = Path(__file__).resolve().parent / "mitm_addon.py"
    capture_path = config.output_dir_path / "live_capture.jsonl"
    capture_path.parent.mkdir(parents=True, exist_ok=True)
    if capture_path.exists():
        capture_path.unlink()

    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    env["PERF_CAPTURE_OUT"] = str(capture_path)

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

    try:
        with WindowsSystemProxyGuard(port):
            console.print(
                Panel(
                    f"[bold green]✓ 内置抓包代理已启动（127.0.0.1:{port}）[/bold green]\n"
                    "Windows 系统代理已自动接管（停止录制时会自动恢复原状，不影响上网）。\n\n"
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
    finally:
        stop_event.set()
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()
        console.print("[green]✓[/green] 已停止录制并恢复 Windows 系统代理。")

    if not capture_path.is_file() or capture_path.stat().st_size == 0:
        console.print(
            Panel(
                "本次录制未捕获到任何业务 JSON 接口。\n"
                "可能原因：\n"
                "  1. 微信小程序页面未刷新（请关掉小程序重新打开，或下拉刷新列表）。\n"
                "  2. 电脑版微信内开启了独立代理或需重启微信使新证书生效。",
                title="未捕获到接口",
                border_style="yellow",
            )
        )
        return None

    return import_capture_interactive(console, config, capture_file=capture_path)
