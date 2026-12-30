"""gsdoc 桌面端启动器：本地 FastAPI 服务 + Win11 原生 WebView2 窗口（自动回退浏览器）。"""

from __future__ import annotations

import argparse
import os
import socket
import sys
import threading
import time
import webbrowser
from typing import TextIO

import uvicorn

_STDIO_LOG_STREAM: TextIO | None = None


def _ensure_stdio() -> None:
    """在 Windows PyInstaller console=False 无控制台环境下重定向缺失的标准流，避免 isatty 崩溃。"""
    global _STDIO_LOG_STREAM
    if sys.stdout is not None and sys.stderr is not None:
        return

    stream = _STDIO_LOG_STREAM
    if stream is None or stream.closed:
        try:
            from gsdoc.config import get_gsdoc_home

            log_path = get_gsdoc_home() / "gui.log"
            stream = open(log_path, "a", encoding="utf-8", buffering=1)  # noqa: SIM115
        except OSError:
            stream = open(os.devnull, "w", encoding="utf-8")  # noqa: SIM115
        _STDIO_LOG_STREAM = stream

    if sys.stdout is None:
        sys.stdout = stream
    if sys.stderr is None:
        sys.stderr = stream


def _connect_host_for(host: str) -> str:
    return "127.0.0.1" if host in ("0.0.0.0", "::", "") else host


def _find_free_port(host: str = "127.0.0.1", preferred: int = 18765) -> int:
    bind_host = host or "127.0.0.1"
    family = socket.AF_INET6 if ":" in bind_host else socket.AF_INET
    for port in (preferred, 0):
        with socket.socket(family, socket.SOCK_STREAM) as s:
            try:
                s.bind((bind_host, port))
                return int(s.getsockname()[1])
            except OSError:
                continue
    return preferred


def _wait_server_ready(
    host: str,
    port: int,
    *,
    thread: threading.Thread | None = None,
    timeout: float = 10.0,
) -> bool:
    connect_host = _connect_host_for(host)
    family = socket.AF_INET6 if ":" in connect_host else socket.AF_INET
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if thread is not None and not thread.is_alive():
            return False
        with socket.socket(family, socket.SOCK_STREAM) as s:
            s.settimeout(0.3)
            try:
                if s.connect_ex((connect_host, port)) == 0:
                    return True
            except OSError:
                pass
        time.sleep(0.1)
    return False


def _open_browser_when_ready(connect_host: str, port: int, url: str) -> None:
    if _wait_server_ready(connect_host, port, timeout=10.0):
        webbrowser.open(url)


def launch_gui(
    *,
    host: str = "127.0.0.1",
    port: int | None = None,
    browser_only: bool = False,
    no_browser: bool = False,
) -> None:
    """启动本地桌面应用。优先使用 pywebview 原生窗口，未安装或指定 --browser 时打开系统浏览器。"""
    _ensure_stdio()
    from gsdoc.gui.app import create_app

    actual_port = port or _find_free_port(host)
    connect_host = _connect_host_for(host)
    url = f"http://{connect_host}:{actual_port}"
    app = create_app()

    config = uvicorn.Config(
        app,
        host=host,
        port=actual_port,
        log_level="warning",
        log_config=None,
        access_log=False,
    )
    server = uvicorn.Server(config)

    if no_browser:
        print(f"格式文档 gsdoc 已在本地启动（无浏览器模式）: {url}")
        server.run()
        return

    if browser_only:
        threading.Thread(
            target=_open_browser_when_ready,
            args=(connect_host, actual_port, url),
            daemon=True,
        ).start()
        print(f"格式文档 gsdoc 已在本地启动: {url}")
        server.run()
        return

    try:
        import webview  # type: ignore[import-not-found]
    except ImportError:
        threading.Thread(
            target=_open_browser_when_ready,
            args=(connect_host, actual_port, url),
            daemon=True,
        ).start()
        print(f"未检测到 pywebview，已自动在浏览器打开格式文档 gsdoc: {url}")
        server.run()
        return

    server_errors: list[BaseException] = []

    def _run_server() -> None:
        try:
            server.run()
        except BaseException as exc:  # noqa: BLE001
            server_errors.append(exc)

    server_thread = threading.Thread(target=_run_server, daemon=True)
    server_thread.start()

    ready = _wait_server_ready(connect_host, actual_port, thread=server_thread, timeout=10.0)
    if server_errors:
        raise server_errors[0]
    if not ready:
        server.should_exit = True
        server_thread.join(timeout=3.0)
        raise RuntimeError(f"本地服务未能在预期时间内就绪: {url}")

    try:
        webview.create_window(
            title="格式文档 gsdoc — 干净的本地 PDF 与 Office 工具箱",
            url=url,
            width=1160,
            height=780,
            min_size=(900, 620),
        )
        webview.start()
    except Exception as exc:  # noqa: BLE001
        print(f"原生窗口初始化失败（{exc}），已自动回退到系统浏览器打开: {url}")
        webbrowser.open(url)
        try:
            while server_thread.is_alive():
                server_thread.join(timeout=0.5)
        except KeyboardInterrupt:
            pass
    finally:
        server.should_exit = True
        server_thread.join(timeout=3.0)


def main() -> None:
    _ensure_stdio()
    parser = argparse.ArgumentParser(description="启动格式文档 gsdoc 本地桌面界面")
    parser.add_argument("--host", default="127.0.0.1", help="监听地址（默认 127.0.0.1）")
    parser.add_argument("--port", type=int, default=None, help="监听端口（默认自动分配）")
    parser.add_argument("--browser", action="store_true", help="直接在系统浏览器中打开")
    parser.add_argument("--no-browser", action="store_true", help="仅启动本地 HTTP 服务，不打开窗口或浏览器")
    args = parser.parse_args()
    launch_gui(host=args.host, port=args.port, browser_only=args.browser, no_browser=args.no_browser)


if __name__ == "__main__":
    main()

