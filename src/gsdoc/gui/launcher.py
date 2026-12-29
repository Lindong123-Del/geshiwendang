"""gsdoc 桌面端启动器：本地 FastAPI 服务 + Win11 原生 WebView2 窗口（自动回退浏览器）。"""

from __future__ import annotations

import argparse
import socket
import threading
import time
import webbrowser

import uvicorn


def _find_free_port(host: str = "127.0.0.1", preferred: int = 18765) -> int:
    for port in (preferred, 0):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind((host, port))
                return int(s.getsockname()[1])
            except OSError:
                continue
    return preferred


def _wait_server_ready(host: str, port: int, timeout: float = 10.0) -> bool:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.settimeout(0.3)
            if s.connect_ex((host, port)) == 0:
                return True
        time.sleep(0.1)
    return False


def launch_gui(*, host: str = "127.0.0.1", port: int | None = None, browser_only: bool = False) -> None:
    """启动本地桌面应用。优先使用 pywebview 原生窗口，未安装或指定 --browser 时打开系统浏览器。"""
    from gsdoc.gui.app import create_app

    actual_port = port or _find_free_port(host)
    url = f"http://{host}:{actual_port}"
    app = create_app()

    config = uvicorn.Config(app, host=host, port=actual_port, log_level="warning")
    server = uvicorn.Server(config)

    if browser_only:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
        print(f"格式文档 gsdoc 已在本地启动: {url}")
        server.run()
        return

    try:
        import webview  # type: ignore[import-not-found]
    except ImportError:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
        print(f"未检测到 pywebview，已自动在浏览器打开格式文档 gsdoc: {url}")
        server.run()
        return

    server_thread = threading.Thread(target=server.run, daemon=True)
    server_thread.start()
    _wait_server_ready(host, actual_port)

    webview.create_window(
        title="格式文档 gsdoc — 干净的本地 PDF 与 Office 工具箱",
        url=url,
        width=1160,
        height=780,
        min_size=(900, 620),
    )
    webview.start()
    server.should_exit = True


def main() -> None:
    parser = argparse.ArgumentParser(description="启动格式文档 gsdoc 本地桌面界面")
    parser.add_argument("--host", default="127.0.0.1", help="监听地址（默认 127.0.0.1）")
    parser.add_argument("--port", type=int, default=None, help="监听端口（默认自动分配）")
    parser.add_argument("--browser", action="store_true", help="直接在系统浏览器中打开")
    args = parser.parse_args()
    launch_gui(host=args.host, port=args.port, browser_only=args.browser)


if __name__ == "__main__":
    main()
