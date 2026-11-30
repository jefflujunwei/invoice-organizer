from __future__ import annotations

import argparse
import os
import socket
import subprocess
import sys
import threading
import time
import webbrowser

import uvicorn

from app.server import app


def find_free_port(preferred: int = 18765) -> int:
    for port in (preferred, *range(18766, 18800)):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", port))
                return port
            except OSError:
                continue
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def wait_until_ready(port: int, timeout: float = 15.0) -> bool:
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            with socket.create_connection(("127.0.0.1", port), timeout=0.3):
                return True
        except OSError:
            time.sleep(0.15)
    return False


def launch_desktop_window(port: int, url: str) -> None:
    if not wait_until_ready(port, timeout=15.0):
        return
    edge_paths = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    ]
    for browser in edge_paths:
        if os.path.isfile(browser):
            try:
                subprocess.Popen([browser, f"--app={url}", "--window-size=1440,920"])
                return
            except Exception:
                pass
    webbrowser.open(url)


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass

    parser = argparse.ArgumentParser(description="差旅报销票据整理助手")
    parser.add_argument("--port", type=int, default=18765)
    parser.add_argument("--no-browser", action="store_true")
    args = parser.parse_args()

    port = find_free_port(args.port)
    url = f"http://127.0.0.1:{port}"
    print("==========================================", flush=True)
    print("  差旅报销票据整理助手 已启动", flush=True)
    print(f"  本地地址: {url}", flush=True)
    print("  如未自动弹出窗口，请复制上方地址到浏览器打开", flush=True)
    print("  使用完毕关闭此窗口即可退出程序", flush=True)
    print("==========================================", flush=True)

    if not args.no_browser:
        threading.Thread(target=launch_desktop_window, args=(port, url), daemon=True).start()

    uvicorn.run(app, host="127.0.0.1", port=port, log_level="warning")


if __name__ == "__main__":
    main()
