"""Outlook 组邮箱工具 — 启动入口（默认访问 http://127.0.0.1:5005）。"""
from __future__ import annotations

import os
import socket
import sys
import threading
import time
import webbrowser

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import config

HOST = config.HOST
PORT = config.PORT
OPEN_HOST = "127.0.0.1" if HOST in ("0.0.0.0", "::") else HOST
URL = f"http://{OPEN_HOST}:{PORT}"


def _is_port_in_use(host: str, port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.3)
        try:
            return s.connect_ex((host, port)) == 0
        except OSError:
            return False


def _open_browser():
    if os.environ.get("GROUP_MAIL_NO_BROWSER", "").lower() in ("1", "true"):
        return
    deadline = time.time() + 10.0
    while time.time() < deadline:
        try:
            with socket.create_connection((OPEN_HOST, PORT), timeout=0.3):
                webbrowser.open(URL)
                return
        except OSError:
            time.sleep(0.2)


def main():
    if _is_port_in_use(OPEN_HOST, PORT):
        print(f"端口 {PORT} 已被占用，服务可能已在运行：{URL}")
        print("如需更换端口，请设置环境变量 GROUP_MAIL_PORT。")
        sys.exit(1)

    threading.Thread(target=_open_browser, daemon=True).start()
    print("=" * 56)
    print("  Outlook 组邮箱工具")
    print(f"  监听地址: {HOST}:{PORT}")
    print(f"  访问地址: {URL}")
    print(f"  账号隔离: 多用户已启用（默认管理员: {config.ADMIN_USER}）")
    print("=" * 56)
    from app import app
    app.run(host=HOST, port=PORT, debug=False, threaded=True)


if __name__ == "__main__":
    main()
