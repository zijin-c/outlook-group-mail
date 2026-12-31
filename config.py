"""Outlook 组邮箱工具 — 运行配置。"""
from __future__ import annotations

import glob
import os
import pathlib
import secrets
import sys

from dotenv import load_dotenv

load_dotenv()

# ── 服务监听 ──────────────────────────────────────────────────
HOST = os.getenv("GROUP_MAIL_HOST", "127.0.0.1").strip() or "127.0.0.1"
PORT = int(os.getenv("GROUP_MAIL_PORT", "5005"))

# ── 多用户与访问保护（VPS 部署） ─────────────────────────────
ADMIN_USER = os.getenv("GROUP_MAIL_ADMIN_USER", "admin").strip() or "admin"
ACCESS_PASSWORD = (os.getenv("GROUP_MAIL_PASSWORD") or os.getenv("ACCESS_PASSWORD") or "outlook123").strip() or "outlook123"
ALLOW_REGISTER = os.getenv("GROUP_MAIL_ALLOW_REGISTER", "false").lower() == "true"
SECRET_KEY = os.getenv("GROUP_MAIL_SECRET_KEY", "").strip()
SESSION_DAYS = max(1, int(os.getenv("GROUP_MAIL_SESSION_DAYS", "7")))
SECURE_COOKIE = os.getenv("GROUP_MAIL_SECURE_COOKIE", "false").lower() == "true"
TRUST_PROXY = os.getenv("GROUP_MAIL_TRUST_PROXY", "false").lower() == "true"


def load_or_create_secret_key() -> str:
    if SECRET_KEY:
        return SECRET_KEY
    key_path = pathlib.Path(__file__).resolve().parent / "data" / ".secret_key"
    try:
        if key_path.exists():
            val = key_path.read_text(encoding="utf-8").strip()
            if val:
                return val
        key_path.parent.mkdir(parents=True, exist_ok=True)
        val = secrets.token_hex(32)
        key_path.write_text(val, encoding="utf-8")
        return val
    except OSError:
        return secrets.token_hex(32)

# ── 浏览器 ────────────────────────────────────────────────────
HEADLESS = os.getenv("HEADLESS", "true").lower() == "true"
TIMEOUT = int(os.getenv("TIMEOUT", "60000"))
# 纯 HTTP 登录遇到特殊验证（如强制 MFA）时是否允许回退到 Playwright 浏览器
ENABLE_BROWSER_FALLBACK = os.getenv("ENABLE_BROWSER_FALLBACK", "true").lower() == "true"

# ── 自动恢复与后台保活 ────────────────────────────────────────
AUTO_RESTORE = os.getenv("GROUP_MAIL_AUTO_RESTORE", "true").lower() == "true"
KEEPALIVE_MINUTES = max(0, int(os.getenv("GROUP_MAIL_KEEPALIVE_MINUTES", "20")))


def _find_chromium() -> str | None:
    home = pathlib.Path.home()
    if sys.platform == "win32":
        base = home / "AppData" / "Local" / "ms-playwright"
        for pattern in [
            str(base / "chromium-*" / "chrome-win64" / "chrome.exe"),
            str(base / "chromium-*" / "chrome-win" / "chrome.exe"),
        ]:
            candidates = sorted(glob.glob(pattern), reverse=True)
            if candidates:
                return candidates[0]
        alt_paths = [
            home / "AppData" / "Local" / "Google" / "Chrome" / "Application" / "chrome.exe",
            pathlib.Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
            pathlib.Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
        ]
        for p in alt_paths:
            if p.exists():
                return str(p)
    else:
        base = home / ".cache" / "ms-playwright"
        if not base.exists():
            base = home / "Library" / "Caches" / "ms-playwright"
        for pattern in [
            str(base / "chromium-*" / "chrome-linux" / "chrome"),
            str(base / "chromium-*" / "chrome-mac" / "Chromium.app" / "Contents" / "MacOS" / "Chromium"),
        ]:
            candidates = sorted(glob.glob(pattern), reverse=True)
            if candidates:
                return candidates[0]
        for p in ["/usr/bin/chromium", "/usr/bin/chromium-browser", "/usr/bin/google-chrome"]:
            if os.path.exists(p):
                return p
    return None


CHROMIUM_PATH = os.getenv("CHROMIUM_PATH", "").strip() or _find_chromium()
