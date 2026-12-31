"""Outlook 组邮箱工具 — 多用户隔离版后端。

特点：
1. SQLite 多用户鉴权（签名 HttpOnly Cookie + 改密自动失效 + 防爆破限流）。
2. 严格账号隔离：每个用户拥有独立的内存工作区、多邮箱列表、登录任务以及磁盘会话目录
   data/outlook_sessions/u_<user_id>/，互不可见、互不干扰。
3. 所有业务操作直接走 outlook.cloud.microsoft API。
"""
from __future__ import annotations

import asyncio
import html as _html
import os
import re
import sys
import threading
import time
import urllib.parse
import uuid
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone

from flask import Flask, g, jsonify, render_template, request, session

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import config
import users
from group_api import LoginCancelledError, OutlookApiError, OutlookGroupClient, generate_random_alias

app = Flask(
    __name__,
    template_folder=os.path.join(os.path.dirname(os.path.abspath(__file__)), "templates"),
)
app.secret_key = config.load_or_create_secret_key()
app.config["SESSION_COOKIE_NAME"] = "ogm_auth"
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["SESSION_COOKIE_SECURE"] = config.SECURE_COOKIE
app.config["PERMANENT_SESSION_LIFETIME"] = timedelta(days=config.SESSION_DAYS)

users.init_db(config.ADMIN_USER, config.ACCESS_PASSWORD)

MAX_ARCHIVE = 200
MAX_SEEN = 1000
JOB_TTL_SECONDS = 600
AUTH_MAX_FAILURES = 5
AUTH_WINDOW_SECONDS = 300


# ── 每用户隔离的内存工作区（可挂载多个 Outlook 邮箱） ───────────
@dataclass
class MailboxSess:
    client: OutlookGroupClient
    email: str
    groups: list = field(default_factory=list)
    group_id: str = ""
    auto_delete: bool = False
    seen: set = field(default_factory=set)
    archive: list = field(default_factory=list)
    lock: threading.RLock = field(default_factory=threading.RLock)


@dataclass
class UserWorkspace:
    uid: int
    mailboxes: dict[str, MailboxSess] = field(default_factory=dict)
    active_email: str = ""
    manually_disconnected: set = field(default_factory=set)
    lock: threading.RLock = field(default_factory=threading.RLock)


_workspaces: dict[int, UserWorkspace] = {}
_jobs: dict[str, dict] = {}
_auth_failures: dict[str, list[float]] = {}
_restoring_uids: set[int] = set()
_last_restore_at: dict[int, float] = {}
_keepalive_started = False
_lock = threading.Lock()


def _get_ws(uid: int) -> UserWorkspace:
    uid = int(uid)
    with _lock:
        ws = _workspaces.get(uid)
        if ws is None:
            ws = UserWorkspace(uid=uid)
            _workspaces[uid] = ws
        return ws


def _active_mailbox(
    ws: UserWorkspace,
    requested_email: str = "",
    set_active: bool = False,
) -> MailboxSess | None:
    target = requested_email.strip().lower()
    with ws.lock:
        if target and target in ws.mailboxes:
            if set_active:
                ws.active_email = target
            return ws.mailboxes[target]
        if target and target not in ws.mailboxes:
            return None
        if ws.active_email and ws.active_email in ws.mailboxes:
            return ws.mailboxes[ws.active_email]
        if ws.mailboxes:
            first = next(iter(ws.mailboxes))
            ws.active_email = first
            return ws.mailboxes[first]
        return None


def _ws_snapshot(ws: UserWorkspace) -> dict:
    with ws.lock:
        mb_list = []
        for em, mb in ws.mailboxes.items():
            mb_list.append({
                "email": mb.email,
                "group_count": len(mb.groups),
                "token_exp": mb.client.token_exp,
            })
        active = _active_mailbox(ws)
        if not active:
            return {
                "logged_in": False,
                "email": "",
                "active_mailbox": "",
                "mailboxes": mb_list,
                "groups": [],
                "group_id": "",
                "auto_delete": False,
                "archive_count": 0,
                "token_exp": 0,
            }
        with active.lock:
            return {
                "logged_in": True,
                "email": active.email,
                "active_mailbox": active.email,
                "mailboxes": mb_list,
                "groups": active.groups,
                "group_id": active.group_id,
                "auto_delete": active.auto_delete,
                "archive_count": len(active.archive),
                "token_exp": active.client.token_exp,
            }


def _prune_jobs() -> None:
    now = time.time()
    with _lock:
        stale = [
            jid
            for jid, job in _jobs.items()
            if job.get("status") != "running" and now - float(job.get("created") or 0) > JOB_TTL_SECONDS
        ]
        for jid in stale:
            _jobs.pop(jid, None)


# ── 登录鉴权 & 防爆破限流 ───────────────────────────────────────
def _set_user_session(user: dict) -> None:
    session.clear()
    session.permanent = True
    session["uid"] = int(user["id"])
    session["pw_v"] = int(user["pw_version"])


def _current_user() -> dict | None:
    uid = session.get("uid")
    pw_v = session.get("pw_v")
    if uid is None or pw_v is None:
        return None
    u = users.get_user_by_id(int(uid))
    if not u or int(u["pw_version"]) != int(pw_v):
        session.clear()
        return None
    return u


def _client_ip() -> str:
    if config.TRUST_PROXY:
        xff = request.headers.get("X-Forwarded-For", "").strip()
        if xff:
            return xff.split(",")[0].strip() or "unknown"
    return request.remote_addr or "unknown"


def _prune_failures(ip: str, now: float) -> list[float]:
    ts = [t for t in _auth_failures.get(ip, []) if now - t < AUTH_WINDOW_SECONDS]
    if ts:
        _auth_failures[ip] = ts
    else:
        _auth_failures.pop(ip, None)
    return ts


def _check_rate_limit(ip: str) -> int:
    now = time.time()
    with _lock:
        ts = _prune_failures(ip, now)
        if len(ts) >= AUTH_MAX_FAILURES:
            return max(1, int(AUTH_WINDOW_SECONDS - (now - ts[0])))
        return 0


def _record_failure(ip: str) -> int:
    now = time.time()
    with _lock:
        ts = _prune_failures(ip, now)
        ts.append(now)
        _auth_failures[ip] = ts
        return max(0, AUTH_MAX_FAILURES - len(ts))


def _clear_failures(ip: str) -> None:
    with _lock:
        _auth_failures.pop(ip, None)


_PUBLIC_API_PATHS = {
    "/api/auth/me",
    "/api/auth/status",
    "/api/auth/login",
    "/api/auth/register",
    "/api/auth/logout",
}


@app.before_request
def _require_panel_auth():
    if not request.path.startswith("/api/"):
        return None
    if request.path.startswith("/api/share/"):
        return None
    if request.path in _PUBLIC_API_PATHS:
        g.user = _current_user()
        return None

    # 优先检查 API Key（X-API-Key 或 Authorization: Bearer ogm_...）
    api_key = request.headers.get("X-API-Key", "").strip()
    if not api_key:
        auth_hdr = request.headers.get("Authorization", "").strip()
        if auth_hdr.lower().startswith("bearer "):
            tok = auth_hdr[7:].strip()
            if tok and (tok.startswith("ogm_") or request.path.startswith("/api/v1/")):
                api_key = tok
    if api_key:
        u = users.get_user_by_api_key(api_key)
        if not u:
            return jsonify({
                "ok": False,
                "error": "API Key 无效",
                "auth_required": True,
            }), 401
        g.user = u
        g.auth_via = "api_key"
        return None

    u = _current_user()
    g.user = u
    g.auth_via = "cookie"
    if u is None:
        return jsonify({
            "ok": False,
            "error": "请先登录账号或提供有效的 X-API-Key",
            "auth_required": True,
        }), 401
    return None


def _require_admin():
    u = g.user
    if not u or u.get("role") != "admin":
        return jsonify({"ok": False, "error": "需要管理员权限"}), 403
    return None


# ── 后台登录 Outlook 邮箱任务 ───────────────────────────────────
def _run_login_job(
    job_id: str,
    uid: int,
    email: str,
    password: str,
    auto_create_group: bool = True,
    totp_secret: str = "",
):
    with _lock:
        job = _jobs.get(job_id)
        if not job:
            return
        cancel_event: threading.Event | None = job.get("cancel_event")

    norm_email = email.strip().lower()
    sdir = users.user_session_dir(uid)

    def _is_cancelled() -> bool:
        if cancel_event is not None and cancel_event.is_set():
            return True
        with _lock:
            cur = _jobs.get(job_id)
            return cur is None or cur.get("status") == "cancelled"

    def _ensure_not_cancelled():
        if _is_cancelled():
            raise LoginCancelledError("已停止登录")

    def cb(msg: str):
        with _lock:
            if job.get("status") == "cancelled":
                return
            job["logs"].append(str(msg))
            if len(job["logs"]) > 300:
                del job["logs"][:100]

    try:
        _ensure_not_cancelled()
        client = asyncio.run(
            OutlookGroupClient.login(
                email,
                password,
                headless=config.HEADLESS,
                cb=cb,
                session_dir=sdir,
                cancel_event=cancel_event,
                totp_secret=totp_secret,
            )
        )
        _ensure_not_cancelled()
        groups = client.get_groups()
        _ensure_not_cancelled()
        if not groups and auto_create_group:
            cb("  ✨ 当前账号尚无组，正在自动创建组邮箱...")
            try:
                created = client.create_group(allow_external=True, auto_subscribe=False, cb=cb)
                groups = list(client._groups or [created])
                cb(f"  ✅ 已自动创建组邮箱: {created['email']}")
            except Exception as ce:
                cb(f"  ⚠️ 自动创建组失败（可进入控制台后手动重试）: {ce}")
        _ensure_not_cancelled()
        ws = _get_ws(uid)
        with ws.lock:
            _ensure_not_cancelled()
            existing = ws.mailboxes.get(norm_email)
            if existing:
                with existing.lock:
                    existing.client = client
                    existing.groups = groups
                    ids = [grp["id"] for grp in groups]
                    if groups and existing.group_id not in ids:
                        existing.group_id = groups[0]["id"]
            else:
                gid = groups[0]["id"] if groups else ""
                ws.mailboxes[norm_email] = MailboxSess(
                    client=client,
                    email=norm_email,
                    groups=groups,
                    group_id=gid,
                )
            ws.active_email = norm_email
            ws.manually_disconnected.discard(norm_email)
        snap = _ws_snapshot(ws)
        snap["ok"] = True
        with _lock:
            if job.get("status") == "cancelled" or (cancel_event is not None and cancel_event.is_set()):
                job["status"] = "cancelled"
                job["error"] = "已停止登录"
            else:
                job["status"] = "done"
                job["result"] = snap
    except LoginCancelledError:
        with _lock:
            job["status"] = "cancelled"
            job["error"] = "已停止登录"
    except Exception as e:
        with _lock:
            if job.get("status") == "cancelled" or (cancel_event is not None and cancel_event.is_set()):
                job["status"] = "cancelled"
                job["error"] = "已停止登录"
            else:
                job["status"] = "error"
                job["error"] = str(e)
            job["result"] = {"ok": False, "error": str(e)}


# ── 邮件内容处理 ────────────────────────────────────────────────
_URL_RE = re.compile(r'https?://[^\s"\'<>\\]+', re.IGNORECASE)
_CODE_ANCHORED_RE = re.compile(
    r"(?:验证码|校验码|动态码|安全代码|登录码|一次性密码|"
    r"confirmation\s+code|verification\s+code|security\s+code|"
    r"passcode|one[- ]time\s+(?:code|password)|otp)"
    r"\s*(?:为|是|：|:|is)?\s*[「【\[\(\*]*([0-9]{4,8})[」】\]\)\*]*",
    re.IGNORECASE,
)
_CODE_FALLBACK_RE = re.compile(r"(?<!\d)(\d{6})(?!\d)")
_DATE_OR_TIME_RE = re.compile(r"\b\d{4}[-/]\d{1,2}[-/]\d{1,2}\b|\b\d{1,2}:\d{2}(?::\d{2})?\b")


def _html_to_text(s: str) -> str:
    s = re.sub(r"(?is)<(script|style)[^>]*>.*?</\1>", " ", s or "")
    s = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</li>|</h[1-6]>", "\n", s)
    s = re.sub(r"<[^>]+>", " ", s)
    s = _html.unescape(s)
    s = re.sub(r"[ \t\r\f\v]+", " ", s)
    s = re.sub(r"\n\s*\n+", "\n\n", s)
    return s.strip()


def _extract_links(text: str) -> list[str]:
    links, seen = [], set()
    for m in _URL_RE.finditer(text or ""):
        u = m.group(0).rstrip(".,;:!?)]}'\"。，")
        if u and u not in seen:
            seen.add(u)
            links.append(u)
    return links[:20]


_ASSET_EXT_RE = re.compile(
    r"\.(?:png|jpe?g|gif|svg|ico|webp|bmp|css|js|mjs|woff2?|ttf|eot|otf|pdf|zip)(?:$|[?#])",
    re.IGNORECASE,
)
_NOISE_DOMAINS = (
    "w3.org",
    "schemas.microsoft.com",
    "schemas.openxmlformats.org",
    "xmlns.com",
    "purl.org",
)
_VERIFY_KW_RE = re.compile(
    r"verify|confirm|activate|activation|validate|magic|auth|token|code|"
    r"sign[-_]?in|log[-_]?in|reset|register|invite|redeem|email[-_]?verification|"
    r"callback|approve|验证|确认|激活|登录|重置|绑定|完成注册|点击验证",
    re.IGNORECASE,
)
_NOISE_KW_RE = re.compile(
    r"unsubscribe|opt[-_]?out|privacy|terms|legal|cookie|preferences|"
    r"help[-_]?center|support|feedback|status\.|twitter\.com|facebook\.com|"
    r"linkedin\.com|instagram\.com|youtube\.com|退订|取消订阅|隐私|条款",
    re.IGNORECASE,
)
_QUERY_TOKEN_RE = re.compile(r"[?&](?:token|code|key|sig|signature|hash|t|v|verify|nonce|auth|ticket)=", re.IGNORECASE)
_ANCHOR_RE = re.compile(r'(?is)<a\b[^>]*href=["\']([^"\']+)["\'][^>]*>(.*?)</a>')


def _extract_verify_links(links: list[str], html_content: str = "", text: str = "") -> list[str]:
    """从邮件链接中智能筛选并排序最可能是验证/激活/登录链接的地址。"""
    anchor_map: dict[str, list[str]] = {}
    if html_content:
        for m in _ANCHOR_RE.finditer(html_content):
            href = _html.unescape(m.group(1)).strip().rstrip(".,;:!?)]}'\"。，")
            if not href.lower().startswith(("http://", "https://")):
                continue
            label = re.sub(r"(?s)<[^>]+>", " ", m.group(2))
            label = re.sub(r"\s+", " ", _html.unescape(label)).strip()
            anchor_map.setdefault(href, []).append(label)

    cands: list[tuple[int, int, str]] = []
    seen: set[str] = set()
    pool = list(anchor_map.keys()) + list(links or [])
    for idx, raw_url in enumerate(pool):
        u = str(raw_url or "").strip()
        if not u or u in seen or not u.lower().startswith(("http://", "https://")):
            continue
        seen.add(u)
        try:
            parsed = urllib.parse.urlparse(u)
            host = (parsed.hostname or "").lower()
            path_q = (parsed.path or "") + ("?" + parsed.query if parsed.query else "")
        except Exception:
            continue
        if any(host == d or host.endswith("." + d) for d in _NOISE_DOMAINS):
            continue
        if _ASSET_EXT_RE.search(path_q):
            continue

        anchor_txt = " ".join(anchor_map.get(u, []))
        has_verify = bool(_VERIFY_KW_RE.search(path_q) or _VERIFY_KW_RE.search(anchor_txt))
        has_noise = bool(_NOISE_KW_RE.search(path_q) or _NOISE_KW_RE.search(anchor_txt))
        if has_noise and not has_verify:
            continue

        score = 0
        if _VERIFY_KW_RE.search(path_q):
            score += 10
        if _VERIFY_KW_RE.search(anchor_txt):
            score += 8
        if _QUERY_TOKEN_RE.search(path_q):
            score += 5
        if u in anchor_map:
            score += 2
        if "?" in path_q:
            score += 1
        if score > 0:
            cands.append((-score, idx, u))

    cands.sort()
    return [u for _, _, u in cands[:10]]


def _extract_codes(text: str) -> list[str]:
    if not text:
        return []
    cleaned = _URL_RE.sub(" ", text)
    cleaned = _DATE_OR_TIME_RE.sub(" ", cleaned)
    cleaned = re.sub(r"#[0-9a-fA-F]{6}\b", " ", cleaned)
    codes: list[str] = []
    seen: set[str] = set()
    for m in _CODE_ANCHORED_RE.finditer(cleaned):
        c = m.group(1)
        if c not in seen:
            seen.add(c)
            codes.append(c)
        if len(codes) >= 3:
            return codes
    if not codes:
        for m in _CODE_FALLBACK_RE.finditer(cleaned):
            c = m.group(1)
            if c not in seen:
                seen.add(c)
                codes.append(c)
            if len(codes) >= 3:
                return codes
    return codes


def _summary(msg: dict) -> dict:
    frm = (msg.get("From") or {}).get("EmailAddress") or {}
    subject = msg.get("Subject") or "(无主题)"
    preview = (msg.get("BodyPreview") or "")[:200]
    return {
        "id": msg.get("Id") or "",
        "subject": subject,
        "sender": frm.get("Name") or frm.get("Address") or "",
        "sender_email": frm.get("Address") or "",
        "received": msg.get("ReceivedDateTime") or "",
        "preview": preview,
        "is_read": msg.get("IsRead"),
        "deleted": False,
        "codes": _extract_codes(subject + "\n" + preview),
    }


def _detail_item(detail: dict) -> dict:
    item = _summary(detail)
    body = detail.get("Body") or {}
    ctype = (body.get("ContentType") or "").lower()
    content = body.get("Content") or ""
    text = _html_to_text(content) if ctype == "html" else (content or "")
    item["body"] = text[:20000]
    item["body_html"] = content[:100000] if ctype == "html" else ""
    item["links"] = _extract_links(content + "\n" + text)
    item["verify_links"] = _extract_verify_links(
        item["links"], content if ctype == "html" else "", text
    )
    item["codes"] = _extract_codes((item["subject"] or "") + "\n" + text)
    item["web_link"] = detail.get("WebLink") or ""
    to_list = []
    for rcpt in detail.get("ToRecipients") or []:
        addr = (rcpt.get("EmailAddress") or {}).get("Address")
        if addr:
            to_list.append(addr)
    item["to"] = ", ".join(to_list)
    return item


# ── 页面 ─────────────────────────────────────────────────────────
@app.route("/")
def index():
    return render_template("index.html")


# ── 控制台多用户鉴权 ────────────────────────────────────────────
@app.route("/api/auth/me")
@app.route("/api/auth/status")
def api_auth_me():
    u = g.user
    return jsonify({
        "ok": True,
        "enabled": True,
        "authenticated": u is not None,
        "allow_register": config.ALLOW_REGISTER,
        "user": {
            "id": u["id"],
            "username": u["username"],
            "role": u["role"],
        } if u else None,
    })


@app.route("/api/auth/login", methods=["POST"])
def api_auth_login():
    ip = _client_ip()
    wait = _check_rate_limit(ip)
    if wait > 0:
        return jsonify({
            "ok": False,
            "error": f"尝试次数过多，请 {wait} 秒后再试",
            "retry_after": wait,
        }), 429
    data = request.get_json(silent=True) or {}
    username = str(data.get("username") or "").strip()
    password = str(data.get("password") or "")
    if not username or not password:
        return jsonify({"ok": False, "error": "请输入账号和密码"}), 400
    u = users.authenticate(username, password)
    if u:
        _clear_failures(ip)
        _set_user_session(u)
        return jsonify({
            "ok": True,
            "authenticated": True,
            "user": {"id": u["id"], "username": u["username"], "role": u["role"]},
        })
    rem = _record_failure(ip)
    if rem == 0:
        return jsonify({
            "ok": False,
            "error": f"密码错误次数过多，请 {AUTH_WINDOW_SECONDS} 秒后再试",
            "retry_after": AUTH_WINDOW_SECONDS,
        }), 429
    return jsonify({"ok": False, "error": f"账号或密码错误（还可重试 {rem} 次）"}), 401


@app.route("/api/auth/register", methods=["POST"])
def api_auth_register():
    if not config.ALLOW_REGISTER:
        return jsonify({"ok": False, "error": "管理员未开放自助注册"}), 403
    data = request.get_json(silent=True) or {}
    username = str(data.get("username") or "").strip()
    password = str(data.get("password") or "")
    try:
        u = users.create_user(username, password, role="user")
    except ValueError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    _set_user_session(u)
    return jsonify({
        "ok": True,
        "authenticated": True,
        "user": {"id": u["id"], "username": u["username"], "role": u["role"]},
    })


@app.route("/api/auth/logout", methods=["POST"])
def api_auth_logout():
    session.clear()
    return jsonify({"ok": True, "authenticated": False})


@app.route("/api/auth/password", methods=["POST"])
def api_auth_change_password():
    u = g.user
    data = request.get_json(silent=True) or {}
    old_pw = str(data.get("old_password") or "")
    new_pw = str(data.get("new_password") or "")
    try:
        updated = users.change_password(int(u["id"]), old_pw, new_pw)
    except ValueError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    _set_user_session(updated)
    return jsonify({"ok": True})


@app.route("/api/auth/apikey", methods=["GET"])
def api_auth_get_apikey():
    key = users.get_api_key(int(g.user["id"]))
    return jsonify({"ok": True, "api_key": key})


@app.route("/api/auth/apikey/reset", methods=["POST"])
def api_auth_reset_apikey():
    key = users.rotate_api_key(int(g.user["id"]))
    return jsonify({"ok": True, "api_key": key})


# ── 管理员账号管理（仅 admin 可访问） ───────────────────────────
@app.route("/api/admin/users", methods=["GET"])
def api_admin_list_users():
    err = _require_admin()
    if err:
        return err
    rows = users.list_users()
    out = []
    for r in rows:
        uid = int(r["id"])
        with _lock:
            ws = _workspaces.get(uid)
            active_mb_cnt = len(ws.mailboxes) if ws else 0
        cached_cnt = len(OutlookGroupClient.list_cached_sessions(users.user_session_dir(uid)))
        out.append({
            "id": uid,
            "username": r["username"],
            "role": r["role"],
            "created_at": r["created_at"],
            "mailbox_count": active_mb_cnt,
            "cached_count": cached_cnt,
        })
    return jsonify({"ok": True, "users": out})


@app.route("/api/admin/users", methods=["POST"])
def api_admin_create_user():
    err = _require_admin()
    if err:
        return err
    data = request.get_json(silent=True) or {}
    username = str(data.get("username") or "").strip()
    password = str(data.get("password") or "")
    role = "admin" if str(data.get("role") or "") == "admin" else "user"
    try:
        created = users.create_user(username, password, role=role)
    except ValueError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    return jsonify({"ok": True, "user": {
        "id": created["id"],
        "username": created["username"],
        "role": created["role"],
        "created_at": created["created_at"],
    }})


@app.route("/api/admin/users/<int:target_id>/password", methods=["POST"])
def api_admin_reset_password(target_id: int):
    err = _require_admin()
    if err:
        return err
    data = request.get_json(silent=True) or {}
    new_pw = str(data.get("password") or "")
    try:
        updated = users.set_password(target_id, new_pw)
    except ValueError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    if int(target_id) == int(g.user["id"]):
        _set_user_session(updated)
    return jsonify({"ok": True})


@app.route("/api/admin/users/<int:target_id>", methods=["DELETE"])
def api_admin_delete_user(target_id: int):
    err = _require_admin()
    if err:
        return err
    try:
        users.delete_user(target_id, int(g.user["id"]))
    except ValueError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    with _lock:
        _workspaces.pop(int(target_id), None)
        stale_jobs = [jid for jid, j in _jobs.items() if int(j.get("owner_uid") or -1) == int(target_id)]
        for jid in stale_jobs:
            _jobs.pop(jid, None)
    return jsonify({"ok": True})


# ── 用户隔离工作区 / 多邮箱管理 ─────────────────────────────────
def _has_restorable_cache(uid: int, ws: UserWorkspace) -> bool:
    sdir = users.user_session_dir(uid)
    try:
        cached_list = OutlookGroupClient.list_cached_sessions(sdir)
    except Exception:
        return False
    with ws.lock:
        mounted = set(ws.mailboxes.keys())
        disconnected = set(ws.manually_disconnected)
    return any(
        str(cs.get("email") or "").strip().lower() not in (mounted | disconnected)
        for cs in cached_list
        if str(cs.get("email") or "").strip()
    )


def _run_restore_user_mailboxes(uid: int) -> int:
    uid = int(uid)
    restored = 0
    try:
        ws = _get_ws(uid)
        sdir = users.user_session_dir(uid)
        cached_list = OutlookGroupClient.list_cached_sessions(sdir)
        for cs in cached_list:
            em = str(cs.get("email") or "").strip().lower()
            if not em:
                continue
            with ws.lock:
                if em in ws.mailboxes or em in ws.manually_disconnected:
                    continue
            client = OutlookGroupClient.from_cache(em, session_dir=sdir, allow_refresh=True)
            if client is None:
                continue
            try:
                groups = client.get_groups()
            except Exception:
                groups = []
            with ws.lock:
                if em in ws.mailboxes or em in ws.manually_disconnected:
                    continue
                ws.mailboxes[em] = MailboxSess(
                    client=client,
                    email=em,
                    groups=groups,
                    group_id=(groups[0]["id"] if groups else ""),
                )
                if not ws.active_email:
                    ws.active_email = em
                restored += 1
        if restored > 0:
            print(f"[keepalive] uid={uid} restored {restored} mailbox(es)", flush=True)
    except Exception as e:
        print(f"[keepalive] uid={uid} restore error: {e}", flush=True)
    finally:
        with _lock:
            _restoring_uids.discard(uid)
    return restored


def _restore_user_mailboxes(uid: int) -> int:
    uid = int(uid)
    with _lock:
        if uid in _restoring_uids:
            return 0
        _restoring_uids.add(uid)
        _last_restore_at[uid] = time.time()
    return _run_restore_user_mailboxes(uid)


def _trigger_user_restore(uid: int, force: bool = False) -> bool:
    uid = int(uid)
    now = time.time()
    with _lock:
        if uid in _restoring_uids:
            return True
        if not force and (now - _last_restore_at.get(uid, 0.0) < 15.0):
            return False
        _restoring_uids.add(uid)
        _last_restore_at[uid] = now
    threading.Thread(target=_run_restore_user_mailboxes, args=(uid,), daemon=True).start()
    return True


def _keepalive_tick() -> None:
    try:
        all_users = users.list_users()
    except Exception:
        return
    for u in all_users:
        uid = int(u["id"])
        ws = _get_ws(uid)
        sdir = users.user_session_dir(uid)
        with ws.lock:
            mounted = list(ws.mailboxes.values())
            mounted_emails = set(ws.mailboxes.keys())
            disconnected = set(ws.manually_disconnected)
        for mb in mounted:
            try:
                mb.client.keepalive_refresh(min_ttl_seconds=1500)
            except Exception:
                pass
        try:
            cached_list = OutlookGroupClient.list_cached_sessions(sdir)
        except Exception:
            cached_list = []
        need_restore = False
        for cs in cached_list:
            em = str(cs.get("email") or "").strip().lower()
            if not em or em in mounted_emails:
                continue
            if config.AUTO_RESTORE and em not in disconnected:
                need_restore = True
            else:
                try:
                    c = OutlookGroupClient.from_cache(em, session_dir=sdir, allow_refresh=True)
                    if c is not None:
                        c.keepalive_refresh(min_ttl_seconds=1500)
                except Exception:
                    pass
        if need_restore:
            _restore_user_mailboxes(uid)


def _start_keepalive_daemon() -> None:
    global _keepalive_started
    if os.getenv("GROUP_MAIL_DISABLE_DAEMON", "").lower() in ("1", "true"):
        return
    with _lock:
        if _keepalive_started:
            return
        _keepalive_started = True

    if config.AUTO_RESTORE:
        try:
            for u in users.list_users():
                uid = int(u["id"])
                if _has_restorable_cache(uid, _get_ws(uid)):
                    _trigger_user_restore(uid, force=True)
        except Exception:
            pass

    if config.KEEPALIVE_MINUTES <= 0:
        return

    def _loop():
        interval = max(60, config.KEEPALIVE_MINUTES * 60)
        while True:
            time.sleep(interval)
            try:
                _keepalive_tick()
            except Exception:
                pass

    threading.Thread(target=_loop, daemon=True, name="ogm-keepalive").start()


@app.route("/api/status")
def api_status():
    uid = int(g.user["id"])
    ws = _get_ws(uid)
    if config.AUTO_RESTORE and _has_restorable_cache(uid, ws):
        _trigger_user_restore(uid)
    req_mb = request.args.get("mailbox", "")
    if req_mb:
        _active_mailbox(ws, req_mb, set_active=True)
    snap = _ws_snapshot(ws)
    with _lock:
        snap["restoring"] = uid in _restoring_uids
    snap["keepalive_minutes"] = config.KEEPALIVE_MINUTES
    snap["ok"] = True
    return jsonify(snap)


@app.route("/api/cached-sessions", methods=["GET"])
def api_cached_sessions():
    sdir = users.user_session_dir(int(g.user["id"]))
    return jsonify({"ok": True, "sessions": OutlookGroupClient.list_cached_sessions(sdir)})


@app.route("/api/cached-sessions", methods=["DELETE"])
def api_delete_cached_session():
    uid = int(g.user["id"])
    data = request.get_json(silent=True) or {}
    email = str(data.get("email") or request.args.get("email") or "").strip()
    if not email:
        return jsonify({"ok": False, "error": "缺少邮箱地址"}), 400
    sdir = users.user_session_dir(uid)
    OutlookGroupClient.delete_cache(email, session_dir=sdir)
    norm_email = email.lower()
    ws = _get_ws(uid)
    with ws.lock:
        ws.manually_disconnected.discard(norm_email)
        if norm_email in ws.mailboxes:
            ws.mailboxes.pop(norm_email, None)
        if ws.active_email == norm_email:
            ws.active_email = next(iter(ws.mailboxes), "")
    return jsonify({"ok": True, "snapshot": _ws_snapshot(ws)})


@app.route("/api/mailbox/connect", methods=["POST"])
@app.route("/api/login", methods=["POST"])
def api_mailbox_connect():
    uid = int(g.user["id"])
    data = request.get_json(silent=True) or {}
    email = str(data.get("email") or "").strip()
    password = str(data.get("password") or "")
    if not email:
        return jsonify({"ok": False, "error": "请填写 Outlook 邮箱地址"}), 400
    sdir = users.user_session_dir(uid)
    has_cached = (
        OutlookGroupClient.from_cache(email, session_dir=sdir, allow_refresh=False) is not None
        or any(x["email"].lower() == email.lower() for x in OutlookGroupClient.list_cached_sessions(sdir))
    )
    if not password and not has_cached:
        return jsonify({"ok": False, "error": "请填写邮箱密码（当前账号下无有效缓存会话）"}), 400
    _prune_jobs()
    job_id = uuid.uuid4().hex
    with _lock:
        _jobs[job_id] = {
            "owner_uid": uid,
            "status": "running",
            "logs": [],
            "error": "",
            "result": None,
            "created": time.time(),
            "cancel_event": threading.Event(),
        }
    auto_create_group = bool(data.get("auto_create_group", True))
    totp_secret = str(
        data.get("totp_secret") or data.get("totp") or data.get("mfa_secret") or data.get("otp") or ""
    ).strip()
    threading.Thread(
        target=_run_login_job,
        args=(job_id, uid, email, password, auto_create_group, totp_secret),
        daemon=True,
    ).start()
    return jsonify({"ok": True, "job": job_id})


@app.route("/api/login/status")
def api_login_status():
    uid = int(g.user["id"])
    job_id = request.args.get("job", "")
    with _lock:
        job = _jobs.get(job_id)
        if not job or int(job.get("owner_uid") or -1) != uid:
            return jsonify({"ok": False, "error": "任务不存在"}), 404
        return jsonify({
            "ok": True,
            "status": job["status"],
            "logs": list(job["logs"][-60:]),
            "error": job["error"],
            "result": job["result"],
        })


@app.route("/api/login/cancel", methods=["POST"])
@app.route("/api/mailbox/cancel", methods=["POST"])
def api_login_cancel():
    uid = int(g.user["id"])
    data = request.get_json(silent=True) or {}
    job_id = str(data.get("job") or request.args.get("job") or "").strip()
    with _lock:
        job = _jobs.get(job_id)
        if not job or int(job.get("owner_uid") or -1) != uid:
            return jsonify({"ok": False, "error": "任务不存在"}), 404
        if job["status"] == "running":
            ev = job.get("cancel_event")
            if ev is not None:
                ev.set()
            job["status"] = "cancelled"
            job["error"] = "已停止登录"
            job["logs"].append("  ⏹️ 已手动停止登录")
        return jsonify({"ok": True, "status": job["status"]})


@app.route("/api/mailbox/select", methods=["POST"])
def api_mailbox_select():
    ws = _get_ws(int(g.user["id"]))
    data = request.get_json(silent=True) or {}
    email = str(data.get("email") or "").strip().lower()
    mb = _active_mailbox(ws, email, set_active=True)
    if not mb:
        return jsonify({"ok": False, "error": "该邮箱未连接"}), 404
    snap = _ws_snapshot(ws)
    snap["ok"] = True
    return jsonify(snap)


@app.route("/api/mailbox/disconnect", methods=["POST"])
@app.route("/api/logout", methods=["POST"])
def api_mailbox_disconnect():
    uid = int(g.user["id"])
    ws = _get_ws(uid)
    data = request.get_json(silent=True) or {}
    email = str(data.get("email") or "").strip().lower()
    delete_cache = bool(data.get("delete_cache", False))
    with ws.lock:
        target = email or ws.active_email
        if target:
            ws.mailboxes.pop(target, None)
            if delete_cache:
                ws.manually_disconnected.discard(target)
            else:
                ws.manually_disconnected.add(target)
        if ws.active_email == target:
            ws.active_email = next(iter(ws.mailboxes), "")
    if target and delete_cache:
        OutlookGroupClient.delete_cache(target, session_dir=users.user_session_dir(uid))
    snap = _ws_snapshot(ws)
    snap["ok"] = True
    return jsonify(snap)


# ── 组管理（严格限定在当前用户的选中邮箱内） ────────────────────
@app.route("/api/groups")
def api_groups():
    ws = _get_ws(int(g.user["id"]))
    mb = _active_mailbox(ws, request.args.get("mailbox", ""))
    if not mb:
        return jsonify({"ok": False, "error": "请先连接 Outlook 邮箱"}), 400
    with mb.lock:
        try:
            mb.groups = mb.client.get_groups(force=True)
        except Exception as e:
            return jsonify({"ok": False, "error": str(e)})
        return jsonify({"ok": True, "groups": mb.groups, "group_id": mb.group_id, "mailbox": mb.email})


@app.route("/api/groups/create", methods=["POST"])
def api_create_group():
    ws = _get_ws(int(g.user["id"]))
    data = request.get_json(silent=True) or {}
    mb = _active_mailbox(ws, str(data.get("mailbox") or ""))
    if not mb:
        return jsonify({"ok": False, "error": "请先连接 Outlook 邮箱"}), 400
    with mb.lock:
        alias = str(data.get("alias") or "").strip()
        display_name = str(data.get("display_name") or "").strip()
        allow_external = bool(data.get("allow_external", True))
        auto_subscribe = bool(data.get("auto_subscribe", False))
        try:
            created = mb.client.create_group(
                alias=alias,
                display_name=display_name,
                allow_external=allow_external,
                auto_subscribe=auto_subscribe,
            )
            mb.groups = [dict(grp) for grp in (mb.client._groups or mb.groups)]
            if not any(grp.get("id") == created["id"] for grp in mb.groups):
                mb.groups.insert(0, dict(created))
            mb.group_id = created["id"]
            return jsonify({
                "ok": True,
                "group": created,
                "groups": mb.groups,
                "group_id": mb.group_id,
            })
        except OutlookApiError as e:
            return jsonify({"ok": False, "error": str(e)})
        except Exception as e:
            return jsonify({"ok": False, "error": f"创建组失败: {e}"})


@app.route("/api/groups/delete", methods=["POST"])
def api_delete_group():
    ws = _get_ws(int(g.user["id"]))
    data = request.get_json(silent=True) or {}
    mb = _active_mailbox(ws, str(data.get("mailbox") or ""))
    if not mb:
        return jsonify({"ok": False, "error": "请先连接 Outlook 邮箱"}), 400
    with mb.lock:
        gid = str(data.get("group_id") or "").strip()
        if not gid:
            return jsonify({"ok": False, "error": "缺少组 ID"}), 400
        try:
            mb.client.delete_group(gid)
            users.delete_shares_for_group(int(g.user["id"]), mb.email, gid)
            mb.groups = [grp for grp in mb.groups if grp.get("id") != gid]
            mb.archive = [a for a in mb.archive if a.get("group_id") != gid]
            if mb.group_id == gid:
                mb.group_id = mb.groups[0]["id"] if mb.groups else ""
            return jsonify({
                "ok": True,
                "groups": mb.groups,
                "group_id": mb.group_id,
            })
        except OutlookApiError as e:
            return jsonify({"ok": False, "error": str(e)})
        except Exception as e:
            return jsonify({"ok": False, "error": f"删除组失败: {e}"})


@app.route("/api/set-email", methods=["POST"])
def api_set_email():
    ws = _get_ws(int(g.user["id"]))
    data = request.get_json(silent=True) or {}
    mb = _active_mailbox(ws, str(data.get("mailbox") or ""))
    if not mb:
        return jsonify({"ok": False, "error": "请先连接 Outlook 邮箱"}), 400
    with mb.lock:
        group_id = str(data.get("group_id") or mb.group_id or "").strip()
        new_email = str(data.get("email") or "").strip()
        if not group_id:
            return jsonify({"ok": False, "error": "请选择一个组"})
        try:
            res = mb.client.set_group_email(group_id, new_email)
            updated_email = res.get("email") or ""
            mb.groups = [dict(g) for g in (mb.client._groups or mb.groups)]
            if updated_email:
                users.update_share_group_email(int(g.user["id"]), mb.email, group_id, updated_email)
                for grp in mb.groups:
                    if grp.get("id") == group_id:
                        grp["email"] = updated_email
                        break
            mb.group_id = group_id
            return jsonify({
                "ok": True,
                "email": updated_email,
                "unchanged": bool(res.get("unchanged")),
                "groups": mb.groups,
                "group_id": group_id,
            })
        except OutlookApiError as e:
            return jsonify({"ok": False, "error": str(e)})
        except Exception as e:
            return jsonify({"ok": False, "error": f"保存失败: {e}"})


@app.route("/api/group/subscription", methods=["GET", "POST"])
def api_group_subscription():
    ws = _get_ws(int(g.user["id"]))
    if request.method == "GET":
        mb = _active_mailbox(ws, request.args.get("mailbox", ""))
        if not mb:
            return jsonify({"ok": False, "error": "请先连接 Outlook 邮箱"}), 400
        with mb.lock:
            gid = str(request.args.get("group_id") or mb.group_id or "").strip()
            if not gid:
                return jsonify({"ok": False, "error": "请选择一个组"}), 400
            try:
                res = mb.client.get_group_subscription(gid)
                return jsonify({
                    "ok": True,
                    "group_id": gid,
                    "is_subscribed": res["is_subscribed"],
                })
            except OutlookApiError as e:
                return jsonify({"ok": False, "error": str(e)})
            except Exception as e:
                return jsonify({"ok": False, "error": f"读取失败: {e}"})

    data = request.get_json(silent=True) or {}
    mb = _active_mailbox(ws, str(data.get("mailbox") or ""))
    if not mb:
        return jsonify({"ok": False, "error": "请先连接 Outlook 邮箱"}), 400
    with mb.lock:
        gid = str(data.get("group_id") or mb.group_id or "").strip()
        if not gid:
            return jsonify({"ok": False, "error": "请选择一个组"}), 400
        subscribed = bool(data.get("subscribed"))
        try:
            res = mb.client.set_group_subscription(gid, subscribed)
            return jsonify({
                "ok": True,
                "group_id": gid,
                "is_subscribed": res["is_subscribed"],
            })
        except OutlookApiError as e:
            return jsonify({"ok": False, "error": str(e)})
        except Exception as e:
            return jsonify({"ok": False, "error": f"更新失败: {e}"})


# ── 收件箱（严格限定在当前用户的选中邮箱内） ────────────────────
@app.route("/api/poll", methods=["GET", "POST"])
def api_poll():
    data = request.get_json(silent=True) or {}
    ws = _get_ws(int(g.user["id"]))
    req_mb = str(data.get("mailbox") or request.args.get("mailbox", ""))
    mb = _active_mailbox(ws, req_mb)
    if not mb:
        return jsonify({"ok": False, "error": "请先连接 Outlook 邮箱"}), 400
    with mb.lock:
        gid = str(request.args.get("group_id") or data.get("group_id") or mb.group_id or "").strip()
        if not gid:
            return jsonify({"ok": False, "error": "请先选择一个组"})
        mb.group_id = gid
        live: list[dict] = []
        try:
            msgs = mb.client.list_messages(gid, top=30)
            batch_ids: set[str] = set()
            for m in msgs:
                mid = m.get("Id") or ""
                if mid:
                    batch_ids.add(mid)
                if mb.auto_delete:
                    if mid in mb.seen:
                        continue
                    mb.seen.add(mid)
                    try:
                        detail = mb.client.get_message(gid, mid)
                        item = _detail_item(detail)
                    except Exception:
                        item = _summary(m)
                        item["body"] = item.get("preview", "")
                        item["body_html"] = ""
                        item["links"] = []
                    item["group_id"] = gid
                    mb.archive.insert(0, item)
                    try:
                        mb.client.delete_message(gid, mid)
                        item["deleted"] = True
                    except Exception as e:
                        item["deleted"] = False
                        item["delete_error"] = str(e)[:120]
                else:
                    live.append(_summary(m))
            if len(mb.archive) > MAX_ARCHIVE:
                del mb.archive[MAX_ARCHIVE:]
            if len(mb.seen) > MAX_SEEN:
                keep = {a.get("id") for a in mb.archive if a.get("id")} | batch_ids
                mb.seen = keep
            arch = [a for a in mb.archive if a.get("group_id") == gid][:100]
            return jsonify({
                "ok": True,
                "mailbox": mb.email,
                "auto_delete": mb.auto_delete,
                "live": live,
                "archive": arch,
                "group_id": gid,
                "token_exp": mb.client.token_exp,
            })
        except Exception as e:
            arch = [a for a in mb.archive if a.get("group_id") == gid][:100]
            return jsonify({
                "ok": False,
                "error": str(e),
                "auto_delete": mb.auto_delete,
                "live": [],
                "archive": arch,
            })


@app.route("/api/message")
def api_message():
    ws = _get_ws(int(g.user["id"]))
    mb = _active_mailbox(ws, request.args.get("mailbox", ""))
    if not mb:
        return jsonify({"ok": False, "error": "请先连接 Outlook 邮箱"}), 400
    with mb.lock:
        gid = (request.args.get("group_id") or mb.group_id or "").strip()
        mid = request.args.get("id") or ""
        if not gid or not mid:
            return jsonify({"ok": False, "error": "参数缺失"})
        try:
            detail = mb.client.get_message(gid, mid)
            return jsonify({"ok": True, "message": _detail_item(detail)})
        except Exception as e:
            return jsonify({"ok": False, "error": str(e)})


@app.route("/api/delete", methods=["POST"])
def api_delete():
    ws = _get_ws(int(g.user["id"]))
    data = request.get_json(silent=True) or {}
    mb = _active_mailbox(ws, str(data.get("mailbox") or ""))
    if not mb:
        return jsonify({"ok": False, "error": "请先连接 Outlook 邮箱"}), 400
    with mb.lock:
        gid = str(data.get("group_id") or mb.group_id or "").strip()
        mid = str(data.get("id") or "")
        try:
            mb.client.delete_message(gid, mid)
            return jsonify({"ok": True})
        except Exception as e:
            return jsonify({"ok": False, "error": str(e)})


@app.route("/api/auto-delete", methods=["POST"])
def api_auto_delete():
    ws = _get_ws(int(g.user["id"]))
    data = request.get_json(silent=True) or {}
    mb = _active_mailbox(ws, str(data.get("mailbox") or ""))
    if not mb:
        return jsonify({"ok": False, "error": "请先连接 Outlook 邮箱"}), 400
    with mb.lock:
        mb.auto_delete = bool(data.get("enabled"))
        return jsonify({"ok": True, "auto_delete": mb.auto_delete})


@app.route("/api/clear-archive", methods=["POST"])
def api_clear_archive():
    ws = _get_ws(int(g.user["id"]))
    data = request.get_json(silent=True) or {}
    mb = _active_mailbox(ws, str(data.get("mailbox") or ""))
    if not mb:
        return jsonify({"ok": False, "error": "请先连接 Outlook 邮箱"}), 400
    with mb.lock:
        mb.archive = []
        mb.seen = set()
    return jsonify({"ok": True})


# ── 程序化 REST API (/api/v1/*，使用 X-API-Key 或 Bearer 调用) ───
def _parse_bool(val, default: bool = False) -> bool:
    if val is None or val == "":
        return default
    if isinstance(val, bool):
        return val
    return str(val).strip().lower() in ("1", "true", "yes", "on")


def _parse_since(val) -> float:
    raw = str(val or "").strip()
    if not raw:
        return 0.0
    try:
        return float(raw)
    except ValueError:
        pass
    try:
        s = raw.replace("Z", "+00:00")
        dt = datetime.fromisoformat(s)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt.timestamp()
    except Exception:
        return 0.0


def _msg_timestamp(iso: str) -> float:
    if not iso:
        return 0.0
    return _parse_since(iso)


def _v1_params() -> dict:
    data = request.get_json(silent=True)
    merged = {}
    for k, v in request.args.items():
        merged[k] = v
    if isinstance(data, dict):
        merged.update(data)
    return merged


def _v1_resolve_mailbox(uid: int, req_email: str = "") -> MailboxSess:
    ws = _get_ws(uid)
    sdir = users.user_session_dir(uid)
    target = str(req_email or "").strip().lower()

    with ws.lock:
        if target and target in ws.mailboxes:
            return ws.mailboxes[target]
        if not target and ws.active_email and ws.active_email in ws.mailboxes:
            return ws.mailboxes[ws.active_email]
        if not target and ws.mailboxes:
            first = next(iter(ws.mailboxes))
            return ws.mailboxes[first]

    # 若内存未挂载，尝试从该用户隔离缓存自动恢复（纯 HTTP / 自动续期）
    restore_email = target
    if not restore_email:
        cached_list = OutlookGroupClient.list_cached_sessions(sdir)
        if cached_list:
            restore_email = str(cached_list[0]["email"]).strip().lower()
    if not restore_email:
        raise OutlookApiError("当前账号尚未连接任何 Outlook 邮箱，请先调用 POST /api/v1/mailboxes/connect")

    client = OutlookGroupClient.from_cache(restore_email, session_dir=sdir, allow_refresh=True)
    if client is None:
        raise OutlookApiError(f"邮箱 {restore_email} 未连接且无有效缓存，请先调用 POST /api/v1/mailboxes/connect")
    groups = client.get_groups()
    gid = groups[0]["id"] if groups else ""
    mb = MailboxSess(client=client, email=restore_email, groups=groups, group_id=gid)
    with ws.lock:
        ws.mailboxes[restore_email] = mb
        if not ws.active_email:
            ws.active_email = restore_email
    return mb


def _v1_resolve_group(mb: MailboxSess, group_id: str = "", group_email: str = "") -> dict:
    gid = str(group_id or "").strip()
    gem = str(group_email or "").strip().lower()

    def _find(groups: list[dict]) -> dict | None:
        if gid:
            for grp in groups:
                if (grp.get("id") or "") == gid:
                    return grp
        if gem:
            for grp in groups:
                ge = (grp.get("email") or "").lower()
                if ge == gem:
                    return grp
            if "@" not in gem:
                for grp in groups:
                    ge = (grp.get("email") or "").lower()
                    if ge.split("@", 1)[0] == gem:
                        return grp
        return None

    with mb.lock:
        found = _find(mb.groups)
        if found:
            return found
        if gid or gem:
            try:
                mb.groups = mb.client.get_groups(force=True)
            except Exception:
                pass
            found = _find(mb.groups)
            if found:
                return found
            raise OutlookApiError(f"找不到指定组: {gid or gem}")

        if not mb.groups:
            mb.groups = mb.client.get_groups(force=True)
        if not mb.groups:
            raise OutlookApiError("当前邮箱下没有任何组，请先调用 POST /api/v1/groups 创建")
        if mb.group_id:
            for grp in mb.groups:
                if grp.get("id") == mb.group_id:
                    return grp
        return mb.groups[0]


def _match_group_in_list(groups: list[dict], group_id: str = "", group_email: str = "") -> dict | None:
    gid = str(group_id or "").strip()
    gem = str(group_email or "").strip().lower()
    if gid:
        for grp in groups:
            if (grp.get("id") or "") == gid:
                return grp
    if gem:
        for grp in groups:
            if (grp.get("email") or "").lower() == gem:
                return grp
        if "@" not in gem:
            for grp in groups:
                if (grp.get("email") or "").lower().split("@", 1)[0] == gem:
                    return grp
    return None


def _v1_resolve_mailbox_and_group(
    uid: int,
    req_email: str = "",
    group_id: str = "",
    group_email: str = "",
) -> tuple[MailboxSess, dict]:
    """解析目标邮箱与组。
    - 若显式传入 mailbox：严格限定在该邮箱内查找。
    - 若未传 mailbox 但传入了 group_id / group_email：自动遍历该用户下所有邮箱
      （先查内存缓存，再自动恢复磁盘缓存，最后强制刷新列表），精确路由到真正拥有该组的邮箱。
    """
    target_mb = str(req_email or "").strip()
    gid = str(group_id or "").strip()
    gem = str(group_email or "").strip()

    if target_mb or (not gid and not gem):
        mb = _v1_resolve_mailbox(uid, target_mb)
        grp = _v1_resolve_group(mb, gid, gem)
        return mb, grp

    ws = _get_ws(uid)
    sdir = users.user_session_dir(uid)

    # 1. 先检查内存中已连接的邮箱（优先活跃邮箱）
    with ws.lock:
        ordered: list[MailboxSess] = []
        if ws.active_email and ws.active_email in ws.mailboxes:
            ordered.append(ws.mailboxes[ws.active_email])
        for em, mb in ws.mailboxes.items():
            if em != ws.active_email:
                ordered.append(mb)
    for mb in ordered:
        with mb.lock:
            found = _match_group_in_list(mb.groups, gid, gem)
            if found:
                return mb, found

    # 2. 自动恢复磁盘上尚未挂载到内存的其他缓存邮箱并查找
    connected_emails = {mb.email.lower() for mb in ordered}
    for cs in OutlookGroupClient.list_cached_sessions(sdir):
        em = str(cs.get("email") or "").strip().lower()
        if not em or em in connected_emails:
            continue
        try:
            client = OutlookGroupClient.from_cache(em, session_dir=sdir, allow_refresh=True)
            if client is None:
                continue
            groups = client.get_groups()
            new_mb = MailboxSess(
                client=client,
                email=em,
                groups=groups,
                group_id=groups[0]["id"] if groups else "",
            )
            with ws.lock:
                if em not in ws.mailboxes:
                    ws.mailboxes[em] = new_mb
                else:
                    new_mb = ws.mailboxes[em]
            ordered.append(new_mb)
            connected_emails.add(em)
            with new_mb.lock:
                found = _match_group_in_list(new_mb.groups, gid, gem)
                if found:
                    return new_mb, found
        except Exception:
            continue

    # 3. 若仍未找到，强制刷新所有已挂载邮箱的组列表再找一次（处理新创建或刚改名的组）
    for mb in ordered:
        with mb.lock:
            try:
                mb.groups = mb.client.get_groups(force=True)
            except Exception:
                continue
            found = _match_group_in_list(mb.groups, gid, gem)
            if found:
                return mb, found

    raise OutlookApiError(f"当前账号下所有邮箱均找不到指定组: {gid or gem}")


def _v1_fetch_messages(
    mb: MailboxSess,
    gid: str,
    top: int = 10,
    include_body: bool = True,
    include_html: bool = False,
    sender: str = "",
    subject: str = "",
    since_ts: float = 0.0,
    auto_delete: bool = False,
) -> list[dict]:
    sender_q = sender.strip().lower()
    subject_q = subject.strip().lower()
    with mb.lock:
        raw_msgs = mb.client.list_messages(gid, top=max(1, min(30, int(top))))
        out: list[dict] = []
        for m in raw_msgs:
            if since_ts > 0 and _msg_timestamp(m.get("ReceivedDateTime") or "") < since_ts:
                continue
            summ = _summary(m)
            if sender_q:
                hay_s = f"{summ.get('sender', '')} {summ.get('sender_email', '')}".lower()
                if sender_q not in hay_s:
                    continue
            if subject_q and subject_q not in (summ.get("subject") or "").lower():
                continue
            mid = summ.get("id") or ""
            if include_body and mid:
                try:
                    detail = mb.client.get_message(gid, mid)
                    item = _detail_item(detail)
                except Exception:
                    item = summ
                    item.setdefault("body", item.get("preview", ""))
                    item.setdefault("links", [])
                    item.setdefault("verify_links", [])
                if not include_html:
                    item.pop("body_html", None)
            else:
                item = summ
                item.setdefault("links", [])
                item.setdefault("verify_links", [])
            item["code"] = (item.get("codes") or [None])[0]
            item["verify_link"] = (item.get("verify_links") or [None])[0]
            if auto_delete and mid:
                try:
                    mb.client.delete_message(gid, mid)
                    item["deleted"] = True
                except Exception as e:
                    item["deleted"] = False
                    item["delete_error"] = str(e)[:120]
            out.append(item)
        return out


@app.route("/api/v1/mailboxes", methods=["GET"])
def v1_list_mailboxes():
    uid = int(g.user["id"])
    ws = _get_ws(uid)
    sdir = users.user_session_dir(uid)
    with ws.lock:
        connected = {
            em: {
                "email": mb.email,
                "connected": True,
                "active": em == ws.active_email,
                "group_count": len(mb.groups),
                "token_exp": mb.client.token_exp,
            }
            for em, mb in ws.mailboxes.items()
        }
    cached = OutlookGroupClient.list_cached_sessions(sdir)
    for cs in cached:
        em = cs["email"].strip().lower()
        if em in connected:
            connected[em]["renewable"] = cs["renewable"]
        else:
            connected[em] = {
                "email": cs["email"],
                "connected": False,
                "active": False,
                "group_count": None,
                "token_exp": cs["exp"],
                "renewable": cs["renewable"],
            }
    return jsonify({"ok": True, "mailboxes": list(connected.values())})


@app.route("/api/v1/mailboxes/connect", methods=["POST"])
def v1_connect_mailbox():
    uid = int(g.user["id"])
    p = _v1_params()
    email = str(p.get("email") or "").strip()
    password = str(p.get("password") or "")
    totp_secret = str(
        p.get("totp_secret") or p.get("totp") or p.get("mfa_secret") or p.get("otp") or ""
    ).strip()
    auto_create = _parse_bool(p.get("auto_create_group"), default=True)
    if not email:
        return jsonify({"ok": False, "error": "请提供 email"}), 400
    sdir = users.user_session_dir(uid)
    norm_email = email.lower()
    try:
        client = asyncio.run(
            OutlookGroupClient.login(
                email,
                password,
                headless=config.HEADLESS,
                session_dir=sdir,
                totp_secret=totp_secret,
            )
        )
        groups = client.get_groups()
        if not groups and auto_create:
            created = client.create_group(allow_external=True, auto_subscribe=False)
            groups = list(client._groups or [created])
        ws = _get_ws(uid)
        with ws.lock:
            gid = groups[0]["id"] if groups else ""
            existing = ws.mailboxes.get(norm_email)
            if existing:
                with existing.lock:
                    existing.client = client
                    existing.groups = groups
                    if groups and existing.group_id not in [x["id"] for x in groups]:
                        existing.group_id = gid
                    gid = existing.group_id
            else:
                ws.mailboxes[norm_email] = MailboxSess(
                    client=client, email=norm_email, groups=groups, group_id=gid
                )
            ws.active_email = norm_email
            ws.manually_disconnected.discard(norm_email)
        return jsonify({
            "ok": True,
            "mailbox": norm_email,
            "groups": groups,
            "group_id": gid,
            "token_exp": client.token_exp,
        })
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    except Exception as e:
        return jsonify({"ok": False, "error": f"连接失败: {e}"}), 500


@app.route("/api/v1/groups", methods=["GET"])
def v1_list_groups():
    uid = int(g.user["id"])
    p = _v1_params()
    try:
        mb = _v1_resolve_mailbox(uid, p.get("mailbox", ""))
        with mb.lock:
            if _parse_bool(p.get("refresh"), default=False) or not mb.groups:
                mb.groups = mb.client.get_groups(force=True)
            return jsonify({
                "ok": True,
                "mailbox": mb.email,
                "groups": mb.groups,
                "group_id": mb.group_id,
            })
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400


@app.route("/api/v1/groups", methods=["POST"])
def v1_create_group():
    uid = int(g.user["id"])
    p = _v1_params()
    try:
        mb = _v1_resolve_mailbox(uid, p.get("mailbox", ""))
        with mb.lock:
            alias = str(p.get("alias") or "").strip()
            if alias.lower() == "random":
                alias = ""
            created = mb.client.create_group(
                alias=alias,
                display_name=str(p.get("display_name") or "").strip(),
                allow_external=_parse_bool(p.get("allow_external"), default=True),
                auto_subscribe=_parse_bool(p.get("auto_subscribe"), default=False),
            )
            mb.groups = [dict(grp) for grp in (mb.client._groups or mb.groups)]
            if not any(grp.get("id") == created["id"] for grp in mb.groups):
                mb.groups.insert(0, dict(created))
            mb.group_id = created["id"]
            return jsonify({
                "ok": True,
                "mailbox": mb.email,
                "group": created,
                "groups": mb.groups,
                "group_id": mb.group_id,
            })
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400


@app.route("/api/v1/groups/alias", methods=["POST", "PATCH"])
def v1_set_group_alias():
    uid = int(g.user["id"])
    p = _v1_params()
    try:
        mb, grp = _v1_resolve_mailbox_and_group(uid, p.get("mailbox", ""), p.get("group_id", ""), p.get("group_email", ""))
        gid = grp["id"]
        raw_alias = str(p.get("alias") or p.get("email") or "").strip()
        if not raw_alias or raw_alias.lower() == "random":
            raw_alias = generate_random_alias("mjustu", 10)
        with mb.lock:
            res = mb.client.set_group_email(gid, raw_alias)
            updated_email = res.get("email") or ""
            mb.groups = [dict(x) for x in (mb.client._groups or mb.groups)]
            if updated_email:
                users.update_share_group_email(uid, mb.email, gid, updated_email)
                for x in mb.groups:
                    if x.get("id") == gid:
                        x["email"] = updated_email
                        break
            mb.group_id = gid
            return jsonify({
                "ok": True,
                "mailbox": mb.email,
                "group_id": gid,
                "email": updated_email,
                "unchanged": bool(res.get("unchanged")),
            })
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400


@app.route("/api/v1/groups", methods=["DELETE"])
@app.route("/api/v1/groups/delete", methods=["POST"])
def v1_delete_group():
    uid = int(g.user["id"])
    p = _v1_params()
    try:
        mb, grp = _v1_resolve_mailbox_and_group(uid, p.get("mailbox", ""), p.get("group_id", ""), p.get("group_email", ""))
        gid = grp["id"]
        with mb.lock:
            mb.client.delete_group(gid)
            users.delete_shares_for_group(uid, mb.email, gid)
            mb.groups = [x for x in mb.groups if x.get("id") != gid]
            mb.archive = [a for a in mb.archive if a.get("group_id") != gid]
            if mb.group_id == gid:
                mb.group_id = mb.groups[0]["id"] if mb.groups else ""
            return jsonify({
                "ok": True,
                "mailbox": mb.email,
                "deleted_group_id": gid,
                "groups": mb.groups,
                "group_id": mb.group_id,
            })
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400


@app.route("/api/v1/groups/subscription", methods=["GET", "POST"])
def v1_group_subscription():
    uid = int(g.user["id"])
    p = _v1_params()
    try:
        mb, grp = _v1_resolve_mailbox_and_group(uid, p.get("mailbox", ""), p.get("group_id", ""), p.get("group_email", ""))
        gid = grp["id"]
        with mb.lock:
            if request.method == "GET":
                res = mb.client.get_group_subscription(gid)
            else:
                res = mb.client.set_group_subscription(gid, _parse_bool(p.get("subscribed"), False))
            return jsonify({
                "ok": True,
                "mailbox": mb.email,
                "group_id": gid,
                "is_subscribed": res["is_subscribed"],
            })
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400


@app.route("/api/v1/messages", methods=["GET"])
def v1_list_messages():
    uid = int(g.user["id"])
    p = _v1_params()
    try:
        mb, grp = _v1_resolve_mailbox_and_group(uid, p.get("mailbox", ""), p.get("group_id", ""), p.get("group_email", ""))
        gid = grp["id"]
        top = int(p.get("top") or 10)
        msgs = _v1_fetch_messages(
            mb,
            gid,
            top=top,
            include_body=_parse_bool(p.get("include_body"), default=True),
            include_html=_parse_bool(p.get("include_html"), default=False),
            sender=str(p.get("sender") or ""),
            subject=str(p.get("subject") or ""),
            since_ts=_parse_since(p.get("since")),
            auto_delete=_parse_bool(p.get("auto_delete"), default=False),
        )
        return jsonify({
            "ok": True,
            "mailbox": mb.email,
            "group_id": gid,
            "group_email": grp.get("email") or "",
            "count": len(msgs),
            "messages": msgs,
        })
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400


@app.route("/api/v1/messages/wait", methods=["GET"])
def v1_wait_message():
    uid = int(g.user["id"])
    p = _v1_params()
    try:
        mb, grp = _v1_resolve_mailbox_and_group(uid, p.get("mailbox", ""), p.get("group_id", ""), p.get("group_email", ""))
        gid = grp["id"]
        timeout_sec = max(1, min(120, int(p.get("timeout") or 30)))
        interval_sec = max(2, min(15, int(p.get("interval") or 3)))
        require = str(p.get("require") or "any").strip().lower()
        include_html = _parse_bool(p.get("include_html"), default=False)
        sender = str(p.get("sender") or "")
        subject = str(p.get("subject") or "")
        since_ts = _parse_since(p.get("since"))
        auto_delete = _parse_bool(p.get("auto_delete"), default=False)

        deadline = time.time() + timeout_sec
        while True:
            msgs = _v1_fetch_messages(
                mb,
                gid,
                top=15,
                include_body=True,
                include_html=include_html,
                sender=sender,
                subject=subject,
                since_ts=since_ts,
                auto_delete=False,
            )
            matched = None
            for item in msgs:
                if require == "code" and not item.get("codes"):
                    continue
                if require == "verify_link" and not item.get("verify_links"):
                    continue
                matched = item
                break
            if matched is not None:
                if auto_delete and matched.get("id"):
                    try:
                        with mb.lock:
                            mb.client.delete_message(gid, matched["id"])
                        matched["deleted"] = True
                    except Exception as e:
                        matched["deleted"] = False
                        matched["delete_error"] = str(e)[:120]
                return jsonify({
                    "ok": True,
                    "found": True,
                    "mailbox": mb.email,
                    "group_id": gid,
                    "group_email": grp.get("email") or "",
                    "message": matched,
                    "code": matched.get("code"),
                    "codes": matched.get("codes") or [],
                    "verify_link": matched.get("verify_link"),
                    "verify_links": matched.get("verify_links") or [],
                })
            if time.time() >= deadline:
                return jsonify({
                    "ok": True,
                    "found": False,
                    "mailbox": mb.email,
                    "group_id": gid,
                    "group_email": grp.get("email") or "",
                    "message": None,
                    "code": None,
                    "codes": [],
                    "verify_link": None,
                    "verify_links": [],
                })
            time.sleep(min(interval_sec, max(0.5, deadline - time.time())))
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400


@app.route("/api/v1/message", methods=["GET"])
def v1_get_message():
    uid = int(g.user["id"])
    p = _v1_params()
    mid = str(p.get("id") or "").strip()
    if not mid:
        return jsonify({"ok": False, "error": "缺少邮件 id"}), 400
    try:
        mb, grp = _v1_resolve_mailbox_and_group(uid, p.get("mailbox", ""), p.get("group_id", ""), p.get("group_email", ""))
        gid = grp["id"]
        with mb.lock:
            detail = mb.client.get_message(gid, mid)
        item = _detail_item(detail)
        if not _parse_bool(p.get("include_html"), default=False):
            item.pop("body_html", None)
        item["code"] = (item.get("codes") or [None])[0]
        item["verify_link"] = (item.get("verify_links") or [None])[0]
        return jsonify({"ok": True, "mailbox": mb.email, "group_id": gid, "message": item})
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400


@app.route("/api/v1/message", methods=["DELETE"])
@app.route("/api/v1/message/delete", methods=["POST"])
def v1_delete_message():
    uid = int(g.user["id"])
    p = _v1_params()
    mid = str(p.get("id") or "").strip()
    if not mid:
        return jsonify({"ok": False, "error": "缺少邮件 id"}), 400
    try:
        mb, grp = _v1_resolve_mailbox_and_group(uid, p.get("mailbox", ""), p.get("group_id", ""), p.get("group_email", ""))
        gid = grp["id"]
        with mb.lock:
            mb.client.delete_message(gid, mid)
        return jsonify({"ok": True, "mailbox": mb.email, "group_id": gid, "deleted_id": mid})
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400


# ── 组邮箱分享管理（需登录） & 公开分享收件箱（/s/<token>） ────────
def _share_public_dict(s: dict) -> dict:
    out = dict(s)
    out.pop("passcode_hash", None)
    out["url_path"] = f"/s/{s['token']}"
    return out


def _share_is_unlocked(share: dict) -> bool:
    if not share.get("has_passcode"):
        return True
    unlocked_map = session.get("share_unlocked") or {}
    if not isinstance(unlocked_map, dict):
        return False
    expected = str(share.get("passcode_hash") or "")[:24]
    return bool(expected and unlocked_map.get(share["token"]) == expected)


def _require_share(token: str, need_unlock: bool = True):
    share = users.get_share_by_token(token, include_secret=True)
    if not share:
        return None, (jsonify({"ok": False, "error": "分享链接不存在或已被撤销", "gone": True}), 404)
    if share.get("expired"):
        return None, (jsonify({"ok": False, "error": "该分享链接已过期", "expired": True}), 410)
    if need_unlock and not _share_is_unlocked(share):
        return None, (jsonify({"ok": False, "error": "请输入访问密码", "passcode_required": True}), 401)
    return share, None


def _resolve_share_runtime(share: dict) -> tuple[MailboxSess, dict]:
    try:
        mb = _v1_resolve_mailbox(int(share["owner_uid"]), str(share["mailbox"]))
    except OutlookApiError:
        raise OutlookApiError("分享者邮箱当前离线或会话已失效，请联系分享者重新连接")
    except Exception:
        raise OutlookApiError("分享者邮箱当前暂不可用，请稍后再试")
    try:
        grp = _v1_resolve_group(mb, group_id=str(share["group_id"]))
    except OutlookApiError:
        raise OutlookApiError("该组邮箱已不存在或已被删除")
    live_email = str(grp.get("email") or "").strip()
    if live_email and live_email != str(share.get("group_email") or ""):
        users.update_share_group_email(
            int(share["owner_uid"]), str(share["mailbox"]), str(share["group_id"]), live_email
        )
        share["group_email"] = live_email
    return mb, grp


@app.route("/api/shares", methods=["GET"])
def api_list_shares():
    uid = int(g.user["id"])
    mailbox = str(request.args.get("mailbox") or "").strip().lower()
    group_id = str(request.args.get("group_id") or "").strip()
    shares = [_share_public_dict(s) for s in users.list_shares(uid, mailbox=mailbox, group_id=group_id)]
    return jsonify({"ok": True, "shares": shares})


@app.route("/api/shares", methods=["POST"])
def api_create_share():
    uid = int(g.user["id"])
    data = request.get_json(silent=True) or {}
    req_mb = str(data.get("mailbox") or "").strip().lower()
    req_gid = str(data.get("group_id") or "").strip()
    ws = _get_ws(uid)
    mb = _active_mailbox(ws, req_mb)
    if not mb:
        try:
            mb = _v1_resolve_mailbox(uid, req_mb)
        except OutlookApiError as e:
            return jsonify({"ok": False, "error": str(e)}), 400
    try:
        grp = _v1_resolve_group(mb, group_id=req_gid)
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    try:
        expires_in = int(data.get("expires_in") or 0)
    except (TypeError, ValueError):
        expires_in = 0
    if expires_in < 0:
        expires_in = 0
    try:
        created = users.create_share(
            owner_uid=uid,
            mailbox=mb.email,
            group_id=str(grp.get("id") or ""),
            group_email=str(grp.get("email") or ""),
            group_name=str(grp.get("display_name") or ""),
            label=str(data.get("label") or "").strip(),
            passcode=str(data.get("passcode") or "").strip(),
            allow_delete=bool(data.get("allow_delete", False)),
            allow_alias=bool(data.get("allow_alias", False)),
            expires_in=expires_in,
        )
    except ValueError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    return jsonify({"ok": True, "share": _share_public_dict(created)})


@app.route("/api/shares/<int:share_id>", methods=["DELETE"])
def api_delete_share(share_id: int):
    uid = int(g.user["id"])
    deleted = users.delete_share(uid, share_id)
    if not deleted:
        return jsonify({"ok": False, "error": "分享链接不存在"}), 404
    return jsonify({"ok": True})


@app.route("/s/<token>")
def share_page(token: str):
    return render_template("share.html", share_token=token)


@app.route("/api/share/<token>/info", methods=["GET"])
def api_share_info(token: str):
    share, err = _require_share(token, need_unlock=False)
    if err:
        return err
    unlocked = _share_is_unlocked(share)
    if not unlocked:
        return jsonify({
            "ok": True,
            "unlocked": False,
            "has_passcode": True,
            "title": share.get("label") or "加密分享收件箱",
            "expires_at": share.get("expires_at") or 0,
        })
    live_email = str(share.get("group_email") or "")
    live_name = str(share.get("group_name") or "")
    offline_error = ""
    try:
        _, grp = _resolve_share_runtime(share)
        live_email = str(grp.get("email") or live_email)
        live_name = str(grp.get("display_name") or live_name)
    except OutlookApiError as e:
        offline_error = str(e)
    return jsonify({
        "ok": True,
        "unlocked": True,
        "has_passcode": bool(share.get("has_passcode")),
        "title": share.get("label") or live_name or live_email or "分享收件箱",
        "group_name": live_name,
        "group_email": live_email,
        "allow_delete": bool(share.get("allow_delete")),
        "allow_alias": bool(share.get("allow_alias")),
        "expires_at": share.get("expires_at") or 0,
        "offline_error": offline_error,
    })


@app.route("/api/share/<token>/unlock", methods=["POST"])
def api_share_unlock(token: str):
    share, err = _require_share(token, need_unlock=False)
    if err:
        return err
    if not share.get("has_passcode"):
        return jsonify({"ok": True})
    ip = _client_ip()
    retry_after = _check_rate_limit(ip)
    if retry_after > 0:
        return jsonify({"ok": False, "error": f"尝试次数过多，请 {retry_after} 秒后再试"}), 429
    data = request.get_json(silent=True) or {}
    passcode = str(data.get("passcode") or "")
    if not users.verify_share_passcode(share, passcode):
        left = _record_failure(ip)
        msg = "访问密码错误" if left > 0 else "访问密码错误次数过多，请稍后再试"
        return jsonify({"ok": False, "error": msg}), 401
    _clear_failures(ip)
    unlocked_map = dict(session.get("share_unlocked") or {})
    if len(unlocked_map) > 50:
        unlocked_map.clear()
    unlocked_map[share["token"]] = str(share.get("passcode_hash") or "")[:24]
    session["share_unlocked"] = unlocked_map
    session.permanent = True
    return jsonify({"ok": True})


@app.route("/api/share/<token>/messages", methods=["GET"])
def api_share_messages(token: str):
    share, err = _require_share(token, need_unlock=True)
    if err:
        return err
    try:
        mb, grp = _resolve_share_runtime(share)
        gid = str(grp["id"])
        with mb.lock:
            msgs = mb.client.list_messages(gid, top=30)
        return jsonify({
            "ok": True,
            "group_email": str(grp.get("email") or ""),
            "group_name": str(grp.get("display_name") or ""),
            "messages": [_summary(m) for m in msgs],
        })
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    except Exception:
        return jsonify({"ok": False, "error": "拉取邮件失败，请稍后重试"}), 500


@app.route("/api/share/<token>/message", methods=["GET"])
def api_share_message(token: str):
    share, err = _require_share(token, need_unlock=True)
    if err:
        return err
    mid = str(request.args.get("id") or "").strip()
    if not mid:
        return jsonify({"ok": False, "error": "缺少邮件 ID"}), 400
    try:
        mb, grp = _resolve_share_runtime(share)
        gid = str(grp["id"])
        with mb.lock:
            detail = mb.client.get_message(gid, mid)
        return jsonify({"ok": True, "message": _detail_item(detail)})
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    except Exception:
        return jsonify({"ok": False, "error": "读取邮件失败，请稍后重试"}), 500


@app.route("/api/share/<token>/delete", methods=["POST"])
def api_share_delete(token: str):
    share, err = _require_share(token, need_unlock=True)
    if err:
        return err
    if not share.get("allow_delete"):
        return jsonify({"ok": False, "error": "该分享未开启删除邮件权限"}), 403
    data = request.get_json(silent=True) or {}
    mid = str(data.get("id") or "").strip()
    if not mid:
        return jsonify({"ok": False, "error": "缺少邮件 ID"}), 400
    try:
        mb, grp = _resolve_share_runtime(share)
        gid = str(grp["id"])
        with mb.lock:
            mb.client.delete_message(gid, mid)
        return jsonify({"ok": True})
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    except Exception:
        return jsonify({"ok": False, "error": "删除邮件失败，请稍后重试"}), 500


@app.route("/api/share/<token>/alias", methods=["POST"])
def api_share_alias(token: str):
    share, err = _require_share(token, need_unlock=True)
    if err:
        return err
    if not share.get("allow_alias"):
        return jsonify({"ok": False, "error": "该分享未开启修改别名权限"}), 403
    data = request.get_json(silent=True) or {}
    raw_alias = str(data.get("alias") or "").strip()
    if not raw_alias or raw_alias.lower() == "random":
        raw_alias = generate_random_alias("mjustu", 10)
    try:
        mb, grp = _resolve_share_runtime(share)
        gid = str(grp["id"])
        with mb.lock:
            res = mb.client.set_group_email(gid, raw_alias)
            updated_email = str(res.get("email") or "").strip()
            mb.groups = [dict(x) for x in (mb.client._groups or mb.groups)]
            if updated_email:
                for x in mb.groups:
                    if x.get("id") == gid:
                        x["email"] = updated_email
                        break
        if updated_email:
            users.update_share_group_email(
                int(share["owner_uid"]), str(share["mailbox"]), gid, updated_email
            )
        return jsonify({
            "ok": True,
            "email": updated_email,
            "unchanged": bool(res.get("unchanged")),
        })
    except OutlookApiError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    except Exception:
        return jsonify({"ok": False, "error": "修改别名失败，请稍后重试"}), 500


_start_keepalive_daemon()

if __name__ == "__main__":
    app.run(host=config.HOST, port=config.PORT, debug=False, threaded=True)
