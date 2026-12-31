"""多用户账号存储（SQLite）与严格目录隔离。"""
from __future__ import annotations

import hmac
import os
import re
import secrets
import shutil
import sqlite3
import threading
import time

from werkzeug.security import check_password_hash, generate_password_hash

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
DB_PATH = os.path.join(DATA_DIR, "users.db")
SESSION_ROOT = os.path.join(DATA_DIR, "outlook_sessions")

_USERNAME_RE = re.compile(r"^[a-zA-Z0-9._-]{2,32}$")
_db_lock = threading.RLock()


def user_session_dir(user_id: int) -> str:
    return os.path.join(SESSION_ROOT, f"u_{int(user_id)}")


def _connect() -> sqlite3.Connection:
    os.makedirs(DATA_DIR, exist_ok=True)
    conn = sqlite3.connect(DB_PATH, timeout=15)
    conn.row_factory = sqlite3.Row
    return conn


def _new_api_key() -> str:
    return "ogm_" + secrets.token_hex(24)


def _row_to_dict(row: sqlite3.Row | None) -> dict | None:
    if row is None:
        return None
    return {
        "id": int(row["id"]),
        "username": str(row["username"]),
        "role": str(row["role"]),
        "pw_version": int(row["pw_version"]),
        "created_at": float(row["created_at"]),
    }


def _normalize_username(username: str) -> str:
    u = str(username or "").strip().lower()
    if not _USERNAME_RE.fullmatch(u):
        raise ValueError("用户名需为 2–32 位字母、数字、点、下划线或短横线")
    return u


def _validate_password(password: str) -> str:
    pw = str(password or "")
    if len(pw) < 4:
        raise ValueError("密码长度至少为 4 位")
    return pw


def init_db(default_admin_user: str = "admin", default_admin_password: str = "outlook123") -> None:
    with _db_lock:
        os.makedirs(SESSION_ROOT, exist_ok=True)
        with _connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS users (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    username TEXT NOT NULL UNIQUE,
                    password_hash TEXT NOT NULL,
                    role TEXT NOT NULL DEFAULT 'user',
                    pw_version INTEGER NOT NULL DEFAULT 1,
                    created_at REAL NOT NULL,
                    api_key TEXT
                )
                """
            )
            cols = {r["name"] for r in conn.execute("PRAGMA table_info(users)").fetchall()}
            if "api_key" not in cols:
                conn.execute("ALTER TABLE users ADD COLUMN api_key TEXT")
            conn.execute(
                "CREATE UNIQUE INDEX IF NOT EXISTS idx_users_api_key "
                "ON users(api_key) WHERE api_key IS NOT NULL AND api_key != ''"
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS group_shares (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    token TEXT NOT NULL UNIQUE,
                    owner_uid INTEGER NOT NULL,
                    mailbox TEXT NOT NULL,
                    group_id TEXT NOT NULL,
                    group_email TEXT NOT NULL DEFAULT '',
                    group_name TEXT NOT NULL DEFAULT '',
                    label TEXT NOT NULL DEFAULT '',
                    passcode_hash TEXT NOT NULL DEFAULT '',
                    allow_delete INTEGER NOT NULL DEFAULT 0,
                    allow_alias INTEGER NOT NULL DEFAULT 0,
                    expires_at REAL NOT NULL DEFAULT 0,
                    created_at REAL NOT NULL
                )
                """
            )
            conn.execute(
                "CREATE INDEX IF NOT EXISTS idx_group_shares_owner "
                "ON group_shares(owner_uid, mailbox, group_id)"
            )
            count = conn.execute("SELECT COUNT(*) FROM users").fetchone()[0]
            if count == 0:
                admin_name = str(default_admin_user or "admin").strip().lower()
                if not _USERNAME_RE.fullmatch(admin_name):
                    admin_name = "admin"
                admin_pw = str(default_admin_password or "outlook123")
                if len(admin_pw) < 4:
                    admin_pw = "outlook123"
                conn.execute(
                    "INSERT INTO users (username, password_hash, role, pw_version, created_at, api_key) "
                    "VALUES (?, ?, 'admin', 1, ?, ?)",
                    (admin_name, generate_password_hash(admin_pw), time.time(), _new_api_key()),
                )
            else:
                missing = conn.execute(
                    "SELECT id FROM users WHERE api_key IS NULL OR api_key = ''"
                ).fetchall()
                for mrow in missing:
                    conn.execute(
                        "UPDATE users SET api_key = ? WHERE id = ?",
                        (_new_api_key(), int(mrow["id"])),
                    )
            conn.commit()


def authenticate(username: str, password: str) -> dict | None:
    u = str(username or "").strip().lower()
    pw = str(password or "")
    if not u or not pw:
        return None
    with _db_lock:
        with _connect() as conn:
            row = conn.execute("SELECT * FROM users WHERE username = ?", (u,)).fetchone()
    if row is None:
        return None
    if not check_password_hash(str(row["password_hash"]), pw):
        return None
    return _row_to_dict(row)


def get_user_by_id(user_id: int) -> dict | None:
    with _db_lock:
        with _connect() as conn:
            row = conn.execute("SELECT * FROM users WHERE id = ?", (int(user_id),)).fetchone()
    return _row_to_dict(row)


def list_users() -> list[dict]:
    with _db_lock:
        with _connect() as conn:
            rows = conn.execute(
                "SELECT id, username, role, pw_version, created_at FROM users ORDER BY id ASC"
            ).fetchall()
    return [_row_to_dict(r) for r in rows if r is not None]


def create_user(username: str, password: str, role: str = "user") -> dict:
    u = _normalize_username(username)
    pw = _validate_password(password)
    r = "admin" if role == "admin" else "user"
    now = time.time()
    with _db_lock:
        try:
            with _connect() as conn:
                cur = conn.execute(
                    "INSERT INTO users (username, password_hash, role, pw_version, created_at, api_key) "
                    "VALUES (?, ?, ?, 1, ?, ?)",
                    (u, generate_password_hash(pw), r, now, _new_api_key()),
                )
                uid = int(cur.lastrowid)
                conn.commit()
        except sqlite3.IntegrityError:
            raise ValueError(f"用户名已存在：{u}")
    os.makedirs(user_session_dir(uid), exist_ok=True)
    return {
        "id": uid,
        "username": u,
        "role": r,
        "pw_version": 1,
        "created_at": now,
    }


def set_password(user_id: int, new_password: str) -> dict:
    pw = _validate_password(new_password)
    uid = int(user_id)
    with _db_lock:
        with _connect() as conn:
            row = conn.execute("SELECT * FROM users WHERE id = ?", (uid,)).fetchone()
            if row is None:
                raise ValueError("用户不存在")
            conn.execute(
                "UPDATE users SET password_hash = ?, pw_version = pw_version + 1 WHERE id = ?",
                (generate_password_hash(pw), uid),
            )
            conn.commit()
            updated = conn.execute("SELECT * FROM users WHERE id = ?", (uid,)).fetchone()
    return _row_to_dict(updated)  # type: ignore[return-value]


def change_password(user_id: int, old_password: str, new_password: str) -> dict:
    uid = int(user_id)
    old_pw = str(old_password or "")
    new_pw = _validate_password(new_password)
    with _db_lock:
        with _connect() as conn:
            row = conn.execute("SELECT * FROM users WHERE id = ?", (uid,)).fetchone()
            if row is None:
                raise ValueError("用户不存在")
            if not check_password_hash(str(row["password_hash"]), old_pw):
                raise ValueError("原密码不正确")
            conn.execute(
                "UPDATE users SET password_hash = ?, pw_version = pw_version + 1 WHERE id = ?",
                (generate_password_hash(new_pw), uid),
            )
            conn.commit()
            updated = conn.execute("SELECT * FROM users WHERE id = ?", (uid,)).fetchone()
    return _row_to_dict(updated)  # type: ignore[return-value]


def delete_user(user_id: int, actor_id: int) -> None:
    uid = int(user_id)
    if uid == int(actor_id):
        raise ValueError("不能删除当前正在登录的账号")
    with _db_lock:
        with _connect() as conn:
            row = conn.execute("SELECT * FROM users WHERE id = ?", (uid,)).fetchone()
            if row is None:
                raise ValueError("用户不存在")
            if str(row["role"]) == "admin":
                admin_cnt = conn.execute(
                    "SELECT COUNT(*) FROM users WHERE role = 'admin'"
                ).fetchone()[0]
                if admin_cnt <= 1:
                    raise ValueError("必须至少保留一个管理员账号")
            conn.execute("DELETE FROM group_shares WHERE owner_uid = ?", (uid,))
            conn.execute("DELETE FROM users WHERE id = ?", (uid,))
            conn.commit()
    shutil.rmtree(user_session_dir(uid), ignore_errors=True)


def get_api_key(user_id: int) -> str:
    uid = int(user_id)
    with _db_lock:
        with _connect() as conn:
            row = conn.execute("SELECT api_key FROM users WHERE id = ?", (uid,)).fetchone()
            if row is None:
                raise ValueError("用户不存在")
            key = str(row["api_key"] or "")
            if key:
                return key
            key = _new_api_key()
            conn.execute("UPDATE users SET api_key = ? WHERE id = ?", (key, uid))
            conn.commit()
            return key


def rotate_api_key(user_id: int) -> str:
    uid = int(user_id)
    key = _new_api_key()
    with _db_lock:
        with _connect() as conn:
            row = conn.execute("SELECT id FROM users WHERE id = ?", (uid,)).fetchone()
            if row is None:
                raise ValueError("用户不存在")
            conn.execute("UPDATE users SET api_key = ? WHERE id = ?", (key, uid))
            conn.commit()
    return key


def get_user_by_api_key(raw_key: str) -> dict | None:
    key = str(raw_key or "").strip()
    if not key:
        return None
    with _db_lock:
        with _connect() as conn:
            row = conn.execute("SELECT * FROM users WHERE api_key = ?", (key,)).fetchone()
    if row is None:
        return None
    stored = str(row["api_key"] or "")
    if not stored or not hmac.compare_digest(stored, key):
        return None
    return _row_to_dict(row)


# ── 组邮箱分享链接（SQLite 持久化） ──────────────────────────────
def _share_row_to_dict(row: sqlite3.Row | None, include_secret: bool = False) -> dict | None:
    if row is None:
        return None
    expires_at = float(row["expires_at"] or 0)
    data = {
        "id": int(row["id"]),
        "token": str(row["token"]),
        "owner_uid": int(row["owner_uid"]),
        "mailbox": str(row["mailbox"]),
        "group_id": str(row["group_id"]),
        "group_email": str(row["group_email"] or ""),
        "group_name": str(row["group_name"] or ""),
        "label": str(row["label"] or ""),
        "has_passcode": bool(row["passcode_hash"]),
        "allow_delete": bool(row["allow_delete"]),
        "allow_alias": bool(row["allow_alias"]),
        "expires_at": expires_at,
        "created_at": float(row["created_at"] or 0),
        "expired": bool(expires_at > 0 and time.time() > expires_at),
    }
    if include_secret:
        data["passcode_hash"] = str(row["passcode_hash"] or "")
    return data


def create_share(
    owner_uid: int,
    mailbox: str,
    group_id: str,
    group_email: str = "",
    group_name: str = "",
    label: str = "",
    passcode: str = "",
    allow_delete: bool = False,
    allow_alias: bool = False,
    expires_in: int = 0,
) -> dict:
    uid = int(owner_uid)
    mb = str(mailbox or "").strip().lower()
    gid = str(group_id or "").strip()
    if not mb or not gid:
        raise ValueError("缺少邮箱或组 ID")
    now = time.time()
    try:
        exp_sec = int(expires_in or 0)
    except (TypeError, ValueError):
        exp_sec = 0
    expires_at = (now + exp_sec) if exp_sec > 0 else 0.0
    pc = str(passcode or "").strip()
    pc_hash = generate_password_hash(pc) if pc else ""
    token = secrets.token_urlsafe(18)
    with _db_lock:
        with _connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO group_shares (
                    token, owner_uid, mailbox, group_id, group_email, group_name,
                    label, passcode_hash, allow_delete, allow_alias, expires_at, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    token, uid, mb, gid,
                    str(group_email or "").strip(),
                    str(group_name or "").strip()[:80],
                    str(label or "").strip()[:80],
                    pc_hash,
                    1 if allow_delete else 0,
                    1 if allow_alias else 0,
                    expires_at,
                    now,
                ),
            )
            sid = int(cur.lastrowid)
            conn.commit()
            row = conn.execute("SELECT * FROM group_shares WHERE id = ?", (sid,)).fetchone()
    return _share_row_to_dict(row)  # type: ignore[return-value]


def list_shares(owner_uid: int, mailbox: str = "", group_id: str = "") -> list[dict]:
    uid = int(owner_uid)
    mb = str(mailbox or "").strip().lower()
    gid = str(group_id or "").strip()
    clauses = ["owner_uid = ?"]
    params: list = [uid]
    if mb:
        clauses.append("mailbox = ?")
        params.append(mb)
    if gid:
        clauses.append("group_id = ?")
        params.append(gid)
    sql = "SELECT * FROM group_shares WHERE " + " AND ".join(clauses) + " ORDER BY created_at DESC"
    with _db_lock:
        with _connect() as conn:
            rows = conn.execute(sql, params).fetchall()
    return [_share_row_to_dict(r) for r in rows if r is not None]


def get_share_by_token(token: str, include_secret: bool = False) -> dict | None:
    tok = str(token or "").strip()
    if not tok:
        return None
    with _db_lock:
        with _connect() as conn:
            row = conn.execute("SELECT * FROM group_shares WHERE token = ?", (tok,)).fetchone()
    return _share_row_to_dict(row, include_secret=include_secret)


def verify_share_passcode(share_row: dict, passcode: str) -> bool:
    pc_hash = str(share_row.get("passcode_hash") or "")
    if not pc_hash:
        return True
    return check_password_hash(pc_hash, str(passcode or "").strip())


def delete_share(owner_uid: int, share_id: int) -> bool:
    with _db_lock:
        with _connect() as conn:
            cur = conn.execute(
                "DELETE FROM group_shares WHERE id = ? AND owner_uid = ?",
                (int(share_id), int(owner_uid)),
            )
            conn.commit()
            return cur.rowcount > 0


def delete_shares_for_group(owner_uid: int, mailbox: str, group_id: str) -> None:
    with _db_lock:
        with _connect() as conn:
            conn.execute(
                "DELETE FROM group_shares WHERE owner_uid = ? AND mailbox = ? AND group_id = ?",
                (int(owner_uid), str(mailbox or "").strip().lower(), str(group_id or "").strip()),
            )
            conn.commit()


def update_share_group_email(owner_uid: int, mailbox: str, group_id: str, new_email: str) -> None:
    em = str(new_email or "").strip()
    if not em:
        return
    with _db_lock:
        with _connect() as conn:
            conn.execute(
                "UPDATE group_shares SET group_email = ? WHERE owner_uid = ? AND mailbox = ? AND group_id = ?",
                (em, int(owner_uid), str(mailbox or "").strip().lower(), str(group_id or "").strip()),
            )
            conn.commit()
