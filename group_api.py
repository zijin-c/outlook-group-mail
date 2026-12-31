"""Outlook 组邮箱 API 客户端。

登录：Playwright(headless) 走一次学生邮箱登录，拿到 cookie + Bearer token；
之后的组列表 / 改邮箱 / 收件 / 删除全部走 outlook.cloud.microsoft HTTP API。
"""
from __future__ import annotations

import asyncio
import base64
import hashlib
import hmac
import html
import importlib.util
import json
import os
import re
import secrets
import struct
import threading
import time
import urllib.parse
import uuid
from typing import Callable, Optional

import requests

import config

HOST = "https://outlook.cloud.microsoft"
MAIL_ENTRY_URL = "https://outlook.office365.com/mail/"
OAUTH_CLIENT_ID = "9199bf20-a13f-4107-85dc-02114787ef48"
OAUTH_REDIRECT_URI = "https://outlook.cloud.microsoft/mail/"
OAUTH_SCOPE = "https://outlook.office.com/.default openid profile offline_access"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36")

_SESSION_DIR = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "data", "outlook_sessions",
)

ProgressCallback = Optional[Callable[[str], None]]


class OutlookApiError(Exception):
    """Outlook 组 API 调用失败。"""


class _HttpLoginUnsupportedError(OutlookApiError):
    """纯 HTTP 登录遇到需浏览器处理的验证步骤，可触发可选浏览器回退。"""


class LoginCancelledError(OutlookApiError):
    """用户主动取消登录。"""


def _check_cancel(cancel_event: threading.Event | None) -> None:
    if cancel_event is not None and cancel_event.is_set():
        raise LoginCancelledError("已停止登录")


def _emit(cb: ProgressCallback, msg: str) -> None:
    if cb:
        try:
            cb(msg)
            return
        except Exception:
            pass


def _decode_jwt(token: str) -> dict:
    try:
        seg = token.split(".")[1]
        seg += "=" * (-len(seg) % 4)
        return json.loads(base64.urlsafe_b64decode(seg))
    except Exception:
        return {}


# ── TOTP (RFC 6238) 2FA 辅助 ────────────────────────────────────
def _parse_totp_input(raw: str) -> tuple[str, bool, int, int]:
    """解析 2FA 输入，返回 (值, 是否为密钥, 位数, 周期秒数)。

    支持三种形式：
    1. otpauth://totp/... 链接
    2. 6-8 位一次性动态验证码（如 123456）
    3. Base32 TOTP 密钥（自动忽略空格/横杠并转大写）
    """
    text = str(raw or "").strip()
    if not text:
        raise OutlookApiError("2FA 密钥或验证码不能为空")

    if text.lower().startswith("otpauth://"):
        parsed = urllib.parse.urlparse(text)
        qs = urllib.parse.parse_qs(parsed.query)
        secret_raw = (qs.get("secret") or [""])[0]
        try:
            digits = int((qs.get("digits") or ["6"])[0])
            step = int((qs.get("period") or ["30"])[0])
        except ValueError:
            raise OutlookApiError("2FA otpauth:// 链接参数无效")
        if digits < 6 or digits > 8 or step <= 0:
            raise OutlookApiError("2FA otpauth:// 链接的 digits/period 参数无效")
        secret_clean = re.sub(r"[\s-]+", "", secret_raw).upper()
        if not secret_clean or not re.fullmatch(r"[A-Z2-7]+=*", secret_clean):
            raise OutlookApiError("2FA otpauth:// 链接中的 secret 不是有效的 Base32 密钥")
        padded = secret_clean + "=" * (-len(secret_clean) % 8)
        try:
            base64.b32decode(padded, casefold=True)
        except Exception:
            raise OutlookApiError("2FA otpauth:// 链接中的 secret 解码失败")
        return secret_clean, True, digits, step

    compact = re.sub(r"[\s-]+", "", text)
    if re.fullmatch(r"\d{6,8}", compact):
        return compact, False, len(compact), 30

    secret_clean = compact.upper()
    if len(secret_clean) >= 8 and re.fullmatch(r"[A-Z2-7]+=*", secret_clean):
        padded = secret_clean + "=" * (-len(secret_clean) % 8)
        try:
            key = base64.b32decode(padded, casefold=True)
            if key:
                return secret_clean, True, 6, 30
        except Exception:
            pass

    raise OutlookApiError("2FA 密钥或验证码格式不正确（支持 Base32 密钥、otpauth:// 链接或 6 位动态验证码）")


def _generate_totp(
    secret: str,
    offset: int = 0,
    step: int = 30,
    digits: int = 6,
    for_time: float | None = None,
) -> str:
    s = re.sub(r"[\s-]+", "", str(secret or "")).upper()
    s += "=" * (-len(s) % 8)
    key = base64.b32decode(s, casefold=True)
    ts = time.time() if for_time is None else float(for_time)
    counter = int(ts // step) + int(offset)
    msg = struct.pack(">Q", counter)
    digest = hmac.new(key, msg, hashlib.sha1).digest()
    off = digest[-1] & 0x0F
    code = (struct.unpack(">I", digest[off:off + 4])[0] & 0x7FFFFFFF) % (10 ** digits)
    return str(code).zfill(digits)


def _resolve_totp_code(raw: str, offset: int = 0) -> tuple[str, bool]:
    val, is_secret, digits, step = _parse_totp_input(raw)
    if is_secret:
        return _generate_totp(val, offset=offset, step=step, digits=digits), True
    return val, False


def _complete_http_totp_mfa(
    sess: requests.Session,
    cur: requests.Response,
    c2: dict,
    email: str,
    totp_secret: str,
    cb: ProgressCallback = None,
    cancel_event: threading.Event | None = None,
) -> requests.Response:
    """在纯 HTTP 登录遇到 ConvergedTFA 时，通过 SAS PhoneAppOTP 完成 2FA 验证。"""
    proofs = c2.get("arrUserProofs") or []
    begin_url_raw = c2.get("urlBeginAuth") or ""
    end_url_raw = c2.get("urlEndAuth") or ""
    proc_url_raw = c2.get("urlPost") or ""
    if not begin_url_raw or not end_url_raw or not proc_url_raw:
        raise _HttpLoginUnsupportedError("2FA 页面缺少 BeginAuth/EndAuth/ProcessAuth 参数")

    has_phone_app_otp = any(
        str(p.get("authMethodId") or "").lower() == "phoneappotp" for p in proofs
    )
    if proofs and not has_phone_app_otp:
        raise _HttpLoginUnsupportedError("该账号的 2FA 未启用 Authenticator 动态验证码（PhoneAppOTP）")

    if not str(totp_secret or "").strip():
        raise OutlookApiError("该账号已开启 2FA 双重验证，请填写 2FA 密钥（TOTP Secret）或 6 位动态验证码")

    first_code, is_secret = _resolve_totp_code(totp_secret, offset=0)
    _emit(cb, "  🔐 检测到 2FA 验证，正在通过 TOTP 自动验证...")

    api_headers = {
        "canary": c2.get("apiCanary") or c2.get("canary", ""),
        "Accept": "application/json",
        "Content-Type": "application/json; charset=UTF-8",
        "Origin": "https://login.microsoftonline.com",
        "Referer": cur.url,
    }
    begin_url = urllib.parse.urljoin(cur.url, begin_url_raw)
    end_url = urllib.parse.urljoin(cur.url, end_url_raw)
    proc_url = _add_sso_reload(urllib.parse.urljoin(cur.url, proc_url_raw))

    flow_token = c2.get("sFT", "")
    ctx = c2.get("sCtx", "")
    offsets = (0, -1, 1) if is_secret else (0,)
    last_err = "验证码错误或已过期"
    verified_code = ""
    t0 = 0
    t1 = 0
    ej: dict = {}
    bj: dict = {}

    for off in offsets:
        _check_cancel(cancel_event)
        code = first_code if off == 0 else _resolve_totp_code(totp_secret, offset=off)[0]
        try:
            rb = sess.post(
                begin_url,
                json={
                    "AuthMethodId": "PhoneAppOTP",
                    "Method": "BeginAuth",
                    "ctx": ctx,
                    "flowToken": flow_token,
                },
                headers=api_headers,
                timeout=25,
            )
            bj = rb.json()
        except requests.RequestException as e:
            raise OutlookApiError(f"2FA BeginAuth 请求失败: {e}")
        except ValueError:
            raise _HttpLoginUnsupportedError("2FA BeginAuth 返回非 JSON 响应")

        if not bj.get("Success"):
            err_msg = str(bj.get("Message") or bj.get("ResultValue") or "BeginAuth 失败")
            raise OutlookApiError(f"2FA 初始化失败: {err_msg}")

        flow_token = bj.get("FlowToken") or flow_token
        ctx = bj.get("Ctx") or ctx

        _check_cancel(cancel_event)
        t0 = int(time.time() * 1000)
        try:
            re_resp = sess.post(
                end_url,
                json={
                    "Method": "EndAuth",
                    "SessionId": bj.get("SessionId", ""),
                    "FlowToken": flow_token,
                    "Ctx": ctx,
                    "AuthMethodId": "PhoneAppOTP",
                    "AdditionalAuthData": code,
                    "PollCount": 1,
                },
                headers=api_headers,
                timeout=25,
            )
            ej = re_resp.json()
        except requests.RequestException as e:
            raise OutlookApiError(f"2FA EndAuth 请求失败: {e}")
        except ValueError:
            raise _HttpLoginUnsupportedError("2FA EndAuth 返回非 JSON 响应")
        t1 = int(time.time() * 1000)

        flow_token = ej.get("FlowToken") or flow_token
        ctx = ej.get("Ctx") or ctx

        if ej.get("Success"):
            verified_code = code
            break
        last_err = str(ej.get("Message") or ej.get("ResultValue") or last_err)

    if not verified_code:
        raise OutlookApiError(f"2FA 验证失败: {last_err}")

    _check_cancel(cancel_event)
    try:
        return sess.post(
            proc_url,
            data={
                "type": "18",
                "GeneralVerify": "false",
                "request": ctx,
                "mfaLastPollStart": str(t0),
                "mfaLastPollEnd": str(t1),
                "mfaAuthMethod": "PhoneAppOTP",
                "login": c2.get("sPOST_Username") or email,
                "flowToken": flow_token,
                "ctx": ctx,
                "hpgrequestid": c2.get("sessionId", ""),
                "canary": c2.get("canary", ""),
                "otc": verified_code,
                "i19": "12345",
            },
            allow_redirects=False,
            timeout=25,
        )
    except requests.RequestException as e:
        raise OutlookApiError(f"提交 2FA 验证结果失败: {e}")


# ── 纯 HTTP OAuth2 PKCE 登录 / 自动续期 ─────────────────────────
def _extract_ms_config(text: str) -> dict | None:
    m = re.search(r'\$Config\s*=\s*(\{.*?\});\s*(?://|</script>|\n)', text or "", re.S)
    if not m:
        return None
    try:
        return json.loads(m.group(1))
    except Exception:
        return None


def _add_sso_reload(url: str) -> str:
    if not url or "sso_reload=" in url.lower():
        return url
    return url + ("&" if "?" in url else "?") + "sso_reload=true"


def _pkce_pair() -> tuple[str, str]:
    verifier = secrets.token_urlsafe(48)
    challenge = base64.urlsafe_b64encode(
        hashlib.sha256(verifier.encode("ascii")).digest()
    ).rstrip(b"=").decode("ascii")
    return verifier, challenge


def generate_random_alias(prefix: str = "mjustu", digits: int = 10) -> str:
    return prefix + "".join(secrets.choice("0123456789") for _ in range(digits))


def _export_cookies(sess: requests.Session) -> list[dict]:
    out: list[dict] = []
    for c in sess.cookies:
        out.append({
            "name": c.name,
            "value": c.value,
            "domain": c.domain,
            "path": c.path or "/",
        })
    return out


def _has_ests_cookie(cookies: list[dict]) -> bool:
    return any(str(c.get("name") or "").upper().startswith("ESTSAUTH") for c in (cookies or []))


def _exchange_code(sess: requests.Session, tenant: str, code: str, verifier: str) -> dict:
    token_url = f"https://login.microsoftonline.com/{tenant or 'organizations'}/oauth2/v2.0/token"
    try:
        r = sess.post(
            token_url,
            headers={"Origin": HOST},
            data={
                "client_id": OAUTH_CLIENT_ID,
                "scope": OAUTH_SCOPE,
                "code": code,
                "redirect_uri": OAUTH_REDIRECT_URI,
                "grant_type": "authorization_code",
                "code_verifier": verifier,
            },
            timeout=25,
        )
    except requests.RequestException as e:
        raise OutlookApiError(f"换取登录令牌失败: {e}")
    try:
        j = r.json()
    except Exception:
        raise OutlookApiError(f"换取登录令牌失败 (HTTP {r.status_code})")
    at = str(j.get("access_token") or "")
    if not at:
        desc = str(j.get("error_description") or j.get("error") or f"HTTP {r.status_code}")
        raise OutlookApiError(f"获取 access_token 失败: {desc[:200]}")
    return {
        "cookies": _export_cookies(sess),
        "token": at,
        "refresh_token": str(j.get("refresh_token") or ""),
        "claims": _decode_jwt(at),
    }


def refresh_with_token(refresh_token: str, tenant: str = "organizations",
                       cb: ProgressCallback = None) -> dict:
    """使用 refresh_token 纯 HTTP 静默换取新的 access_token。"""
    if not refresh_token:
        raise OutlookApiError("缺少 refresh_token")
    token_url = f"https://login.microsoftonline.com/{tenant or 'organizations'}/oauth2/v2.0/token"
    try:
        r = requests.post(
            token_url,
            headers={"Origin": HOST, "User-Agent": UA},
            data={
                "client_id": OAUTH_CLIENT_ID,
                "scope": OAUTH_SCOPE,
                "refresh_token": refresh_token,
                "grant_type": "refresh_token",
            },
            timeout=25,
        )
    except requests.RequestException as e:
        raise OutlookApiError(f"refresh_token 续期网络失败: {e}")
    try:
        j = r.json()
    except Exception:
        raise OutlookApiError(f"refresh_token 续期失败 (HTTP {r.status_code})")
    at = str(j.get("access_token") or "")
    if not at:
        desc = str(j.get("error_description") or j.get("error") or f"HTTP {r.status_code}")
        raise OutlookApiError(f"refresh_token 已失效: {desc[:180]}")
    claims = _decode_jwt(at)
    _emit(cb, f"  ♻️ 纯 HTTP 自动续期成功，有效期至 "
              f"{time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(int(claims.get('exp') or 0)))}")
    return {
        "token": at,
        "refresh_token": str(j.get("refresh_token") or refresh_token),
        "claims": claims,
    }


def refresh_with_cookies(email: str, cookies: list[dict], tenant: str = "organizations",
                         cb: ProgressCallback = None) -> dict:
    """使用已缓存的 ESTSAUTH 长效 Cookie 纯 HTTP 静默换取新 token + refresh_token。"""
    sess = requests.Session()
    sess.headers.update({"User-Agent": UA, "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8"})
    for c in cookies or []:
        try:
            sess.cookies.set(
                c.get("name", ""),
                c.get("value", ""),
                domain=c.get("domain", ""),
                path=c.get("path", "/"),
            )
        except Exception:
            pass
    verifier, challenge = _pkce_pair()
    params = {
        "client_id": OAUTH_CLIENT_ID,
        "scope": OAUTH_SCOPE,
        "redirect_uri": OAUTH_REDIRECT_URI,
        "response_mode": "fragment",
        "response_type": "code",
        "code_challenge": challenge,
        "code_challenge_method": "S256",
        "prompt": "none",
        "login_hint": email,
    }
    auth_url = f"https://login.microsoftonline.com/{tenant or 'organizations'}/oauth2/v2.0/authorize"
    try:
        r = sess.get(auth_url, params=params, allow_redirects=False, timeout=25)
        loc = r.headers.get("Location", "")
        if not loc and r.status_code == 200:
            cfg = _extract_ms_config(r.text)
            if cfg and cfg.get("urlPost"):
                r = sess.get(urllib.parse.urljoin(r.url, cfg["urlPost"]), allow_redirects=False, timeout=25)
                loc = r.headers.get("Location", "")
    except requests.RequestException as e:
        raise OutlookApiError(f"Cookie 静默续期网络失败: {e}")
    if "code=" not in loc:
        raise OutlookApiError("Cookie 静默续期失败：未返回授权码")
    parsed = urllib.parse.urlparse(loc)
    qs = urllib.parse.parse_qs(parsed.fragment or parsed.query)
    code = (qs.get("code") or [""])[0]
    if not code:
        raise OutlookApiError("Cookie 静默续期失败：授权码为空")
    creds = _exchange_code(sess, tenant or "organizations", code, verifier)
    _emit(cb, f"  ♻️ Cookie 静默续期成功，有效期至 "
              f"{time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(int(creds['claims'].get('exp') or 0)))}")
    return creds


def http_login(email: str, password: str, cb: ProgressCallback = None,
               cancel_event: threading.Event | None = None,
               totp_secret: str = "") -> dict:
    """纯 HTTP OAuth2 PKCE 登录微软账号（支持 TOTP 2FA，不启动浏览器）。"""
    _check_cancel(cancel_event)
    _emit(cb, f"  ⚡ 纯 HTTP 登录: {email}")
    sess = requests.Session()
    sess.headers.update({"User-Agent": UA, "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8"})
    verifier, challenge = _pkce_pair()
    tenant_hint = email.split("@", 1)[1].strip().lower() if "@" in email else "organizations"

    try:
        r = sess.get(
            "https://login.microsoftonline.com/common/oauth2/v2.0/authorize",
            params={
                "client_id": OAUTH_CLIENT_ID,
                "scope": OAUTH_SCOPE,
                "redirect_uri": OAUTH_REDIRECT_URI,
                "response_mode": "fragment",
                "response_type": "code",
                "code_challenge": challenge,
                "code_challenge_method": "S256",
                "sso_reload": "true",
            },
            allow_redirects=True,
            timeout=25,
        )
    except requests.RequestException as e:
        raise OutlookApiError(f"连接微软登录服务失败: {e}")

    _check_cancel(cancel_event)
    cfg = _extract_ms_config(r.text)
    if cfg and not cfg.get("sFT") and cfg.get("urlPost"):
        try:
            r = sess.get(_add_sso_reload(urllib.parse.urljoin(r.url, cfg["urlPost"])), allow_redirects=True, timeout=25)
            cfg = _extract_ms_config(r.text)
        except requests.RequestException as e:
            raise OutlookApiError(f"加载微软登录页失败: {e}")

    if not cfg or not cfg.get("urlPost") or not cfg.get("sFT"):
        raise _HttpLoginUnsupportedError("未能解析微软登录页参数")

    _check_cancel(cancel_event)
    gct_url = urllib.parse.urljoin(r.url, cfg.get("urlGetCredentialType") or "/common/GetCredentialType")
    flow_token = cfg.get("sFT", "")
    try:
        rg = sess.post(
            gct_url,
            json={
                "username": email,
                "isOtherIdpSupported": True,
                "checkPhones": False,
                "isRemoteNGCSupported": True,
                "isCookieBannerShown": False,
                "isFidoSupported": True,
                "originalRequest": cfg.get("sCtx", ""),
                "flowToken": flow_token,
            },
            headers={"canary": cfg.get("canary", "")},
            timeout=25,
        )
        if rg.status_code == 200:
            gj = rg.json()
            if gj.get("IfExistsResult") == 1:
                raise OutlookApiError("账号不存在或用户名不正确")
            flow_token = gj.get("FlowToken") or flow_token
    except OutlookApiError:
        raise
    except Exception:
        pass

    _check_cancel(cancel_event)
    url_post = _add_sso_reload(urllib.parse.urljoin(r.url, cfg["urlPost"]))
    login_data = {
        "i13": "0",
        "login": email,
        "loginfmt": email,
        "type": "11",
        "LoginOptions": "3",
        "lrt": "", "lrtPartition": "", "hisRegion": "", "hisScaleUnit": "",
        "passwd": password,
        "ps": "2", "psRNGCDefaultType": "", "psRNGCEntropy": "", "psRNGCSLK": "",
        "canary": cfg.get("canary", ""),
        "ctx": cfg.get("sCtx", ""),
        "hpgrequestid": cfg.get("sessionId", ""),
        "flowToken": flow_token,
        "PPSX": "", "NewUser": "1", "FoundMSAs": "", "fspost": "0",
        "i21": "0", "CookieDisclosure": "0", "IsFidoSupported": "1",
        "isSignupPost": "0", "i19": "12345",
    }
    try:
        cur = sess.post(url_post, data=login_data, allow_redirects=False, timeout=25)
    except requests.RequestException as e:
        raise OutlookApiError(f"提交登录凭据失败: {e}")

    bad_codes = {50126, 50053, 50034, 50056, "50126", "50053", "50034", "50056"}
    for _ in range(14):
        _check_cancel(cancel_event)
        loc = cur.headers.get("Location", "")
        if loc and "code=" in loc:
            parsed = urllib.parse.urlparse(loc)
            qs = urllib.parse.parse_qs(parsed.fragment or parsed.query)
            code = (qs.get("code") or [""])[0]
            if not code:
                raise _HttpLoginUnsupportedError("授权码为空")
            _check_cancel(cancel_event)
            creds = _exchange_code(sess, tenant_hint, code, verifier)
            exp_ts = int(creds["claims"].get("exp") or 0)
            _emit(cb, f"  ✅ 纯 HTTP 登录完成，有效期至 {time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(exp_ts))}")
            return creds
        if loc and "error=" in loc:
            parsed = urllib.parse.urlparse(loc)
            qs = urllib.parse.parse_qs(parsed.fragment or parsed.query)
            desc = (qs.get("error_description") or qs.get("error") or ["OAuth 错误"])[0]
            raise _HttpLoginUnsupportedError(str(desc)[:160])
        if loc:
            try:
                cur = sess.get(_add_sso_reload(urllib.parse.urljoin(cur.url, loc)), allow_redirects=False, timeout=25)
            except requests.RequestException as e:
                raise OutlookApiError(f"登录跳转失败: {e}")
            continue

        c2 = _extract_ms_config(cur.text)
        if c2:
            err_code = c2.get("sErrorCode")
            msg = str(c2.get("strMainMessage") or c2.get("sErrTxt") or "")
            low_msg = msg.lower()
            if err_code in bad_codes or any(k in low_msg for k in (
                "密码不正确", "password is incorrect", "account or password is incorrect",
                "用户名可能不正确", "username may be incorrect", "sign-in name", "does not exist",
            )):
                raise OutlookApiError("账号或密码不正确")

            pgid = str(c2.get("pgid") or "")
            up = str(c2.get("urlPost") or "")

            # 跳过「保护帐户」注册提示页（ConvergedProofUpRedirect）
            if pgid == "ConvergedProofUpRedirect" and c2.get("urlCancel"):
                _emit(cb, "  ↪️ 自动跳过保护帐户页")
                try:
                    rc = sess.get(_add_sso_reload(c2["urlCancel"]), allow_redirects=False, timeout=25)
                    cc = _extract_ms_config(rc.text)
                    if cc and not cc.get("pgid") and cc.get("urlPost"):
                        rc = sess.get(_add_sso_reload(urllib.parse.urljoin(rc.url, cc["urlPost"])), allow_redirects=False, timeout=25)
                        cc = _extract_ms_config(rc.text)
                    sessions = (cc or {}).get("arrSessions") or []
                    if cc and sessions and cc.get("urlLogin"):
                        target = next(
                            (x for x in sessions if str(x.get("name") or "").lower() == email.lower()),
                            next((x for x in sessions if x.get("isSignedIn")), sessions[0]),
                        )
                        sid = str(target.get("id") or "")
                        reproc = _add_sso_reload(f"{cc['urlLogin']}&sessionid={urllib.parse.quote(sid)}")
                        cur = sess.get(reproc, allow_redirects=False, timeout=25)
                        continue
                except requests.RequestException as e:
                    raise OutlookApiError(f"跳过保护帐户页失败: {e}")
                raise _HttpLoginUnsupportedError("跳过保护帐户页后未找到已登录会话")

            # 自动处理「保持登录」(KMSI)
            if pgid == "KmsiInterrupt" or "kmsi" in up.lower():
                try:
                    cur = sess.post(
                        _add_sso_reload(urllib.parse.urljoin(cur.url, up)),
                        data={
                            "LoginOptions": "1",
                            "type": "28",
                            "ctx": c2.get("sCtx", ""),
                            "hpgrequestid": c2.get("sessionId", ""),
                            "flowToken": c2.get("sFT", ""),
                            "canary": c2.get("canary", ""),
                            "DontShowAgain": "true",
                        },
                        allow_redirects=False,
                        timeout=25,
                    )
                except requests.RequestException as e:
                    raise OutlookApiError(f"处理保持登录页失败: {e}")
                continue

            # 自动处理 2FA 双重验证（ConvergedTFA / PhoneAppOTP）
            if pgid == "ConvergedTFA" or (c2.get("urlBeginAuth") and c2.get("urlEndAuth")):
                cur = _complete_http_totp_mfa(
                    sess, cur, c2, email, totp_secret, cb=cb, cancel_event=cancel_event
                )
                continue

            if not pgid and up:
                try:
                    cur = sess.get(urllib.parse.urljoin(cur.url, up), allow_redirects=False, timeout=25)
                except requests.RequestException as e:
                    raise OutlookApiError(f"加载登录状态失败: {e}")
                continue

            raise _HttpLoginUnsupportedError(f"遇到需浏览器处理的验证页 ({pgid or err_code or 'unknown'})")

        forms = re.findall(r'<form[^>]+action="([^"]+)"', cur.text or "", re.I)
        if forms:
            act = html.unescape(forms[0])
            inps = {
                k: html.unescape(v)
                for k, v in re.findall(r'<input[^>]+name="([^"]+)"[^>]+value="([^"]*)"', cur.text or "", re.I)
            }
            if inps:
                try:
                    cur = sess.post(urllib.parse.urljoin(cur.url, act), data=inps, allow_redirects=False, timeout=25)
                except requests.RequestException as e:
                    raise OutlookApiError(f"提交中转表单失败: {e}")
                continue

        raise _HttpLoginUnsupportedError("纯 HTTP 登录遇到未识别页面")

    raise _HttpLoginUnsupportedError("纯 HTTP 登录跳转次数超过限制")


async def _body_text(page) -> str:
    try:
        return await page.locator("body").inner_text(timeout=2000)
    except Exception:
        return ""


async def browser_login(email: str, password: str, headless: bool = True,
                        cb: ProgressCallback = None, login_timeout: int = 180,
                        cancel_event: threading.Event | None = None,
                        totp_secret: str = "") -> dict:
    """用 Playwright 完成一次微软登录，返回 cookie + Bearer token。"""
    _check_cancel(cancel_event)
    from playwright.async_api import async_playwright

    _emit(cb, f"  🌐 浏览器登录: {email}")
    pw = await async_playwright().start()
    browser = None
    tokens: list[str] = []
    try:
        exe = (config.CHROMIUM_PATH
               if getattr(config, "CHROMIUM_PATH", "") and os.path.exists(config.CHROMIUM_PATH)
               else None)
        browser = await pw.chromium.launch(
            executable_path=exe, headless=headless, slow_mo=10,
            args=["--disable-blink-features=AutomationControlled", "--disable-infobars"],
        )
        ctx = await browser.new_context(
            viewport={"width": 1440, "height": 900}, locale="zh-CN",
            user_agent=UA, timezone_id="America/New_York",
        )
        page = await ctx.new_page()
        page.set_default_timeout(30000)

        def _on_request(r):
            try:
                if any(k in r.url for k in ("service.svc", "/api/", "startupdata")):
                    a = r.headers.get("authorization") or ""
                    if a.startswith("Bearer "):
                        t = a[7:]
                        if t not in tokens:
                            tokens.append(t)
            except Exception:
                pass
        page.on("request", _on_request)

        for _ in range(4):
            _check_cancel(cancel_event)
            try:
                await page.goto(MAIL_ENTRY_URL, wait_until="domcontentloaded", timeout=60000)
                break
            except Exception as e:
                _emit(cb, f"  ⚠️ 打开邮箱页失败，重试: {str(e)[:80]}")
                await asyncio.sleep(2)

        # 等待登录页
        for _ in range(40):
            _check_cancel(cancel_event)
            await asyncio.sleep(1)
            if "login.microsoftonline.com" in page.url:
                break

        em = page.locator(
            "input[type='email']:not(.moveOffScreen), input#i0116:not(.moveOffScreen)"
        ).first
        email_ok = False
        for _ in range(30):
            _check_cancel(cancel_event)
            try:
                if await em.is_visible(timeout=800):
                    await asyncio.sleep(1.0)
                    email_ok = True
                    break
            except Exception:
                pass
            await asyncio.sleep(1)
        if not email_ok:
            try:
                await page.reload(wait_until="domcontentloaded", timeout=30000)
                for _ in range(20):
                    _check_cancel(cancel_event)
                    await asyncio.sleep(1)
                    if await em.is_visible(timeout=800):
                        email_ok = True
                        break
            except LoginCancelledError:
                raise
            except Exception:
                pass
        if not email_ok:
            raise OutlookApiError(f"登录页邮箱输入框未出现（{page.url[:90]}）")

        await em.fill(email)
        await page.keyboard.press("Enter")
        await asyncio.sleep(3)

        pwi = page.locator(
            "input[type='password']:not(.moveOffScreen), input#i0118:not(.moveOffScreen)"
        ).first
        await pwi.wait_for(state="visible", timeout=30000)
        await pwi.fill(password)
        await page.keyboard.press("Enter")

        deadline = time.time() + login_timeout
        last_submitted_otc = ""
        while time.time() < deadline:
            _check_cancel(cancel_event)
            await asyncio.sleep(1.5)
            _check_cancel(cancel_event)
            try:
                url = page.url
                low_url = url.lower()
                if ("outlook.cloud.microsoft/mail" in low_url
                        or "outlook.office365.com/mail" in low_url):
                    if tokens:
                        break
                    continue
                text = await _body_text(page)
                low = text.lower()
                if ("保护帐户" in text or "保护账户" in text
                        or "protect your account" in low
                        or "使用其他帐户" in text or "使用其他账户" in text):
                    clicked = False
                    for sel in ("a:has-text('使用其他帐户')", "a:has-text('使用其他账户')",
                                "a:has-text('Use a different account')",
                                "a:has-text('Use another account')"):
                        try:
                            loc = page.locator(sel).first
                            if await loc.is_visible(timeout=800):
                                await loc.click()
                                clicked = True
                                break
                        except Exception:
                            pass
                    if not clicked:
                        try:
                            clicked = await page.evaluate("""() => {
                                const el = [...document.querySelectorAll('a,button')].find(
                                    e => /使用其他帐[户戶]|use another account|use a different account/i
                                         .test(e.innerText || ''));
                                if (el) { el.click(); return true; }
                                return false;
                            }""")
                        except Exception:
                            pass
                    _emit(cb, f"  ↪️ 跳过保护帐户页: {clicked}")
                    continue
                if (email.lower() in low and
                        ("选择帐户" in text or "选择账户" in text
                         or "pick an account" in low or "choose an account" in low
                         or "已登录" in text)):
                    ok = await page.evaluate("""(email) => {
                        const skip = ['使用另','使用其他','another','different','sign out','注销'];
                        const cands = [];
                        document.querySelectorAll('div,li,a').forEach(el => {
                            const r = el.getBoundingClientRect(), h = r.height;
                            if (h < 35 || h > 130) return;
                            const t = (el.innerText || '').toLowerCase();
                            if (!t.includes(email.toLowerCase())) return;
                            if (skip.some(s => t.includes(s))) return;
                            cands.push({el, h});
                        });
                        if (!cands.length) return false;
                        cands.sort((a, b) => a.h - b.h);
                        cands[0].el.click();
                        return true;
                    }""", email)
                    _emit(cb, f"  👆 选择已登录账户: {ok}")
                    continue
                if "保持登录" in text or "stay signed in" in low or "kmsi" in low_url:
                    for sel in ("input#idBtn_Back", "button#CancelButton",
                                "button:has-text('否')", "button:has-text('No')"):
                        try:
                            loc = page.locator(sel).first
                            if await loc.is_visible(timeout=800):
                                await loc.click()
                                break
                        except Exception:
                            pass
                    continue
                if ("用户名可能不正确" in text or "this username may be incorrect" in low
                        or "密码不正确" in text or "password is incorrect" in low):
                    raise OutlookApiError("账号或密码不正确")
                if str(totp_secret or "").strip():
                    otc_inp = page.locator(
                        "input[name='otc']:not(.moveOffScreen), input#idTxtBx_SAOTCC_OTC:not(.moveOffScreen)"
                    ).first
                    try:
                        if await otc_inp.is_visible(timeout=500):
                            code, is_secret = _resolve_totp_code(totp_secret)
                            if code and (code != last_submitted_otc or not is_secret):
                                if code != last_submitted_otc:
                                    await otc_inp.fill(code)
                                    await page.keyboard.press("Enter")
                                    last_submitted_otc = code
                                    _emit(cb, "  🔐 已自动填入 2FA 验证码")
                                    await asyncio.sleep(2)
                                    continue
                    except LoginCancelledError:
                        raise
                    except OutlookApiError:
                        raise
                    except Exception:
                        pass
            except OutlookApiError:
                raise
            except Exception:
                continue

        # 等 token 与收件箱就绪
        for _ in range(30):
            _check_cancel(cancel_event)
            if tokens and "收件箱" in (await _body_text(page)):
                break
            await asyncio.sleep(1)

        cookies = await ctx.cookies()
        token = ""
        best_exp = 0
        for t in tokens:
            claims = _decode_jwt(t)
            aud = str(claims.get("aud") or "")
            exp = int(claims.get("exp") or 0)
            if "outlook.office" in aud and exp >= best_exp:
                token = t
                best_exp = exp
        if not token and tokens:
            token = tokens[-1]
        if not token:
            raise OutlookApiError("登录成功但未拿到 Outlook API Bearer token")
        claims = _decode_jwt(token)
        _emit(cb, f"  ✅ 登录完成，token 有效期至 "
                  f"{time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(best_exp or claims.get('exp', 0)))}")
        return {"cookies": cookies, "token": token, "claims": claims}
    finally:
        if browser:
            try:
                await browser.close()
            except Exception:
                pass
        try:
            await pw.stop()
        except Exception:
            pass


class OutlookGroupClient:
    """基于 requests 的 Outlook 组/组邮箱 API 客户端。"""

    def __init__(
        self,
        email: str,
        cookies: list[dict],
        token: str,
        claims: dict | None = None,
        session_dir: str | None = None,
        refresh_token: str = "",
    ):
        self.email = email.strip()
        self.cookies = cookies or []
        self.token = token
        self.refresh_token = refresh_token or ""
        self.claims = claims or _decode_jwt(token)
        self.session_dir = session_dir or _SESSION_DIR
        self.tenant = str(self.claims.get("tid") or "")
        self.puid = str(self.claims.get("puid") or "")
        self.session_id = str(uuid.uuid4())
        self._password = ""
        self._totp_secret = ""
        self._groups: list[dict] = []
        self._inbox_cache: dict[str, str] = {}
        self._lock = threading.RLock()
        self.s = requests.Session()
        self._build_session()

    # ---------- 认证 / 会话 ----------
    @property
    def token_exp(self) -> int:
        return int(self.claims.get("exp") or 0)

    @property
    def token_valid(self) -> bool:
        return self.token_exp > time.time() + 60

    def _apply_auth(
        self,
        cookies: list[dict],
        token: str,
        claims: dict | None = None,
        refresh_token: str | None = None,
    ):
        self.cookies = cookies or []
        self.token = token
        if refresh_token is not None:
            self.refresh_token = refresh_token
        self.claims = claims or _decode_jwt(token)
        self.tenant = str(self.claims.get("tid") or self.tenant)
        self.puid = str(self.claims.get("puid") or self.puid)
        self._build_session()

    def _build_session(self):
        s = requests.Session()
        s.headers.update({
            "user-agent": UA,
            "accept": "*/*",
            "accept-language": "zh-CN,zh;q=0.9,en;q=0.8",
            "origin": HOST,
            "referer": HOST + "/groups/home",
            "authorization": f"Bearer {self.token}",
        })
        for c in self.cookies:
            try:
                s.cookies.set(c.get("name", ""), c.get("value", ""),
                              domain=c.get("domain", ""), path=c.get("path", "/"))
            except Exception:
                try:
                    s.cookies.set(c.get("name", ""), c.get("value", ""))
                except Exception:
                    pass
        self.s = s

    def _relogin(self):
        with self._lock:
            tenant = self.tenant or (self.email.split("@", 1)[1].strip().lower() if "@" in self.email else "organizations")
            if self.refresh_token:
                try:
                    creds = refresh_with_token(self.refresh_token, tenant=tenant)
                    self._apply_auth(self.cookies, creds["token"], creds.get("claims"), creds.get("refresh_token"))
                    self.save_cache()
                    return
                except Exception:
                    pass
            if _has_ests_cookie(self.cookies):
                try:
                    creds = refresh_with_cookies(self.email, self.cookies, tenant=tenant)
                    self._apply_auth(creds["cookies"], creds["token"], creds.get("claims"), creds.get("refresh_token"))
                    self.save_cache()
                    return
                except Exception:
                    pass
            if not self._password:
                raise OutlookApiError("登录已过期，请重新登录")
            try:
                creds = http_login(self.email, self._password, totp_secret=self._totp_secret)
            except _HttpLoginUnsupportedError as e:
                if getattr(config, "ENABLE_BROWSER_FALLBACK", True) and importlib.util.find_spec("playwright") is not None:
                    creds = asyncio.run(
                        browser_login(
                            self.email, self._password,
                            headless=config.HEADLESS, totp_secret=self._totp_secret,
                        )
                    )
                else:
                    raise OutlookApiError(f"登录已过期且自动续期失败: {e}")
            self._apply_auth(creds["cookies"], creds["token"], creds.get("claims"), creds.get("refresh_token", ""))
            self.save_cache()

    def _ensure_token(self):
        with self._lock:
            if not self.token_valid:
                self._relogin()

    def keepalive_refresh(self, min_ttl_seconds: int = 1500) -> bool:
        """静默保活续期：剩余有效期不足 min_ttl_seconds 时用 refresh_token / Cookie 刷新并落盘。"""
        with self._lock:
            if self.token_exp > time.time() + max(60, int(min_ttl_seconds)):
                return True
            tenant = self.tenant or (
                self.email.split("@", 1)[1].strip().lower() if "@" in self.email else "organizations"
            )
            if self.refresh_token:
                try:
                    creds = refresh_with_token(self.refresh_token, tenant=tenant)
                    self._apply_auth(self.cookies, creds["token"], creds.get("claims"), creds.get("refresh_token"))
                    self.save_cache()
                    return True
                except Exception:
                    pass
            if _has_ests_cookie(self.cookies):
                try:
                    creds = refresh_with_cookies(self.email, self.cookies, tenant=tenant)
                    self._apply_auth(creds["cookies"], creds["token"], creds.get("claims"), creds.get("refresh_token"))
                    self.save_cache()
                    return True
                except Exception:
                    pass
            return False

    def _request(self, method: str, url: str, **kwargs) -> requests.Response:
        timeout = kwargs.pop("timeout", 40)
        with self._lock:
            self._ensure_token()
            try:
                r = self.s.request(method, url, timeout=timeout, **kwargs)
            except requests.Timeout:
                raise OutlookApiError("请求超时，请检查网络连接")
            except requests.RequestException as e:
                raise OutlookApiError(f"网络请求失败: {e}")
            if r.status_code == 401:
                self._relogin()
                try:
                    r = self.s.request(method, url, timeout=timeout, **kwargs)
                except requests.Timeout:
                    raise OutlookApiError("请求超时，请检查网络连接")
                except requests.RequestException as e:
                    raise OutlookApiError(f"网络请求失败: {e}")
            return r

    # ---------- 缓存 ----------
    def _cache_path(self) -> str:
        safe = hashlib.sha1(self.email.lower().encode("utf-8")).hexdigest()[:16]
        return os.path.join(self.session_dir, f"{safe}.json")

    def save_cache(self):
        try:
            os.makedirs(self.session_dir, exist_ok=True)
            data = {
                "email": self.email,
                "cookies": self.cookies,
                "token": self.token,
                "refresh_token": self.refresh_token,
                "claims": self.claims,
                "saved_at": time.time(),
            }
            path = self._cache_path()
            tmp = path + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False)
            os.replace(tmp, path)
        except Exception:
            pass

    @classmethod
    def delete_cache(cls, email: str, session_dir: str | None = None) -> bool:
        target_dir = session_dir or _SESSION_DIR
        safe = hashlib.sha1(email.strip().lower().encode("utf-8")).hexdigest()[:16]
        path = os.path.join(target_dir, f"{safe}.json")
        try:
            if os.path.exists(path):
                os.remove(path)
                return True
        except Exception:
            pass
        return False

    @classmethod
    def from_cache(cls, email: str, session_dir: str | None = None, allow_refresh: bool = False):
        target_dir = session_dir or _SESSION_DIR
        safe = hashlib.sha1(email.strip().lower().encode("utf-8")).hexdigest()[:16]
        path = os.path.join(target_dir, f"{safe}.json")
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception:
            return None
        token = str(data.get("token") or "")
        refresh_token = str(data.get("refresh_token") or "")
        cookies = data.get("cookies") or []
        if not token and not refresh_token and not _has_ests_cookie(cookies):
            return None
        client = cls(
            email,
            cookies,
            token,
            data.get("claims"),
            session_dir=target_dir,
            refresh_token=refresh_token,
        )
        if client.token_valid:
            return client
        if not allow_refresh:
            return None
        tenant = client.tenant or (email.split("@", 1)[1].strip().lower() if "@" in email else "organizations")
        if client.refresh_token:
            try:
                creds = refresh_with_token(client.refresh_token, tenant=tenant)
                client._apply_auth(client.cookies, creds["token"], creds.get("claims"), creds.get("refresh_token"))
                client.save_cache()
                return client
            except Exception:
                pass
        if _has_ests_cookie(client.cookies):
            try:
                creds = refresh_with_cookies(email, client.cookies, tenant=tenant)
                client._apply_auth(creds["cookies"], creds["token"], creds.get("claims"), creds.get("refresh_token"))
                client.save_cache()
                return client
            except Exception:
                pass
        return None

    @classmethod
    def list_cached_sessions(cls, session_dir: str | None = None) -> list[dict]:
        """列出指定目录中仍然有效或可纯 HTTP 续期的缓存会话（不包含 token 或 cookies）。"""
        target_dir = session_dir or _SESSION_DIR
        now = time.time()
        items: list[dict] = []
        if not os.path.isdir(target_dir):
            return items
        for name in os.listdir(target_dir):
            if not name.endswith(".json"):
                continue
            path = os.path.join(target_dir, name)
            try:
                with open(path, "r", encoding="utf-8") as f:
                    data = json.load(f)
            except Exception:
                continue
            email = str(data.get("email") or "").strip()
            token = str(data.get("token") or "")
            refresh_token = str(data.get("refresh_token") or "")
            cookies = data.get("cookies") or []
            if not email:
                continue
            claims = data.get("claims") or (_decode_jwt(token) if token else {})
            exp = int(claims.get("exp") or 0)
            renewable = bool(refresh_token or _has_ests_cookie(cookies))
            if exp <= now + 60 and not renewable:
                continue
            items.append({
                "email": email,
                "exp": exp,
                "saved_at": float(data.get("saved_at") or 0),
                "renewable": renewable,
            })
        items.sort(key=lambda x: x["saved_at"], reverse=True)
        return items

    @classmethod
    async def login(
        cls,
        email: str,
        password: str = "",
        headless: bool = True,
        cb: ProgressCallback = None,
        session_dir: str | None = None,
        cancel_event: threading.Event | None = None,
        totp_secret: str = "",
    ) -> "OutlookGroupClient":
        _check_cancel(cancel_event)
        target_dir = session_dir or _SESSION_DIR
        cached = cls.from_cache(email, session_dir=target_dir, allow_refresh=True)
        _check_cancel(cancel_event)
        if cached is not None:
            cached._password = password or ""
            cached._totp_secret = totp_secret or ""
            _emit(cb, "  ♻️ 复用已保存的登录会话（纯 HTTP）")
            return cached
        if not password:
            raise OutlookApiError("本地会话已过期或不存在，请输入密码重新登录")
        try:
            _check_cancel(cancel_event)
            creds = http_login(
                email, password, cb=cb, cancel_event=cancel_event, totp_secret=totp_secret
            )
        except _HttpLoginUnsupportedError as e:
            _check_cancel(cancel_event)
            if getattr(config, "ENABLE_BROWSER_FALLBACK", True) and importlib.util.find_spec("playwright") is not None:
                _emit(cb, f"  ↪️ {e}，自动回退浏览器登录...")
                creds = await browser_login(
                    email, password, headless=headless, cb=cb,
                    cancel_event=cancel_event, totp_secret=totp_secret,
                )
            else:
                raise OutlookApiError(f"{e}（当前环境未启用浏览器回退）")
        _check_cancel(cancel_event)
        client = cls(
            email,
            creds["cookies"],
            creds["token"],
            creds.get("claims"),
            session_dir=target_dir,
            refresh_token=str(creds.get("refresh_token") or ""),
        )
        client._password = password
        client._totp_secret = totp_secret or ""
        _check_cancel(cancel_event)
        client.save_cache()
        return client

    # ---------- OWA service.svc ----------
    def _anchor_puid(self) -> str:
        return f"PUID:{self.puid}@{self.tenant}" if self.puid else f"PUID:@{self.tenant}"

    def _svc(self, action: str, body_obj: dict, n: int = 1,
             mailbox_anchor: str | None = None, timeout: int = 40) -> requests.Response:
        payload = {
            "__type": f"{action}JsonRequest:#Exchange",
            "Header": {
                "__type": "JsonRequestHeaders:#Exchange",
                "RequestServerVersion": "V2018_01_08",
                "TimeZoneContext": {
                    "__type": "TimeZoneContext:#Exchange",
                    "TimeZoneDefinition": {
                        "__type": "TimeZoneDefinitionType:#Exchange",
                        "Id": "Mountain Standard Time",
                    },
                },
            },
            "Body": body_obj,
        }
        headers = {
            "content-type": "application/json; charset=utf-8",
            "action": action,
            "x-owa-urlpostdata": urllib.parse.quote(json.dumps(payload, ensure_ascii=False)),
            "x-owa-actionsource": action,
            "x-owa-correlationid": str(uuid.uuid4()),
            "x-owa-sessionid": self.session_id,
            "x-owa-hosted-ux": "false",
            "x-client-version": "20261218034.01",
            "x-req-source": "Groups",
            "x-tenantid": self.tenant,
            "prefer": 'IdType="ImmutableId", exchange.behavior="IncludeThirdPartyOnlineMeetingProviders"',
            "x-anchormailbox": mailbox_anchor or self._anchor_puid(),
        }
        return self._request(
            "POST", f"{HOST}/owa/service.svc?action={action}&app=Groups&n={n}",
            headers=headers, data=b"", timeout=timeout,
        )

    # ---------- 组 ----------
    def get_groups(self, force: bool = False) -> list[dict]:
        if self._groups and not force:
            return self._groups
        r = self._svc("GetUserUnifiedGroups", {
            "__type": "GetUserUnifiedGroupsRequest:#Exchange",
            "GroupSets": ["All"],
        })
        if r.status_code != 200:
            raise OutlookApiError(f"获取组列表失败 (HTTP {r.status_code})")
        try:
            j = r.json()
        except Exception:
            raise OutlookApiError("获取组列表失败：响应不是 JSON")
        body = j.get("Body") or {}
        if body.get("ResponseClass") == "Error":
            raise OutlookApiError(f"获取组列表失败: {body.get('MessageText') or body.get('ResponseCode')}")
        groups: list[dict] = []
        seen = set()
        for gs in body.get("GroupsSets") or []:
            for g in gs.get("Groups") or []:
                if g.get("WhenSoftDeletedUtc"):
                    continue
                ext = g.get("ExternalDirectoryObjectId") or ""
                tenant = g.get("ExternalDirectoryOrganizationId") or self.tenant
                if not ext:
                    continue
                gid = f"{ext}@{tenant}"
                if gid in seen:
                    continue
                seen.add(gid)
                ap = g.get("AdditionalProperties") or {}
                groups.append({
                    "id": gid,
                    "display_name": g.get("DisplayName") or "",
                    "email": g.get("SmtpAddress") or "",
                    "member_count": ap.get("MemberCount", 0),
                    "is_owner": bool(ap.get("IsOwner")),
                })
        # 补充 Graph ownedObjects 中的 Unified 组，避免新建组因 Exchange 列表同步延迟或成员未同步而丢失
        if self.refresh_token:
            try:
                gt = self._get_graph_token()
                rg = requests.get(
                    "https://graph.microsoft.com/v1.0/me/ownedObjects/microsoft.graph.group"
                    "?$select=id,displayName,mail,groupTypes",
                    headers={"Authorization": f"Bearer {gt}", "User-Agent": UA},
                    timeout=20,
                )
                if rg.status_code == 200:
                    for item in (rg.json() or {}).get("value") or []:
                        if "Unified" not in (item.get("groupTypes") or []):
                            continue
                        obj_id = str(item.get("id") or "")
                        mail = str(item.get("mail") or "")
                        if not obj_id or not mail:
                            continue
                        gid = f"{obj_id}@{self.tenant}"
                        if gid in seen:
                            continue
                        seen.add(gid)
                        groups.append({
                            "id": gid,
                            "display_name": str(item.get("displayName") or mail),
                            "email": mail,
                            "member_count": 1,
                            "is_owner": True,
                        })
            except Exception:
                pass
        self._groups = groups
        return groups

    def validate_alias(self, alias: str, timeout: int = 15) -> dict:
        r = self._svc("ValidateUnifiedGroupProperties", {
            "__type": "ValidateUnifiedGroupPropertiesRequest:#Exchange",
            "Name": None,
            "Alias": alias,
        }, n=2, timeout=timeout)
        if r.status_code != 200:
            raise OutlookApiError(f"校验邮箱别名失败 (HTTP {r.status_code})")
        try:
            body = (r.json().get("Body") or {})
        except Exception:
            raise OutlookApiError("校验邮箱别名失败：响应不是 JSON")
        return body.get("AliasValidationResult") or {}

    def set_group_email(self, group_id: str, new_email: str) -> dict:
        g = next((x for x in self._groups if x.get("id") == group_id), None)
        if not g:
            groups = self.get_groups(force=True)
            g = next((x for x in groups if x.get("id") == group_id), None)
        if not g:
            raise OutlookApiError("找不到指定组")
        current = g.get("email") or ""
        domain = current.split("@")[-1] if "@" in current else ""
        raw = (new_email or "").strip()
        if not raw:
            raise OutlookApiError("请输入新的邮箱地址")
        if "@" in raw:
            local, dom = raw.split("@", 1)
            local = local.strip().lower()
            dom = dom.strip().lower()
            if domain and dom != domain.lower():
                raise OutlookApiError(f"邮箱域名必须为 @{domain}")
        else:
            local = raw.lower()
        if not re.fullmatch(r"[a-z0-9][a-z0-9._-]{0,63}", local):
            raise OutlookApiError("邮箱前缀格式不合法（仅支持字母、数字、. _ -，且需以字母或数字开头）")
        full = f"{local}@{domain}"
        if full.lower() == current.lower():
            return {"email": current, "unchanged": True}

        vr = self.validate_alias(local)
        if vr:
            if vr.get("IsAliasUnique") is False:
                raise OutlookApiError(f"该邮箱地址已被占用: {full}")
            if (vr.get("BannedWordsValidation") or {}).get("ContainsBannedWords"):
                raise OutlookApiError(f"地址包含不允许的词: {full}")

        r = self._request(
            "PATCH", f"{HOST}/api/beta/groups/{group_id}",
            headers={
                "content-type": "application/json",
                "prefer": 'exchange.behavior="UpdateGroup"',
                "x-anchormailbox": f"OID:{group_id}",
            },
            data=json.dumps({"EmailAddress": full}),
        )
        if r.status_code not in (200, 204):
            msg = ""
            try:
                j = r.json()
                err = j.get("error") or {}
                msg = err.get("message") or ""
                inner = ((err.get("innererror") or {}).get("message")) or ""
                if inner and not msg:
                    msg = inner
            except Exception:
                msg = (r.text or "")[:200]
            if "duplicate" in msg.lower() or "already exists" in msg.lower():
                msg = f"地址冲突（该地址已被占用或曾是旧地址）: {msg}"
            raise OutlookApiError(f"保存邮箱失败: {msg or f'HTTP {r.status_code}'}")
        try:
            updated = (r.json() or {}).get("EmailAddress") or full
        except Exception:
            updated = full
        g["email"] = updated
        return {"email": updated, "unchanged": False}

    def _get_graph_token(self) -> str:
        """使用 refresh_token 换取 Microsoft Graph access_token（含 Group.ReadWrite.All）。"""
        with self._lock:
            tenant = self.tenant or (
                self.email.split("@", 1)[1].strip().lower() if "@" in self.email else "organizations"
            )
            if not self.refresh_token and _has_ests_cookie(self.cookies):
                creds = refresh_with_cookies(self.email, self.cookies, tenant=tenant)
                self._apply_auth(creds["cookies"], creds["token"], creds.get("claims"), creds.get("refresh_token"))
                self.save_cache()
            if not self.refresh_token:
                raise OutlookApiError("缺少 refresh_token，请重新登录账号后再创建组")
            try:
                r = requests.post(
                    f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token",
                    headers={"Origin": HOST, "User-Agent": UA},
                    data={
                        "client_id": OAUTH_CLIENT_ID,
                        "scope": "https://graph.microsoft.com/Group.ReadWrite.All https://graph.microsoft.com/User.Read openid profile offline_access",
                        "refresh_token": self.refresh_token,
                        "grant_type": "refresh_token",
                    },
                    timeout=25,
                )
            except requests.RequestException as e:
                raise OutlookApiError(f"获取 Graph 令牌网络失败: {e}")
            try:
                j = r.json()
            except Exception:
                raise OutlookApiError(f"获取 Graph 令牌失败 (HTTP {r.status_code})")
            gt = str(j.get("access_token") or "")
            if not gt:
                desc = str(j.get("error_description") or j.get("error") or f"HTTP {r.status_code}")
                raise OutlookApiError(f"获取 Graph 令牌失败: {desc[:180]}")
            if j.get("refresh_token"):
                self.refresh_token = str(j["refresh_token"])
                self.save_cache()
            return gt

    def _sync_group_settings_once(
        self,
        gid: str,
        domain: str,
        email_synced: bool,
        ext_done: bool,
        sub_done: bool,
        timeout: int = 8,
    ) -> tuple[str, bool, bool, bool]:
        real_email = ""
        if not email_synced or not ext_done:
            try:
                rg = self._request(
                    "GET", f"{HOST}/api/beta/groups/{gid}",
                    headers=self._group_headers(gid),
                    timeout=timeout,
                )
                if rg.status_code == 200:
                    gj = rg.json() or {}
                    em = str(gj.get("EmailAddress") or "").strip()
                    if em:
                        real_email = em
                        if em.lower().endswith(f"@{domain}"):
                            email_synced = True
                    if gj.get("AllowExternalSenders") is True:
                        ext_done = True
            except Exception:
                pass
        if not ext_done:
            try:
                rp = self._request(
                    "PATCH", f"{HOST}/api/beta/groups/{gid}",
                    headers={
                        "content-type": "application/json",
                        "prefer": 'exchange.behavior="UpdateGroup"',
                        "x-anchormailbox": f"OID:{gid}",
                    },
                    data=json.dumps({"AllowExternalSenders": True}),
                    timeout=timeout,
                )
                if rp.status_code in (200, 204):
                    ext_done = True
            except Exception:
                pass
        if not sub_done:
            try:
                self.set_group_subscription(gid, False, timeout=timeout)
                sub_done = True
            except Exception:
                pass
        return real_email, email_synced, ext_done, sub_done

    def _sync_group_settings_bg(
        self,
        gid: str,
        domain: str,
        email_synced: bool,
        ext_done: bool,
        sub_done: bool,
    ) -> None:
        def _worker():
            em_ok, ex_ok, sb_ok = email_synced, ext_done, sub_done
            for _ in range(10):
                if em_ok and ex_ok and sb_ok:
                    break
                time.sleep(5)
                real_em, em_ok, ex_ok, sb_ok = self._sync_group_settings_once(
                    gid, domain, em_ok, ex_ok, sb_ok, timeout=12
                )
                if real_em:
                    with self._lock:
                        for grp in self._groups:
                            if grp.get("id") == gid:
                                grp["email"] = real_em
                                break

        threading.Thread(target=_worker, daemon=True).start()

    def create_group(
        self,
        alias: str = "",
        display_name: str = "",
        allow_external: bool = True,
        auto_subscribe: bool = False,
        cb: ProgressCallback = None,
    ) -> dict:
        """通过 Microsoft Graph v1.0 创建新的 Microsoft 365 组邮箱。"""
        if "@" not in self.email:
            raise OutlookApiError("无法确定邮箱域名")
        domain = self.email.split("@", 1)[1].strip().lower()
        raw = (alias or "").strip()
        if raw:
            if "@" in raw:
                local, dom = raw.split("@", 1)
                local = local.strip().lower()
                dom = dom.strip().lower()
                if dom != domain:
                    raise OutlookApiError(f"邮箱域名必须为 @{domain}")
            else:
                local = raw.lower()
            if not re.fullmatch(r"[a-z0-9][a-z0-9._-]{0,63}", local):
                raise OutlookApiError("邮箱前缀格式不合法（仅支持小写字母、数字、. _ -，且需以字母或数字开头）")
            vr = self.validate_alias(local, timeout=12)
            if vr:
                if vr.get("IsAliasUnique") is False:
                    raise OutlookApiError(f"该邮箱地址已被占用: {local}@{domain}")
                if (vr.get("BannedWordsValidation") or {}).get("ContainsBannedWords"):
                    raise OutlookApiError(f"地址包含不允许的词: {local}@{domain}")
        else:
            local = ""
            for _ in range(4):
                cand = generate_random_alias("mjustu", 10)
                try:
                    vr = self.validate_alias(cand, timeout=12)
                except Exception:
                    local = cand
                    break
                if not vr or (
                    vr.get("IsAliasUnique") is not False
                    and not (vr.get("BannedWordsValidation") or {}).get("ContainsBannedWords")
                ):
                    local = cand
                    break
            if not local:
                raise OutlookApiError("自动生成可用别名失败，请重试")

        name = (display_name or "").strip() or local
        full_email = f"{local}@{domain}"
        _emit(cb, f"  ➕ 正在创建组邮箱: {full_email}")

        graph_tok = self._get_graph_token()
        me_id = str(self.claims.get("oid") or "")
        if not me_id:
            try:
                rme = requests.get(
                    "https://graph.microsoft.com/v1.0/me?$select=id",
                    headers={"Authorization": f"Bearer {graph_tok}", "User-Agent": UA},
                    timeout=15,
                )
                if rme.status_code == 200:
                    me_id = str((rme.json() or {}).get("id") or "")
            except Exception:
                pass
        payload = {
            "displayName": name,
            "description": name,
            "groupTypes": ["Unified"],
            "mailEnabled": True,
            "mailNickname": local,
            "securityEnabled": False,
            "visibility": "Private",
        }
        if me_id:
            user_ref = f"https://graph.microsoft.com/v1.0/users/{me_id}"
            payload["owners@odata.bind"] = [user_ref]
            payload["members@odata.bind"] = [user_ref]
        try:
            r = requests.post(
                "https://graph.microsoft.com/v1.0/groups",
                headers={
                    "Authorization": f"Bearer {graph_tok}",
                    "Content-Type": "application/json",
                    "User-Agent": UA,
                },
                data=json.dumps(payload),
                timeout=30,
            )
        except requests.RequestException as e:
            raise OutlookApiError(f"创建组网络请求失败: {e}")

        if r.status_code not in (200, 201):
            msg = ""
            try:
                err = (r.json() or {}).get("error") or {}
                msg = str(err.get("message") or "")
            except Exception:
                msg = (r.text or "")[:240]
            raise OutlookApiError(f"创建组失败 (HTTP {r.status_code}): {msg or '未知错误'}")

        j = r.json() or {}
        obj_id = str(j.get("id") or "")
        if not obj_id:
            raise OutlookApiError("创建组成功但未返回组 ID，请稍后刷新组列表")
        gid = f"{obj_id}@{self.tenant}"
        created_email = str(j.get("mail") or full_email).strip()
        created_name = str(j.get("displayName") or name)

        # Exchange 初始化新组邮箱有时较慢；这里先快速同步最多 2 次（8 秒预算），
        # 未完成的部分交由后台线程继续完成，避免前端/反代超时误报“网络异常”。
        ext_done = not allow_external
        sub_done = bool(auto_subscribe)
        email_synced = created_email.lower().endswith(f"@{domain}")
        _emit(cb, "  ⏳ 正在等待组邮箱初始化并同步设置...")
        sync_deadline = time.time() + 8.0
        for attempt in range(2):
            real_em, email_synced, ext_done, sub_done = self._sync_group_settings_once(
                gid, domain, email_synced, ext_done, sub_done, timeout=8
            )
            if real_em:
                created_email = real_em
            if email_synced and ext_done and sub_done:
                break
            if attempt == 0 and time.time() < sync_deadline:
                time.sleep(1.5)
        if not created_email:
            created_email = full_email

        created = {
            "id": gid,
            "display_name": created_name,
            "email": created_email,
            "member_count": 1,
            "is_owner": True,
        }
        with self._lock:
            self._groups = [created] + [g for g in self._groups if g.get("id") != gid]

        if not (email_synced and ext_done and sub_done):
            _emit(cb, "  ℹ️ 组已创建，外部收信/副本设置正在后台继续同步")
            self._sync_group_settings_bg(gid, domain, email_synced, ext_done, sub_done)

        return created

    def delete_group(self, group_id: str) -> bool:
        """通过 Microsoft Graph v1.0 删除组（仅组所有者有权限）。"""
        obj_id = str(group_id or "").split("@", 1)[0].strip()
        if not obj_id:
            raise OutlookApiError("无效的组 ID")
        graph_tok = self._get_graph_token()
        try:
            r = requests.delete(
                f"https://graph.microsoft.com/v1.0/groups/{urllib.parse.quote(obj_id, safe='')}",
                headers={"Authorization": f"Bearer {graph_tok}", "User-Agent": UA},
                timeout=25,
            )
        except requests.RequestException as e:
            raise OutlookApiError(f"删除组网络请求失败: {e}")
        if r.status_code in (200, 202, 204, 404):
            self._groups = [g for g in self._groups if g.get("id") != group_id]
            self._inbox_cache.pop(group_id, None)
            return True
        if r.status_code == 403:
            raise OutlookApiError("没有权限删除该组（仅组所有者可删除）")
        msg = ""
        try:
            err = (r.json() or {}).get("error") or {}
            msg = str(err.get("message") or "")
        except Exception:
            msg = (r.text or "")[:200]
        raise OutlookApiError(f"删除组失败 (HTTP {r.status_code}): {msg or '未知错误'}")

    # ---------- 组邮件 ----------
    def _group_headers(self, group_id: str) -> dict:
        return {"x-anchormailbox": f"OID:{group_id}"}

    def get_group_subscription(self, group_id: str) -> dict:
        """读取当前账号对该组的「在收件箱中关注」状态。"""
        r = self._request(
            "GET", f"{HOST}/api/beta/groups/{group_id}",
            headers=self._group_headers(group_id),
        )
        if r.status_code != 200:
            raise OutlookApiError(f"读取关注状态失败 (HTTP {r.status_code}): {(r.text or '')[:200]}")
        try:
            j = r.json()
        except Exception:
            raise OutlookApiError("读取关注状态失败：响应不是 JSON")
        return {
            "is_subscribed": bool(j.get("IsSubscribedByMail")),
            "auto_subscribe_new_members": bool(j.get("AutoSubscribeNewMembers")),
        }

    def set_group_subscription(self, group_id: str, subscribed: bool, timeout: int = 20) -> dict:
        """开启或关闭主账号收件箱接收该组邮件副本。"""
        action = "SubscribeByMail" if subscribed else "UnsubscribeByMail"
        r = self._request(
            "POST", f"{HOST}/api/beta/groups/{group_id}/{action}",
            headers={
                "x-anchormailbox": f"OID:{group_id}",
                "content-type": "application/json",
            },
            data=b"{}",
            timeout=timeout,
        )
        if r.status_code not in (200, 202, 204):
            msg = ""
            try:
                err = (r.json() or {}).get("error") or {}
                msg = err.get("message") or ""
            except Exception:
                msg = (r.text or "")[:200]
            raise OutlookApiError(f"更新关注设置失败: {msg or f'HTTP {r.status_code}'}")
        return {"is_subscribed": bool(subscribed)}

    def get_inbox_id(self, group_id: str) -> str:
        if group_id in self._inbox_cache:
            return self._inbox_cache[group_id]
        r = self._request(
            "GET", f"{HOST}/api/beta/groups/{group_id}/mailfolders",
            headers=self._group_headers(group_id),
        )
        if r.status_code != 200:
            body_txt = (r.text or "")[:300]
            low = body_txt.lower()
            if r.status_code in (404, 500, 503) and any(
                k in low for k in ("mailboxnotenabled", "errornonexistentmailbox", "groupmailbox", "not found", "initializing", "provision")
            ):
                raise OutlookApiError("新创建的组邮箱正在初始化，请稍候几秒后自动刷新")
            raise OutlookApiError(f"读取组文件夹失败 (HTTP {r.status_code}): {body_txt[:200]}")
        try:
            folders = r.json().get("value") or []
        except Exception:
            raise OutlookApiError("读取组文件夹失败：响应不是 JSON")
        inbox_id = ""
        for f in folders:
            if f.get("WellKnownName") == "inbox":
                inbox_id = f.get("Id") or ""
                break
        if not inbox_id:
            for f in folders:
                if (f.get("DisplayName") or "").lower() in ("inbox", "收件箱"):
                    inbox_id = f.get("Id") or ""
                    break
        if not inbox_id:
            raise OutlookApiError("找不到组的收件箱文件夹")
        self._inbox_cache[group_id] = inbox_id
        return inbox_id

    def list_messages(self, group_id: str, top: int = 30) -> list[dict]:
        inbox_id = self.get_inbox_id(group_id)
        url = (f"{HOST}/api/beta/groups/{group_id}/mailfolders('{inbox_id}')"
               f"/messages?$top={int(top)}&$orderby=ReceivedDateTime desc")
        r = self._request("GET", url, headers=self._group_headers(group_id))
        if r.status_code != 200:
            raise OutlookApiError(f"读取收件箱失败 (HTTP {r.status_code}): {(r.text or '')[:200]}")
        try:
            return r.json().get("value") or []
        except Exception:
            raise OutlookApiError("读取收件箱失败：响应不是 JSON")

    def get_message(self, group_id: str, message_id: str) -> dict:
        mid = urllib.parse.quote(message_id, safe="")
        url = (f"{HOST}/api/beta/groups/{group_id}/messages('{mid}')"
               "?$select=Id,Subject,Body,From,ToRecipients,ReceivedDateTime,BodyPreview,WebLink")
        r = self._request("GET", url, headers=self._group_headers(group_id))
        if r.status_code != 200:
            raise OutlookApiError(f"读取邮件内容失败 (HTTP {r.status_code}): {(r.text or '')[:200]}")
        try:
            return r.json()
        except Exception:
            raise OutlookApiError("读取邮件内容失败：响应不是 JSON")

    def delete_message(self, group_id: str, message_id: str) -> bool:
        mid = urllib.parse.quote(message_id, safe="")
        url = f"{HOST}/api/beta/groups/{group_id}/messages('{mid}')"
        r = self._request("DELETE", url, headers=self._group_headers(group_id))
        if r.status_code in (200, 202, 204):
            return True
        raise OutlookApiError(f"删除邮件失败 (HTTP {r.status_code}): {(r.text or '')[:200]}")
