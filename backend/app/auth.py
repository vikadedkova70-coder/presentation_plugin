"""Google OpenID Connect for the PowerPoint task pane (authorization code + PKCE)."""
import base64
import hashlib
import logging
import secrets
import time
from typing import Literal
from urllib.parse import urlencode, urlsplit

import anyio
import httpx
import requests
from fastapi import APIRouter, Depends, Header, HTTPException, Response
from fastapi.responses import HTMLResponse, RedirectResponse
from fastapi.security import HTTPAuthorizationCredentials, HTTPBearer
from google.auth.exceptions import GoogleAuthError, TransportError
from google.auth.transport.requests import Request as GoogleRequest
from google.oauth2 import id_token
from pydantic import BaseModel, Field

from .config import Settings, get_settings
from .db import connect

router = APIRouter(prefix="/api/auth", tags=["auth"])
bearer = HTTPBearer(auto_error=False)
SESSION_IDLE_TTL = 3 * 24 * 60 * 60
LOGIN_TTL = 10 * 60
PRIVATE = {"Cache-Control": "no-store", "Referrer-Policy": "no-referrer"}


def redact_login_query(record: logging.LogRecord) -> bool:
    # Uvicorn access records contain (client, method, request_target, version, status).
    args = record.args
    if isinstance(args, tuple) and len(args) == 5 and isinstance(args[2], str):
        path, _, query = args[2].partition("?")
        if query and path in {"/api/auth/google/callback", "/api/auth/google/dialog", "/api/auth/google/open"}:
            record.args = (*args[:2], path, *args[3:])
    return True


class LoginRequest(BaseModel):
    code_challenge: str = Field(pattern=r"^[A-Za-z0-9_-]{43}$")


class ExchangeRequest(BaseModel):
    state: str = Field(pattern=r"^[A-Za-z0-9_-]{43}$")
    code: str = Field(min_length=1, max_length=4096)
    code_verifier: str = Field(pattern=r"^[A-Za-z0-9._~-]{43,128}$")


class User(BaseModel):
    sub: str
    email: str
    role: Literal["member", "admin"]


class SessionResponse(BaseModel):
    access_token: str
    token_type: Literal["Bearer"] = "Bearer"
    expires_in: int = SESSION_IDLE_TTL
    user: User


def _role(email: str, s: Settings, authoritative_email: bool) -> Literal["member", "admin"]:
    def contains(addresses: str) -> bool:
        return email in {entry.strip().casefold() for entry in addresses.split(",") if entry.strip()}

    if authoritative_email and contains(s.auth_admin_emails):
        return "admin"
    if s.auth_open_registration or (authoritative_email and contains(s.auth_member_emails)):
        return "member"
    raise HTTPException(403, "Этот Google-аккаунт не имеет доступа к библиотеке")


def _google_settings(s: Settings = Depends(get_settings)) -> Settings:
    uri = urlsplit(s.auth_redirect_uri)
    if (s.auth_mode != "google" or not s.auth_google_client_id or not s.auth_google_client_secret
            or uri.scheme != "https" or not uri.hostname or uri.path != "/api/auth/google/callback"
            or uri.query or uri.fragment):
        raise HTTPException(503, "Вход через Google не настроен")
    return s


def _digest(value: str) -> str:
    return hashlib.sha256(value.encode()).hexdigest()


@router.get("/config")
def config(response: Response, s: Settings = Depends(get_settings)):
    response.headers.update(PRIVATE)
    return {"mode": s.auth_mode}


@router.post("/google/start")
def start(body: LoginRequest, response: Response, s: Settings = Depends(_google_settings)):
    state, nonce = secrets.token_urlsafe(32), secrets.token_urlsafe(32)
    now = int(time.time())
    with connect(s.db_path) as c:
        c.execute("DELETE FROM login_attempts WHERE expires_at<=?", (now,))
        c.execute("DELETE FROM sessions WHERE expires_at<=?", (now,))
        c.execute("INSERT INTO login_attempts VALUES (?,?,?,?)",
                  (state, body.code_challenge, nonce, now + LOGIN_TTL))
    response.headers.update(PRIVATE)
    return {"state": state, "dialog_url": "/api/auth/google/open?state=" + state}


@router.get("/google/open", response_class=HTMLResponse)
def open_google():
    return HTMLResponse("""<!doctype html><html lang="ru"><meta charset="utf-8">
<title>Вход в Слайдотеку</title><p>Открываем окно Google…</p>
<script>location.replace('/api/auth/google/dialog' + location.search);</script></html>""", headers=PRIVATE)


@router.get("/google/dialog")
def dialog(state: str, s: Settings = Depends(_google_settings)):
    with connect(s.db_path) as c:
        attempt = c.execute("SELECT * FROM login_attempts WHERE state=? AND expires_at>?",
                            (state, int(time.time()))).fetchone()
    if not attempt:
        raise HTTPException(400, "Начните вход заново")
    params = urlencode({
        "client_id": s.auth_google_client_id, "redirect_uri": s.auth_redirect_uri,
        "response_type": "code", "scope": "openid email", "state": state,
        "nonce": attempt["nonce"], "code_challenge": attempt["challenge"],
        "code_challenge_method": "S256", "prompt": "select_account",
    })
    return RedirectResponse("https://accounts.google.com/o/oauth2/v2/auth?" + params, headers=PRIVATE)


@router.get("/google/callback", response_class=HTMLResponse)
def callback():
    # Only the initiating pane holds the verifier needed to redeem this code.
    return HTMLResponse("""<!doctype html><html lang="ru"><meta charset="utf-8">
<title>Вход в Слайдотеку</title><p>Завершение входа. Вернитесь в панель PowerPoint.</p>
<script>
const params = new URLSearchParams(location.search);
const result = {type: 'google-login', state: params.get('state'),
                code: params.get('code'), error: params.get('error')};
history.replaceState(null, '', location.pathname);
</script>
<script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script>
<script>Office.onReady(() => Office.context.ui.messageParent(JSON.stringify(result),
    {targetOrigin: location.origin}));</script></html>""", headers=PRIVATE)


async def _google_claims(body: ExchangeRequest, s: Settings) -> dict:
    try:
        async with httpx.AsyncClient(timeout=15) as client:
            result = await client.post("https://oauth2.googleapis.com/token", data={
                "grant_type": "authorization_code", "code": body.code, "code_verifier": body.code_verifier,
                "client_id": s.auth_google_client_id, "client_secret": s.auth_google_client_secret,
                "redirect_uri": s.auth_redirect_uri,
            })
        if result.status_code == 400 and result.json().get("error") == "invalid_grant":
            raise HTTPException(401, "Google отклонил код входа")
        result.raise_for_status()
        token = result.json()["id_token"]
        return await anyio.to_thread.run_sync(id_token.verify_oauth2_token, token, GoogleRequest(),
                                              s.auth_google_client_id)
    except (httpx.HTTPError, TransportError, requests.RequestException, KeyError) as exc:
        raise HTTPException(502, "Не удалось связаться с Google для входа") from exc
    except (ValueError, GoogleAuthError) as exc:
        raise HTTPException(401, "Не удалось подтвердить Google-аккаунт") from exc


@router.post("/session", response_model=SessionResponse)
async def exchange(body: ExchangeRequest, response: Response, s: Settings = Depends(_google_settings)):
    challenge = base64.urlsafe_b64encode(hashlib.sha256(body.code_verifier.encode()).digest()).decode().rstrip("=")
    with connect(s.db_path) as c:
        attempt = c.execute(
            "DELETE FROM login_attempts WHERE state=? AND challenge=? AND expires_at>? RETURNING nonce",
            (body.state, challenge, int(time.time())),
        ).fetchone()
    if not attempt:
        raise HTTPException(400, "Попытка входа недействительна или истекла")
    claims = await _google_claims(body, s)
    if not claims.get("sub") or claims.get("nonce") != attempt["nonce"] or claims.get("email_verified") is not True:
        raise HTTPException(401, "Google не подтвердил данные входа")
    email = str(claims.get("email") or "").strip().casefold()
    if not email:
        raise HTTPException(401, "Google не подтвердил адрес аккаунта")
    authoritative = email.endswith("@gmail.com") or bool(claims.get("hd"))
    user = User(sub=claims["sub"], email=email, role=_role(email, s, authoritative))
    token = secrets.token_urlsafe(32)
    with connect(s.db_path) as c:
        c.execute("INSERT INTO sessions(token_hash,subject,email,expires_at,authoritative_email) VALUES (?,?,?,?,?)",
                  (_digest(token), user.sub, email, int(time.time()) + SESSION_IDLE_TTL, authoritative))
    response.headers.update(PRIVATE)
    return SessionResponse(access_token=token, user=user)


def require_user(credentials: HTTPAuthorizationCredentials | None = Depends(bearer),
                 s: Settings = Depends(get_settings)) -> User:
    if s.auth_mode == "google" and credentials:
        token_hash = _digest(credentials.credentials)
        now = int(time.time())
        expires_at = now + SESSION_IDLE_TTL
        with connect(s.db_path) as c:
            row = c.execute(
                "SELECT subject,email,authoritative_email,expires_at FROM sessions "
                "WHERE token_hash=? AND expires_at>?", (token_hash, now),
            ).fetchone()
            if row:
                user = User(sub=row["subject"], email=row["email"],
                            role=_role(row["email"], s, bool(row["authoritative_email"])))
                if row["expires_at"] >= expires_at:
                    return user
                updated = c.execute(
                    "UPDATE sessions SET expires_at=MAX(expires_at,?) WHERE token_hash=? AND expires_at>?",
                    (expires_at, token_hash, now),
                )
                if updated.rowcount:
                    return user
    raise HTTPException(401, "Войдите через Google", headers={"WWW-Authenticate": "Bearer"})


def require_upload(credentials: HTTPAuthorizationCredentials | None = Depends(bearer),
                   s: Settings = Depends(get_settings)) -> User | None:
    if s.auth_mode == "google":
        return require_user(credentials, s)
    return None


def require_admin(credentials: HTTPAuthorizationCredentials | None = Depends(bearer),
                  x_admin_token: str | None = Header(default=None), s: Settings = Depends(get_settings)):
    if s.auth_mode == "legacy":
        if not s.admin_token:
            raise HTTPException(503, "Административный API отключён")
        if not x_admin_token or not secrets.compare_digest(x_admin_token.encode(), s.admin_token.encode()):
            raise HTTPException(401, "Нужен заголовок X-Admin-Token")
    elif require_user(credentials, s).role != "admin":
        raise HTTPException(403, "Нужна роль администратора")


def require_history_reader(credentials: HTTPAuthorizationCredentials | None = Depends(bearer),
                           x_admin_token: str | None = Header(default=None),
                           s: Settings = Depends(get_settings)) -> User | None:
    if s.auth_mode == "legacy":
        require_admin(credentials, x_admin_token, s)
        return None
    return require_user(credentials, s)


@router.get("/me", response_model=User)
def me(response: Response, user: User = Depends(require_user)):
    response.headers.update(PRIVATE)
    return user


@router.post("/logout", status_code=204)
def logout(credentials: HTTPAuthorizationCredentials = Depends(HTTPBearer()), s: Settings = Depends(get_settings)):
    with connect(s.db_path) as c:
        c.execute("DELETE FROM sessions WHERE token_hash=?", (_digest(credentials.credentials),))
    return Response(status_code=204, headers=PRIVATE)
