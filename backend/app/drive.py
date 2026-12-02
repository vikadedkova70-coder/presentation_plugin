import json
from pathlib import Path
from typing import AsyncIterator, Protocol

import anyio
import httpx
from google.auth.transport.requests import Request
from google.oauth2 import service_account
from google.oauth2.credentials import Credentials as OAuthCredentials

from .config import Settings

SCOPES = ["https://www.googleapis.com/auth/drive"]
TOKEN_URI = "https://oauth2.googleapis.com/token"
UPLOAD_URL = "https://www.googleapis.com/upload/drive/v3/files"
API_URL = "https://www.googleapis.com/drive/v3/files"
PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"


class DriveError(Exception):
    """Любая ошибка при общении с Google Drive."""


class Drive(Protocol):
    async def list_presentations(self) -> list[dict]: ...

    async def download(self, file_id: str, path: Path, max_bytes: int) -> int: ...

    async def upload(
        self, path: Path, name: str, description: str, mime: str,
        app_properties: dict[str, str] | None = None,
    ) -> dict: ...


class StubDrive:
    """Заглушка: ничего не отправляет. Нужна, чтобы фронтенд работал до настройки Google."""

    def __init__(self) -> None:
        self._files: dict[str, dict] = {}

    async def upload(
        self, path: Path, name: str, description: str, mime: str,
        app_properties: dict[str, str] | None = None,
    ) -> dict:
        export_id = (app_properties or {}).get("backend_export_id")
        if export_id and export_id in self._files:
            return self._files[export_id]
        fake_id = f"stub-{export_id}" if export_id else f"stub-{path.stem}"
        info = {"id": fake_id, "name": name, "webViewLink": f"https://example.com/stub/{fake_id}"}
        if export_id:
            self._files[export_id] = info
        return info

    async def list_presentations(self) -> list[dict]:
        return []

    async def download(self, file_id: str, path: Path, max_bytes: int) -> int:
        raise DriveError("Google Drive is disabled")


async def _iter_file(path: Path, chunk: int = 1024 * 1024) -> AsyncIterator[bytes]:
    async with await anyio.open_file(path, "rb") as f:
        while data := await f.read(chunk):
            yield data


class DriveClient:
    def __init__(self, creds, folder_id: str | None, make_public: bool):
        self._creds = creds
        self._folder_id = folder_id
        self._make_public = make_public

    @classmethod
    def from_settings(cls, s: Settings) -> "DriveClient":
        # Вариант 1: OAuth от имени вашего Google-аккаунта (подходит для обычного Gmail)
        if s.google_oauth_refresh_token:
            if not (s.google_oauth_client_id and s.google_oauth_client_secret):
                raise DriveError("Для OAuth нужны GOOGLE_OAUTH_CLIENT_ID и GOOGLE_OAUTH_CLIENT_SECRET")
            creds = OAuthCredentials(
                token=None,
                refresh_token=s.google_oauth_refresh_token,
                client_id=s.google_oauth_client_id,
                client_secret=s.google_oauth_client_secret,
                token_uri=TOKEN_URI,
                scopes=SCOPES,
            )
        # Вариант 2: сервисный аккаунт (нужен Общий диск, т.е. Google Workspace)
        elif s.google_service_account_json:
            creds = service_account.Credentials.from_service_account_info(
                json.loads(s.google_service_account_json), scopes=SCOPES
            )
        elif s.google_service_account_file:
            creds = service_account.Credentials.from_service_account_file(
                s.google_service_account_file, scopes=SCOPES
            )
        else:
            raise DriveError("Не заданы данные доступа к Google (OAuth или сервисный аккаунт)")
        return cls(creds, s.google_drive_folder_id, s.google_make_public)

    def _token_sync(self) -> str:
        if not self._creds.valid:
            self._creds.refresh(Request())  # блокирующий вызов -> в поток
        return self._creds.token

    async def _headers(self) -> dict[str, str]:
        try:
            token = await anyio.to_thread.run_sync(self._token_sync)
            return {"Authorization": f"Bearer {token}"}
        except Exception as e:
            raise DriveError(f"Drive auth error: {e!r}") from e

    async def _find_by_export_id(self, auth: dict[str, str], export_id: str) -> dict | None:
        timeout = httpx.Timeout(30.0, connect=10.0)
        try:
            async with httpx.AsyncClient(timeout=timeout) as client:
                response = await client.get(
                    API_URL,
                    params={
                        "q": (
                            "appProperties has { key='backend_export_id' "
                            f"and value='{export_id}' }} and trashed=false"
                        ),
                        "supportsAllDrives": "true",
                        "includeItemsFromAllDrives": "true",
                        "fields": "files(id,name,webViewLink)",
                    },
                    headers=auth,
                )
                response.raise_for_status()
                files = response.json().get("files", [])
                return files[0] if files else None
        except DriveError:
            raise
        except httpx.HTTPStatusError as e:
            raise DriveError(f"Drive HTTP {e.response.status_code}: {e.response.text[:300]}") from e
        except (httpx.HTTPError, ValueError) as e:
            raise DriveError(f"Drive network/protocol error: {e!r}") from e

    async def list_presentations(self) -> list[dict]:
        if not self._folder_id:
            raise DriveError("Не задана папка GOOGLE_DRIVE_FOLDER_ID")
        auth = await self._headers()
        folder_id = self._folder_id.replace("\\", "\\\\").replace("'", "\\'")
        query = (
            f"'{folder_id}' in parents and "
            f"mimeType='{PPTX_MIME}' and trashed=false"
        )
        files = []
        page_token = None
        timeout = httpx.Timeout(30.0, connect=10.0)
        try:
            async with httpx.AsyncClient(timeout=timeout) as client:
                while True:
                    params = {
                        "q": query,
                        "pageSize": 1000,
                        "supportsAllDrives": "true",
                        "includeItemsFromAllDrives": "true",
                        "fields": (
                            "nextPageToken,files(id,name,mimeType,webViewLink,"
                            "description,size)"
                        ),
                    }
                    if page_token:
                        params["pageToken"] = page_token
                    response = await client.get(API_URL, params=params, headers=auth)
                    response.raise_for_status()
                    result = response.json()
                    files.extend(result.get("files", []))
                    page_token = result.get("nextPageToken")
                    if not page_token:
                        return files
        except httpx.HTTPStatusError as e:
            raise DriveError(f"Drive HTTP {e.response.status_code}: {e.response.text[:300]}") from e
        except (httpx.HTTPError, ValueError) as e:
            raise DriveError(f"Drive network/protocol error: {e!r}") from e

    async def download(self, file_id: str, path: Path, max_bytes: int) -> int:
        auth = await self._headers()
        timeout = httpx.Timeout(600.0, connect=10.0)
        size = 0
        try:
            async with httpx.AsyncClient(timeout=timeout) as client:
                async with client.stream(
                    "GET",
                    f"{API_URL}/{file_id}",
                    params={"alt": "media", "supportsAllDrives": "true"},
                    headers=auth,
                ) as response:
                    response.raise_for_status()
                    content_length = response.headers.get("content-length")
                    if content_length and int(content_length) > max_bytes:
                        raise DriveError(f"Файл превышает лимит {max_bytes} байт")
                    with path.open("wb") as target:
                        async for chunk in response.aiter_bytes(1024 * 1024):
                            size += len(chunk)
                            if size > max_bytes:
                                raise DriveError(f"Файл превышает лимит {max_bytes} байт")
                            target.write(chunk)
            return size
        except DriveError:
            raise
        except httpx.HTTPStatusError as e:
            raise DriveError(f"Drive HTTP {e.response.status_code}: {e.response.text[:300]}") from e
        except (httpx.HTTPError, OSError, ValueError) as e:
            raise DriveError(f"Drive download error: {e!r}") from e

    async def _ensure_public(self, auth: dict[str, str], file_id: str) -> None:
        timeout = httpx.Timeout(30.0, connect=10.0)
        try:
            async with httpx.AsyncClient(timeout=timeout) as client:
                response = await client.get(
                    f"{API_URL}/{file_id}/permissions",
                    params={
                        "supportsAllDrives": "true",
                        "fields": "permissions(type,role)",
                    },
                    headers=auth,
                )
                response.raise_for_status()
                permissions = response.json().get("permissions", [])
                if any(p.get("type") == "anyone" and p.get("role") == "reader" for p in permissions):
                    return
                response = await client.post(
                    f"{API_URL}/{file_id}/permissions",
                    params={"supportsAllDrives": "true"},
                    headers=auth,
                    json={"role": "reader", "type": "anyone"},
                )
                response.raise_for_status()
        except DriveError:
            raise
        except httpx.HTTPStatusError as e:
            raise DriveError(f"Drive HTTP {e.response.status_code}: {e.response.text[:300]}") from e
        except (httpx.HTTPError, ValueError) as e:
            raise DriveError(f"Drive network/protocol error: {e!r}") from e

    async def upload(
        self, path: Path, name: str, description: str, mime: str,
        app_properties: dict[str, str] | None = None,
    ) -> dict:
        size = path.stat().st_size
        metadata = {"name": name, "description": description}
        export_id = (app_properties or {}).get("backend_export_id")
        if app_properties:
            metadata["appProperties"] = app_properties
        if self._folder_id:
            metadata["parents"] = [self._folder_id]
        timeout = httpx.Timeout(600.0, connect=10.0)
        try:
            auth = await self._headers()
            if export_id:
                existing = await self._find_by_export_id(auth, export_id)
                if existing:
                    if self._make_public:
                        await self._ensure_public(auth, existing["id"])
                    return existing
            async with httpx.AsyncClient(timeout=timeout) as client:
                init = await client.post(
                    UPLOAD_URL,
                    params={
                        "uploadType": "resumable",
                        "supportsAllDrives": "true",
                        "fields": "id,name,webViewLink",
                    },
                    headers={
                        **auth,
                        "Content-Type": "application/json; charset=UTF-8",
                        "X-Upload-Content-Type": mime,
                        "X-Upload-Content-Length": str(size),
                    },
                    content=json.dumps(metadata),
                )
                init.raise_for_status()
                session_uri = init.headers["Location"]

                put = await client.put(
                    session_uri,
                    headers={"Content-Type": mime, "Content-Length": str(size)},
                    content=_iter_file(path),
                )
                put.raise_for_status()
                info = put.json()

                if self._make_public:
                    await self._ensure_public(auth, info["id"])
                return info
        except DriveError:
            raise
        except httpx.HTTPStatusError as e:
            raise DriveError(f"Drive HTTP {e.response.status_code}: {e.response.text[:300]}") from e
        except (httpx.HTTPError, KeyError) as e:
            raise DriveError(f"Drive network/protocol error: {e!r}") from e
        except Exception as e:  # ошибки google-auth (битый/просроченный ключ)
            raise DriveError(f"Drive auth error: {e!r}") from e
