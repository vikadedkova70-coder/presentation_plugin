import hashlib
import json
import shutil
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import AsyncIterator, Protocol
from urllib.parse import quote

import anyio
import httpx
from google.auth.transport.requests import Request
from google.oauth2 import service_account
from google.oauth2.credentials import Credentials as OAuthCredentials

from .config import Settings
from .naming import title_from_filename, title_key

SCOPES = ["https://www.googleapis.com/auth/drive"]
TOKEN_URI = "https://oauth2.googleapis.com/token"
UPLOAD_URL = "https://www.googleapis.com/upload/drive/v3/files"
API_URL = "https://www.googleapis.com/drive/v3/files"
PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
FOLDER_MIME = "application/vnd.google-apps.folder"


class DriveError(Exception):
    """Любая ошибка при общении с Google Drive."""


class DriveNameConflict(DriveError):
    """Имя уже занято файлом в целевой папке."""


class DriveFileMissing(DriveError):
    """Drive вернул 404 при получении файла."""


def file_link(file_id: str) -> str:
    return f"https://drive.google.com/file/d/{file_id}/view"


class Drive(Protocol):
    async def list_presentations(self) -> list[dict]: ...

    async def file_available(self, file_id: str) -> bool: ...

    async def download(self, file_id: str, path: Path, max_bytes: int) -> int: ...

    async def trash(self, file_id: str) -> None: ...

    async def upload(
        self, path: Path, name: str, description: str, mime: str,
        app_properties: dict[str, str] | None = None,
        legacy_retry_sha256: str | None = None,
    ) -> dict: ...


class StubDrive:
    """Заглушка: ничего не отправляет. Нужна, чтобы фронтенд работал до настройки Google."""

    def __init__(self, directory: Path) -> None:
        self._directory = directory

    def _path(self, file_id: str) -> Path:
        return self._directory / hashlib.sha256(file_id.encode()).hexdigest()

    async def upload(
        self, path: Path, name: str, description: str, mime: str,
        app_properties: dict[str, str] | None = None,
        legacy_retry_sha256: str | None = None,
    ) -> dict:
        export_id = (app_properties or {}).get("backend_export_id")
        fake_id = f"stub-{export_id}" if export_id else f"stub-{path.stem}"
        destination = self._path(fake_id)
        if not destination.exists():
            tmp = None
            try:
                self._directory.mkdir(exist_ok=True, parents=True)
                with NamedTemporaryFile(dir=self._directory, delete=False) as handle:
                    tmp = Path(handle.name)
                await anyio.to_thread.run_sync(shutil.copyfile, path, tmp)
                tmp.replace(destination)
            except OSError as exc:
                raise DriveError("Не удалось записать тестовый файл") from exc
            finally:
                if tmp:
                    tmp.unlink(missing_ok=True)
        return {"id": fake_id, "name": name, "webViewLink": f"https://example.com/stub/{fake_id}"}

    async def list_presentations(self) -> list[dict]:
        return []

    async def file_available(self, file_id: str) -> bool:
        return self._path(file_id).is_file()

    async def download(self, file_id: str, path: Path, max_bytes: int) -> int:
        source = self._path(file_id)
        try:
            size = source.stat().st_size
            if size > max_bytes:
                raise DriveError("Файл превышает лимит")
            await anyio.to_thread.run_sync(shutil.copyfile, source, path)
            return size
        except FileNotFoundError as exc:
            raise DriveFileMissing("Файл заглушки недоступен") from exc
        except OSError as exc:
            raise DriveError("Не удалось прочитать тестовый файл") from exc

    async def trash(self, file_id: str) -> None:
        if not file_id.startswith("stub-"):
            raise DriveError("Для удаления файла нужно подключение к Google Drive")
        try:
            await anyio.to_thread.run_sync(lambda: self._path(file_id).unlink(missing_ok=True))
        except OSError as exc:
            raise DriveError("Не удалось удалить тестовый файл") from exc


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
        return cls(creds, s.google_drive_folder_id, s.auth_mode == "legacy" and s.google_make_public)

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

    async def _find_by_export_id(
        self, auth: dict[str, str], export_id: str, *, sha256: str | None = None,
    ) -> dict | None:
        timeout = httpx.Timeout(30.0, connect=10.0)
        query = f"appProperties has {{ key='backend_export_id' and value='{export_id}' }} and trashed=false"
        if self._folder_id:
            folder_id = self._folder_id.replace("\\", "\\\\").replace("'", "\\'")
            query += f" and '{folder_id}' in parents"
        try:
            async with httpx.AsyncClient(timeout=timeout) as client:
                response = await client.get(
                    API_URL,
                    params={
                        "q": query,
                        "supportsAllDrives": "true",
                        "includeItemsFromAllDrives": "true",
                        "fields": "files(id,name,webViewLink,sha256Checksum)",
                    },
                    headers=auth,
                )
                response.raise_for_status()
                return next(
                    (item for item in response.json().get("files", [])
                     if sha256 is None or item.get("sha256Checksum") == sha256),
                    None,
                )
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
        query = f"'{folder_id}' in parents and trashed=false and mimeType!='{FOLDER_MIME}'"
        files = []
        page_token = None
        timeout = httpx.Timeout(30.0, connect=10.0)
        try:
            async with httpx.AsyncClient(timeout=timeout) as client:
                folder_response = await client.get(
                    f"{API_URL}/{self._folder_id}",
                    params={"fields": "mimeType,trashed,driveId", "supportsAllDrives": "true"},
                    headers=auth,
                )
                folder_response.raise_for_status()
                folder = folder_response.json()
                if folder.get("mimeType") != FOLDER_MIME or folder.get("trashed"):
                    raise DriveError("GOOGLE_DRIVE_FOLDER_ID должен указывать на доступную папку")
                while True:
                    params = {
                        "q": query,
                        "pageSize": 1000,
                        "supportsAllDrives": "true",
                        "includeItemsFromAllDrives": "true",
                        "fields": (
                            "nextPageToken,incompleteSearch,files(id,name,mimeType,webViewLink,"
                            "description,sha256Checksum,appProperties)"
                        ),
                    }
                    if drive_id := folder.get("driveId"):
                        params.update(corpora="drive", driveId=drive_id)
                    if page_token:
                        params["pageToken"] = page_token
                    response = await client.get(API_URL, params=params, headers=auth)
                    response.raise_for_status()
                    result = response.json()
                    if result.get("incompleteSearch"):
                        raise DriveError("Google Drive вернул неполный список файлов")
                    for item in result.get("files", []):
                        mime = item.get("mimeType", "")
                        if mime == PPTX_MIME or (
                            not mime.startswith("application/vnd.google-apps.")
                            and item.get("name", "").lower().endswith(".pptx")
                        ):
                            files.append(item)
                    page_token = result.get("nextPageToken")
                    if not page_token:
                        return files
        except httpx.HTTPStatusError as e:
            raise DriveError(f"Drive HTTP {e.response.status_code}: {e.response.text[:300]}") from e
        except (httpx.HTTPError, ValueError) as e:
            raise DriveError(f"Drive network/protocol error: {e!r}") from e

    async def file_available(self, file_id: str) -> bool:
        auth = await self._headers()
        try:
            async with httpx.AsyncClient(timeout=10.0) as client:
                response = await client.get(
                    f"{API_URL}/{quote(file_id, safe='')}",
                    params={"fields": "trashed", "supportsAllDrives": "true"},
                    headers=auth,
                )
                if response.status_code == 404:
                    return False
                response.raise_for_status()
                return not response.json().get("trashed", False)
        except httpx.HTTPStatusError as e:
            raise DriveError(f"Drive file availability check returned HTTP {e.response.status_code}") from e
        except (httpx.HTTPError, ValueError) as e:
            raise DriveError("Не удалось проверить доступность файла в Google Drive") from e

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
                    if response.status_code == 404:
                        raise DriveFileMissing("Файл не найден в Google Drive")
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
            raise DriveError(f"Drive download HTTP {e.response.status_code}") from e
        except (httpx.HTTPError, OSError, ValueError) as e:
            raise DriveError(f"Drive download error: {e!r}") from e

    async def trash(self, file_id: str) -> None:
        auth = await self._headers()
        try:
            async with httpx.AsyncClient(timeout=15.0) as client:
                response = await client.patch(
                    f"{API_URL}/{quote(file_id, safe='')}",
                    params={"supportsAllDrives": "true", "fields": "id,trashed"},
                    headers=auth,
                    json={"trashed": True},
                )
                if response.status_code != 404:
                    response.raise_for_status()
        except httpx.HTTPError as exc:
            raise DriveError("Не удалось переместить файл в корзину Google Drive") from exc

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
        legacy_retry_sha256: str | None = None,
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
                if existing is None and legacy_retry_sha256:
                    existing = await self._find_by_export_id(
                        auth, export_id.partition(":")[0], sha256=legacy_retry_sha256,
                    )
                if existing:
                    if self._make_public:
                        await self._ensure_public(auth, existing["id"])
                    existing["webViewLink"] = existing.get("webViewLink") or file_link(existing["id"])
                    return existing
            if self._folder_id:
                key = title_key(title_from_filename(name))
                if any(
                    title_key(title_from_filename(item["name"])) == key
                    for item in await self.list_presentations() if item.get("name")
                ):
                    raise DriveNameConflict(name)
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
                info["webViewLink"] = info.get("webViewLink") or file_link(info["id"])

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
