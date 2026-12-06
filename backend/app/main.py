import asyncio
import hashlib
import logging
import sqlite3
import zipfile
import zlib
from collections.abc import Callable
from contextlib import asynccontextmanager, suppress
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import Annotated, Literal

from fastapi import (
    Depends,
    FastAPI,
    File,
    Form,
    HTTPException,
    Query,
    Request,
    Response,
    UploadFile,
)
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from pydantic import BaseModel

from . import auth, db
from .config import Settings, get_settings
from .dedup import (
    FINGERPRINT_VERSION,
    ContentTooLargeError,
    KeyedLock,
    content_fingerprints,
)
from .drive import (
    Drive,
    DriveClient,
    DriveError,
    DriveFileMissing,
    DriveNameConflict,
    StubDrive,
    file_link,
)
from .naming import drive_filename, title_from_filename, title_key, version_title

PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
ALLOWED_MIME = {PPTX_MIME, "application/octet-stream"}  # браузеры/Office иногда шлют octet-stream
CHUNK = 1024 * 1024
MAX_BATCH_FILES = 10
DRIVE_CHECK_INTERVAL_SECONDS = 60
_fingerprint_lock = KeyedLock()
_title_lock = KeyedLock()
_version_lock = KeyedLock()
_drive_index_lock = KeyedLock()
TITLE_CONFLICT_MESSAGE = "Презентация с таким названием уже есть. Укажите другое название."
logger = logging.getLogger("uvicorn.error").getChild("drive_sync")
ADMIN_RESPONSES = {
    401: {"description": "Требуется авторизация"},
    403: {"description": "Недостаточно прав"},
}


@dataclass(frozen=True)
class PreparedUpload:
    path: Path
    filename: str
    sha256: str
    fingerprint: str
    legacy_fingerprint: str
    size: int


class ExportResponse(BaseModel):
    id: int
    presentation_id: int
    version_number: int
    is_active: bool
    title: str
    status: Literal["success"]
    sha256: str
    drive_file_id: str
    drive_url: str


class BatchItemResponse(BaseModel):
    index: int
    filename: str
    status: Literal["success", "duplicate", "failed"]
    code: int | None = None
    error: str | None = None
    drive_url: str | None = None
    id: int | None = None
    presentation_id: int | None = None
    version_number: int | None = None
    is_active: bool | None = None
    title: str | None = None
    sha256: str | None = None
    drive_file_id: str | None = None


class BatchResponse(BaseModel):
    results: list[BatchItemResponse]
    total: int
    succeeded: int
    duplicates: int
    failed: int


class VersionResponse(BaseModel):
    id: int
    presentation_id: int
    version_number: int
    title: str
    filename: str | None
    status: Literal["pending", "success", "failed"]
    is_active: bool
    sha256: str
    size_bytes: int | None
    drive_file_id: str | None
    drive_url: str | None
    drive_unavailable_at: str | None
    error: str | None
    retry_count: int
    created_at: str


class VersionsResponse(BaseModel):
    presentation_id: int
    versions: list[VersionResponse]


class ActivateVersionResponse(BaseModel):
    presentation_id: int
    active_version_id: int
    drive_file_id: str
    drive_url: str


class HistoryItemResponse(BaseModel):
    id: int
    title: str
    description: str | None
    tags: str | None
    filename: str | None
    sha256: str
    size_bytes: int | None
    status: Literal["pending", "success", "failed"]
    presentation_id: int
    version_number: int
    is_active: bool
    retry_count: int
    drive_url: str | None
    drive_unavailable_at: str | None
    deleted_at: str | None
    error: str | None
    created_at: str


class HistoryResponse(BaseModel):
    items: list[HistoryItemResponse]
    total: int
    limit: int
    offset: int


class LibraryItem(BaseModel):
    presentation_id: int
    version_id: int
    version_number: int
    title: str
    description: str | None
    tags: list[str]
    size_bytes: int | None
    created_at: str
    can_delete: bool
    drive_unavailable_at: str | None


class LibraryResponse(BaseModel):
    items: list[LibraryItem]
    total: int
    limit: int
    offset: int


class DriveSyncResponse(BaseModel):
    total: int
    imported: int
    duplicates: int
    unavailable: int
    failed: int
    errors: list[dict[str, str]]


@lru_cache
def get_drive() -> Drive:
    s = get_settings()
    return StubDrive(Path(s.db_path).parent / "stub-files") if s.drive_stub else DriveClient.from_settings(s)


SettingsDep = Annotated[Settings, Depends(get_settings)]
DriveDep = Annotated[Drive, Depends(get_drive)]


@asynccontextmanager
async def lifespan(app: FastAPI):
    logging.getLogger("uvicorn.access").addFilter(auth.redact_login_query)
    settings = get_settings()
    db.init_db(settings.db_path)
    monitor = None
    if not settings.drive_stub and settings.google_drive_folder_id:
        logger.info("Indexing Google Drive presentations before accepting uploads")
        drive = get_drive()
        await _sync_drive(settings, drive)
        monitor = asyncio.create_task(_monitor_drive(settings, drive))
    try:
        yield
    finally:
        if monitor is not None:
            monitor.cancel()
            with suppress(asyncio.CancelledError):
                await monitor


app = FastAPI(title="Slidoteka Export API", version="0.1.0", lifespan=lifespan)
app.include_router(auth.router)
app.add_middleware(
    CORSMiddleware,
    allow_origins=get_settings().origins,  # конкретные origin, без "*"
    allow_methods=["GET", "POST", "DELETE", "OPTIONS"],
    allow_headers=["*"],
)


def _is_valid_pptx(path: Path) -> bool:
    if not zipfile.is_zipfile(path):
        return False
    try:
        with zipfile.ZipFile(path) as z:
            return "ppt/presentation.xml" in z.namelist()
    except zipfile.BadZipFile:
        return False


def _normalize_tags(tags: str) -> str:
    return ",".join(list(dict.fromkeys(t.strip() for t in tags.split(",") if t.strip()))[:20])


async def _prepare_upload(file: UploadFile, s: Settings) -> PreparedUpload:
    tmp_path: Path | None = None
    try:
        filename = file.filename or ""
        if not filename.lower().endswith(".pptx"):
            raise HTTPException(415, "Допустимы только файлы .pptx")
        if (file.content_type or "") not in ALLOWED_MIME:
            raise HTTPException(415, f"Неподдерживаемый тип: {file.content_type}")

        sha = hashlib.sha256()
        size = 0
        with NamedTemporaryFile(delete=False, suffix=".pptx") as tmp:
            tmp_path = Path(tmp.name)
            while chunk := await file.read(CHUNK):
                size += len(chunk)
                if size > s.max_bytes:
                    raise HTTPException(413, f"Файл больше {s.max_upload_mb} МБ")
                sha.update(chunk)
                tmp.write(chunk)
        if size == 0:
            raise HTTPException(400, "Пустой файл")
        if not _is_valid_pptx(tmp_path):
            raise HTTPException(400, "Файл повреждён или не является презентацией PowerPoint")

        try:
            fingerprint, legacy_fingerprint = content_fingerprints(tmp_path, s.max_bytes)
        except ContentTooLargeError as e:
            raise HTTPException(413, "Распакованный файл слишком большой") from e
        except (OSError, EOFError, zipfile.BadZipFile, RuntimeError, zlib.error) as e:
            raise HTTPException(400, "Файл повреждён или не является презентацией PowerPoint") from e

        return PreparedUpload(tmp_path, filename, sha.hexdigest(), fingerprint, legacy_fingerprint, size)
    except Exception:
        if tmp_path:
            tmp_path.unlink(missing_ok=True)
        raise
    finally:
        await file.close()


def _error_detail(error: HTTPException) -> str:
    if isinstance(error.detail, dict) and isinstance(error.detail.get("message"), str):
        return error.detail["message"]
    return str(error.detail)


def _find_duplicate(s: Settings, prepared: PreparedUpload) -> sqlite3.Row | None:
    return (
        db.find_success_by_normalized_fingerprint(s.db_path, prepared.fingerprint)
        or db.find_success_by_fingerprint(s.db_path, prepared.legacy_fingerprint)
        or db.find_success_by_hash(s.db_path, prepared.sha256)
    )


async def _find_available_export(
    s: Settings, drive: Drive, find: Callable[[], sqlite3.Row | None],
) -> sqlite3.Row | None:
    while record := find():
        file_id = record["drive_file_id"]
        if isinstance(drive, StubDrive) and file_id and not file_id.startswith("stub-"):
            return record  # A local stub cannot check an existing Google Drive record.
        try:
            if file_id and (s.drive_stub or not file_id.startswith("stub-")) and await drive.file_available(file_id):
                return record
        except DriveError as e:
            raise HTTPException(502, "Не удалось проверить существующий файл в Google Drive") from e
        db.mark_drive_unavailable(s.db_path, file_id)
    return None


def _title_conflict() -> HTTPException:
    return HTTPException(409, detail={"code": "TITLE_CONFLICT", "message": TITLE_CONFLICT_MESSAGE})


async def _store_prepared(
    prepared: PreparedUpload,
    *,
    title: str,
    description: str,
    tags: str,
    s: Settings,
    drive: Drive,
    drive_title_keys: set[str] | None = None,
    presentation_id: int | None = None,
    retry_export_id: int | None = None,
    retry_original_sha256: str | None = None,
    owner_subject: str | None = None,
) -> dict:
    key = title_key(title)
    async with _fingerprint_lock.hold(prepared.fingerprint), _title_lock.hold(key):
        if (drive_title_keys and key in drive_title_keys) or await _find_available_export(
            s, drive, lambda: db.find_success_by_title(s.db_path, key)
        ):
            raise _title_conflict()

        dup = await _find_available_export(s, drive, lambda: _find_duplicate(s, prepared))
        if dup:
            raise HTTPException(
                409,
                detail={
                    "message": "Такая презентация уже загружена",
                    "drive_url": dup["drive_url"] or file_link(dup["drive_file_id"]),
                },
            )

        if retry_export_id is None:
            rec_id = db.create_pending(
                s.db_path,
                title=title,
                description=description,
                tags=tags,
                filename=prepared.filename,
                sha256=prepared.sha256,
                content_fingerprint=prepared.legacy_fingerprint,
                normalized_fingerprint=prepared.fingerprint,
                size=prepared.size,
                presentation_id=presentation_id,
                owner_subject=owner_subject,
            )
        else:
            if retry_original_sha256 is None:
                raise ValueError("Original SHA-256 is required for a retry")
            if not db.prepare_retry(
                s.db_path,
                retry_export_id,
                sha256=prepared.sha256,
                original_sha256=retry_original_sha256,
                content_fingerprint=prepared.legacy_fingerprint,
                normalized_fingerprint=prepared.fingerprint,
                size=prepared.size,
            ):
                raise HTTPException(409, "Запись уже обрабатывается или отпечаток файла изменился")
            rec_id = retry_export_id

        try:
            info = await drive.upload(
                prepared.path,
                drive_filename(title),
                f"{description}\n\nТеги: {tags}".strip(),
                PPTX_MIME,
                app_properties={"backend_export_id": f"{rec_id}:{prepared.fingerprint}"},
                legacy_retry_sha256=retry_original_sha256,
            )
        except DriveNameConflict as e:
            db.mark_failed(s.db_path, rec_id, TITLE_CONFLICT_MESSAGE)
            raise _title_conflict() from e
        except DriveError as e:
            db.mark_failed(s.db_path, rec_id, str(e))
            raise HTTPException(502, "Не удалось сохранить файл в Google Drive") from e

        try:
            db.mark_success(s.db_path, rec_id, info["id"], info["webViewLink"])
        except sqlite3.IntegrityError as e:
            db.mark_failed(s.db_path, rec_id, "duplicate (race)")
            dup = _find_duplicate(s, prepared)
            if dup:
                raise HTTPException(
                    409,
                    detail={
                        "message": "Такая презентация уже загружена",
                        "drive_url": dup["drive_url"],
                    },
                ) from e
            raise

        record = db.get_export(s.db_path, rec_id)
        return {
            "id": rec_id,
            "presentation_id": record["presentation_id"],
            "version_number": record["version_number"],
            "is_active": bool(record["is_active"]),
            "title": title,
            "status": "success",
            "sha256": prepared.sha256,
            "drive_file_id": info["id"],
            "drive_url": info["webViewLink"],
        }


@app.get("/health")
def health():
    return {"status": "ok"}


@app.get("/api/library", response_model=LibraryResponse)
def list_library(
    *,
    q: Annotated[str, Query(max_length=255)] = "",
    tag: Annotated[str, Query(max_length=500)] = "",
    limit: Annotated[int, Query(ge=1, le=100)] = 50,
    offset: Annotated[int, Query(ge=0)] = 0,
    include_unavailable: bool = False,
    s: SettingsDep,
    user: Annotated[auth.User, Depends(auth.require_user)],
):
    return db.list_library(
        s.db_path, q, tag, limit, offset, user.sub, user.role == "admin",
        include_unavailable=include_unavailable,
    )


@app.delete("/api/library/{presentation_id}", status_code=204)
async def delete_presentation(
    presentation_id: int,
    user: Annotated[auth.User, Depends(auth.require_user)],
    s: SettingsDep,
    drive: DriveDep,
):
    async with _version_lock.hold(str(presentation_id)):
        root = db.get_export(s.db_path, presentation_id)
        if not root or root["presentation_id"] != presentation_id:
            raise HTTPException(404, "Презентация не найдена")
        if user.role != "admin" and root["owner_subject"] != user.sub:
            raise HTTPException(403, "Можно удалять только свои презентации")
        if root["deleted_at"]:
            return Response(status_code=204)
        if user.role != "admin" and db.has_shared_files(s.db_path, presentation_id):
            raise HTTPException(409, "Файл связан с другой презентацией. Обратитесь к администратору")
        files = db.files_to_trash(s.db_path, presentation_id)
        if not files:
            raise HTTPException(404, "У презентации нет загруженных файлов")
        try:
            for file_id in files[:-1]:
                await drive.trash(file_id)
                db.mark_drive_unavailable(s.db_path, file_id)
            await drive.trash(files[-1])
        except DriveError as exc:
            raise HTTPException(502, "Не удалось удалить все версии. Повторите удаление") from exc
        db.record_deletion(s.db_path, presentation_id, user.sub)
        return Response(status_code=204)


class DownloadedPresentation(FileResponse):
    async def __call__(self, scope, receive, send):
        try:
            await super().__call__(scope, receive, send)
        finally:
            Path(self.path).unlink(missing_ok=True)


@app.get("/api/library/{presentation_id}/file", dependencies=[Depends(auth.require_user)],
         response_class=FileResponse, responses={200: {"content": {PPTX_MIME: {}}}})
async def library_file(presentation_id: int, s: SettingsDep, drive: DriveDep):
    record = db.library_file(s.db_path, presentation_id)
    if not record:
        raise HTTPException(404, "В библиотеке нет доступной версии презентации")
    file_id = record["drive_file_id"]
    if isinstance(drive, StubDrive) and not file_id.startswith("stub-"):
        raise HTTPException(503, "Для открытия этого файла нужно подключение к Google Drive")
    path = None
    try:
        if not await drive.file_available(file_id):
            raise DriveFileMissing("Файл недоступен")
        with NamedTemporaryFile(delete=False, suffix=".pptx") as tmp:
            path = Path(tmp.name)
        await drive.download(file_id, path, s.max_bytes)
        response = DownloadedPresentation(path, filename=drive_filename(record["title"]),
                                          media_type=PPTX_MIME, headers={"Cache-Control": "private, no-store"})
        path = None  # Response owns the temporary file until transmission finishes.
        return response
    except DriveFileMissing as exc:
        db.mark_drive_unavailable(s.db_path, file_id)
        raise HTTPException(404, "Файл удалён или недоступен. Обновите библиотеку") from exc
    except DriveError as exc:
        raise HTTPException(502, "Не удалось получить презентацию из Google Drive") from exc
    finally:
        if path is not None:
            path.unlink(missing_ok=True)


@app.get("/api/exports", response_model=HistoryResponse, responses=ADMIN_RESPONSES)
def list_exports(
    *,
    limit: Annotated[int, Query(ge=1, le=500)] = 100,
    offset: Annotated[int, Query(ge=0)] = 0,
    status: Literal["pending", "success", "failed"] | None = None,
    available_only: bool = False,
    _admin: Annotated[None, Depends(auth.require_admin)],
    s: SettingsDep,
):
    """Журнал загрузок для страницы администратора."""
    return db.list_exports(s.db_path, limit, offset, status, available_only)


@app.post(
    "/api/exports/sync-drive",
    response_model=DriveSyncResponse,
    responses={
        **ADMIN_RESPONSES,
        502: {"description": "Не удалось получить список файлов из Google Drive"},
        503: {"description": "Google Drive или папка для импорта не настроены"},
    },
)
async def sync_drive(
    _admin: Annotated[None, Depends(auth.require_admin)],
    s: SettingsDep,
    drive: DriveDep,
):
    if s.drive_stub or not s.google_drive_folder_id:
        raise HTTPException(503, "Для синхронизации задайте Google Drive и GOOGLE_DRIVE_FOLDER_ID")
    try:
        result, _ = await _sync_drive(s, drive)
        return result
    except DriveError as e:
        logger.error("Google Drive index: unable to list folder contents")
        raise HTTPException(502, "Не удалось получить список из Google Drive") from e


async def _reconcile_drive(s: Settings, drive: Drive) -> tuple[list[dict], int, list[dict[str, str]]]:
    registered_ids = db.available_drive_ids(s.db_path)
    files = await drive.list_presentations()
    missing_ids = registered_ids - {item["id"] for item in files if item.get("id")}
    unavailable = 0
    errors = []
    for file_id in sorted(missing_ids):
        try:
            if file_id.startswith("stub-") or not await drive.file_available(file_id):
                unavailable += db.mark_drive_unavailable(s.db_path, file_id)
        except DriveError as exc:
            errors.append({"filename": file_id, "error": str(exc)})
    return files, unavailable, errors


async def _monitor_drive(s: Settings, drive: Drive) -> None:
    while True:
        await asyncio.sleep(DRIVE_CHECK_INTERVAL_SECONDS)
        try:
            await _sync_drive(s, drive, log_summary=False)
        except (DriveError, sqlite3.Error) as exc:
            logger.warning("Google Drive availability check failed: %s", exc)


async def _sync_drive(
    s: Settings, drive: Drive, *, log_summary: bool = True,
) -> tuple[DriveSyncResponse, set[str]]:
    async with _drive_index_lock.hold(s.db_path):
        return await _index_drive_folder(s, drive, log_summary=log_summary)


async def _upload_drive_titles(s: Settings, drive: Drive) -> set[str]:
    if s.drive_stub or not s.google_drive_folder_id:
        return set()
    try:
        _, titles = await _sync_drive(s, drive, log_summary=False)
        return titles
    except DriveError as e:
        raise HTTPException(502, "Не удалось проверить существующие презентации в Google Drive") from e


def _is_recoverable_upload(s: Settings, item: dict, sha256: str) -> bool:
    marker = (item.get("appProperties") or {}).get("backend_export_id", "")
    export_id, _, _ = marker.partition(":")
    if not export_id.isascii() or not export_id.isdecimal() or len(export_id) > 18:
        return False
    record = db.get_export(s.db_path, int(export_id))
    return bool(record and record["status"] in {"pending", "failed"} and not record["deleted_at"]
                and sha256 == record["sha256"])


def _inspect_drive_pptx(path: Path, size: int, max_uncompressed: int) -> tuple[str, str, str]:
    if size == 0 or not _is_valid_pptx(path):
        raise ValueError("Файл повреждён или не является презентацией PowerPoint")
    with path.open("rb") as source:
        sha256 = hashlib.file_digest(source, "sha256").hexdigest()
    fingerprint, legacy_fingerprint = content_fingerprints(path, max_uncompressed)
    return sha256, fingerprint, legacy_fingerprint


async def _index_drive_folder(
    s: Settings, drive: Drive, *, log_summary: bool,
) -> tuple[DriveSyncResponse, set[str]]:
    files, unavailable, errors = await _reconcile_drive(s, drive)
    title_keys = {title_key(title_from_filename(item["name"])) for item in files if item.get("name")}
    imported = 0
    duplicates = 0
    for item in files:
        filename = str(item.get("name") or f"{item.get('id', 'unknown')}.pptx")
        file_id = str(item.get("id") or "")
        if not file_id:
            errors.append({"filename": filename, "error": "У файла отсутствует Google Drive ID"})
            continue
        if checksum := item.get("sha256Checksum"):
            if _is_recoverable_upload(s, item, checksum):
                continue
            existing = db.find_success_by_hash(s.db_path, checksum)
            if (
                existing and existing["fingerprint_version"] == FINGERPRINT_VERSION
                and existing["normalized_fingerprint"] and existing["drive_url"]
                and existing["drive_file_id"] and not existing["drive_file_id"].startswith("stub-")
            ):
                duplicates += 1
                continue

        tmp_path = None
        try:
            with NamedTemporaryFile(delete=False, suffix=".pptx") as tmp:
                tmp_path = Path(tmp.name)
            size = await drive.download(file_id, tmp_path, s.max_bytes)
            sha256, fingerprint, legacy_fingerprint = await asyncio.to_thread(
                _inspect_drive_pptx, tmp_path, size, s.max_bytes
            )
            title = (title_from_filename(filename) or "presentation")[:255]
            drive_url = item.get("webViewLink") or file_link(file_id)
            async with _fingerprint_lock.hold(fingerprint):
                if _is_recoverable_upload(s, item, sha256):
                    continue
                if db.import_success(
                    s.db_path,
                    title=title,
                    description=str(item.get("description") or ""),
                    filename=filename,
                    sha256=sha256,
                    content_fingerprint=legacy_fingerprint,
                    normalized_fingerprint=fingerprint,
                    size=size,
                    drive_file_id=file_id,
                    drive_url=drive_url,
                ):
                    imported += 1
                else:
                    duplicates += 1
        except ContentTooLargeError:
            errors.append({"filename": filename, "error": "Распакованный файл превышает лимит"})
        except (
            DriveError,
            OSError,
            ValueError,
            EOFError,
            zipfile.BadZipFile,
            RuntimeError,
            zlib.error,
        ) as e:
            errors.append({"filename": filename, "error": str(e)})
        finally:
            if tmp_path:
                tmp_path.unlink(missing_ok=True)

    if log_summary or imported or unavailable or errors:
        logger.info(
            "Google Drive index: total=%d imported=%d duplicates=%d failed=%d unavailable=%d",
            len(files), imported, duplicates, len(errors), unavailable,
        )
    for error in errors:
        logger.warning("Google Drive index skipped %r: %s", error["filename"], error["error"])
    result = DriveSyncResponse(
        total=len(files), imported=imported, duplicates=duplicates, unavailable=unavailable,
        failed=len(errors), errors=errors,
    )
    return result, title_keys


@app.post(
    "/api/exports",
    status_code=201,
    response_model=ExportResponse,
    responses={
        400: {"description": "Пустой или повреждённый PPTX"},
        409: {"description": "Совпало содержимое или название презентации"},
        413: {"description": "Превышен лимит размера"},
        415: {"description": "Неверное расширение или MIME"},
        502: {"description": "Ошибка Google Drive"},
    },
)
async def create_export(
    request: Request,
    user: Annotated[auth.User | None, Depends(auth.require_upload)],
    *,
    title: Annotated[str, Form(min_length=1, max_length=255)],
    description: Annotated[str, Form(max_length=2000)] = "",
    tags: Annotated[str, Form(max_length=500)] = "",
    file: Annotated[UploadFile, File()],
    s: SettingsDep,
    drive: DriveDep,
):
    try:
        cl = int(request.headers.get("content-length", "0"))
    except ValueError:
        cl = 0
    if cl > s.max_bytes + 64 * 1024:
        raise HTTPException(413, f"Файл больше {s.max_upload_mb} МБ")

    prepared = await _prepare_upload(file, s)
    try:
        return await _store_prepared(
            prepared,
            title=title,
            description=description,
            tags=_normalize_tags(tags),
            s=s,
            drive=drive,
            drive_title_keys=await _upload_drive_titles(s, drive),
            owner_subject=user.sub if user else None,
        )
    finally:
        prepared.path.unlink(missing_ok=True)


@app.post(
    "/api/exports/batch",
    status_code=201,
    response_model=BatchResponse,
    responses={
        207: {
            "model": BatchResponse,
            "description": "Пакет обработан, но часть файлов завершилась ошибкой или дубликатом",
        },
        400: {"description": "Пустой пакет"},
        413: {"description": "Превышен лимит количества файлов или общего размера"},
    },
)
async def create_exports_batch(
    request: Request,
    user: Annotated[auth.User | None, Depends(auth.require_upload)],
    *,
    files: Annotated[list[UploadFile], File(default_factory=list, json_schema_extra={"default": []})],
    description: Annotated[str, Form(max_length=2000)] = "",
    tags: Annotated[str, Form(max_length=500)] = "",
    s: SettingsDep,
    drive: DriveDep,
):
    if not files:
        raise HTTPException(400, "Пакет файлов пуст")
    if len(files) > MAX_BATCH_FILES:
        raise HTTPException(413, f"За один запрос можно загрузить не более {MAX_BATCH_FILES} файлов")
    try:
        cl = int(request.headers.get("content-length", "0"))
    except ValueError:
        cl = 0
    if cl > s.max_bytes + 64 * 1024:
        raise HTTPException(413, f"Суммарный размер пакета больше {s.max_upload_mb} МБ")
    if all(file.size is not None for file in files) and sum(file.size or 0 for file in files) > s.max_bytes:
        raise HTTPException(413, f"Суммарный размер пакета больше {s.max_upload_mb} МБ")

    tags_value = _normalize_tags(tags)
    results: list[dict] = []
    prepared_items: list[tuple[int, PreparedUpload]] = []
    try:
        for index, file in enumerate(files):
            try:
                prepared = await _prepare_upload(file, s)
            except HTTPException as e:
                results.append(
                    {
                        "index": index,
                        "filename": file.filename,
                        "status": "failed",
                        "code": e.status_code,
                        "error": _error_detail(e),
                    }
                )
                continue
            prepared_items.append((index, prepared))

        if sum(item.size for _, item in prepared_items) > s.max_bytes:
            raise HTTPException(413, f"Суммарный размер пакета больше {s.max_upload_mb} МБ")

        drive_titles = await _upload_drive_titles(s, drive) if prepared_items else set()
        for index, prepared in prepared_items:
            base_name = prepared.filename.replace("\\", "/").rsplit("/", 1)[-1]
            title = (title_from_filename(base_name) or "presentation")[:255]
            try:
                result = await _store_prepared(
                    prepared,
                    title=title,
                    description=description,
                    tags=tags_value,
                    s=s,
                    drive=drive,
                    drive_title_keys=drive_titles,
                    owner_subject=user.sub if user else None,
                )
                results.append({"index": index, "filename": prepared.filename, **result})
            except HTTPException as e:
                duplicate = e.status_code == 409 and isinstance(e.detail, dict) and bool(e.detail.get("drive_url"))
                results.append(
                    {
                        "index": index,
                        "filename": prepared.filename,
                        "status": "duplicate" if duplicate else "failed",
                        "code": e.status_code,
                        "error": _error_detail(e),
                        "drive_url": e.detail.get("drive_url") if duplicate else None,
                    }
                )

        results.sort(key=lambda result: result["index"])
        succeeded = sum(result["status"] == "success" for result in results)
        duplicates = sum(result["status"] == "duplicate" for result in results)
        failed = sum(result["status"] == "failed" for result in results)
        response_code = 201 if failed == 0 and duplicates == 0 else 207
        return JSONResponse(
            status_code=response_code,
            content={
                "results": results,
                "total": len(files),
                "succeeded": succeeded,
                "duplicates": duplicates,
                "failed": failed,
            },
        )
    finally:
        for _, prepared in prepared_items:
            prepared.path.unlink(missing_ok=True)


@app.get(
    "/api/exports/{export_id}/versions",
    response_model=VersionsResponse,
    responses={**ADMIN_RESPONSES, 404: {"description": "Презентация не найдена"}},
)
def get_versions(
    export_id: int,
    reader: Annotated[auth.User | None, Depends(auth.require_history_reader)],
    s: SettingsDep,
):
    record = db.get_export(s.db_path, export_id)
    if record is None:
        raise HTTPException(404, "Презентация не найдена")
    versions = db.list_versions(s.db_path, record["presentation_id"])
    if reader and reader.role == "member":
        versions = [v for v in versions if v["status"] == "success"]
        if not versions:
            raise HTTPException(404, "Презентация не найдена")
    return {"presentation_id": record["presentation_id"], "versions": versions}


@app.post(
    "/api/exports/{export_id}/versions",
    status_code=201,
    response_model=ExportResponse,
    responses={
        **ADMIN_RESPONSES,
        404: {"description": "Презентация не найдена"},
        409: {"description": "Нет успешной исходной презентации, совпало содержимое или занято название"},
        413: {"description": "Превышен лимит размера"},
        415: {"description": "Неверное расширение или MIME"},
        502: {"description": "Ошибка Google Drive"},
    },
)
async def create_version(
    export_id: int,
    file: Annotated[UploadFile, File()],
    *,
    title: Annotated[str | None, Form(min_length=1, max_length=255)] = None,
    _admin: Annotated[None, Depends(auth.require_admin)],
    s: SettingsDep,
    drive: DriveDep,
):
    record = db.get_export(s.db_path, export_id)
    if record is None:
        raise HTTPException(404, "Презентация не найдена")
    presentation_id = record["presentation_id"]
    async with _version_lock.hold(str(presentation_id)):
        if db.get_export(s.db_path, presentation_id)["deleted_at"]:
            raise HTTPException(404, "Презентация удалена")
        versions = db.list_versions(s.db_path, presentation_id)
        successful = [version for version in versions if version["status"] == "success"]
        if not successful:
            raise HTTPException(409, "Нельзя создать версию без успешной исходной презентации")
        active = next((version for version in successful if version["is_active"]), successful[0])
        metadata = db.get_export(s.db_path, active["id"])
        prepared = await _prepare_upload(file, s)
        try:
            return await _store_prepared(
                prepared,
                title=title or version_title(versions[-1]["title"], versions[0]["version_number"] + 1),
                description=metadata["description"] or "",
                tags=metadata["tags"] or "",
                s=s,
                drive=drive,
                drive_title_keys=await _upload_drive_titles(s, drive),
                presentation_id=presentation_id,
            )
        finally:
            prepared.path.unlink(missing_ok=True)


@app.post(
    "/api/exports/{export_id}/versions/{version_id}/activate",
    response_model=ActivateVersionResponse,
    responses={
        **ADMIN_RESPONSES,
        404: {"description": "Версия не найдена в указанной презентации"},
        409: {"description": "Версия не была успешно загружена"},
    },
)
async def activate_version(
    export_id: int,
    version_id: int,
    _admin: Annotated[None, Depends(auth.require_admin)],
    s: SettingsDep,
):
    record = db.get_export(s.db_path, export_id)
    target = db.get_export(s.db_path, version_id)
    if record is None or target is None or target["presentation_id"] != record["presentation_id"]:
        raise HTTPException(404, "Версия не найдена")
    async with _version_lock.hold(str(record["presentation_id"])):
        if target["status"] != "success":
            raise HTTPException(409, "Активировать можно только успешно загруженную версию")
        if not db.activate_version(s.db_path, record["presentation_id"], version_id):
            raise HTTPException(409, "Файл версии недоступен")
    return {
        "presentation_id": record["presentation_id"],
        "active_version_id": version_id,
        "drive_file_id": target["drive_file_id"],
        "drive_url": target["drive_url"],
    }


@app.post(
    "/api/exports/{export_id}/retry",
    response_model=ExportResponse,
    responses={
        **ADMIN_RESPONSES,
        404: {"description": "Запись загрузки не найдена"},
        409: {"description": "Запись не failed или отпечаток не совпадает"},
        413: {"description": "Превышен лимит размера"},
        415: {"description": "Неверное расширение или MIME"},
        502: {"description": "Ошибка Google Drive"},
    },
)
async def retry_export(
    export_id: int,
    file: Annotated[UploadFile, File()],
    _admin: Annotated[None, Depends(auth.require_admin)],
    s: SettingsDep,
    drive: DriveDep,
):
    record = db.get_export(s.db_path, export_id)
    if record is None:
        raise HTTPException(404, "Запись загрузки не найдена")
    if record["status"] != "failed":
        raise HTTPException(409, "Повторить можно только неудачную загрузку")

    prepared = await _prepare_upload(file, s)
    try:
        same_content = (
            prepared.fingerprint == record["normalized_fingerprint"]
            or prepared.legacy_fingerprint == record["content_fingerprint"]
            or (record["content_fingerprint"] is None and prepared.sha256 == record["sha256"])
        )
        if not same_content:
            raise HTTPException(409, "Для повтора нужен файл с тем же содержимым")
        async with _version_lock.hold(str(record["presentation_id"])):
            if db.get_export(s.db_path, export_id)["deleted_at"]:
                raise HTTPException(404, "Презентация удалена")
            return await _store_prepared(
                prepared,
                title=record["title"],
                description=record["description"] or "",
                tags=record["tags"] or "",
                s=s,
                drive=drive,
                retry_export_id=export_id,
                retry_original_sha256=record["sha256"],
            )
    finally:
        prepared.path.unlink(missing_ok=True)
