import hashlib
import re
import secrets
import sqlite3
import zipfile
import zlib
from contextlib import asynccontextmanager
from functools import lru_cache
from pathlib import Path
from tempfile import NamedTemporaryFile
from typing import Literal

from fastapi import Depends, FastAPI, File, Form, Header, HTTPException, Query, Request, UploadFile
from fastapi.concurrency import run_in_threadpool
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel, Field

from . import db
from .config import Settings, get_settings
from .dedup import ContentTooLargeError, KeyedLock, content_fingerprint
from .drive import Drive, DriveClient, DriveError, StubDrive

PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
ALLOWED_MIME = {PPTX_MIME, "application/octet-stream"}
CHUNK = 1024 * 1024

dedup_lock = KeyedLock()
version_lock = KeyedLock()
MAX_BATCH_FILES = 10


@lru_cache
def get_drive() -> Drive:
    s = get_settings()
    return StubDrive() if s.drive_stub else DriveClient.from_settings(s)


@asynccontextmanager
async def lifespan(app: FastAPI):
    db.init_db(get_settings().db_path)
    yield


app = FastAPI(title="Slidoteka Export API", version="0.2.0", lifespan=lifespan)
app.add_middleware(
    CORSMiddleware,
    allow_origins=get_settings().origins,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["*"],
)


def _safe_name(title: str) -> str:
    name = re.sub(r'[\\/:*?"<>|\r\n\t]+', " ", title).strip()[:150] or "presentation"
    return f"{name}.pptx"


def _is_valid_pptx(path: Path) -> bool:
    if not zipfile.is_zipfile(path):
        return False
    try:
        with zipfile.ZipFile(path) as z:
            return "ppt/presentation.xml" in z.namelist()
    except zipfile.BadZipFile:
        return False


class PermissionRequest(BaseModel):
    type: Literal["anyone", "user", "group", "domain"]
    role: Literal["reader", "commenter", "writer"]
    email_address: str | None = Field(default=None, max_length=320)
    domain: str | None = Field(default=None, max_length=253)


def _require_admin(s: Settings, token: str | None) -> None:
    if not s.admin_token:
        raise HTTPException(503, "Административный API недоступен: настройте ADMIN_TOKEN")
    if not token or not secrets.compare_digest(token, s.admin_token):
        raise HTTPException(401, "Нужен заголовок X-Admin-Token")


def _drive_file_for_export(db_path: str, export_id: int) -> dict:
    record = db.get_export(db_path, export_id)
    if not record or record["status"] != "success" or not record["drive_file_id"]:
        raise HTTPException(404, "Загруженная презентация не найдена")
    return record


@app.get("/health")
def health():
    return {"status": "ok"}


@app.get("/api/exports")
def list_exports(
    limit: int = Query(default=100, ge=1, le=500),
    offset: int = Query(default=0, ge=0),
    status: Literal["pending", "success", "failed"] | None = None,
    x_admin_token: str | None = Header(default=None),
    s: Settings = Depends(get_settings),
):
    """Журнал загрузок для страницы администратора."""
    _require_admin(s, x_admin_token)
    return db.list_exports(s.db_path, limit, offset, status)


@app.get("/api/drive/folders")
async def list_drive_folders(
    x_admin_token: str | None = Header(default=None),
    s: Settings = Depends(get_settings),
    drive: Drive = Depends(get_drive),
):
    _require_admin(s, x_admin_token)
    try:
        return await drive.list_folders()
    except DriveError as e:
        raise HTTPException(502, "Не удалось получить папки Google Drive") from e


@app.post("/api/exports", status_code=201)
async def create_export(
    title: str = Form(..., min_length=1, max_length=255),
    description: str = Form("", max_length=2000),
    tags: str = Form("", max_length=500),
    folder_id: str | None = Form(None, max_length=255),
    uploaded_by: str | None = Form(None, max_length=255),
    file: UploadFile = File(...),
    s: Settings = Depends(get_settings),
    drive: Drive = Depends(get_drive),
):
    return await _process_upload(
        title, description, tags, file, s, drive, folder_id=folder_id, uploaded_by=uploaded_by
    )


@app.post("/api/exports/batch")
async def create_exports_batch(
    request: Request,
    files: list[UploadFile] = File(...),
    tags: str = Form("", max_length=500),
    folder_id: str | None = Form(None, max_length=255),
    uploaded_by: str | None = Form(None, max_length=255),
    s: Settings = Depends(get_settings),
    drive: Drive = Depends(get_drive),
):
    if not files or len(files) > MAX_BATCH_FILES:
        raise HTTPException(400, f"За один запрос можно загрузить от 1 до {MAX_BATCH_FILES} файлов")
    request_size = request.headers.get("content-length")
    if request_size and request_size.isdecimal() and int(request_size) > s.max_bytes + 256 * 1024:
        raise HTTPException(413, f"Общий размер пакета не должен превышать {s.max_upload_mb} МБ")

    total_size = 0
    for upload in files:
        if upload.size is not None:
            total_size += upload.size
        else:
            await upload.seek(0)
            while chunk := await upload.read(CHUNK):
                total_size += len(chunk)
            await upload.seek(0)
    if total_size > s.max_bytes:
        raise HTTPException(413, f"Общий размер пакета не должен превышать {s.max_upload_mb} МБ")

    results = []
    for upload in files:
        filename = upload.filename or ""
        title = Path(filename).stem[:255] or "Презентация"
        try:
            result = await _process_upload(
                title, "", tags, upload, s, drive,
                folder_id=folder_id, uploaded_by=uploaded_by,
            )
            results.append({"filename": filename, "status": "success", "result": result})
        except HTTPException as e:
            results.append({
                "filename": filename,
                "status": "failed",
                "error": {"status": e.status_code, "message": e.detail},
            })
    return {"results": results}


@app.post("/api/exports/{export_id}/versions", status_code=201)
async def create_export_version(
    export_id: int,
    title: str | None = Form(None, min_length=1, max_length=255),
    description: str | None = Form(None, max_length=2000),
    tags: str | None = Form(None, max_length=500),
    folder_id: str | None = Form(None, max_length=255),
    uploaded_by: str | None = Form(None, max_length=255),
    file: UploadFile = File(...),
    s: Settings = Depends(get_settings),
    drive: Drive = Depends(get_drive),
):
    parent = db.get_export(s.db_path, export_id)
    if not parent or parent["status"] != "success":
        raise HTTPException(404, "Исходная презентация не найдена")
    root_id = parent["root_export_id"] or parent["id"]
    async with version_lock.hold(f"root:{root_id}"):
        version_number = db.latest_version_number(s.db_path, root_id) + 1
        return await _process_upload(
            title or parent["title"],
            parent["description"] if description is None else description,
            parent["tags"] if tags is None else tags,
            file,
            s,
            drive,
            folder_id=folder_id or parent["folder_id"],
            root_export_id=root_id,
            version_number=version_number,
            uploaded_by=uploaded_by,
        )


@app.get("/api/exports/{export_id}/versions")
def get_export_versions(
    export_id: int,
    x_admin_token: str | None = Header(default=None),
    s: Settings = Depends(get_settings),
):
    _require_admin(s, x_admin_token)
    record = db.get_export(s.db_path, export_id)
    if not record:
        raise HTTPException(404, "Презентация не найдена")
    root_id = record["root_export_id"] or record["id"]
    return db.list_versions(s.db_path, root_id)


@app.post("/api/exports/{export_id}/restore/{version_id}")
def restore_export_version(
    export_id: int,
    version_id: int,
    x_admin_token: str | None = Header(default=None),
    s: Settings = Depends(get_settings),
):
    _require_admin(s, x_admin_token)
    record = db.get_export(s.db_path, export_id)
    if not record:
        raise HTTPException(404, "Презентация не найдена")
    root_id = record["root_export_id"] or record["id"]
    if not db.activate_version(s.db_path, root_id, version_id):
        raise HTTPException(404, "Версия не найдена")
    return {"active_version_id": version_id, "restored_drive_url": db.get_export(s.db_path, version_id)["drive_url"]}


@app.post("/api/exports/{export_id}/retry", status_code=201)
async def retry_export(
    export_id: int,
    file: UploadFile = File(...),
    folder_id: str | None = Form(None, max_length=255),
    uploaded_by: str | None = Form(None, max_length=255),
    s: Settings = Depends(get_settings),
    drive: Drive = Depends(get_drive),
):
    previous = db.get_export(s.db_path, export_id)
    if not previous or previous["status"] != "failed":
        raise HTTPException(409, "Повторить можно только неудачную загрузку")
    return await _process_upload(
        previous["title"],
        previous["description"] or "",
        previous["tags"] or "",
        file,
        s,
        drive,
        folder_id=folder_id or previous["folder_id"],
        uploaded_by=uploaded_by or previous["uploaded_by"],
    )


@app.get("/api/exports/{export_id}/permissions")
async def get_export_permissions(
    export_id: int,
    x_admin_token: str | None = Header(default=None),
    s: Settings = Depends(get_settings),
    drive: Drive = Depends(get_drive),
):
    _require_admin(s, x_admin_token)
    record = _drive_file_for_export(s.db_path, export_id)
    try:
        return await drive.list_permissions(record["drive_file_id"])
    except DriveError as e:
        raise HTTPException(502, "Не удалось получить разрешения Google Drive") from e


@app.post("/api/exports/{export_id}/permissions")
async def create_export_permission(
    export_id: int,
    permission: PermissionRequest,
    x_admin_token: str | None = Header(default=None),
    s: Settings = Depends(get_settings),
    drive: Drive = Depends(get_drive),
):
    _require_admin(s, x_admin_token)
    if permission.type in {"user", "group"} and not permission.email_address:
        raise HTTPException(422, "Для разрешения user/group укажите email_address")
    if permission.type == "domain" and not permission.domain:
        raise HTTPException(422, "Для разрешения domain укажите domain")
    record = _drive_file_for_export(s.db_path, export_id)
    payload = {"type": permission.type, "role": permission.role}
    if permission.email_address:
        payload["emailAddress"] = permission.email_address
    if permission.domain:
        payload["domain"] = permission.domain
    try:
        return await drive.create_permission(record["drive_file_id"], payload)
    except DriveError as e:
        raise HTTPException(502, "Не удалось изменить разрешения Google Drive") from e


@app.delete("/api/exports/{export_id}/permissions/{permission_id}", status_code=204)
async def delete_export_permission(
    export_id: int,
    permission_id: str,
    x_admin_token: str | None = Header(default=None),
    s: Settings = Depends(get_settings),
    drive: Drive = Depends(get_drive),
):
    _require_admin(s, x_admin_token)
    record = _drive_file_for_export(s.db_path, export_id)
    try:
        await drive.delete_permission(record["drive_file_id"], permission_id)
    except DriveError as e:
        raise HTTPException(502, "Не удалось удалить разрешение Google Drive") from e
    return None


async def _process_upload(
    title: str,
    description: str,
    tags: str,
    file: UploadFile,
    s: Settings,
    drive: Drive,
    *,
    folder_id: str | None = None,
    root_export_id: int | None = None,
    version_number: int = 1,
    uploaded_by: str | None = None,
):
    tmp_path: Path | None = None
    target_folder_id = folder_id or s.google_drive_folder_id
    try:
        filename = file.filename or ""
        if not title.strip():
            raise HTTPException(422, "Укажите название презентации")
        if not filename.lower().endswith(".pptx"):
            raise HTTPException(415, "Допустимы только файлы .pptx")
        if (file.content_type or "") not in ALLOWED_MIME:
            raise HTTPException(415, f"Неподдерживаемый тип: {file.content_type}")

        tags_str = ",".join(list(dict.fromkeys(t.strip() for t in tags.split(",") if t.strip()))[:20])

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
        digest = sha.hexdigest()

        if not _is_valid_pptx(tmp_path):
            raise HTTPException(400, "Файл повреждён или не является презентацией PowerPoint")

        try:
            content_hash = await run_in_threadpool(
                content_fingerprint, tmp_path, s.max_uncompressed_bytes
            )
        except ContentTooLargeError:
            raise HTTPException(400, "Содержимое файла слишком велико") from None
        except (zipfile.BadZipFile, zlib.error, EOFError, NotImplementedError, RuntimeError, OSError):
            raise HTTPException(
                400, "Файл повреждён или не является презентацией PowerPoint"
            ) from None

        async with dedup_lock.hold(content_hash):
            dup = db.find_success_duplicate(s.db_path, digest, content_hash)
            if dup:
                raise HTTPException(
                    409,
                    detail={
                        "message": "Такая презентация уже загружена",
                        "drive_url": dup["drive_url"],
                    },
                )

            try:
                rec_id = db.create_pending(
                    s.db_path, title=title, description=description, tags=tags_str,
                    filename=filename, sha256=digest, size=size, content_hash=content_hash,
                    folder_id=target_folder_id, root_export_id=root_export_id,
                    version_number=version_number, uploaded_by=uploaded_by,
                )
            except sqlite3.IntegrityError as e:
                raise HTTPException(409, "Эта версия уже создаётся") from e

            drive_description = f"{description}\n\nТеги: {tags_str}".strip()
            try:
                info = await drive.upload(
                    tmp_path, _safe_name(title), drive_description, PPTX_MIME, target_folder_id
                )
            except DriveError as e:
                db.mark_failed(s.db_path, rec_id, str(e))
                raise HTTPException(502, "Не удалось сохранить файл в Google Drive") from e

            try:
                db.mark_success(s.db_path, rec_id, info["id"], info["webViewLink"])
            except sqlite3.IntegrityError:
                db.mark_failed(s.db_path, rec_id, "duplicate (race)")
                raise HTTPException(409, "Такая презентация уже загружена")

        return {
            "id": rec_id,
            "title": title,
            "status": "success",
            "sha256": digest,
            "content_hash": content_hash,
            "drive_file_id": info["id"],
            "drive_url": info["webViewLink"],
            "root_export_id": root_export_id or rec_id,
            "version_number": version_number,
            "folder_id": target_folder_id,
        }
    finally:
        await file.close()
        if tmp_path:
            tmp_path.unlink(missing_ok=True)
