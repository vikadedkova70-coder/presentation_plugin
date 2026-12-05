import io
import os
import tempfile
import zipfile
import asyncio

_dir = tempfile.mkdtemp()
os.environ["DB_PATH"] = os.path.join(_dir, "test.db")
os.environ["MAX_UPLOAD_MB"] = "1"
os.environ["MAX_UNCOMPRESSED_MB"] = "5"
os.environ["DRIVE_STUB"] = "true"
os.environ["ADMIN_TOKEN"] = "test-admin"
os.environ["AUTH_MODE"] = "legacy"

import pytest
from fastapi.testclient import TestClient

from app.drive import DriveError
from app.main import app, get_drive


class FakeDrive:
    def __init__(self):
        self.fail = False
        self.fail_after_accept = False
        self.delay = 0
        self.calls = 0
        self.folder_ids = []
        self.permissions = {}
        self.files = {}
        self.presentations = []
        self.presentation_bytes = {}
        self.unavailable_files = set()
        self.fail_availability_check = False
        self.fail_trash = set()
        self.trashed = []

    async def upload(self, path, name, description, mime, app_properties=None, legacy_retry_sha256=None):
        assert path.exists()
        export_id = (app_properties or {}).get("backend_export_id")
        if export_id in self.files:
            return self.files[export_id]
        if self.fail:
            raise DriveError("boom")
        if self.delay:
            await asyncio.sleep(self.delay)
        self.calls += 1
        info = {"id": f"id{self.calls}", "webViewLink": f"https://drive.example/{self.calls}"}
        if export_id:
            self.files[export_id] = info
        if self.fail_after_accept:
            raise DriveError("response lost after Drive accepted the file")
        return info

    async def list_presentations(self):
        return self.presentations

    async def file_available(self, file_id):
        if self.fail_availability_check:
            raise DriveError("availability check failed")
        return file_id not in self.unavailable_files

    async def download(self, file_id, path, max_bytes):
        content = self.presentation_bytes[file_id]
        if len(content) > max_bytes:
            raise DriveError("file exceeds configured limit")
        path.write_bytes(content)
        return len(content)

    async def trash(self, file_id):
        if file_id in self.fail_trash:
            raise DriveError("trash failed")
        self.unavailable_files.add(file_id)
        if file_id not in self.trashed:
            self.trashed.append(file_id)

    async def list_folders(self):
        return [{"id": "folder-1", "name": "Presentations"}]

    async def list_permissions(self, file_id):
        return list(self.permissions.get(file_id, []))

    async def create_permission(self, file_id, permission):
        item = {"id": f"permission-{len(self.permissions.get(file_id, [])) + 1}", **permission}
        self.permissions.setdefault(file_id, []).append(item)
        return item

    async def delete_permission(self, file_id, permission_id):
        self.permissions[file_id] = [
            item for item in self.permissions.get(file_id, []) if item["id"] != permission_id
        ]


@pytest.fixture()
def fake_drive():
    d = FakeDrive()
    app.dependency_overrides[get_drive] = lambda: d
    yield d
    app.dependency_overrides.clear()


@pytest.fixture()
def client(fake_drive):
    with TestClient(app) as c:
        yield c


def make_pptx(marker: str = "a", extra_bytes: int = 0) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_STORED) as z:
        z.writestr("ppt/presentation.xml", f"<p>{marker}</p>")
        if extra_bytes:
            z.writestr("ppt/media/big.bin", os.urandom(extra_bytes))
    return buf.getvalue()


def make_realistic_pptx(
    slide_text: str = "A",
    core: str = "v1",
    date_time: tuple = (2026, 1, 1, 0, 0, 0),
    compression: int = zipfile.ZIP_DEFLATED,
    reverse: bool = False,
) -> bytes:
    """Имитация того, как PowerPoint пересобирает один и тот же файл:
    меняются docProps, время записей ZIP, сжатие и порядок частей."""
    parts = [
        ("[Content_Types].xml", "<Types/>"),
        ("ppt/presentation.xml", "<p/>"),
        ("ppt/slides/slide1.xml", f"<s>{slide_text}</s>"),
        ("docProps/core.xml", f"<core>{core}</core>"),
    ]
    if reverse:
        parts.reverse()
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for name, data in parts:
            zi = zipfile.ZipInfo(name, date_time=date_time)
            zi.compress_type = compression
            z.writestr(zi, data)
    return buf.getvalue()
