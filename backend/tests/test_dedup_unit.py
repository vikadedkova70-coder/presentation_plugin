import asyncio
import io
import sqlite3
import zipfile

from app import db
from app.dedup import KeyedLock, content_fingerprint


def make_realistic_pptx(
    slide_text="A",
    core="v1",
    date_time=(2026, 1, 1, 0, 0, 0),
    compression=zipfile.ZIP_DEFLATED,
    reverse=False,
):
    parts = [
        ("[Content_Types].xml", "<Types/>"),
        ("ppt/presentation.xml", "<p/>"),
        ("ppt/slides/slide1.xml", f"<s>{slide_text}</s>"),
        ("docProps/core.xml", f"<core>{core}</core>"),
    ]
    if reverse:
        parts.reverse()
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as archive:
        for name, data in parts:
            info = zipfile.ZipInfo(name, date_time=date_time)
            info.compress_type = compression
            archive.writestr(info, data)
    return buf.getvalue()


def test_fingerprint_ignores_docprops_and_zip_metadata(tmp_path):
    a, b = tmp_path / "a.pptx", tmp_path / "b.pptx"
    a.write_bytes(make_realistic_pptx("S"))
    b.write_bytes(make_realistic_pptx("S", core="other", date_time=(2030, 1, 1, 1, 1, 2),
                                      compression=zipfile.ZIP_STORED, reverse=True))
    assert a.read_bytes() != b.read_bytes()
    assert content_fingerprint(a, 10**9) == content_fingerprint(b, 10**9)


def test_fingerprint_changes_with_slide_content(tmp_path):
    a, b = tmp_path / "a.pptx", tmp_path / "b.pptx"
    a.write_bytes(make_realistic_pptx("one"))
    b.write_bytes(make_realistic_pptx("two"))
    assert content_fingerprint(a, 10**9) != content_fingerprint(b, 10**9)


def test_keyed_lock_serializes_and_cleans_up():
    lock = KeyedLock()
    order = []

    async def worker(name):
        async with lock.hold("k"):
            order.append(f"{name}-in")
            await asyncio.sleep(0.01)
            order.append(f"{name}-out")

    async def main():
        await asyncio.gather(worker("a"), worker("b"))

    asyncio.run(main())
    assert order in (["a-in", "a-out", "b-in", "b-out"], ["b-in", "b-out", "a-in", "a-out"])
    assert lock._locks == {} and lock._users == {}


def test_init_db_migrates_existing_exports_table(tmp_path):
    path = tmp_path / "legacy.db"
    with sqlite3.connect(path) as connection:
        connection.execute(
            "CREATE TABLE exports ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT, title TEXT NOT NULL, description TEXT, "
            "tags TEXT, filename TEXT, sha256 TEXT NOT NULL, size_bytes INTEGER, "
            "status TEXT NOT NULL, drive_file_id TEXT, drive_url TEXT, error TEXT, "
            "created_at TEXT NOT NULL DEFAULT '2026-01-01T00:00:00Z')"
        )
        connection.execute(
            "INSERT INTO exports(title,sha256,status,drive_file_id,drive_url) "
            "VALUES ('legacy','old-hash','success','drive-id','https://drive.example/legacy')"
        )
        connection.execute(
            "INSERT INTO exports(title,sha256,status) VALUES ('legacy-failed','failed-hash','failed')"
        )

    db.init_db(str(path))
    record = db.get_export(str(path), 1)
    assert record["presentation_id"] == 1
    assert record["version_number"] == 1
    assert record["is_active"] == 1
    assert record["retry_count"] == 0
    assert record["content_fingerprint"] is None
    assert db.find_success_by_title(str(path), "legacy")["id"] == record["id"]
    assert db.prepare_retry(
        str(path),
        2,
        sha256="new-sha",
        original_sha256="failed-hash",
        content_fingerprint="new-fingerprint",
        size=42,
    )
    retried = db.get_export(str(path), 2)
    assert retried["status"] == "pending"
    assert retried["content_fingerprint"] == "new-fingerprint"


def test_successful_fingerprint_survives_database_reinitialization(tmp_path):
    path = str(tmp_path / "persistent.db")
    db.init_db(path)
    record_id = db.create_pending(
        path,
        title="Persistent",
        description="",
        tags="",
        filename="persistent.pptx",
        sha256="persistent-sha",
        content_fingerprint="persistent-fingerprint",
        size=42,
    )
    db.mark_success(path, record_id, "drive-id", "https://drive.example/persistent")

    db.init_db(path)

    record = db.find_success_by_fingerprint(path, "persistent-fingerprint")
    assert record is not None
    assert record["id"] == record_id
