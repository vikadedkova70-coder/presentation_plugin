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


def test_old_database_is_migrated(tmp_path):
    path = str(tmp_path / "old.db")
    conn = sqlite3.connect(path)
    conn.executescript(
        """
        CREATE TABLE exports (
            id INTEGER PRIMARY KEY AUTOINCREMENT, title TEXT NOT NULL, description TEXT,
            tags TEXT, filename TEXT, sha256 TEXT NOT NULL, size_bytes INTEGER,
            status TEXT NOT NULL CHECK (status IN ('pending','success','failed')),
            drive_file_id TEXT, drive_url TEXT, error TEXT,
            created_at TEXT NOT NULL DEFAULT (strftime('%Y-%m-%dT%H:%M:%fZ','now'))
        );
        INSERT INTO exports(title,sha256,status,drive_url) VALUES ('old','h1','success','u1');
        """
    )
    conn.commit()
    conn.close()

    db.init_db(path)
    db.init_db(path)
    old = db.get_export(path, 1)
    assert old["root_export_id"] == 1
    assert old["is_active"] == 1

    rec = db.create_pending(path, title="n", description="", tags="", filename="f.pptx",
                            sha256="h2", size=1, content_hash="c1")
    db.mark_success(path, rec, "id", "url")
    assert db.find_success_duplicate(path, "zzz", "c1")["drive_url"] == "url"
    assert db.find_success_duplicate(path, "h1", "zzz")["drive_url"] == "u1"
    assert db.find_success_duplicate(path, "zzz", "zzz") is None
