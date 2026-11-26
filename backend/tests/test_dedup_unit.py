import asyncio
import sqlite3
import zipfile

from conftest import make_realistic_pptx

from app import db
from app.dedup import KeyedLock, content_fingerprint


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
