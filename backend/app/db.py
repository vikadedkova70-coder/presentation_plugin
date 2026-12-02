"""Слой SQLite. Схему БД ведёт Team Lead (Михаил); здесь рабочая минимальная версия."""
import sqlite3
from contextlib import contextmanager
from typing import Iterator

SCHEMA = """
CREATE TABLE IF NOT EXISTS exports (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    title         TEXT NOT NULL,
    description   TEXT,
    tags          TEXT,
    filename      TEXT,
    sha256        TEXT NOT NULL,
    content_fingerprint TEXT,
    normalized_fingerprint TEXT,
    size_bytes    INTEGER,
    status        TEXT NOT NULL CHECK (status IN ('pending','success','failed')),
    presentation_id INTEGER,
    version_number INTEGER NOT NULL DEFAULT 1,
    is_active     INTEGER NOT NULL DEFAULT 1,
    retry_count   INTEGER NOT NULL DEFAULT 0,
    drive_file_id TEXT,
    drive_url     TEXT,
    error         TEXT,
    created_at    TEXT NOT NULL DEFAULT (strftime('%Y-%m-%dT%H:%M:%fZ','now'))
);
CREATE INDEX IF NOT EXISTS ix_exports_created ON exports(created_at DESC);
-- закрывает гонку: два одновременных одинаковых файла не станут оба 'success'
CREATE UNIQUE INDEX IF NOT EXISTS ux_exports_sha_success
    ON exports(sha256) WHERE status = 'success';
"""


@contextmanager
def connect(db_path: str) -> Iterator[sqlite3.Connection]:
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def init_db(db_path: str) -> None:
    with connect(db_path) as c:
        c.executescript(SCHEMA)
        c.execute("BEGIN IMMEDIATE")
        columns = {row["name"] for row in c.execute("PRAGMA table_info(exports)")}
        if "content_fingerprint" not in columns:
            c.execute("ALTER TABLE exports ADD COLUMN content_fingerprint TEXT")
        if "normalized_fingerprint" not in columns:
            c.execute("ALTER TABLE exports ADD COLUMN normalized_fingerprint TEXT")
        if "presentation_id" not in columns:
            c.execute("ALTER TABLE exports ADD COLUMN presentation_id INTEGER")
        if "version_number" not in columns:
            c.execute("ALTER TABLE exports ADD COLUMN version_number INTEGER NOT NULL DEFAULT 1")
        if "is_active" not in columns:
            c.execute("ALTER TABLE exports ADD COLUMN is_active INTEGER NOT NULL DEFAULT 1")
        if "retry_count" not in columns:
            c.execute("ALTER TABLE exports ADD COLUMN retry_count INTEGER NOT NULL DEFAULT 0")
        c.execute("UPDATE exports SET presentation_id=id WHERE presentation_id IS NULL")
        c.execute("UPDATE exports SET is_active=0 WHERE status!='success'")
        c.execute(
            "CREATE UNIQUE INDEX IF NOT EXISTS ux_exports_fingerprint_success "
            "ON exports(content_fingerprint) "
            "WHERE status='success' AND content_fingerprint IS NOT NULL"
        )
        # Несколько старых экспортов могут дать один новый отпечаток. Сохраняем их историю.
        c.execute(
            "CREATE INDEX IF NOT EXISTS ix_exports_normalized_success "
            "ON exports(normalized_fingerprint) WHERE status='success'"
        )
        c.execute(
            "CREATE UNIQUE INDEX IF NOT EXISTS ux_exports_presentation_version "
            "ON exports(presentation_id, version_number)"
        )
        c.execute(
            "CREATE INDEX IF NOT EXISTS ix_exports_presentation "
            "ON exports(presentation_id, version_number DESC)"
        )
        c.execute(
            "CREATE UNIQUE INDEX IF NOT EXISTS ux_exports_active_success "
            "ON exports(presentation_id) WHERE status='success' AND is_active=1"
        )


def find_success_by_hash(db_path: str, sha256: str) -> sqlite3.Row | None:
    with connect(db_path) as c:
        return c.execute(
            "SELECT * FROM exports WHERE sha256=? AND status='success' LIMIT 1", (sha256,)
        ).fetchone()


def find_success_by_fingerprint(db_path: str, fingerprint: str) -> sqlite3.Row | None:
    with connect(db_path) as c:
        return c.execute(
            "SELECT * FROM exports WHERE content_fingerprint=? AND status='success' LIMIT 1",
            (fingerprint,),
        ).fetchone()


def find_success_by_normalized_fingerprint(db_path: str, fingerprint: str) -> sqlite3.Row | None:
    with connect(db_path) as c:
        return c.execute(
            "SELECT * FROM exports WHERE normalized_fingerprint=? AND status='success' "
            "ORDER BY (drive_file_id IS NULL OR drive_file_id LIKE 'stub-%' OR drive_url IS NULL), id LIMIT 1",
            (fingerprint,),
        ).fetchone()


def get_export(db_path: str, export_id: int) -> dict | None:
    with connect(db_path) as c:
        row = c.execute("SELECT * FROM exports WHERE id=?", (export_id,)).fetchone()
        return dict(row) if row else None


def create_pending(
    db_path: str, *, title, description, tags, filename, sha256, content_fingerprint, size,
    presentation_id=None, normalized_fingerprint=None,
) -> int:
    with connect(db_path) as c:
        c.execute("BEGIN IMMEDIATE")
        fields = (title, description, tags, filename, sha256, content_fingerprint, normalized_fingerprint, size)
        if presentation_id is None:
            cur = c.execute(
                "INSERT INTO exports(title,description,tags,filename,sha256,content_fingerprint,"
                "normalized_fingerprint,size_bytes,status,presentation_id,version_number,is_active)"
                " VALUES (?,?,?,?,?,?,?,?, 'pending',NULL,1,0)",
                fields,
            )
            rec_id = cur.lastrowid
            c.execute("UPDATE exports SET presentation_id=? WHERE id=?", (rec_id, rec_id))
            return rec_id

        latest = c.execute(
            "SELECT COALESCE(MAX(version_number),0) FROM exports WHERE presentation_id=?",
            (presentation_id,),
        ).fetchone()[0]
        cur = c.execute(
            "INSERT INTO exports(title,description,tags,filename,sha256,content_fingerprint,"
            "normalized_fingerprint,size_bytes,status,presentation_id,version_number,is_active)"
            " VALUES (?,?,?,?,?,?,?,?, 'pending',?,?,0)",
            (*fields, presentation_id, latest + 1),
        )
        return cur.lastrowid


def prepare_retry(
    db_path: str, export_id: int, *, sha256: str, original_sha256: str,
    content_fingerprint: str, size: int, normalized_fingerprint: str | None = None,
) -> bool:
    with connect(db_path) as c:
        cur = c.execute(
            "UPDATE exports SET status='pending', sha256=?, content_fingerprint=?,"
            "normalized_fingerprint=?, size_bytes=?, error=NULL,"
            "retry_count=retry_count+1 WHERE id=? AND status='failed' "
            "AND (normalized_fingerprint=? OR content_fingerprint=? "
            "OR (content_fingerprint IS NULL AND sha256=?))",
            (
                sha256, content_fingerprint, normalized_fingerprint, size, export_id,
                normalized_fingerprint, content_fingerprint, original_sha256,
            ),
        )
        return cur.rowcount == 1


def list_versions(db_path: str, presentation_id: int) -> list[dict]:
    with connect(db_path) as c:
        rows = c.execute(
            "SELECT id,presentation_id,version_number,title,filename,status,is_active,"
            "sha256,size_bytes,drive_file_id,drive_url,error,retry_count,created_at "
            "FROM exports WHERE presentation_id=? ORDER BY version_number DESC",
            (presentation_id,),
        ).fetchall()
        versions = [dict(row) for row in rows]
        for version in versions:
            version["is_active"] = bool(version["is_active"])
        return versions


def activate_version(db_path: str, presentation_id: int, version_id: int) -> bool:
    with connect(db_path) as c:
        c.execute("BEGIN IMMEDIATE")
        target = c.execute(
            "SELECT id FROM exports WHERE id=? AND presentation_id=? AND status='success'",
            (version_id, presentation_id),
        ).fetchone()
        if target is None:
            return False
        c.execute(
            "UPDATE exports SET is_active=0 WHERE presentation_id=?",
            (presentation_id,),
        )
        c.execute("UPDATE exports SET is_active=1 WHERE id=?", (version_id,))
        return True


def list_exports(db_path: str, limit: int = 100, offset: int = 0, status: str | None = None) -> dict:
    where = " WHERE status=?" if status else ""
    params: tuple = (status, limit, offset) if status else (limit, offset)
    with connect(db_path) as c:
        total = c.execute("SELECT COUNT(*) FROM exports" + where, (status,) if status else ()).fetchone()[0]
        rows = c.execute(
            "SELECT id,title,description,tags,filename,sha256,size_bytes,status,"
            "presentation_id,version_number,is_active,retry_count,drive_url,error,created_at "
            "FROM exports" + where + " ORDER BY id DESC LIMIT ? OFFSET ?",
            params,
        ).fetchall()
        items = [dict(row) for row in rows]
        for item in items:
            item["is_active"] = bool(item["is_active"])
        return {
            "items": items,
            "total": total,
            "limit": limit,
            "offset": offset,
        }


def mark_success(db_path: str, rec_id: int, drive_file_id: str, drive_url: str) -> None:
    with connect(db_path) as c:
        row = c.execute("SELECT presentation_id FROM exports WHERE id=?", (rec_id,)).fetchone()
        if row is None:
            raise ValueError(f"Export record {rec_id} does not exist")
        c.execute(
            "UPDATE exports SET is_active=0 WHERE presentation_id=? AND id<>?",
            (row["presentation_id"], rec_id),
        )
        c.execute(
            "UPDATE exports SET status='success', drive_file_id=?, drive_url=?,"
            "is_active=1 WHERE id=?",
            (drive_file_id, drive_url, rec_id),
        )


def import_success(
    db_path: str, *, title: str, description: str, filename: str, sha256: str,
    content_fingerprint: str, normalized_fingerprint: str, size: int,
    drive_file_id: str, drive_url: str,
) -> bool:
    with connect(db_path) as c:
        c.execute("BEGIN IMMEDIATE")
        existing = c.execute(
            "SELECT id,drive_file_id,drive_url,normalized_fingerprint FROM exports WHERE status='success' "
            "AND (sha256=? OR content_fingerprint=? OR normalized_fingerprint=?) "
            "ORDER BY (sha256=?) DESC, (content_fingerprint=?) DESC, id LIMIT 1",
            (sha256, content_fingerprint, normalized_fingerprint, sha256, content_fingerprint),
        ).fetchone()
        if existing:
            if existing["normalized_fingerprint"] != normalized_fingerprint:
                c.execute(
                    "UPDATE exports SET normalized_fingerprint=? WHERE id=?",
                    (normalized_fingerprint, existing["id"]),
                )
            current_drive_id = existing["drive_file_id"]
            if not existing["drive_url"] or not current_drive_id or current_drive_id.startswith("stub-"):
                c.execute(
                    "UPDATE exports SET drive_file_id=?,drive_url=? WHERE id=?",
                    (drive_file_id, drive_url, existing["id"]),
                )
            return False
        cur = c.execute(
            "INSERT INTO exports(title,description,tags,filename,sha256,content_fingerprint,"
            "normalized_fingerprint,size_bytes,status,presentation_id,version_number,is_active,drive_file_id,drive_url) "
            "VALUES (?,?, '', ?,?,?,?,?, 'success',NULL,1,0,?,?)",
            (
                title, description, filename, sha256, content_fingerprint, normalized_fingerprint, size,
                drive_file_id, drive_url,
            ),
        )
        rec_id = cur.lastrowid
        c.execute(
            "UPDATE exports SET presentation_id=?,is_active=1 WHERE id=?",
            (rec_id, rec_id),
        )
        return True


def mark_failed(db_path: str, rec_id: int, error: str) -> None:
    with connect(db_path) as c:
        c.execute("UPDATE exports SET status='failed', error=? WHERE id=?", (error[:1000], rec_id))
