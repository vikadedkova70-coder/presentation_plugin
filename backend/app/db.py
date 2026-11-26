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
    content_hash  TEXT,
    size_bytes    INTEGER,
    status        TEXT NOT NULL CHECK (status IN ('pending','success','failed')),
    drive_file_id TEXT,
    drive_url     TEXT,
    folder_id     TEXT,
    root_export_id INTEGER,
    version_number INTEGER NOT NULL DEFAULT 1,
    is_active     INTEGER NOT NULL DEFAULT 0,
    uploaded_by   TEXT,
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
        cols = {row["name"] for row in c.execute("PRAGMA table_info(exports)")}
        migrations = {
            "content_hash": "TEXT",
            "folder_id": "TEXT",
            "root_export_id": "INTEGER",
            "version_number": "INTEGER NOT NULL DEFAULT 1",
            "is_active": "INTEGER NOT NULL DEFAULT 0",
            "uploaded_by": "TEXT",
        }
        for column, definition in migrations.items():
            if column not in cols:
                c.execute(f"ALTER TABLE exports ADD COLUMN {column} {definition}")
        c.execute(
            "UPDATE exports SET root_export_id=id, is_active=1 "
            "WHERE root_export_id IS NULL AND status='success'"
        )
        c.execute("CREATE INDEX IF NOT EXISTS ix_exports_content ON exports(content_hash)")
        c.execute("CREATE INDEX IF NOT EXISTS ix_exports_root_version ON exports(root_export_id,version_number)")
        c.execute(
            "CREATE UNIQUE INDEX IF NOT EXISTS ux_exports_root_version "
            "ON exports(root_export_id,version_number) WHERE root_export_id IS NOT NULL"
        )
        c.execute(
            "CREATE UNIQUE INDEX IF NOT EXISTS ux_exports_content_success "
            "ON exports(content_hash) WHERE status = 'success' AND content_hash IS NOT NULL"
        )


def find_success_by_hash(db_path: str, sha256: str) -> sqlite3.Row | None:
    with connect(db_path) as c:
        return c.execute(
            "SELECT * FROM exports WHERE sha256=? AND status='success' LIMIT 1", (sha256,)
        ).fetchone()


def find_success_duplicate(db_path: str, sha256: str, content_hash: str) -> sqlite3.Row | None:
    """Успешная загрузка с тем же файлом (sha256) ИЛИ с тем же содержимым (content_hash)."""
    with connect(db_path) as c:
        return c.execute(
            "SELECT * FROM exports WHERE status='success' AND (sha256=? OR content_hash=?)"
            " ORDER BY id LIMIT 1",
            (sha256, content_hash),
        ).fetchone()


def create_pending(
    db_path: str, *, title, description, tags, filename, sha256, size, content_hash=None,
    folder_id=None, root_export_id=None, version_number=1, uploaded_by=None
) -> int:
    with connect(db_path) as c:
        cur = c.execute(
            "INSERT INTO exports(title,description,tags,filename,sha256,content_hash,size_bytes,"
            "folder_id,root_export_id,version_number,uploaded_by,status)"
            " VALUES (?,?,?,?,?,?,?,?,?,?,?, 'pending')",
            (
                title, description, tags, filename, sha256, content_hash, size,
                folder_id, root_export_id, version_number, uploaded_by,
            ),
        )
        rec_id = cur.lastrowid
        if root_export_id is None:
            c.execute("UPDATE exports SET root_export_id=? WHERE id=?", (rec_id, rec_id))
        return rec_id


def mark_success(
    db_path: str, rec_id: int, drive_file_id: str, drive_url: str
) -> None:
    with connect(db_path) as c:
        row = c.execute("SELECT root_export_id FROM exports WHERE id=?", (rec_id,)).fetchone()
        if row is None:
            raise ValueError(f"Export {rec_id} does not exist")
        c.execute(
            "UPDATE exports SET is_active=0 WHERE root_export_id=?",
            (row["root_export_id"],),
        )
        c.execute(
            "UPDATE exports SET status='success', drive_file_id=?, drive_url=?, is_active=1 "
            "WHERE id=?",
            (drive_file_id, drive_url, rec_id),
        )


def mark_failed(db_path: str, rec_id: int, error: str) -> None:
    with connect(db_path) as c:
        c.execute("UPDATE exports SET status='failed', error=? WHERE id=?", (error[:1000], rec_id))


def get_export(db_path: str, export_id: int) -> dict | None:
    with connect(db_path) as c:
        row = c.execute("SELECT * FROM exports WHERE id=?", (export_id,)).fetchone()
        return dict(row) if row else None


def latest_version_number(db_path: str, root_export_id: int) -> int:
    with connect(db_path) as c:
        row = c.execute(
            "SELECT COALESCE(MAX(version_number),0) AS version_number "
            "FROM exports WHERE root_export_id=?",
            (root_export_id,),
        ).fetchone()
        return row["version_number"]


def list_versions(db_path: str, root_export_id: int) -> list[dict]:
    with connect(db_path) as c:
        rows = c.execute(
            "SELECT id,title,filename,sha256,content_hash,size_bytes,status,drive_file_id,"
            "drive_url,folder_id,version_number,is_active,uploaded_by,error,created_at "
            "FROM exports WHERE root_export_id=? ORDER BY version_number DESC",
            (root_export_id,),
        ).fetchall()
        return [dict(row) for row in rows]


def activate_version(db_path: str, root_export_id: int, export_id: int) -> bool:
    with connect(db_path) as c:
        exists = c.execute(
            "SELECT 1 FROM exports WHERE id=? AND root_export_id=? AND status='success'",
            (export_id, root_export_id),
        ).fetchone()
        if not exists:
            return False
        c.execute("UPDATE exports SET is_active=0 WHERE root_export_id=?", (root_export_id,))
        c.execute("UPDATE exports SET is_active=1 WHERE id=?", (export_id,))
        return True


def list_exports(
    db_path: str, limit: int = 100, offset: int = 0, status: str | None = None
) -> list[dict]:
    with connect(db_path) as c:
        query = (
            "SELECT id,title,description,tags,filename,sha256,content_hash,size_bytes,status,"
            "drive_file_id,drive_url,folder_id,root_export_id,version_number,is_active,"
            "uploaded_by,error,created_at FROM exports"
        )
        values: list[object] = []
        if status:
            query += " WHERE status=?"
            values.append(status)
        query += " ORDER BY id DESC LIMIT ? OFFSET ?"
        values.extend((limit, offset))
        rows = c.execute(query, values).fetchall()
        return [dict(r) for r in rows]
