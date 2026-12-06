"""Слой SQLite. Схему БД ведёт Team Lead (Михаил); здесь рабочая минимальная версия."""
import sqlite3
from collections.abc import Iterator
from contextlib import contextmanager

from .dedup import FINGERPRINT_VERSION
from .naming import title_key

AVAILABLE = "status='success' AND drive_unavailable_at IS NULL"

SCHEMA = """
CREATE TABLE IF NOT EXISTS exports (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    title         TEXT NOT NULL,
    title_key     TEXT,
    description   TEXT,
    tags          TEXT,
    filename      TEXT,
    sha256        TEXT NOT NULL,
    content_fingerprint TEXT,
    normalized_fingerprint TEXT,
    fingerprint_version INTEGER NOT NULL DEFAULT 1,
    size_bytes    INTEGER,
    status        TEXT NOT NULL CHECK (status IN ('pending','success','failed')),
    presentation_id INTEGER,
    owner_subject TEXT,
    deleted_at TEXT,
    deleted_by TEXT,
    version_number INTEGER NOT NULL DEFAULT 1,
    is_active     INTEGER NOT NULL DEFAULT 1,
    retry_count   INTEGER NOT NULL DEFAULT 0,
    drive_file_id TEXT,
    drive_url     TEXT,
    drive_unavailable_at TEXT,
    error         TEXT,
    created_at    TEXT NOT NULL DEFAULT (strftime('%Y-%m-%dT%H:%M:%fZ','now'))
);
CREATE INDEX IF NOT EXISTS ix_exports_created ON exports(created_at DESC);
CREATE TABLE IF NOT EXISTS login_attempts (
    state TEXT PRIMARY KEY, challenge TEXT NOT NULL, nonce TEXT NOT NULL, expires_at INTEGER NOT NULL
);
CREATE TABLE IF NOT EXISTS sessions (
    token_hash TEXT PRIMARY KEY, subject TEXT NOT NULL, email TEXT NOT NULL, expires_at INTEGER NOT NULL
);
CREATE INDEX IF NOT EXISTS ix_sessions_expiry ON sessions(expires_at);
CREATE INDEX IF NOT EXISTS ix_login_attempts_expiry ON login_attempts(expires_at);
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
        for column in ("owner_subject", "deleted_at", "deleted_by"):
            if column not in columns:
                c.execute(f"ALTER TABLE exports ADD COLUMN {column} TEXT")
        if "authoritative_email" not in {row["name"] for row in c.execute("PRAGMA table_info(sessions)")}:
            c.execute("ALTER TABLE sessions ADD COLUMN authoritative_email INTEGER NOT NULL DEFAULT 0")
        if "title_key" not in columns:
            c.execute("ALTER TABLE exports ADD COLUMN title_key TEXT")
        unindexed_titles = c.execute("SELECT id,title FROM exports WHERE title_key IS NULL").fetchall()
        c.executemany(
            "UPDATE exports SET title_key=? WHERE id=?",
            ((title_key(row["title"]), row["id"]) for row in unindexed_titles),
        )
        if "content_fingerprint" not in columns:
            c.execute("ALTER TABLE exports ADD COLUMN content_fingerprint TEXT")
        if "normalized_fingerprint" not in columns:
            c.execute("ALTER TABLE exports ADD COLUMN normalized_fingerprint TEXT")
        if "fingerprint_version" not in columns:
            c.execute("ALTER TABLE exports ADD COLUMN fingerprint_version INTEGER NOT NULL DEFAULT 1")
        if "drive_unavailable_at" not in columns:
            c.execute("ALTER TABLE exports ADD COLUMN drive_unavailable_at TEXT")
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
        c.execute("DROP INDEX IF EXISTS ux_exports_sha_success")
        c.execute("DROP INDEX IF EXISTS ux_exports_fingerprint_success")
        c.execute("DROP INDEX IF EXISTS ix_exports_normalized_success")
        c.execute(
            f"CREATE UNIQUE INDEX IF NOT EXISTS ux_exports_sha_available ON exports(sha256) WHERE {AVAILABLE}"
        )
        c.execute(
            "CREATE UNIQUE INDEX IF NOT EXISTS ux_exports_fingerprint_available "
            f"ON exports(content_fingerprint) WHERE {AVAILABLE} AND content_fingerprint IS NOT NULL"
        )
        # Несколько старых экспортов могут дать один новый отпечаток. Сохраняем их историю.
        c.execute(
            "CREATE INDEX IF NOT EXISTS ix_exports_normalized_available "
            f"ON exports(normalized_fingerprint) WHERE {AVAILABLE}"
        )
        c.execute(
            "CREATE INDEX IF NOT EXISTS ix_exports_drive_available "
            f"ON exports(drive_file_id) WHERE {AVAILABLE}"
        )
        c.execute(
            "CREATE INDEX IF NOT EXISTS ix_exports_title_available "
            f"ON exports(title_key) WHERE {AVAILABLE}"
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
            f"SELECT * FROM exports WHERE sha256=? AND {AVAILABLE} LIMIT 1", (sha256,)
        ).fetchone()


def find_success_by_fingerprint(db_path: str, fingerprint: str) -> sqlite3.Row | None:
    with connect(db_path) as c:
        return c.execute(
            f"SELECT * FROM exports WHERE content_fingerprint=? AND {AVAILABLE} LIMIT 1",
            (fingerprint,),
        ).fetchone()


def find_success_by_normalized_fingerprint(db_path: str, fingerprint: str) -> sqlite3.Row | None:
    with connect(db_path) as c:
        return c.execute(
            f"SELECT * FROM exports WHERE normalized_fingerprint=? AND fingerprint_version=? AND {AVAILABLE} "
            "ORDER BY (drive_file_id IS NULL OR drive_file_id LIKE 'stub-%' OR drive_url IS NULL), id LIMIT 1",
            (fingerprint, FINGERPRINT_VERSION),
        ).fetchone()


def find_success_by_title(db_path: str, key: str) -> sqlite3.Row | None:
    with connect(db_path) as c:
        return c.execute(
            f"SELECT * FROM exports WHERE title_key=? AND {AVAILABLE} ORDER BY id LIMIT 1",
            (key,),
        ).fetchone()


def available_drive_ids(db_path: str) -> set[str]:
    with connect(db_path) as c:
        return {row[0] for row in c.execute(
            f"SELECT DISTINCT drive_file_id FROM exports WHERE {AVAILABLE} AND drive_file_id IS NOT NULL"
        )}


def _activate_latest_if_missing(c: sqlite3.Connection, presentation_id: int) -> None:
    c.execute(
        "UPDATE exports SET is_active=1 WHERE id=("
        f"SELECT id FROM exports WHERE presentation_id=? AND {AVAILABLE} ORDER BY version_number DESC LIMIT 1"
        f") AND NOT EXISTS (SELECT 1 FROM exports WHERE presentation_id=? AND {AVAILABLE} AND is_active=1)",
        (presentation_id, presentation_id),
    )


def mark_drive_unavailable(db_path: str, file_id: str | None) -> int:
    with connect(db_path) as c:
        c.execute("BEGIN IMMEDIATE")
        affected = c.execute(
            f"SELECT DISTINCT presentation_id FROM exports WHERE drive_file_id IS ? AND {AVAILABLE} AND is_active=1",
            (file_id,),
        ).fetchall()
        result = c.execute(
            "UPDATE exports SET drive_unavailable_at=strftime('%Y-%m-%dT%H:%M:%fZ','now'), is_active=0 "
            f"WHERE drive_file_id IS ? AND {AVAILABLE}",
            (file_id,),
        )
        for row in affected:
            _activate_latest_if_missing(c, row["presentation_id"])
        return result.rowcount


def get_export(db_path: str, export_id: int) -> dict | None:
    with connect(db_path) as c:
        row = c.execute("SELECT * FROM exports WHERE id=?", (export_id,)).fetchone()
        return dict(row) if row else None


LIBRARY_ACTIVE = f"{AVAILABLE} AND is_active=1 AND drive_file_id IS NOT NULL"


def library_file(db_path: str, presentation_id: int) -> sqlite3.Row | None:
    with connect(db_path) as c:
        return c.execute(
            f"SELECT title,drive_file_id FROM exports WHERE presentation_id=? AND {LIBRARY_ACTIVE}",
            (presentation_id,),
        ).fetchone()


def list_library(
    db_path: str, q: str, tag: str, limit: int, offset: int, subject: str, admin: bool,
    *, include_unavailable: bool = False,
) -> dict:
    catalog = ""
    where = f" FROM exports AS entry WHERE {LIBRARY_ACTIVE}"
    if include_unavailable:
        catalog = (
            "WITH ranked AS (SELECT *, ROW_NUMBER() OVER (PARTITION BY presentation_id "
            "ORDER BY (drive_unavailable_at IS NULL) DESC, version_number DESC) AS position "
            "FROM exports WHERE drive_file_id IS NOT NULL AND deleted_at IS NULL AND "
            f"(({LIBRARY_ACTIVE}) OR (status='success' AND drive_unavailable_at IS NOT NULL))) "
        )
        where = " FROM ranked AS entry WHERE position=1"
    params = []
    if q.strip():
        where += " AND (instr(fold(title), ?) OR instr(fold(description), ?))"
        params.extend([q.strip().casefold()] * 2)
    if tag.strip():
        where += " AND has_tag(tags, ?)"
        params.append(tag.strip().casefold())
    with connect(db_path) as c:
        c.create_function("fold", 1, lambda value: (value or "").casefold())
        c.create_function("has_tag", 2, lambda value, key: any(
            entry.strip().casefold() == key for entry in (value or "").split(",")
        ))
        c.execute("BEGIN")
        total = c.execute(catalog + "SELECT COUNT(*)" + where, params).fetchone()[0]
        rows = c.execute(
            catalog + "SELECT presentation_id,id AS version_id,version_number,title,description,tags,"
            "size_bytes,created_at,drive_unavailable_at,"
            "(? OR EXISTS(SELECT 1 FROM exports AS root WHERE root.id=entry.presentation_id AND root.owner_subject=?))"
            " AS can_delete" + where + " ORDER BY created_at DESC,id DESC LIMIT ? OFFSET ?",
            (admin, subject, *params, limit, offset)
        )
        items = []
        for row in rows:
            item = dict(row)
            item["tags"] = [t.strip() for t in (item["tags"] or "").split(",") if t.strip()]
            items.append(item)
        return {"items": items, "total": total, "limit": limit, "offset": offset}


def create_pending(
    db_path: str, *, title, description, tags, filename, sha256, content_fingerprint, size,
    presentation_id=None, normalized_fingerprint=None,
    owner_subject=None,
) -> int:
    with connect(db_path) as c:
        c.execute("BEGIN IMMEDIATE")
        fields = (
            title, title_key(title), description, tags, filename, sha256, content_fingerprint,
            normalized_fingerprint, FINGERPRINT_VERSION, size,
        )
        if presentation_id is None:
            cur = c.execute(
                "INSERT INTO exports(title,title_key,description,tags,filename,sha256,content_fingerprint,"
                "normalized_fingerprint,fingerprint_version,size_bytes,status,presentation_id,version_number,is_active,"
                "owner_subject) VALUES (?,?,?,?,?,?,?,?,?,?, 'pending',NULL,1,0,?)",
                (*fields, owner_subject),
            )
            rec_id = cur.lastrowid
            c.execute("UPDATE exports SET presentation_id=? WHERE id=?", (rec_id, rec_id))
            return rec_id

        latest = c.execute(
            "SELECT COALESCE(MAX(version_number),0) FROM exports WHERE presentation_id=?",
            (presentation_id,),
        ).fetchone()[0]
        cur = c.execute(
            "INSERT INTO exports(title,title_key,description,tags,filename,sha256,content_fingerprint,"
            "normalized_fingerprint,fingerprint_version,size_bytes,status,presentation_id,version_number,is_active)"
            " VALUES (?,?,?,?,?,?,?,?,?,?, 'pending',?,?,0)",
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
            "normalized_fingerprint=?, fingerprint_version=?, size_bytes=?, error=NULL,"
            "retry_count=retry_count+1 WHERE id=? AND status='failed' "
            "AND (normalized_fingerprint=? OR content_fingerprint=? "
            "OR (content_fingerprint IS NULL AND sha256=?))",
            (
                sha256, content_fingerprint, normalized_fingerprint, FINGERPRINT_VERSION, size, export_id,
                normalized_fingerprint, content_fingerprint, original_sha256,
            ),
        )
        return cur.rowcount == 1


def list_versions(db_path: str, presentation_id: int) -> list[dict]:
    with connect(db_path) as c:
        rows = c.execute(
            "SELECT id,presentation_id,version_number,title,filename,status,is_active,"
            "sha256,size_bytes,drive_file_id,CASE WHEN drive_unavailable_at IS NULL THEN drive_url END AS drive_url,"
            "drive_unavailable_at,error,retry_count,created_at "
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
            f"SELECT id FROM exports WHERE id=? AND presentation_id=? AND {AVAILABLE}",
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


def files_to_trash(db_path: str, presentation_id: int) -> list[str]:
    with connect(db_path) as c:
        rows = c.execute(
            "SELECT drive_file_id FROM exports WHERE presentation_id=? AND drive_file_id IS NOT NULL "
            "AND deleted_at IS NULL ORDER BY is_active, version_number",
            (presentation_id,),
        )
        return list(dict.fromkeys(row["drive_file_id"] for row in rows))


def has_shared_files(db_path: str, presentation_id: int) -> bool:
    with connect(db_path) as c:
        return c.execute(
            "SELECT 1 FROM exports AS other WHERE other.presentation_id<>? "
            "AND other.drive_unavailable_at IS NULL AND other.status='success' AND other.drive_file_id IN "
            "(SELECT drive_file_id FROM exports WHERE presentation_id=?) LIMIT 1",
            (presentation_id, presentation_id),
        ).fetchone() is not None


def record_deletion(db_path: str, presentation_id: int, subject: str) -> None:
    with connect(db_path) as c:
        c.execute(
            "UPDATE exports SET deleted_at=strftime('%Y-%m-%dT%H:%M:%fZ','now'),deleted_by=?,"
            " drive_unavailable_at=COALESCE(drive_unavailable_at,strftime('%Y-%m-%dT%H:%M:%fZ','now')),"
            " is_active=0 WHERE presentation_id=? AND deleted_at IS NULL",
            (subject, presentation_id),
        )


def list_exports(
    db_path: str, limit: int = 100, offset: int = 0, status: str | None = None, available_only: bool = False,
) -> dict:
    criteria = ["status=?"] if status else []
    if available_only:
        criteria.append(AVAILABLE)
    where = " WHERE " + " AND ".join(criteria) if criteria else ""
    params = (status,) if status else ()
    with connect(db_path) as c:
        total = c.execute("SELECT COUNT(*) FROM exports" + where, params).fetchone()[0]
        rows = c.execute(
            "SELECT id,title,description,tags,filename,sha256,size_bytes,status,"
            "presentation_id,version_number,is_active,retry_count,"
            "CASE WHEN drive_unavailable_at IS NULL THEN drive_url END AS drive_url,"
            "drive_unavailable_at,deleted_at,error,created_at "
            "FROM exports" + where + " ORDER BY id DESC LIMIT ? OFFSET ?",
            (*params, limit, offset),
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
            "drive_unavailable_at=NULL, is_active=1 WHERE id=?",
            (drive_file_id, drive_url, rec_id),
        )


def import_success(
    db_path: str, *, title: str, description: str, filename: str, sha256: str,
    content_fingerprint: str, normalized_fingerprint: str, size: int,
    drive_file_id: str, drive_url: str,
) -> bool:
    with connect(db_path) as c:
        c.execute("BEGIN IMMEDIATE")
        if c.execute("SELECT 1 FROM exports WHERE drive_file_id=? AND deleted_at IS NOT NULL LIMIT 1",
                     (drive_file_id,)).fetchone():
            return False
        existing = c.execute(
            "SELECT id,drive_file_id,drive_url,normalized_fingerprint,fingerprint_version "
            f"FROM exports WHERE {AVAILABLE} "
            "AND (sha256=? OR content_fingerprint=? OR (normalized_fingerprint=? AND fingerprint_version=?)) "
            "ORDER BY (sha256=?) DESC, (content_fingerprint=?) DESC, id LIMIT 1",
            (sha256, content_fingerprint, normalized_fingerprint, FINGERPRINT_VERSION, sha256, content_fingerprint),
        ).fetchone()
        if existing:
            if (existing["normalized_fingerprint"] != normalized_fingerprint
                    or existing["fingerprint_version"] != FINGERPRINT_VERSION):
                c.execute(
                    "UPDATE exports SET normalized_fingerprint=?,fingerprint_version=? WHERE id=?",
                    (normalized_fingerprint, FINGERPRINT_VERSION, existing["id"]),
                )
            current_drive_id = existing["drive_file_id"]
            if not existing["drive_url"] or not current_drive_id or current_drive_id.startswith("stub-"):
                c.execute(
                    "UPDATE exports SET drive_file_id=?,drive_url=? WHERE id=?",
                    (drive_file_id, drive_url, existing["id"]),
                )
            return False
        archived = c.execute(
            "SELECT id,presentation_id FROM exports WHERE status='success' AND drive_unavailable_at IS NOT NULL "
            "AND drive_file_id=? AND sha256=? ORDER BY id DESC LIMIT 1",
            (drive_file_id, sha256),
        ).fetchone()
        if archived:
            c.execute(
                "UPDATE exports SET drive_unavailable_at=NULL,drive_url=?,normalized_fingerprint=?,"
                "fingerprint_version=? WHERE id=?",
                (drive_url, normalized_fingerprint, FINGERPRINT_VERSION, archived["id"]),
            )
            _activate_latest_if_missing(c, archived["presentation_id"])
            return False
        cur = c.execute(
            "INSERT INTO exports(title,title_key,description,tags,filename,sha256,content_fingerprint,"
            "normalized_fingerprint,fingerprint_version,size_bytes,status,presentation_id,version_number,"
            "is_active,drive_file_id,drive_url) VALUES (?,?,?, '', ?,?,?,?,?,?, 'success',NULL,1,0,?,?)",
            (
                title, title_key(title), description, filename, sha256, content_fingerprint, normalized_fingerprint,
                FINGERPRINT_VERSION, size,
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
