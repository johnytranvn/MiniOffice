"""SQLite storage for document history."""
from __future__ import annotations

import sqlite3
import threading
import time
from dataclasses import dataclass
from pathlib import Path

from minioffice.core.logger import get_logger
from minioffice.core.paths import database_file

log = get_logger("database")

SCHEMA_VERSION = 1
_SCHEMA = """
CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS recent_files (
    path TEXT PRIMARY KEY,
    name TEXT NOT NULL,
    kind TEXT NOT NULL,
    size INTEGER DEFAULT 0,
    last_opened REAL NOT NULL,
    open_count INTEGER DEFAULT 1,
    pinned INTEGER DEFAULT 0
);
CREATE INDEX IF NOT EXISTS idx_recent_last ON recent_files(last_opened DESC);
CREATE TABLE IF NOT EXISTS backups (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    original_path TEXT NOT NULL,
    backup_path TEXT NOT NULL,
    created REAL NOT NULL
);
"""


@dataclass
class RecentFile:
    path: str
    name: str
    kind: str
    size: int
    last_opened: float
    open_count: int
    pinned: bool

    @property
    def exists(self) -> bool:
        return Path(self.path).exists()


class Database:
    def __init__(self, path: Path | None = None) -> None:
        self.path = path or database_file()
        self._lock = threading.Lock()
        self._conn = sqlite3.connect(str(self.path), check_same_thread=False, timeout=5)
        self._conn.execute("PRAGMA journal_mode=WAL")
        self._conn.executescript(_SCHEMA)
        self._conn.execute("INSERT OR IGNORE INTO meta(key, value) VALUES('schema_version', ?)", (str(SCHEMA_VERSION),))
        self._conn.commit()

    def close(self) -> None:
        with self._lock:
            self._conn.close()

    # recent files ------------------------------------------------------
    def touch_recent(self, path: str, kind: str, size: int = 0) -> None:
        name = Path(path).name
        now = time.time()
        with self._lock:
            self._conn.execute(
                """INSERT INTO recent_files(path, name, kind, size, last_opened, open_count)
                   VALUES(?,?,?,?,?,1)
                   ON CONFLICT(path) DO UPDATE SET last_opened=excluded.last_opened,
                   size=excluded.size, kind=excluded.kind, open_count=open_count+1""",
                (path, name, kind, size, now),
            )
            self._conn.commit()

    def list_recent(self, limit: int = 30, query: str = "", kind: str = "") -> list[RecentFile]:
        sql = "SELECT path,name,kind,size,last_opened,open_count,pinned FROM recent_files WHERE 1=1"
        args: list[object] = []
        if query:
            sql += " AND (name LIKE ? ESCAPE '\\' OR path LIKE ? ESCAPE '\\')"
            q = "%" + query.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_") + "%"
            args += [q, q]
        if kind:
            sql += " AND kind = ?"
            args.append(kind)
        sql += " ORDER BY pinned DESC, last_opened DESC LIMIT ?"
        args.append(limit)
        with self._lock:
            rows = self._conn.execute(sql, args).fetchall()
        return [RecentFile(r[0], r[1], r[2], r[3], r[4], r[5], bool(r[6])) for r in rows]

    def remove_recent(self, path: str) -> None:
        with self._lock:
            self._conn.execute("DELETE FROM recent_files WHERE path=?", (path,))
            self._conn.commit()

    def set_pinned(self, path: str, pinned: bool) -> None:
        with self._lock:
            self._conn.execute("UPDATE recent_files SET pinned=? WHERE path=?", (int(pinned), path))
            self._conn.commit()

    def clear_recent(self) -> None:
        with self._lock:
            self._conn.execute("DELETE FROM recent_files WHERE pinned=0")
            self._conn.commit()

    def trim_recent(self, keep: int) -> None:
        with self._lock:
            self._conn.execute(
                """DELETE FROM recent_files WHERE pinned=0 AND path NOT IN
                   (SELECT path FROM recent_files ORDER BY pinned DESC, last_opened DESC LIMIT ?)""",
                (keep,),
            )
            self._conn.commit()

    # backups -----------------------------------------------------------
    def add_backup(self, original: str, backup: str) -> None:
        with self._lock:
            self._conn.execute(
                "INSERT INTO backups(original_path, backup_path, created) VALUES(?,?,?)", (original, backup, time.time())
            )
            self._conn.commit()

    def list_backups(self, original: str) -> list[tuple[int, str, float]]:
        with self._lock:
            return self._conn.execute(
                "SELECT id, backup_path, created FROM backups WHERE original_path=? ORDER BY created DESC", (original,)
            ).fetchall()

    def delete_backup_record(self, backup_id: int) -> None:
        with self._lock:
            self._conn.execute("DELETE FROM backups WHERE id=?", (backup_id,))
            self._conn.commit()


_db: Database | None = None


def get_database() -> Database:
    global _db
    if _db is None:
        _db = Database()
    return _db


def reset_database() -> None:
    global _db
    if _db is not None:
        _db.close()
    _db = None
