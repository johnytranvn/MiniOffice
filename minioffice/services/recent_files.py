"""Recent document history backed by SQLite."""
from __future__ import annotations

from pathlib import Path

from minioffice.core.config import load_config
from minioffice.core.database import RecentFile, get_database
from minioffice.office_compatibility.format_detector import module_for_extension


def add_recent(path: str | Path) -> None:
    p = Path(path)
    kind = module_for_extension(p.suffix) or "other"
    try:
        size = p.stat().st_size
    except OSError:
        size = 0
    db = get_database()
    db.touch_recent(str(p), kind, size)
    db.trim_recent(max(5, load_config().max_recent))


def list_recent(query: str = "", kind: str = "", limit: int | None = None) -> list[RecentFile]:
    return get_database().list_recent(limit or load_config().max_recent, query=query, kind=kind)


def remove_recent(path: str) -> None:
    get_database().remove_recent(path)


def clear_recent() -> None:
    get_database().clear_recent()


def set_pinned(path: str, pinned: bool) -> None:
    get_database().set_pinned(path, pinned)
