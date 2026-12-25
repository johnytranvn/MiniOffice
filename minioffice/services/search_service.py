"""Document search: recent history and file-name search in a chosen folder."""
from __future__ import annotations

import os
from collections.abc import Callable, Iterator
from pathlib import Path

from minioffice.office_compatibility.format_detector import SUPPORTED_EXTENSIONS

SKIP_DIRS = {"$recycle.bin", "system volume information", "windows", "program files", "program files (x86)",
             "appdata", "node_modules", ".git", "__pycache__"}


def iter_documents(root: Path, query: str = "", max_results: int = 500, max_depth: int = 8,
                   cancelled: Callable[[], bool] | None = None) -> Iterator[Path]:
    """Yield office documents below *root* whose name contains *query*.

    Symlinked directories are not followed, to avoid loops and unexpected paths.
    """
    q = query.lower().strip()
    count = 0
    root = root.resolve()
    base_depth = len(root.parts)
    for dirpath, dirnames, filenames in os.walk(root, followlinks=False):
        if cancelled and cancelled():
            return
        depth = len(Path(dirpath).parts) - base_depth
        dirnames[:] = [d for d in dirnames if d.lower() not in SKIP_DIRS and not d.startswith(".")]
        if depth >= max_depth:
            dirnames[:] = []
        for name in filenames:
            if name.startswith("~$"):
                continue  # Office lock files
            ext = os.path.splitext(name)[1].lower()
            if ext in SUPPORTED_EXTENSIONS and (not q or q in name.lower()):
                yield Path(dirpath) / name
                count += 1
                if count >= max_results:
                    return
