"""Creates timestamped backups before a document is overwritten."""
from __future__ import annotations

import hashlib
import shutil
import time
from pathlib import Path

from minioffice.core.config import load_config
from minioffice.core.database import get_database
from minioffice.core.logger import get_logger
from minioffice.core.paths import backup_dir

log = get_logger("backup")


class BackupService:
    def __init__(self, root: Path | None = None) -> None:
        self.root = root or backup_dir()

    def backup(self, path: Path) -> Path | None:
        cfg = load_config()
        if not cfg.backup_before_overwrite or not path.exists():
            return None
        digest = hashlib.sha1(str(path).encode("utf-8")).hexdigest()[:10]
        folder = self.root / f"{path.stem[:40]}_{digest}"
        folder.mkdir(parents=True, exist_ok=True)
        stamp = time.strftime("%Y%m%d-%H%M%S")
        target = folder / f"{stamp}_{path.name}"
        n = 1
        while target.exists():
            target = folder / f"{stamp}-{n}_{path.name}"
            n += 1
        shutil.copy2(path, target)
        get_database().add_backup(str(path), str(target))
        self._prune(path, folder, cfg.backups_to_keep)
        log.info("Backup created: %s", target)
        return target

    def _prune(self, original: Path, folder: Path, keep: int) -> None:
        db = get_database()
        records = db.list_backups(str(original))
        for rec_id, bpath, _created in records[keep:]:
            try:
                Path(bpath).unlink(missing_ok=True)
            except OSError:
                continue
            db.delete_backup_record(rec_id)

    def list_backups(self, path: Path) -> list[tuple[str, float]]:
        return [(b, c) for _id, b, c in get_database().list_backups(str(path)) if Path(b).exists()]


_service: BackupService | None = None


def get_backup_service() -> BackupService:
    global _service
    if _service is None:
        _service = BackupService()
    return _service


def reset_backup_service() -> None:
    global _service
    _service = None
