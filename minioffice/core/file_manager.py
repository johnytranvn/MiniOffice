"""Safe file I/O: input validation, atomic writes and backup-before-overwrite."""
from __future__ import annotations

import contextlib
import os
import tempfile
from collections.abc import Callable, Iterator
from pathlib import Path

from minioffice.core.logger import get_logger
from minioffice.core.paths import normalize_user_path

from minioffice.i18n import tr

log = get_logger("file_manager")

MAX_OPEN_BYTES = 2 * 1024 * 1024 * 1024  # 2 GB hard limit


class FileAccessError(Exception):
    """Raised when a file cannot be opened or written safely."""


def check_readable(path: str | os.PathLike[str]) -> Path:
    p = normalize_user_path(path)
    if not p.exists():
        raise FileAccessError(tr('Không tìm thấy file: {p}', p=p))
    if not p.is_file():
        raise FileAccessError(tr('Không phải là file: {p}', p=p))
    size = p.stat().st_size
    if size > MAX_OPEN_BYTES:
        raise FileAccessError(tr('File quá lớn (> 2 GB), không thể mở an toàn'))
    if not os.access(p, os.R_OK):
        raise FileAccessError(tr('Không có quyền đọc file: {p}', p=p))
    return p


def check_writable_target(path: str | os.PathLike[str]) -> Path:
    p = normalize_user_path(path)
    parent = p.parent
    if not parent.exists():
        raise FileAccessError(tr('Thư mục không tồn tại: {parent}', parent=parent))
    if p.exists() and p.is_dir():
        raise FileAccessError(tr('Đích lưu là một thư mục'))
    if p.exists() and not os.access(p, os.W_OK):
        raise FileAccessError(tr('File đích đang ở chế độ chỉ đọc hoặc không có quyền ghi'))
    return p


@contextlib.contextmanager
def atomic_target(path: str | os.PathLike[str]) -> Iterator[Path]:
    """Yield a temporary path in the destination folder; replace the target on success.

    The original file is never truncated: if writing fails, it stays intact.
    """
    dest = check_writable_target(path)
    fd, tmp_name = tempfile.mkstemp(prefix=".~mo_", suffix=dest.suffix, dir=str(dest.parent))
    os.close(fd)
    tmp = Path(tmp_name)
    try:
        yield tmp
        if not tmp.exists() or tmp.stat().st_size == 0:
            raise FileAccessError(tr('Ghi file thất bại: file tạm rỗng'))
        try:
            os.replace(tmp, dest)
        except PermissionError as exc:
            raise FileAccessError(
                tr('Không thể ghi đè file. File có thể đang được mở bởi chương trình khác (ví dụ Microsoft Office).')
            ) from exc
    finally:
        with contextlib.suppress(OSError):
            if tmp.exists():
                tmp.unlink()


def safe_save(path: str | os.PathLike[str], writer: Callable[[Path], None], backup: bool = True) -> Path:
    """Write a document through *writer(tmp_path)*, backing up any existing file first."""
    dest = check_writable_target(path)
    if backup and dest.exists():
        from minioffice.services.backup_service import get_backup_service

        get_backup_service().backup(dest)
    with atomic_target(dest) as tmp:
        writer(tmp)
    log.info("Saved %s", dest)
    return dest


def human_size(num: int) -> str:
    size = float(num)
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024 or unit == "GB":
            return f"{size:.0f} {unit}" if unit == "B" else f"{size:.1f} {unit}"
        size /= 1024
    return f"{num} B"
