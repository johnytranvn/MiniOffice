"""Application directories (LocalAppData on Windows) and safe path helpers."""
from __future__ import annotations

import os
import sys
from pathlib import Path

from platformdirs import user_data_dir, user_log_dir

from minioffice import APP_AUTHOR, APP_NAME

from minioffice.i18n import tr

_override = os.environ.get("MINIOFFICE_HOME")


def _base_dir() -> Path:
    if _override:
        return Path(_override)
    # On Windows: %LOCALAPPDATA%\MiniOffice\MiniOffice (roaming=False)
    return Path(user_data_dir(APP_NAME, APP_AUTHOR, roaming=False))


def app_data_dir() -> Path:
    p = _base_dir()
    p.mkdir(parents=True, exist_ok=True)
    return p


def config_file() -> Path:
    return app_data_dir() / "config.json"


def secrets_file() -> Path:
    return app_data_dir() / "secrets.bin"


def database_file() -> Path:
    return app_data_dir() / "minioffice.db"


def backup_dir() -> Path:
    p = app_data_dir() / "backups"
    p.mkdir(parents=True, exist_ok=True)
    return p


def temp_dir() -> Path:
    p = app_data_dir() / "tmp"
    p.mkdir(parents=True, exist_ok=True)
    return p


def log_dir() -> Path:
    if _override:
        p = Path(_override) / "logs"
    else:
        p = Path(user_log_dir(APP_NAME, APP_AUTHOR))
    p.mkdir(parents=True, exist_ok=True)
    return p


def resource_dir() -> Path:
    """Directory holding bundled assets (works for source and frozen builds)."""
    meipass = getattr(sys, "_MEIPASS", None)  # PyInstaller one-dir/one-file
    if meipass:
        base = Path(meipass)
    elif getattr(sys, "frozen", False) or "__compiled__" in globals():  # Nuitka standalone
        base = Path(sys.executable).resolve().parent
    else:
        base = Path(__file__).resolve().parents[2]
    return base / "assets"


def normalize_user_path(path: str | os.PathLike[str]) -> Path:
    """Resolve a user supplied path to an absolute, normalized path.

    Rejects device paths (\\\\.\\, \\\\?\\GLOBALROOT) and reserved DOS device names,
    which should never be opened as documents.
    """
    raw = os.fspath(path)
    if not raw or "\x00" in raw:
        raise ValueError(tr('Đường dẫn không hợp lệ'))
    if raw.startswith(("\\\\.\\", "//./")) or raw.upper().startswith("\\\\?\\GLOBALROOT"):
        raise ValueError(tr('Không cho phép mở đường dẫn thiết bị'))
    p = Path(raw).expanduser()
    try:
        p = p.resolve(strict=False)
    except OSError as exc:  # pragma: no cover - OS specific
        raise ValueError(tr('Không thể phân giải đường dẫn: {exc}', exc=exc)) from exc
    stem = p.stem.upper()
    reserved = {"CON", "PRN", "AUX", "NUL"} | {f"COM{i}" for i in range(1, 10)} | {f"LPT{i}" for i in range(1, 10)}
    if os.name == "nt" and stem in reserved:
        raise ValueError(tr('Tên file trùng tên thiết bị hệ thống của Windows'))
    return p
