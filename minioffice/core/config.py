"""JSON configuration stored in LocalAppData. Secrets are stored separately."""
from __future__ import annotations

import base64
import json
import os
import sys
import threading
from dataclasses import asdict, dataclass, field
from typing import Any

from minioffice.core.logger import get_logger, register_secret
from minioffice.core.paths import config_file, secrets_file

log = get_logger("config")


@dataclass
class AISettings:
    enabled: bool = False
    endpoint: str = "https://api.openai.com/v1"
    model: str = "gpt-4o-mini"
    timeout_s: int = 60
    max_chars: int = 20000


@dataclass
class AppConfig:
    theme: str = "light"  # light | dark
    language: str = "vi"  # vi | en (interface language)
    max_recent: int = 30
    backup_before_overwrite: bool = True
    backups_to_keep: int = 10
    libreoffice_path: str = ""  # empty = auto detect
    large_file_warning_mb: int = 50
    ai: AISettings = field(default_factory=AISettings)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "AppConfig":
        cfg = cls()
        for key, value in data.items():
            if key == "ai" and isinstance(value, dict):
                ai = AISettings()
                for k, v in value.items():
                    if hasattr(ai, k) and isinstance(v, type(getattr(ai, k))):
                        setattr(ai, k, v)
                cfg.ai = ai
            elif hasattr(cfg, key) and isinstance(value, type(getattr(cfg, key))):
                setattr(cfg, key, value)
        if cfg.theme not in ("light", "dark"):
            cfg.theme = "light"
        if cfg.language not in ("vi", "en"):
            cfg.language = "vi"
        return cfg


_lock = threading.Lock()
_config: AppConfig | None = None


def load_config() -> AppConfig:
    global _config
    with _lock:
        if _config is not None:
            return _config
        path = config_file()
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            _config = AppConfig.from_dict(data if isinstance(data, dict) else {})
        except FileNotFoundError:
            _config = AppConfig()
        except (OSError, ValueError) as exc:
            log.warning("Config file unreadable, using defaults: %s", exc)
            _config = AppConfig()
        return _config


def save_config(cfg: AppConfig | None = None) -> None:
    global _config
    with _lock:
        if cfg is not None:
            _config = cfg
        if _config is None:
            return
        path = config_file()
        tmp = path.with_suffix(".tmp")
        tmp.write_text(json.dumps(asdict(_config), indent=2, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp, path)


def reset_config_cache() -> None:
    global _config
    with _lock:
        _config = None


# ---------------------------------------------------------------- secrets ---
# On Windows the API key is encrypted with DPAPI (bound to the current Windows
# user). Elsewhere it is stored in a user-only readable file (chmod 600).

def _dpapi(data: bytes, encrypt: bool) -> bytes:
    import ctypes
    from ctypes import wintypes

    class DATA_BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    buf = ctypes.create_string_buffer(data, len(data))
    blob_in = DATA_BLOB(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    blob_out = DATA_BLOB()
    crypt32 = ctypes.windll.crypt32  # type: ignore[attr-defined]
    fn = crypt32.CryptProtectData if encrypt else crypt32.CryptUnprotectData
    ok = fn(ctypes.byref(blob_in), None, None, None, None, 0, ctypes.byref(blob_out))
    if not ok:
        raise OSError("DPAPI operation failed")
    try:
        return ctypes.string_at(blob_out.pbData, blob_out.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(blob_out.pbData)  # type: ignore[attr-defined]


def save_api_key(key: str) -> None:
    path = secrets_file()
    if not key:
        try:
            path.unlink()
        except FileNotFoundError:
            pass
        return
    raw = key.encode("utf-8")
    if sys.platform == "win32":
        payload = b"DPAPI:" + base64.b64encode(_dpapi(raw, True))
    else:
        payload = b"PLAIN:" + base64.b64encode(raw)
    tmp = path.with_suffix(".tmp")
    tmp.write_bytes(payload)
    try:
        os.chmod(tmp, 0o600)
    except OSError:
        pass
    os.replace(tmp, path)
    register_secret(key)


def load_api_key() -> str:
    path = secrets_file()
    try:
        payload = path.read_bytes()
    except FileNotFoundError:
        return ""
    try:
        if payload.startswith(b"DPAPI:"):
            key = _dpapi(base64.b64decode(payload[6:]), False).decode("utf-8")
        elif payload.startswith(b"PLAIN:"):
            key = base64.b64decode(payload[6:]).decode("utf-8")
        else:
            return ""
    except Exception:  # noqa: BLE001
        log.warning("Stored API key could not be decrypted")
        return ""
    register_secret(key)
    return key
