"""Controlled logging: rotating file log with secret redaction."""
from __future__ import annotations

import logging
import sys
import re
from logging.handlers import RotatingFileHandler

from minioffice.core.paths import log_dir

_SECRET_PATTERNS = [
    re.compile(r"(Bearer\s+)[A-Za-z0-9._\-]+", re.I),
    re.compile(r"(api[_-]?key[\"'=:\s]+)[^\s\"',}]+", re.I),
    re.compile(r"\b(sk-[A-Za-z0-9_\-]{6})[A-Za-z0-9_\-]+"),
]
_registered_secrets: set[str] = set()


def register_secret(value: str | None) -> None:
    """Register a secret value so it is always masked in logs."""
    if value and len(value) >= 4:
        _registered_secrets.add(value)


def redact(text: str) -> str:
    for secret in _registered_secrets:
        text = text.replace(secret, "***")
    for pat in _SECRET_PATTERNS:
        text = pat.sub(lambda m: m.group(1) + "***", text)
    return text


class RedactingFilter(logging.Filter):
    def filter(self, record: logging.LogRecord) -> bool:
        try:
            msg = record.getMessage()
        except Exception:  # noqa: BLE001
            return True
        record.msg = redact(msg)
        record.args = ()
        return True


_configured = False


def setup_logging(level: int = logging.INFO) -> None:
    global _configured
    if _configured:
        return
    root = logging.getLogger("minioffice")
    root.setLevel(level)
    fmt = logging.Formatter("%(asctime)s %(levelname)s %(name)s: %(message)s")
    try:
        fh = RotatingFileHandler(log_dir() / "minioffice.log", maxBytes=1_000_000, backupCount=3, encoding="utf-8")
        fh.setFormatter(fmt)
        fh.addFilter(RedactingFilter())
        root.addHandler(fh)
    except OSError:
        pass
    if sys.stderr is not None:  # the windowed (no console) build has no stderr
        sh = logging.StreamHandler()
        sh.setLevel(logging.WARNING)
        sh.setFormatter(fmt)
        sh.addFilter(RedactingFilter())
        root.addHandler(sh)
    _configured = True


def get_logger(name: str) -> logging.Logger:
    if not name.startswith("minioffice"):
        name = f"minioffice.{name}"
    return logging.getLogger(name)
