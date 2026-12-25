"""User-interface language (Vietnamese source strings, English catalog).

Every user-visible string in the code is written in Vietnamese and passed through
:func:`tr`. When the interface language is English, :func:`tr` looks the string up in
``minioffice.i18n.en.EN``; a missing entry falls back to the Vietnamese text, and
``tests/test_i18n.py`` fails if any string in the code has no English entry.

The language is read once from the configuration; changing it in Settings takes
effect after MiniOffice restarts (the Settings dialog offers to restart).
"""
from __future__ import annotations

import os

LANGUAGES = {"vi": "Tiếng Việt", "en": "English"}
_lang: str | None = None
_catalog: dict[str, str] | None = None


def language() -> str:
    global _lang
    if _lang is None:
        env = os.environ.get("MINIOFFICE_LANG")
        if env in LANGUAGES:
            _lang = env
        else:
            try:
                from minioffice.core.config import load_config

                _lang = load_config().language
            except Exception:  # noqa: BLE001 - never fail because of the language setting
                _lang = "vi"
            if _lang not in LANGUAGES:
                _lang = "vi"
    return _lang


def set_language(lang: str) -> None:
    """Switch the language for this process (used at start-up and by tests)."""
    global _lang
    _lang = lang if lang in LANGUAGES else "vi"


def _en() -> dict[str, str]:
    global _catalog
    if _catalog is None:
        from minioffice.i18n.en import EN

        _catalog = EN
    return _catalog


def tr(text: str, /, **kwargs: object) -> str:
    """Translate *text* (Vietnamese) to the interface language, then fill ``{name}`` fields.

    One Vietnamese word can need several English ones: "Sắp xếp##arrange" has its own entry, and what follows ## is never shown.
    """
    if language() == "en":
        text = _en().get(text, text)
    text = text.split("##", 1)[0]
    return text.format(**kwargs) if kwargs else text
