"""Optional parts of MiniPDF (OCR, LibreOffice, digital signatures, AI): are they there, and are they switched on?"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Callable

from PySide6.QtCore import QSettings

from minioffice.core.paths import app_data_dir

from minioffice.i18n import tr


def _store() -> QSettings:
    return QSettings(str(app_data_dir() / "minipdf.ini"), QSettings.Format.IniFormat)


def setting(key: str, default: Any) -> Any:
    v = _store().value(key, default)
    if isinstance(default, bool):
        return v if isinstance(v, bool) else str(v).lower() == "true"
    if isinstance(default, (int, float)):
        try:
            return type(default)(v)
        except (TypeError, ValueError):
            return default
    return v if v is not None else default


def put_setting(key: str, value: Any) -> None:
    s = _store()
    s.setValue(key, value)
    s.sync()


@dataclass(frozen=True)
class Part:
    key: str
    name: str
    what: str
    license: str
    found: Callable[[], str]          # where it is, or ""


def _ocr() -> str:
    from minioffice.modules.pdf import ocr

    p = ocr.program()
    return str(p) if p else ""


def _office() -> str:
    from minioffice.office_compatibility.conversion_manager import find_libreoffice

    p = find_libreoffice()
    return str(p) if p else ""


def _sign() -> str:
    from minioffice.modules.pdf import signatures

    if not signatures.available():
        return ""
    from importlib.metadata import PackageNotFoundError, version

    try:
        return "pyHanko " + version("pyhanko")
    except PackageNotFoundError:
        return "pyHanko"


def _ai() -> str:
    from minioffice.core.config import load_config

    cfg = load_config().ai
    return cfg.model if cfg.enabled else ""


PARTS = {
    "ocr": Part("ocr", tr("Nhận dạng chữ (OCR)"), tr("Đọc chữ trong trang quét bằng Tesseract OCR cài trên máy"), "Apache-2.0", _ocr),
    "libreoffice": Part("libreoffice", tr("Chuyển tệp Office bằng LibreOffice"), tr("Thêm cách chuyển DOCX, XLSX, PPTX và định dạng cũ sang PDF"), "MPL-2.0", _office),
    "signatures": Part("signatures", tr("Chữ ký số"), tr("Ký và kiểm tra chữ ký bằng chứng thư .p12/.pfx"), "MIT", _sign),
    "ai": Part("ai", tr("Trợ lý AI"), tr("Tóm tắt, giải thích, dịch, hỏi đáp; tắt cho đến khi bạn bật trong Cài đặt"), tr("theo dịch vụ bạn chọn"), _ai),
}


def enabled(key: str) -> bool:
    return bool(setting("part_" + key, True))


def enable(key: str, on: bool) -> None:
    put_setting("part_" + key, on)


def usable(key: str) -> bool:
    return enabled(key) and bool(PARTS[key].found())
