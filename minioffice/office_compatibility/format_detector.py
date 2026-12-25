"""Detects document formats from file content (not only the extension) and validates files."""
from __future__ import annotations

import os
import zipfile
from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path

from minioffice.i18n import tr


class DocFormat(str, Enum):
    DOCX = "docx"
    DOC = "doc"
    RTF = "rtf"
    TXT = "txt"
    HTML = "html"
    XLSX = "xlsx"
    XLSM = "xlsm"
    XLS = "xls"
    CSV = "csv"
    ODS = "ods"
    PPTX = "pptx"
    PPT = "ppt"
    ODP = "odp"
    PDF = "pdf"
    UNKNOWN = "unknown"


MODULE_OF: dict[DocFormat, str] = {
    DocFormat.DOCX: "writer", DocFormat.DOC: "writer", DocFormat.RTF: "writer",
    DocFormat.TXT: "writer", DocFormat.HTML: "writer",
    DocFormat.XLSX: "sheet", DocFormat.XLSM: "sheet", DocFormat.XLS: "sheet", DocFormat.CSV: "sheet",
    DocFormat.ODS: "sheet",
    DocFormat.PPTX: "slides", DocFormat.PPT: "slides", DocFormat.ODP: "slides",
    DocFormat.PDF: "pdf",
}

EXTENSION_FORMAT: dict[str, DocFormat] = {
    ".docx": DocFormat.DOCX, ".doc": DocFormat.DOC, ".rtf": DocFormat.RTF, ".txt": DocFormat.TXT,
    ".md": DocFormat.TXT, ".log": DocFormat.TXT,
    ".html": DocFormat.HTML, ".htm": DocFormat.HTML,
    ".xlsx": DocFormat.XLSX, ".xlsm": DocFormat.XLSM, ".xls": DocFormat.XLS, ".csv": DocFormat.CSV,
    ".ods": DocFormat.ODS,
    ".pptx": DocFormat.PPTX, ".ppt": DocFormat.PPT, ".odp": DocFormat.ODP,
    ".pdf": DocFormat.PDF,
}
SUPPORTED_EXTENSIONS = frozenset(EXTENSION_FORMAT)

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
ZIP_MAGIC = b"PK\x03\x04"

# Zip-bomb protection for OOXML packages
MAX_ZIP_ENTRIES = 50_000
MAX_ZIP_UNCOMPRESSED = 3 * 1024 * 1024 * 1024
MAX_ENTRY_RATIO = 250


def module_for_extension(ext: str) -> str | None:
    fmt = EXTENSION_FORMAT.get(ext.lower() if ext.startswith(".") else "." + ext.lower())
    return MODULE_OF.get(fmt) if fmt else None


@dataclass
class DetectionResult:
    path: Path
    format: DocFormat
    valid: bool
    reason: str = ""
    extension_format: DocFormat = DocFormat.UNKNOWN
    encrypted: bool = False
    size: int = 0
    notes: list[str] = field(default_factory=list)

    @property
    def module(self) -> str | None:
        return MODULE_OF.get(self.format)

    @property
    def extension_mismatch(self) -> bool:
        return (self.extension_format != DocFormat.UNKNOWN and self.format != DocFormat.UNKNOWN
                and self.extension_format != self.format
                and {self.extension_format, self.format} != {DocFormat.TXT, DocFormat.CSV})


def _ole_kind(path: Path, size: int) -> tuple[DocFormat, bool]:
    """Identify an OLE2 compound file by scanning for directory entry names (UTF-16LE)."""
    with path.open("rb") as fh:
        if size <= 64 * 1024 * 1024:
            data = fh.read()
        else:
            data = fh.read(16 * 1024 * 1024)
            fh.seek(max(0, size - 16 * 1024 * 1024))
            data += fh.read()

    def has(name: str) -> bool:
        return name.encode("utf-16-le") in data

    if has("EncryptedPackage"):
        return DocFormat.UNKNOWN, True
    if has("WordDocument"):
        return DocFormat.DOC, False
    if has("Workbook") or has("Book"):
        return DocFormat.XLS, False
    if has("PowerPoint Document"):
        return DocFormat.PPT, False
    return DocFormat.UNKNOWN, False


def _zip_kind(path: Path) -> tuple[DocFormat, str]:
    try:
        with zipfile.ZipFile(path) as zf:
            infos = zf.infolist()
            if len(infos) > MAX_ZIP_ENTRIES:
                return DocFormat.UNKNOWN, tr('Gói ZIP chứa quá nhiều mục (nghi ngờ file độc hại)')
            total = 0
            for info in infos:
                total += info.file_size
                if info.compress_size and info.file_size > 10 * 1024 * 1024 and \
                        info.file_size / max(1, info.compress_size) > MAX_ENTRY_RATIO:
                    return DocFormat.UNKNOWN, tr('Tỷ lệ nén bất thường (nghi ngờ zip bomb)')
            if total > MAX_ZIP_UNCOMPRESSED:
                return DocFormat.UNKNOWN, tr('Dữ liệu giải nén quá lớn')
            if infos and infos[0].filename == "mimetype" and infos[0].file_size < 200:
                kind = zf.read("mimetype")
                if kind.startswith(b"application/vnd.oasis.opendocument.spreadsheet"):
                    return DocFormat.ODS, ""
                if kind.startswith(b"application/vnd.oasis.opendocument.presentation"):
                    return DocFormat.ODP, ""
            try:
                ct = zf.read("[Content_Types].xml").decode("utf-8", "replace")
            except KeyError:
                return DocFormat.UNKNOWN, tr('Không phải tài liệu Office Open XML (thiếu [Content_Types].xml)')
    except zipfile.BadZipFile:
        return DocFormat.UNKNOWN, tr('File ZIP/Office bị hỏng')
    if "wordprocessingml.document.main" in ct or "word.document.macroEnabled.main" in ct \
            or "wordprocessingml.template.main" in ct:
        return DocFormat.DOCX, ""
    if "sheet.macroEnabled.main" in ct:
        return DocFormat.XLSM, ""
    if "spreadsheetml.sheet.main" in ct or "spreadsheetml.template.main" in ct:
        return DocFormat.XLSX, ""
    if "presentationml.presentation.main" in ct or "presentation.macroEnabled.main" in ct \
            or "presentationml.slideshow.main" in ct:
        return DocFormat.PPTX, ""
    return DocFormat.UNKNOWN, tr('Gói Office Open XML không được hỗ trợ')


def _text_kind(head: bytes, ext_fmt: DocFormat) -> DocFormat:
    stripped = head.lstrip(b"\xef\xbb\xbf \t\r\n").lower()
    if stripped.startswith(b"{\\rtf"):
        return DocFormat.RTF
    if stripped.startswith((b"<!doctype html", b"<html")) or b"<html" in stripped[:1024]:
        return DocFormat.HTML
    if ext_fmt in (DocFormat.CSV, DocFormat.TXT, DocFormat.HTML):
        return ext_fmt
    return DocFormat.TXT


def _looks_binary(head: bytes) -> bool:
    if not head:
        return False
    if head.startswith((b"\xff\xfe", b"\xfe\xff", b"\xef\xbb\xbf")):
        return False
    return b"\x00" in head[:4096]


def detect_format(path: str | os.PathLike[str]) -> DetectionResult:
    p = Path(path)
    ext_fmt = EXTENSION_FORMAT.get(p.suffix.lower(), DocFormat.UNKNOWN)
    try:
        size = p.stat().st_size
        with p.open("rb") as fh:
            head = fh.read(8192)
    except OSError as exc:
        return DetectionResult(p, DocFormat.UNKNOWN, False, tr('Không đọc được file: {exc}', exc=exc), ext_fmt)
    if size == 0:
        # An empty text/csv file is a valid (empty) document; an empty Office file is corrupt.
        if ext_fmt in (DocFormat.TXT, DocFormat.CSV, DocFormat.HTML):
            return DetectionResult(p, ext_fmt, True, "", ext_fmt, size=0)
        return DetectionResult(p, DocFormat.UNKNOWN, False, tr('File rỗng (0 byte) hoặc bị hỏng'), ext_fmt)

    if head.startswith(b"%PDF-") or b"%PDF-" in head[:1024]:
        return DetectionResult(p, DocFormat.PDF, True, "", ext_fmt, size=size)
    if head.startswith(ZIP_MAGIC):
        fmt, reason = _zip_kind(p)
        return DetectionResult(p, fmt, fmt != DocFormat.UNKNOWN, reason, ext_fmt, size=size)
    if head.startswith(OLE_MAGIC):
        fmt, encrypted = _ole_kind(p, size)
        if encrypted:
            return DetectionResult(p, DocFormat.UNKNOWN, False,
                                   tr('Tài liệu được bảo vệ bằng mật khẩu - chưa hỗ trợ mở'), ext_fmt, True, size)
        reason = "" if fmt != DocFormat.UNKNOWN else tr('File OLE không phải tài liệu Office được hỗ trợ')
        return DetectionResult(p, fmt, fmt != DocFormat.UNKNOWN, reason, ext_fmt, size=size)
    if ext_fmt in (DocFormat.DOCX, DocFormat.XLSX, DocFormat.XLSM, DocFormat.PPTX, DocFormat.PDF,
                   DocFormat.DOC, DocFormat.XLS, DocFormat.PPT, DocFormat.ODS, DocFormat.ODP) and not head.lstrip().startswith(b"{\\rtf") \
            and not head.lstrip().lower().startswith((b"<", b"\xef\xbb\xbf<")):
        return DetectionResult(p, DocFormat.UNKNOWN, False,
                               tr('Nội dung file không khớp định dạng {v} (file hỏng?)', v=ext_fmt.value.upper()), ext_fmt, size=size)
    if _looks_binary(head):
        return DetectionResult(p, DocFormat.UNKNOWN, False, tr('File nhị phân không được hỗ trợ'), ext_fmt, size=size)
    fmt = _text_kind(head, ext_fmt)
    return DetectionResult(p, fmt, True, "", ext_fmt, size=size)
