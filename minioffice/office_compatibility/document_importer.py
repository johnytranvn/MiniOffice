"""Single entry point for opening any supported document.

Steps: validate path -> detect real format -> convert legacy formats via
LibreOffice (if needed) -> inspect features -> load into the module's model.
Safe to call from a worker thread.
"""
from __future__ import annotations

import importlib
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from minioffice.core.file_manager import FileAccessError, check_readable
from minioffice.core.logger import get_logger
from minioffice.office_compatibility import conversion_manager as cm
from minioffice.office_compatibility.compatibility_checker import CompatibilityReport, inspect
from minioffice.office_compatibility.format_detector import DocFormat, DetectionResult, detect_format

from minioffice.i18n import tr

log = get_logger("importer")

ProgressFn = Callable[[int, str], None]


class ImportError_(Exception):
    """Document could not be opened (user-facing message)."""


@dataclass
class ImportedDocument:
    module: str
    source_format: DocFormat       # real format of the file on disk
    original_path: Path
    working_path: Path              # file actually parsed (converted copy for legacy formats)
    payload: Any                    # module specific model
    report: CompatibilityReport
    detection: DetectionResult
    notes: list[str] = field(default_factory=list)

    @property
    def converted(self) -> bool:
        return self.working_path != self.original_path


def _noop(_p: int, _m: str = "") -> None:
    pass


def import_document(path: str | Path, progress: ProgressFn | None = None) -> ImportedDocument:
    progress = progress or _noop
    try:
        p = check_readable(path)
    except (FileAccessError, ValueError) as exc:
        raise ImportError_(str(exc)) from exc
    progress(5, tr('Đang nhận diện định dạng...'))
    det = detect_format(p)
    if not det.valid or det.module is None:
        raise ImportError_(det.reason or tr('Định dạng file không được hỗ trợ'))
    notes: list[str] = []
    if det.extension_mismatch:
        notes.append(tr('Phần mở rộng là .{value} nhưng nội dung thực là {v}; MiniOffice mở theo nội dung thực.', value=det.extension_format.value, v=det.format.value.upper()))
    fmt = det.format
    working = p
    parse_fmt = fmt
    try:
        if fmt in (DocFormat.DOC, DocFormat.RTF):
            progress(15, tr('Đang chuyển đổi bằng LibreOffice...'))
            working = cm.convert(p, "docx")
            parse_fmt = DocFormat.DOCX
            notes.append(tr('Tài liệu được chuyển sang DOCX bằng LibreOffice để chỉnh sửa; file gốc không bị thay đổi.'))
        elif fmt in (DocFormat.PPT, DocFormat.ODP):
            progress(15, tr('Đang chuyển đổi bằng LibreOffice...'))
            working = cm.convert(p, "pptx")
            parse_fmt = DocFormat.PPTX
            notes.append(tr('Bản trình chiếu được chuyển sang PPTX bằng LibreOffice; file gốc không bị thay đổi.'))
        elif fmt == DocFormat.XLS and cm.libreoffice_available():
            progress(15, tr('Đang chuyển đổi bằng LibreOffice...'))
            working = cm.convert(p, "xlsx")
            parse_fmt = DocFormat.XLSX
            notes.append(tr('Bảng tính XLS được chuyển sang XLSX bằng LibreOffice (giữ công thức).'))
        elif fmt == DocFormat.ODS:
            progress(15, tr('Đang chuyển đổi bằng LibreOffice...'))
            working = cm.convert(p, "xlsx")
            parse_fmt = DocFormat.XLSX
            notes.append(tr('Bảng tính ODS được chuyển sang XLSX bằng LibreOffice (giữ công thức); file gốc không bị thay đổi.'))
    except cm.ConversionError as exc:
        raise ImportError_(str(exc)) from exc
    progress(30, tr('Đang kiểm tra khả năng tương thích...'))
    report = inspect(working, parse_fmt)
    report.notes = notes + report.notes
    progress(40, tr('Đang đọc nội dung...'))
    module = det.module
    try:
        if module == "writer":
            from minioffice.modules.writer import writer_io

            payload = writer_io.load(working, parse_fmt)
        elif module == "sheet":
            workbook_io = importlib.import_module("minioffice.modules.sheet.workbook_io")
            payload = workbook_io.load(working, parse_fmt, progress=lambda pc, m="": progress(40 + pc * 55 // 100, m))
            if fmt == DocFormat.XLS and parse_fmt == DocFormat.XLS:
                report.notes.append(tr('Không có LibreOffice: XLS chỉ đọc được giá trị; công thức gốc không đọc được và ô báo lỗi (#N/A...) để trống.'))
        elif module == "slides":
            pptx_io = importlib.import_module("minioffice.modules.slides.pptx_io")
            payload = pptx_io.load(working)
        elif module == "pdf":
            pdf_io = importlib.import_module("minioffice.modules.pdf.pdf_io")
            payload = pdf_io.load(working)
        else:  # pragma: no cover
            raise ImportError_(tr('Module không xác định'))
    except ImportError_:
        raise
    except Exception as exc:  # noqa: BLE001 - parser errors on damaged files
        log.warning("Failed to parse %s: %s", p, exc)
        raise ImportError_(tr('Không thể đọc tài liệu (file có thể bị hỏng): {name}: {exc}', name=type(exc).__name__, exc=exc)) from exc
    progress(100, tr('Hoàn tất'))
    return ImportedDocument(module, fmt, p, working, payload, report, det, notes)
