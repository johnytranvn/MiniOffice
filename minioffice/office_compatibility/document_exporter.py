"""Writes module models to disk in the requested format, safely.

Every save goes through file_manager.safe_save: backup of the existing file,
write to a temporary file, then atomic replace.
"""
from __future__ import annotations

import importlib
import shutil
from pathlib import Path
from typing import Any

from minioffice.core.file_manager import safe_save
from minioffice.office_compatibility import conversion_manager as cm
from minioffice.office_compatibility.format_detector import EXTENSION_FORMAT, DocFormat

from minioffice.i18n import tr

SAVE_FORMATS = {
    "writer": [DocFormat.DOCX, DocFormat.DOC, DocFormat.RTF, DocFormat.HTML, DocFormat.TXT],
    "sheet": [DocFormat.XLSX, DocFormat.XLSM, DocFormat.CSV, DocFormat.XLS, DocFormat.ODS],
    "slides": [DocFormat.PPTX, DocFormat.PPT, DocFormat.ODP],
}
NATIVE = {"writer": DocFormat.DOCX, "sheet": DocFormat.XLSX, "slides": DocFormat.PPTX}
LEGACY = {DocFormat.DOC: "doc", DocFormat.RTF: "rtf", DocFormat.XLS: "xls", DocFormat.PPT: "ppt",
          DocFormat.ODS: "ods", DocFormat.ODP: "odp"}

FILTER_TEXT = {
    DocFormat.DOCX: "Word (*.docx)", DocFormat.DOC: "Word 97-2003 (*.doc)", DocFormat.RTF: "Rich Text (*.rtf)",
    DocFormat.HTML: "HTML (*.html *.htm)", DocFormat.TXT: tr('Văn bản (*.txt)'),
    DocFormat.XLSX: "Excel (*.xlsx)", DocFormat.XLSM: tr('Excel có macro (*.xlsm)'), DocFormat.CSV: "CSV (*.csv)",
    DocFormat.XLS: "Excel 97-2003 (*.xls)", DocFormat.ODS: "OpenDocument (*.ods)", DocFormat.PPTX: "PowerPoint (*.pptx)",
    DocFormat.PPT: "PowerPoint 97-2003 (*.ppt)", DocFormat.ODP: "OpenDocument (*.odp)", DocFormat.PDF: "PDF (*.pdf)",
}


def format_for_path(path: Path, default: DocFormat) -> DocFormat:
    return EXTENSION_FORMAT.get(path.suffix.lower(), default)


def _module_io(module: str):
    return importlib.import_module({
        "writer": "minioffice.modules.writer.writer_io",
        "sheet": "minioffice.modules.sheet.workbook_io",
        "slides": "minioffice.modules.slides.pptx_io",
    }[module])


def export(module: str, payload: Any, path: Path, fmt: DocFormat, backup: bool = True) -> list[str]:
    """Save *payload* of *module* to *path* in *fmt*. Returns non-fatal warnings."""
    io = _module_io(module)
    warnings: list[str] = []
    if fmt in LEGACY:
        if not cm.libreoffice_available():
            raise cm.ConversionError(tr('Cần cài LibreOffice để lưu định dạng .{ext}. Hãy lưu định dạng hiện đại '
                                        'hoặc cài LibreOffice: {url}', ext=LEGACY[fmt], url=cm.LIBREOFFICE_DOWNLOAD_URL))
        native = NATIVE[module]

        def write_legacy(tmp: Path) -> None:
            stage_dir = tmp.parent / (tmp.name + ".stage")
            stage_dir.mkdir(exist_ok=True)
            try:
                staged = stage_dir / ("document." + native.value)
                warnings.extend(io.save(payload, staged, native) or [])
                converted = cm.convert(staged, LEGACY[fmt], out_dir=stage_dir)
                shutil.copyfile(converted, tmp)
            finally:
                shutil.rmtree(stage_dir, ignore_errors=True)

        safe_save(path, write_legacy, backup=backup)
        return warnings

    def write(tmp: Path) -> None:
        warnings.extend(io.save(payload, tmp, fmt) or [])

    safe_save(path, write, backup=backup)
    return warnings
