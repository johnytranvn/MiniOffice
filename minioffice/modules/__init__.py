"""Office modules. Each module is imported lazily when first used."""
from __future__ import annotations

import importlib

MODULES: dict[str, tuple[str, str, str]] = {
    # key: (python module, widget class, display name)
    "writer": ("minioffice.modules.writer.widget", "WriterTab", "MiniWriter"),
    "sheet": ("minioffice.modules.sheet.widget", "SheetTab", "MiniSpreadsheet"),
    "slides": ("minioffice.modules.slides.widget", "SlidesTab", "MiniPresentation"),
    "pdf": ("minioffice.modules.pdf.widget", "PdfTab", "MiniPDF"),
}


def load_tab_class(key: str):
    mod_name, cls_name, _ = MODULES[key]
    return getattr(importlib.import_module(mod_name), cls_name)
