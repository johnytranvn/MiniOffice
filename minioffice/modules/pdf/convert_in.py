"""Other files to PDF: pictures, text, web pages and Office documents (with MiniOffice's own modules, or LibreOffice when it is installed)."""
from __future__ import annotations

import tempfile
from pathlib import Path
from typing import Any

import pymupdf

from minioffice.core.paths import temp_dir
from minioffice.modules.pdf import engines
from minioffice.modules.pdf.pdf_io import PdfError
from minioffice.modules.pdf.textbox import image_page

from minioffice.i18n import tr

IMAGES = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
WRITER = {".docx", ".doc", ".rtf", ".txt", ".md", ".html", ".htm"}
SHEET = {".xlsx", ".xlsm", ".xls", ".ods", ".csv"}
SLIDES = {".pptx", ".ppt", ".odp"}
OFFICE = WRITER | SHEET | SLIDES
ALL = IMAGES | OFFICE | {".pdf"}


def pattern(kinds: set[str]) -> str:
    return " ".join("*" + k for k in sorted(kinds))


def images_to_pdf(items: list[bytes], paper: tuple[float, float] | None = None, margin: float = 0) -> bytes:
    """One page for each picture (each frame of a TIFF); *paper* None makes the page as large as the picture."""
    import io

    from PIL import Image, ImageSequence

    out = pymupdf.open()
    for raw in items:
        try:
            im = Image.open(io.BytesIO(raw))
            frames = [raw]
            if getattr(im, "n_frames", 1) > 1 and im.format == "TIFF":
                frames = []
                for f in ImageSequence.Iterator(im):
                    buf = io.BytesIO()
                    f.convert("RGB" if f.mode not in ("1", "L", "RGB") else f.mode).save(buf, "PNG", dpi=f.info.get("dpi", (96, 96)))
                    frames.append(buf.getvalue())
            for data in frames:
                src = image_page(data)
                r = src[0].rect
                if paper is None:
                    out.insert_pdf(src)
                    continue
                w, h = paper if (r.width <= r.height) == (paper[0] <= paper[1]) else (paper[1], paper[0])
                page = out.new_page(width=w, height=h)
                box = page.rect + (margin, margin, -margin, -margin)
                k = min(box.width / r.width, box.height / r.height)
                c = (box.tl + box.br) / 2
                page.show_pdf_page(pymupdf.Rect(c.x - r.width * k / 2, c.y - r.height * k / 2, c.x + r.width * k / 2, c.y + r.height * k / 2), src)
        except (OSError, ValueError, Image.DecompressionBombError) as exc:
            raise PdfError(tr("Không đọc được hình ảnh: {exc}", exc=exc)) from exc
    if not out.page_count:
        raise PdfError(tr("Không có hình ảnh nào"))
    return out.tobytes(garbage=3, deflate=True)


def with_libreoffice(path: Path) -> bytes:
    """For a worker thread."""
    from minioffice.office_compatibility import conversion_manager as cm

    folder = Path(tempfile.mkdtemp(prefix="to_pdf_", dir=temp_dir()))
    try:
        return cm.convert(path, "pdf", folder).read_bytes()
    except cm.ConversionError as exc:
        raise PdfError(str(exc)) from exc
    finally:
        import shutil

        shutil.rmtree(folder, ignore_errors=True)


def with_minioffice(imported: Any) -> bytes:
    """Draw a document that was read by MiniOffice's importer. Must run in the GUI thread (text layout)."""
    from minioffice.modules import load_tab_class

    out = Path(tempfile.mkdtemp(prefix="to_pdf_", dir=temp_dir())) / "out.pdf"
    tab = None
    try:
        if imported.module == "writer":
            from minioffice.modules.writer import writer_io

            tab = load_tab_class("writer")(imported)
            writer_io.export_pdf(tab.data.qdoc, out, tab.data.session.page, tab._print_floats())
        elif imported.module == "sheet":
            from minioffice.modules.sheet import printing

            tab = load_tab_class("sheet")(imported)
            if not printing.export_pdf(str(out), tab.doc, tab.ctl.file.sheets_to_print("all"), imported.original_path.stem):
                raise PdfError(tr("Trang tính trống, không có gì để in"))
        elif imported.module == "slides":
            from minioffice.modules.slides.render import SlideRenderer
            from minioffice.modules.slides.widget import export_pdf_builtin

            export_pdf_builtin(imported.payload, SlideRenderer(imported.payload.prs), out)
        else:
            raise PdfError(tr("Không chuyển được loại tệp này sang PDF"))
        data = out.read_bytes() if out.exists() else b""
        with pymupdf.open(stream=data, filetype="pdf") as doc:
            if not doc.page_count:
                raise PdfError(tr("Tệp tạo ra bị rỗng"))
        return data
    finally:
        if tab is not None:
            tab.set_unmodified()
            tab.close_resources()
            tab.deleteLater()
        import shutil

        shutil.rmtree(out.parent, ignore_errors=True)


def libreoffice_ready() -> bool:
    return engines.usable("libreoffice")
