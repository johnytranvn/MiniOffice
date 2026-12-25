"""Load/save MiniWriter documents in all supported formats."""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from PySide6.QtGui import QFont, QTextDocument, QTextDocumentWriter

from minioffice.modules.writer.docx_reader import read_docx
from minioffice.modules.writer.docx_session import DocxSession, PageSetup, mm_to_px
from minioffice.modules.writer.docx_writer import write_docx
from minioffice.office_compatibility.format_detector import DocFormat

from minioffice.i18n import tr

TEXT_ENCODINGS = ("utf-8-sig", "utf-16", "cp1258", "cp1252", "latin-1")


@dataclass
class WriterData:
    qdoc: QTextDocument
    session: DocxSession = field(default_factory=DocxSession)
    encoding: str = "utf-8"


def decode_text(raw: bytes) -> tuple[str, str]:
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16"), "utf-16"
    for enc in TEXT_ENCODINGS:
        if enc == "utf-16":
            continue
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace"), "utf-8"


def new_document() -> WriterData:
    qdoc = QTextDocument()
    font = QFont("Calibri")
    font.setPointSizeF(11)
    qdoc.setDefaultFont(font)
    qdoc.setDocumentMargin(24)
    qdoc.setModified(False)
    return WriterData(qdoc)


def _to_gui_thread(qdoc: QTextDocument) -> None:
    """Documents built in a worker thread must be handed over to the GUI thread."""
    from PySide6.QtCore import QCoreApplication, QThread

    app = QCoreApplication.instance()
    if app is not None and QThread.currentThread() is not app.thread():
        qdoc.moveToThread(app.thread())


def load(path: Path, fmt: DocFormat) -> WriterData:
    """*path* is a DOCX, TXT or HTML file (legacy formats are converted beforehand)."""
    if fmt == DocFormat.DOCX:
        qdoc, session = read_docx(path)
        _to_gui_thread(qdoc)
        return WriterData(qdoc, session)
    data = new_document()
    text, enc = decode_text(path.read_bytes())
    data.encoding = "utf-8" if enc == "utf-8-sig" else enc
    if fmt == DocFormat.HTML:
        data.qdoc.setHtml(text)
    else:
        data.qdoc.setPlainText(text)
    data.qdoc.setModified(False)
    _to_gui_thread(data.qdoc)
    return data


def flow_copy(qdoc: QTextDocument) -> QTextDocument:
    """A copy of *qdoc* for formats without page layout: column blocks become plain paragraphs again and the
    automatic soft hyphens are removed."""
    from minioffice.modules.writer import columns as co
    from minioffice.modules.writer import hyphenation as hy

    doc = qdoc.clone()
    for t in reversed(co.column_tables(doc)):
        co.remove_columns(t)
    hy.clear_all(doc)
    return doc


def save(data: WriterData, path: Path, fmt: DocFormat) -> list[str]:
    """Write *data* to *path*. Legacy formats are handled by the document exporter."""
    if fmt == DocFormat.DOCX:
        return write_docx(data.qdoc, data.session, path)
    lost = [tr("Hộp chữ, chữ nghệ thuật và hình nổi ({n}) không lưu được trong định dạng {fmt}; hãy lưu DOCX để "
               "giữ chúng.", n=len(data.session.floats), fmt=fmt.value.upper())] if data.session.floats else []
    if fmt == DocFormat.TXT:
        enc = data.encoding if data.encoding in ("utf-8", "utf-16", "cp1258", "cp1252") else "utf-8"
        text = flow_copy(data.qdoc).toPlainText().replace("\u2028", "\n").replace("\ufffc", "")
        path.write_bytes(text.replace("\n", "\r\n").encode(enc, "replace"))
        return lost
    if fmt == DocFormat.HTML:
        path.write_text(flow_copy(data.qdoc).toHtml(), encoding="utf-8")
        return lost
    raise ValueError(tr('Định dạng {value} không được lưu trực tiếp', value=fmt.value))


def layout_copy(qdoc: QTextDocument, page: PageSetup) -> QTextDocument:
    """A copy of *qdoc* laid out on pages of the document's paper size (96 DPI units)."""
    from PySide6.QtCore import QSizeF

    doc = qdoc.clone()
    fmt = doc.rootFrame().frameFormat()
    for setter in (fmt.setLeftMargin, fmt.setRightMargin, fmt.setTopMargin, fmt.setBottomMargin):
        setter(0)
    doc.rootFrame().setFrameFormat(fmt)
    doc.setPageSize(QSizeF(page.body_width_px, page.body_height_px))
    return doc


def block_pages(qdoc: QTextDocument, page: PageSetup) -> tuple[int, list[int]]:
    """(page count, 1-based page number of every block) for printing on *page*."""
    doc = layout_copy(qdoc, page)
    layout = doc.documentLayout()
    h = page.body_height_px
    pages = []
    b = doc.begin()
    while b.isValid():
        pages.append(int((layout.blockBoundingRect(b).top() + 1) // h) + 1 if h > 0 else 1)
        b = b.next()
    return max(1, doc.pageCount()), pages


def header_footer_rects(page: PageSetup, left: float, width: float):
    """(header rect, footer rect) of a page in 96-DPI page coordinates."""
    from PySide6.QtCore import QRectF

    ph = mm_to_px(page.height_mm)
    top, bottom = mm_to_px(page.top_mm), mm_to_px(page.bottom_mm)
    hy, fy = mm_to_px(page.header_mm), mm_to_px(page.footer_mm)
    head = QRectF(left, hy, width, max(12.0, top - hy - 2))
    foot_h = max(12.0, bottom - fy - 2)
    foot = QRectF(left, ph - fy - foot_h, width, foot_h)
    return head, foot


def header_footer_lines(page: PageSetup, which: str, index: int, count: int, info: dict | None = None) -> list[str]:
    """Lines shown in the header/footer of page *index*: its text (fields resolved) and the page number."""
    from minioffice.modules.writer.docx_session import hf_resolve

    text = page.hf_text(which, index)
    lines = hf_resolve(text, index + 1, count, info).split("\n") if text.strip() else []
    return lines


def draw_header_footer(painter, page: PageSetup, index: int, count: int, left: float, width: float,
                       info: dict | None = None) -> None:
    """Paint the header, footer and page number of page *index* (painter in 96-DPI page coordinates)."""
    from PySide6.QtCore import Qt

    head, foot = header_footer_rects(page, left, width)
    place = page.page_number_place()
    line_h = painter.fontMetrics().height()
    h_lines = header_footer_lines(page, "header", index, count, info)
    f_lines = header_footer_lines(page, "footer", index, count, info)
    if h_lines:
        painter.drawText(head, Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop, "\n".join(h_lines))
    if f_lines:
        rect = foot.adjusted(0, 0, 0, -line_h) if place and place[0] == "footer" else foot
        painter.drawText(rect, Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignBottom, "\n".join(f_lines))
    if place:
        al = {"left": Qt.AlignmentFlag.AlignLeft, "center": Qt.AlignmentFlag.AlignHCenter,
              "right": Qt.AlignmentFlag.AlignRight}[place[1]]
        text = page.page_number_text(index + 1, count)
        if place[0] == "header":
            painter.drawText(head.translated(0, len(h_lines) * line_h), al | Qt.AlignmentFlag.AlignTop, text)
        else:
            painter.drawText(foot, al | Qt.AlignmentFlag.AlignBottom, text)


def _float_place(f, block_top: float, page: PageSetup) -> tuple[int, float, float]:
    """(page index, x, y on that page) of a floating object when printing (96-DPI units)."""
    bh = page.body_height_px
    k = max(0, int((block_top + 0.5) // bh)) if bh > 0 else 0
    left, top = mm_to_px(page.left_mm), mm_to_px(page.top_mm)
    x = f.x + (0.0 if f.h_rel == "page" else left)
    if f.v_rel == "page":
        y = f.y
    elif f.v_rel == "margin":
        y = top + f.y
    else:
        y = top + (block_top - k * bh) + f.y
    return k, x, y


def _draw_floats(painter, items, index: int, behind: bool) -> None:
    from PySide6.QtCore import QRectF
    from PySide6.QtGui import QPainter

    from minioffice.modules.writer.insert_objects import paint_object

    for k, x, y, f, img, spec in items:
        if k != index or f.behind != behind or img.isNull() or getattr(f, "hidden", False):
            continue
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
        painter.translate(x + f.w / 2, y + f.h / 2)
        painter.rotate(f.rot)
        paint_object(painter, QRectF(-f.w / 2, -f.h / 2, f.w, f.h), img, spec)
        painter.restore()


def render_pages(qdoc: QTextDocument, page: PageSetup, printer, info: dict | None = None,
                 floats: list | None = None) -> int:
    """Paint the document on *printer* (a QPrinter / QPdfWriter) page by page.

    Uses the document's own paper size and margins and draws the header, footer and
    page numbers. *floats*: [(anchor block number, FloatObject, QImage[, spec])] drawn behind / in front of the
    text. Returns the number of pages.
    """
    from PySide6.QtCore import QMarginsF, QRectF, QSizeF
    from PySide6.QtGui import QAbstractTextDocumentLayout, QColor, QPageLayout, QPageSize, QPainter

    if info is None:
        info = {"title": qdoc.metaInformation(QTextDocument.MetaInformation.DocumentTitle)}

    printer.setPageLayout(QPageLayout(QPageSize(QSizeF(page.width_mm, page.height_mm), QPageSize.Unit.Millimeter),
                                      QPageLayout.Orientation.Portrait, QMarginsF(0, 0, 0, 0),
                                      QPageLayout.Unit.Millimeter))
    doc = layout_copy(qdoc, page)
    count = max(1, doc.pageCount())
    placed = []
    for item in floats or []:
        number, f, img = item[:3]
        spec = item[3] if len(item) > 3 else None
        block = doc.findBlockByNumber(number)
        top = doc.documentLayout().blockBoundingRect(block).top() if block.isValid() else 0.0
        placed.append((*_float_place(f, top, page), f, img, spec))
    painter = QPainter()
    if not painter.begin(printer):
        raise OSError(tr("Không mở được thiết bị in / file PDF"))
    try:
        scale = printer.resolution() / 96.0
        left, top = mm_to_px(page.left_mm), mm_to_px(page.top_mm)
        bw, bh = page.body_width_px, page.body_height_px
        hf_font = qdoc.defaultFont()
        # the painter is scaled to 96-DPI units, so size the font in those pixels
        hf_font.setPixelSize(max(9, round((qdoc.defaultFont().pointSizeF() - 1) * 96 / 72)))
        from minioffice.modules.writer import line_numbers as lnum

        ln_items = lnum.marks(doc, lnum.get(page), bh)
        ln_font = qdoc.defaultFont()
        ln_font.setPixelSize(max(8, round(qdoc.defaultFont().pointSizeF() * 96 / 72)))
        for i in range(count):
            if i:
                printer.newPage()
            painter.save()
            painter.scale(scale, scale)
            _draw_floats(painter, placed, i, True)
            painter.save()
            painter.translate(left, top - i * bh)
            ctx = QAbstractTextDocumentLayout.PaintContext()
            ctx.clip = QRectF(0, i * bh, bw, bh)
            painter.setClipRect(ctx.clip)
            doc.documentLayout().draw(painter, ctx)
            painter.restore()
            painter.setFont(hf_font)
            painter.setPen(QColor("#404040"))
            draw_header_footer(painter, page, i, count, left, bw, info)
            if ln_items:
                lnum.draw(painter, ln_items, ln_font, left, top - i * bh, "#404040", page=i)
            _draw_floats(painter, placed, i, False)
            painter.restore()
    finally:
        painter.end()
    return count


def export_pdf(qdoc: QTextDocument, path: Path, page: PageSetup | None = None, floats: list | None = None) -> int:
    from PySide6.QtPrintSupport import QPrinter

    printer = QPrinter(QPrinter.PrinterMode.HighResolution)
    printer.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
    printer.setOutputFileName(str(path))
    return render_pages(qdoc, page or PageSetup(), printer, floats=floats)


def export_odt(qdoc: QTextDocument, path: Path) -> bool:
    writer = QTextDocumentWriter(str(path), b"odf")
    return writer.write(flow_copy(qdoc))
