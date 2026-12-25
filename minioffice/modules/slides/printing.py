"""Pages for printing, preview and PDF: full slides, notes pages, handouts and the outline."""
from __future__ import annotations

import math
from pathlib import Path
from typing import Any, Callable, Iterator

from PySide6.QtCore import QMarginsF, QRectF, QSizeF, Qt
from PySide6.QtGui import QColor, QImage, QPageLayout, QPageSize, QPainter, QPdfWriter, QPen, QTextDocument

from minioffice.i18n import tr
from minioffice.modules.slides.render import RenderOptions

LAYOUTS = {"slides": tr("Mỗi trang một slide"), "notes": tr("Trang ghi chú"), "h2": tr("Tờ phát 2 slide"), "h3": tr("Tờ phát 3 slide, có dòng kẻ"), "h4": tr("Tờ phát 4 slide"),
           "h6": tr("Tờ phát 6 slide"), "h9": tr("Tờ phát 9 slide"), "outline": tr("Dàn ý")}
COLORS = {"color": tr("Màu"), "gray": tr("Thang độ xám"), "bw": tr("Đen trắng")}
_GRID = {"h2": (1, 2), "h3": (1, 3), "h4": (2, 2), "h6": (2, 3), "h9": (3, 3)}


def indices(doc: Any, spec: str = "", hidden: bool = False) -> list[int]:
    """Slides of a range such as "1-3, 7"; an empty text means all."""
    n = len(doc)
    if spec.strip():
        out: list[int] = []
        for part in spec.replace(";", ",").split(","):
            a, dash, b = part.strip().partition("-")
            if not a.strip().isdigit() or (dash and not b.strip().isdigit()):
                raise ValueError(tr("Phạm vi slide chưa đúng, ví dụ: 1-3, 7"))
            out += [i - 1 for i in range(int(a), int(b or a) + 1) if 1 <= i <= n]
        return list(dict.fromkeys(out))
    return [i for i in range(n) if hidden or not doc.is_hidden(doc.slides[i])]


def _outline(doc: Any, items: list[int]) -> QTextDocument:
    from html import escape

    html = []
    for i in items:
        slide = doc.slides[i]
        html.append(f"<p style='margin-top:10px;margin-bottom:2px'><b>{i + 1}. {escape(doc.slide_title(slide))}</b></p>")
        title = doc.title_shape(slide)
        for shp in slide.shapes:
            if (title is not None and shp._element is title._element) or not shp.has_text_frame:
                continue
            for p in shp.text_frame.paragraphs:
                if p.text.strip():
                    html.append(f"<p style='margin:0 0 0 {24 + 18 * p.level}px'>• {escape(p.text)}</p>")
    d = QTextDocument()
    d.setDocumentMargin(0)
    d.setHtml("".join(html) or "<p></p>")
    return d


class Pages:
    """The pages of one print job; ``paint(p, number, rect)`` draws a page into *rect*."""

    def __init__(self, doc: Any, renderer: Any, layout: str = "slides", items: list[int] | None = None, mode: str = "color", frame: bool = False) -> None:
        self.doc, self.renderer, self.layout, self.mode, self.frame = doc, renderer, layout, mode, frame
        self.items = indices(doc) if items is None else items
        self.text = None
        if layout == "outline":
            self.text = _outline(doc, self.items)
            self.text.setPageSize(QSizeF(680, 960))
            self.count = self.text.pageCount() if self.items else 0
        elif layout in _GRID:
            a, b = _GRID[layout]
            self.count = math.ceil(len(self.items) / (a * b))
        else:
            self.count = len(self.items)

    def portrait(self) -> bool:
        return self.layout != "slides" or self.doc.size[1] > self.doc.size[0]

    def ratio(self) -> float:
        """Height / width of a page."""
        return self.doc.size[1] / self.doc.size[0] if self.layout == "slides" else 297 / 210

    def _slide(self, p: QPainter, i: int, box: QRectF, frame: bool) -> QRectF:
        w, h = self.doc.size
        k = min(box.width() / w, box.height() / h)
        r = QRectF(box.center().x() - w * k / 2, box.center().y() - h * k / 2, w * k, h * k)
        self.renderer.paint(p, self.doc.slides[i], r, RenderOptions(edit_mode=False, color_mode=self.mode))
        if frame:
            p.setPen(QPen(QColor("#6B7280"), max(1.0, box.width() / 900)))
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.drawRect(r)
        return r

    def paint(self, p: QPainter, page: int, rect: QRectF) -> None:
        if not 0 <= page < self.count:
            return
        p.save()
        if self.layout == "slides":
            self._slide(p, self.items[page], rect, self.frame)
        elif self.layout == "notes":
            m = rect.width() * 0.09
            r = self._slide(p, self.items[page], QRectF(rect.x() + m, rect.y() + m, rect.width() - 2 * m, rect.height() * 0.42), True)
            self._text(p, self.doc.notes_text(self.doc.slides[self.items[page]]), QRectF(rect.x() + m, r.bottom() + m * 0.6, rect.width() - 2 * m, rect.bottom() - m - r.bottom() - m * 0.6))
        elif self.layout == "outline":
            m = rect.width() * 0.09
            k = (rect.width() - 2 * m) / 680
            p.translate(rect.x() + m, rect.y() + m)
            p.scale(k, k)
            p.translate(0, -960 * page)
            self.text.drawContents(p, QRectF(0, 960 * page, 680, 960))
        else:
            a, b = _GRID[self.layout]
            m = rect.width() * 0.08
            cw, ch = (rect.width() - 2 * m) / a, (rect.height() - 2.4 * m) / b
            for k, i in enumerate(self.items[page * a * b:(page + 1) * a * b]):
                r, c = divmod(k, a)
                cell = QRectF(rect.x() + m + c * cw, rect.y() + 1.2 * m + r * ch, cw, ch).adjusted(m * 0.15, m * 0.15, -m * 0.15, -m * 0.15)
                if self.layout == "h3":
                    half = QRectF(cell.x(), cell.y(), cell.width() * 0.5, cell.height())
                    self._slide(p, i, half, True)
                    p.setPen(QPen(QColor("#9CA3AF"), max(1.0, rect.width() / 1200)))
                    for n in range(1, 8):
                        y = cell.y() + cell.height() * n / 8
                        p.drawLine(QRectF(half.right() + m * 0.3, y, 1, 1).topLeft(), QRectF(cell.right(), y, 1, 1).topLeft())
                else:
                    self._slide(p, i, cell, True)
        if self.layout != "slides":
            f = p.font()
            f.setPixelSize(max(1, round(rect.width() / 60)))
            p.setFont(f)
            p.setPen(QColor("#4B5563"))
            p.drawText(QRectF(rect.x(), rect.bottom() - rect.width() * 0.06, rect.width() * 0.94, rect.width() * 0.04), Qt.AlignmentFlag.AlignRight, str(page + 1))
        p.restore()

    @staticmethod
    def _text(p: QPainter, text: str, box: QRectF) -> None:
        d = QTextDocument()
        d.setPlainText(text)
        k = box.width() / 640
        d.setTextWidth(640)
        p.save()
        p.translate(box.topLeft())
        p.scale(k, k)
        d.drawContents(p, QRectF(0, 0, 640, box.height() / k))
        p.restore()


def write_pdf(pages: Pages, path: Path, title: str = "", progress: Callable[[int, int], None] | None = None) -> int:
    from minioffice.core.file_manager import safe_save

    if not pages.count:
        return 0
    w, h = pages.doc.size

    def write(tmp: Path) -> None:
        writer = QPdfWriter(str(tmp))
        writer.setCreator("MiniOffice")
        writer.setTitle(title or "MiniPresentation")
        writer.setResolution(200)
        if pages.layout == "slides":
            writer.setPageSize(QPageSize(QSizeF(w / 36000, h / 36000), QPageSize.Unit.Millimeter, "", QPageSize.SizeMatchPolicy.ExactMatch))
        else:
            writer.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
        writer.setPageMargins(QMarginsF(0, 0, 0, 0))
        p = QPainter()
        if not p.begin(writer):
            raise OSError(tr("Không ghi được tệp PDF"))
        for i in range(pages.count):
            if i:
                writer.newPage()
            if progress:
                progress(i, pages.count)
            pages.paint(p, i, QRectF(0, 0, writer.width(), writer.height()))
        p.end()

    safe_save(path, write, backup=False)
    return pages.count


def print_to(printer: Any, pages: Pages, first: int = 1, last: int = 0) -> int:
    printer.setPageOrientation(QPageLayout.Orientation.Portrait if pages.portrait() else QPageLayout.Orientation.Landscape)
    last = min(pages.count, last or pages.count)
    if first > last:
        return 0
    p = QPainter()
    if not p.begin(printer):
        raise OSError(tr("Không mở được máy in"))
    for k, i in enumerate(range(first - 1, last)):
        if k:
            printer.newPage()
        pages.paint(p, i, QRectF(printer.pageLayout().paintRectPixels(printer.resolution())).translated(-printer.pageLayout().paintRectPixels(printer.resolution()).topLeft()))
    p.end()
    return last - first + 1


def write_images(doc: Any, renderer: Any, folder: Path, ext: str, width: int, items: list[int], stem: str = "Slide") -> Iterator[Path]:
    """One picture for each slide."""
    folder.mkdir(parents=True, exist_ok=True)
    for i in items:
        path = folder / f"{stem}{i + 1:02d}.{ext}"
        img = renderer.render_image(doc.slides[i], width, RenderOptions(edit_mode=False))
        if ext == "jpg":
            img = img.convertToFormat(QImage.Format.Format_RGB32)
        if not img.save(str(path), quality=92 if ext == "jpg" else -1):
            raise OSError(tr("Không ghi được {path}", path=path))
        yield path
