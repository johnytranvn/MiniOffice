"""The document area: lays out the pages, draws what is visible, and hands mouse and keys to the active tool."""
from __future__ import annotations

from collections import OrderedDict
from typing import TYPE_CHECKING, Any

import pymupdf
from PySide6.QtCore import QPointF, QRectF, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QImage, QPainter, QPen, QPixmap, QPolygonF, QTransform
from PySide6.QtWidgets import QAbstractScrollArea, QFrame

from minioffice.modules.pdf import textsel
from minioffice.modules.pdf.workspace.tools import Tools
from minioffice.ui.theme import current_theme

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.pdf.widget import PdfTab

GAP = 14
PX_PER_PT = 96 / 72
MIN_ZOOM, MAX_ZOOM = 0.1, 16.0
TILE = 1024                        # pixels; pages larger than BIG are drawn in tiles
BIG = 5_000_000
CACHE_BYTES = 160 * 1024 * 1024
MODES = ("single", "continuous", "two", "two_cont")


def qimage(pix: pymupdf.Pixmap) -> QImage:
    return QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format.Format_RGB888).copy()


def matrix_of(m: pymupdf.Matrix) -> QTransform:
    return QTransform(m.a, m.b, m.c, m.d, m.e, m.f)


class PdfView(QAbstractScrollArea):
    pageChanged = Signal(int)
    zoomChanged = Signal(float)

    def __init__(self, tab: "PdfTab") -> None:
        super().__init__()
        self.tab = tab
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.viewport().setMouseTracking(True)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.zoom = 1.0
        self.fit = "width"                   # "", "width" or "page": keeps fitting when the window changes
        self.mode = "continuous"
        self.turn = 0                        # rotation of the view only
        self.hits: list[tuple[int, list[pymupdf.Rect]]] = []
        self.current_hit = -1
        self._current = 0
        self._sizes: list[tuple[float, float]] = []          # as shown, before the rotation of the view
        self._spin: list[pymupdf.Matrix] = []                # page coordinates -> as shown
        self._rects: dict[int, QRectF] = {}                  # pages in the scrolled area, in pixels
        self._rows: list[list[int]] = []
        self._total = (0.0, 0.0)
        self._cache: OrderedDict[tuple, tuple[QPixmap, QPointF, float]] = OrderedDict()
        self._bytes = 0
        self._old: dict[int, QPixmap] = {}                   # last picture of a page, shown stretched until the new one is there
        self._bad: set[int] = set()
        self._texts: OrderedDict[int, textsel.PageText] = OrderedDict()
        self._moving = False
        self._timer = QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.setInterval(0)
        self._timer.timeout.connect(self._render_next)
        self.tools = Tools(self)
        self.reload()

    # --------------------------------------------------------- document
    @property
    def pdf(self) -> Any:
        return self.tab.pdf

    @property
    def doc(self) -> pymupdf.Document:
        return self.tab.pdf.doc

    def reload(self, pages: list[int] | None = None) -> None:
        """The document changed; *pages* names the pages whose picture is out of date (None: all, sizes and order too)."""
        if pages is None:
            self._sizes, self._spin = [], []
            for i in range(self.doc.page_count):
                try:
                    p = self.doc[i]
                    r = p.rect
                    self._sizes.append((max(1.0, r.width), max(1.0, r.height)))
                    self._spin.append(pymupdf.Matrix(p.rotation_matrix))
                except Exception:  # noqa: BLE001 - a damaged page keeps its place
                    self._sizes.append((595.0, 842.0))
                    self._spin.append(pymupdf.Matrix(1, 0, 0, 1, 0, 0))
            self._cache.clear()
            self._bytes = 0
            self._old.clear()
            self._bad.clear()
            self._texts.clear()
            self._current = max(0, min(self._current, len(self._sizes) - 1))
        else:
            for i in pages:
                for k in [k for k in self._cache if k[0] == i]:
                    self._bytes -= self._weight(self._cache.pop(k)[0])
                self._texts.pop(i, None)
                self._bad.discard(i)
                p = self.doc[i]
                self._sizes[i] = (max(1.0, p.rect.width), max(1.0, p.rect.height))
                self._spin[i] = pymupdf.Matrix(p.rotation_matrix)
        self.relayout()

    def text(self, i: int) -> textsel.PageText:
        t = self._texts.get(i)
        if t is None:
            try:
                t = textsel.read(self.doc[i])
            except Exception:  # noqa: BLE001 - damaged page
                t = textsel.PageText()
            self._texts[i] = t
            while len(self._texts) > 40:
                self._texts.popitem(last=False)
        else:
            self._texts.move_to_end(i)
        return t

    # ----------------------------------------------------------- layout
    def scale(self) -> float:
        return self.zoom * PX_PER_PT

    def _shown(self, i: int) -> tuple[float, float]:
        w, h = self._sizes[i]
        return (h, w) if self.turn in (90, 270) else (w, h)

    def _make_rows(self) -> list[list[int]]:
        n = len(self._sizes)
        if self.mode in ("two", "two_cont"):
            return [[i for i in (a, a + 1) if i < n] for a in range(0, n, 2)]
        return [[i] for i in range(n)]

    def relayout(self) -> None:
        s = self.scale()
        self._rows = self._make_rows()
        rows = self._rows
        if self.mode in ("single", "two"):
            rows = [r for r in rows if self._current in r]
        vw, vh = self.viewport().width(), self.viewport().height()
        dims = [(sum(self._shown(i)[0] for i in r) * s + GAP * (len(r) - 1), max(self._shown(i)[1] for i in r) * s) for r in rows]
        width = max((w for w, _h in dims), default=0) + 2 * GAP
        height = sum(h + GAP for _w, h in dims) + GAP
        x_mid = max(width, vw) / 2
        y = GAP + (max(0.0, (vh - height) / 2) if self.mode in ("single", "two") else 0)
        self._rects = {}
        for r, (w, h) in zip(rows, dims):
            x = x_mid - w / 2
            for i in r:
                pw, ph = self._shown(i)
                self._rects[i] = QRectF(x, y + (h - ph * s) / 2, pw * s, ph * s)
                x += pw * s + GAP
            y += h + GAP
        self._total = (width, max(height, y))
        self._moving = True
        for bar, total, seen in ((self.verticalScrollBar(), self._total[1], vh), (self.horizontalScrollBar(), width, vw)):
            bar.setRange(0, max(0, int(total - seen)))
            bar.setPageStep(max(1, seen - 40))
            bar.setSingleStep(40)
        self._moving = False
        self.tools.moved()
        self.viewport().update()
        self.tab.view_moved()

    def offset(self) -> QPointF:
        return QPointF(self.horizontalScrollBar().value(), self.verticalScrollBar().value())

    def page_rect(self, i: int) -> QRectF:
        """The page in the window; empty when it is not laid out."""
        r = self._rects.get(i)
        return r.translated(-self.offset()) if r is not None else QRectF()

    def _turned(self, i: int) -> pymupdf.Matrix:
        """Page coordinates -> points as shown, with the rotation of the view."""
        w, h = self._sizes[i]
        t = {0: (1, 0, 0, 1, 0, 0), 90: (0, 1, -1, 0, h, 0), 180: (-1, 0, 0, -1, w, h), 270: (0, -1, 1, 0, 0, w)}[self.turn]
        return self._spin[i] * pymupdf.Matrix(*t)

    def to_window(self, i: int) -> QTransform:
        """Page coordinates -> pixels in the window."""
        r = self.page_rect(i)
        s = self.scale()
        return matrix_of(self._turned(i)) * QTransform.fromScale(s, s) * QTransform.fromTranslate(r.x(), r.y())

    def rect_in_window(self, i: int, r: pymupdf.Rect) -> QRectF:
        return self.to_window(i).mapRect(QRectF(r.x0, r.y0, r.width, r.height))

    def from_window(self, i: int, p: QPointF, inside: bool = True) -> pymupdf.Point:
        inv, _ok = self.to_window(i).inverted()
        if inside:
            r = self.page_rect(i)
            p = QPointF(max(r.left(), min(r.right(), p.x())), max(r.top(), min(r.bottom(), p.y())))
        q = inv.map(QPointF(p))
        return pymupdf.Point(q.x(), q.y())

    def page_at(self, p: QPointF, near: bool = False) -> int:
        """The page under a point of the window, or -1; with *near* the closest visible page."""
        seen = self.visible_pages()
        for i in seen:
            if self.page_rect(i).contains(p):
                return i
        if near and seen:
            return min(seen, key=lambda i: (abs(self.page_rect(i).center().y() - p.y()) + abs(self.page_rect(i).center().x() - p.x())))
        return -1

    def visible_pages(self) -> list[int]:
        view = QRectF(self.viewport().rect())
        return [i for i in self._rects if self.page_rect(i).intersects(view)]

    # ------------------------------------------------------- navigation
    def current_page(self) -> int:
        return self._current

    def _set_current(self, i: int) -> None:
        if i != self._current and 0 <= i < len(self._sizes):
            self._current = i
            self.pageChanged.emit(i)

    def go_to(self, index: int, point: pymupdf.Point | None = None) -> None:
        """Show a page; *point* (page coordinates) is brought to the upper third of the window."""
        if not 0 <= index < len(self._sizes):
            return
        self._set_current(index)
        if index not in self._rects:
            self.relayout()
        self._moving = True
        r = self._rects[index]
        if point is None:
            self.verticalScrollBar().setValue(int(r.y() - GAP))
            if self.mode in ("two", "two_cont") or r.width() > self.viewport().width():
                self.horizontalScrollBar().setValue(int(r.center().x() - self.viewport().width() / 2))
        else:
            q = self.to_window(index).map(QPointF(point.x, point.y)) + self.offset()
            self.verticalScrollBar().setValue(int(q.y() - self.viewport().height() / 3))
            if not 40 < q.x() - self.offset().x() < self.viewport().width() - 40:
                self.horizontalScrollBar().setValue(int(q.x() - self.viewport().width() / 2))
        self._moving = False
        self.viewport().update()

    def step_page(self, d: int) -> None:
        row = next((k for k, r in enumerate(self._rows) if self._current in r), 0)
        k = row + d
        if 0 <= k < len(self._rows):
            self.go_to(self._rows[k][0])

    def set_mode(self, mode: str) -> None:
        self.mode = mode
        self.relayout()
        self.refit()
        self.go_to(self._current)

    def set_turn(self, degrees: int) -> None:
        self.turn = degrees % 360
        self._old.clear()
        self.relayout()
        self.refit()
        self.go_to(self._current)

    # ------------------------------------------------------------- zoom
    def set_zoom(self, zoom: float, at: QPointF | None = None, fit: str = "") -> None:
        """*at* stays under the mouse."""
        zoom = max(MIN_ZOOM, min(MAX_ZOOM, zoom))
        self.fit = fit
        if abs(zoom - self.zoom) < 1e-4:
            return
        at = at or QPointF(self.viewport().width() / 2, min(self.viewport().height() / 2, 200))
        i = self.page_at(at, near=True)
        hold = self.from_window(i, at, inside=False) if i >= 0 else None
        self.zoom = zoom
        self.relayout()
        if hold is not None:
            q = self.to_window(i).map(QPointF(hold.x, hold.y)) - at
            self._moving = True
            self.verticalScrollBar().setValue(int(self.verticalScrollBar().value() + q.y()))
            self.horizontalScrollBar().setValue(int(self.horizontalScrollBar().value() + q.x()))
            self._moving = False
        self.zoomChanged.emit(self.zoom)
        self.viewport().update()

    def _fit_zoom(self, how: str) -> float:
        row = next((r for r in self._rows if self._current in r), None)
        if not row:
            return self.zoom
        rows = [row] if how == "page" or self.mode in ("single", "two") else self._rows
        w = max(sum(self._shown(i)[0] for i in r) for r in rows)
        h = max(self._shown(i)[1] for i in row)
        room = self.viewport().width() - 2 * GAP - GAP * (len(row) - 1) - 4
        z = room / (w * PX_PER_PT)
        return min(z, (self.viewport().height() - 2 * GAP) / (h * PX_PER_PT)) if how == "page" else z

    def fit_width(self) -> None:
        self.set_zoom(self._fit_zoom("width"), fit="width")

    def fit_page(self) -> None:
        self.set_zoom(self._fit_zoom("page"), fit="page")
        self.go_to(self._current)

    def refit(self) -> None:
        if self.fit:
            self.set_zoom(self._fit_zoom(self.fit), fit=self.fit)

    # ---------------------------------------------------------- pictures
    @staticmethod
    def _weight(pm: QPixmap) -> int:
        return pm.width() * pm.height() * 4

    def _keys(self, i: int) -> list[tuple]:
        """The pictures needed for the visible part of a page: (page, scale, turn, tile column, tile row), or one with (-1, -1)."""
        s = round(self.scale() * self.devicePixelRatioF(), 4)
        w, h = (v * s for v in self._shown(i))
        if w * h <= BIG:
            return [(i, s, self.turn, -1, -1)]
        r, dpr = self.page_rect(i), self.devicePixelRatioF()
        seen = QRectF(self.viewport().rect()).intersected(r).translated(-r.topLeft())
        cols = range(int(seen.left() * dpr // TILE), int(max(0, seen.right() * dpr - 1) // TILE) + 1)
        rows = range(int(seen.top() * dpr // TILE), int(max(0, seen.bottom() * dpr - 1) // TILE) + 1)
        return [(i, s, self.turn, c, k) for k in rows for c in cols]

    def _picture(self, key: tuple) -> tuple[QPixmap, QPointF, float]:
        i, s, turn, c, k = key
        page = self.doc[i]
        m = pymupdf.Matrix(turn) * pymupdf.Matrix(s, s)
        box = page.rect * m
        clip = None
        if c >= 0:
            part = pymupdf.Rect(box.x0 + c * TILE, box.y0 + k * TILE, min(box.x1, box.x0 + (c + 1) * TILE), min(box.y1, box.y0 + (k + 1) * TILE))
            clip = (part * ~m).normalize()
        pix = page.get_pixmap(matrix=m, alpha=False, clip=clip)
        return QPixmap.fromImage(qimage(pix)), QPointF(pix.x - box.x0, pix.y - box.y0), s

    def _render_next(self) -> None:
        """One picture for each turn of the event loop, so the window stays usable while pages are drawn."""
        for i in sorted(self.visible_pages(), key=lambda i: abs(i - self._current)):
            for key in self._keys(i):
                if key not in self._cache and i not in self._bad:
                    try:
                        got = self._picture(key)
                    except Exception:  # noqa: BLE001 - damaged page: shown as such, the others go on
                        self._bad.add(i)
                        self.viewport().update()
                        self._timer.start()
                        return
                    self._cache[key] = got
                    self._bytes += self._weight(got[0])
                    if key[3] < 0:
                        self._old[i] = got[0]
                    self._trim()
                    self.viewport().update()
                    self._timer.start()
                    return

    def _trim(self) -> None:
        while self._bytes > CACHE_BYTES and len(self._cache) > 2:
            _k, (pm, _o, _s) = self._cache.popitem(last=False)
            self._bytes -= self._weight(pm)
        for i in [i for i in self._old if abs(i - self._current) > 12]:
            del self._old[i]

    def render_now(self) -> None:
        """Finish all pictures of the visible pages (tests, screenshots)."""
        for _ in range(200):
            before = len(self._cache) + len(self._bad)
            self._render_next()
            if len(self._cache) + len(self._bad) == before:
                break
        self._timer.stop()

    def forget(self) -> None:
        self._timer.stop()
        self._cache.clear()
        self._old.clear()
        self._texts.clear()
        self._bytes = 0

    # ------------------------------------------------------------ paint
    def paintEvent(self, _e: Any) -> None:  # noqa: N802 - Qt API
        p = QPainter(self.viewport())
        dark = current_theme() == "dark"
        p.fillRect(self.viewport().rect(), QColor("#23272E" if dark else "#D5DAE1"))
        dpr = self.devicePixelRatioF()
        missing = False
        for i in self.visible_pages():
            r = self.page_rect(i)
            p.fillRect(r.translated(2, 2), QColor(0, 0, 0, 70 if dark else 40))
            p.fillRect(r, QColor("#FFFFFF"))
            if i in self._bad:
                p.setPen(QColor("#B3261E"))
                from minioffice.i18n import tr

                p.drawText(r, Qt.AlignmentFlag.AlignCenter, tr("Không vẽ được trang này (trang bị hỏng)"))
                continue
            keys = self._keys(i)
            have = [k for k in keys if k in self._cache]
            if len(have) < len(keys):
                missing = True
                if i in self._old:
                    p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform)
                    p.drawPixmap(r, self._old[i], QRectF(self._old[i].rect()))
            for k in have:
                pm, o, _s = self._cache[k]
                self._cache.move_to_end(k)
                x, y = round((r.x() + o.x() / dpr) * dpr) / dpr, round((r.y() + o.y() / dpr) * dpr) / dpr
                p.drawPixmap(QRectF(x, y, pm.width() / dpr, pm.height() / dpr), pm, QRectF(pm.rect()))
            self._paint_hits(p, i)
        self.tools.paint(p)
        p.end()
        if missing and not self._timer.isActive():
            self._timer.start()

    def _paint_hits(self, p: QPainter, i: int) -> None:
        if not self.hits:
            return
        t = self.to_window(i)
        for k, (hp, rects) in enumerate(self.hits):
            if hp == i:
                color = QColor(255, 140, 0, 120) if k == self.current_hit else QColor(255, 225, 0, 90)
                for r in rects:
                    p.fillRect(t.mapRect(QRectF(r.x0, r.y0, r.width, r.height)), color)

    @staticmethod
    def frame(p: QPainter, poly: QPolygonF | QRectF, color: str = "#1A66FF", dashed: bool = False, width: float = 1.2) -> None:
        pen = QPen(QColor(color), width)
        if dashed:
            pen.setStyle(Qt.PenStyle.DashLine)
        p.setPen(pen)
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.drawRect(poly) if isinstance(poly, QRectF) else p.drawPolygon(poly)

    # ----------------------------------------------------------- events
    def resizeEvent(self, e: Any) -> None:  # noqa: N802
        super().resizeEvent(e)
        self.relayout()
        self.refit()

    def scrollContentsBy(self, _dx: int, _dy: int) -> None:  # noqa: N802
        self.viewport().update()
        self.tools.moved()
        self.tab.view_moved()
        if self._moving or self.mode in ("single", "two"):
            return
        mid = self.offset().y() + self.viewport().height() * 0.4
        best = min(self._rects, key=lambda i: (max(self._rects[i].top() - mid, 0, mid - self._rects[i].bottom()), i), default=self._current)
        if not (self.mode == "two_cont" and any(best in r and self._current in r for r in self._rows)):
            self._set_current(best)

    def wheelEvent(self, e: Any) -> None:  # noqa: N802
        d = e.angleDelta().y()
        if e.modifiers() & Qt.KeyboardModifier.ControlModifier:
            if d:
                self.set_zoom(self.zoom * (1.15 if d > 0 else 1 / 1.15), e.position())
            return
        bar = self.verticalScrollBar()
        if self.mode in ("single", "two") and d and (bar.value() == (bar.minimum() if d > 0 else bar.maximum())):
            before = self._current
            self.step_page(-1 if d > 0 else 1)
            if d > 0 and before != self._current:
                bar.setValue(bar.maximum())
            return
        super().wheelEvent(e)

    def mousePressEvent(self, e: Any) -> None:  # noqa: N802
        self.setFocus()
        self.tools.press(e)

    def mouseMoveEvent(self, e: Any) -> None:  # noqa: N802
        self.tools.move(e)

    def mouseReleaseEvent(self, e: Any) -> None:  # noqa: N802
        self.tools.release(e)

    def mouseDoubleClickEvent(self, e: Any) -> None:  # noqa: N802
        self.tools.double(e)

    def contextMenuEvent(self, e: Any) -> None:  # noqa: N802
        self.tools.context(e)

    def keyPressEvent(self, e: Any) -> None:  # noqa: N802
        if self.tools.key(e):
            return
        k = e.key()
        ctrl = e.modifiers() & Qt.KeyboardModifier.ControlModifier
        bar = self.verticalScrollBar()
        if k in (Qt.Key.Key_PageDown, Qt.Key.Key_PageUp) and (ctrl or self.mode in ("single", "two") and bar.value() == (bar.maximum() if k == Qt.Key.Key_PageDown else 0)):
            self.step_page(1 if k == Qt.Key.Key_PageDown else -1)
        elif k == Qt.Key.Key_PageDown or k == Qt.Key.Key_Space and not e.modifiers():
            bar.setValue(bar.value() + bar.pageStep())
        elif k == Qt.Key.Key_PageUp or k == Qt.Key.Key_Space:
            bar.setValue(bar.value() - bar.pageStep())
        elif k == Qt.Key.Key_Home:
            self.go_to(0)
        elif k == Qt.Key.Key_End:
            self.go_to(len(self._sizes) - 1)
        elif k in (Qt.Key.Key_Left, Qt.Key.Key_Right) and self.horizontalScrollBar().maximum() == 0:
            self.step_page(-1 if k == Qt.Key.Key_Left else 1)
        else:
            super().keyPressEvent(e)
