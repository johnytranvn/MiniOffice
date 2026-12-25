"""Page Layout view: the real print pages, one under the other. Only the visible pages are drawn."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QRect, Qt
from PySide6.QtGui import QColor, QImage, QPainter, QPen
from PySide6.QtWidgets import QAbstractScrollArea, QFrame

from minioffice.i18n import tr
from minioffice.modules.sheet import printing
from minioffice.ui.theme import PALETTES, current_theme

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.widget import SheetTab

GAP = 18
KEEP = 12     # page images kept in memory


class PageView(QAbstractScrollArea):
    def __init__(self, tab: "SheetTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("PageView")
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.verticalScrollBar().setSingleStep(40)
        self.images: dict[int, QImage] = {}
        self.reload()

    def reload(self) -> None:
        self.images.clear()
        jobs = printing.jobs(self.tab.doc, [self.tab.ws])
        self.lay, self.model = (jobs[0][1], jobs[0][2]) if jobs else (None, None)
        self._ranges()
        self.viewport().update()

    def page_size(self) -> tuple[int, int]:
        w, h = self.lay.paper
        return round(w * self.tab.zoom), round(h * self.tab.zoom)

    def _ranges(self) -> None:
        if self.lay is None:
            self.verticalScrollBar().setRange(0, 0)
            self.horizontalScrollBar().setRange(0, 0)
            return
        w, h = self.page_size()
        vp = self.viewport()
        self.verticalScrollBar().setPageStep(vp.height())
        self.verticalScrollBar().setRange(0, max(0, len(self.lay.pages) * (h + GAP) + GAP - vp.height()))
        self.horizontalScrollBar().setPageStep(vp.width())
        self.horizontalScrollBar().setRange(0, max(0, w + 2 * GAP - vp.width()))

    def resizeEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().resizeEvent(e)
        self._ranges()

    def wheelEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        if e.modifiers() & Qt.KeyboardModifier.ControlModifier:
            self.tab.ctl.view.zoom_step(1 if e.angleDelta().y() > 0 else -1)
            e.accept()
            return
        super().wheelEvent(e)

    def paintEvent(self, _e: Any) -> None:  # noqa: N802 - Qt API
        p = QPainter(self.viewport())
        c = PALETTES[current_theme()]
        p.fillRect(self.viewport().rect(), QColor(c["page"]))
        if self.lay is None:
            p.setPen(QColor(c["muted"]))
            p.drawText(self.viewport().rect(), Qt.AlignmentFlag.AlignCenter, tr("Trang tính trống, không có gì để in"))
            p.end()
            return
        w, h = self.page_size()
        vp = self.viewport().rect()
        x = max(GAP, (vp.width() - w) // 2) - self.horizontalScrollBar().value()
        top = self.verticalScrollBar().value()
        dpr = self.devicePixelRatioF()
        for i, page in enumerate(self.lay.pages):
            y = GAP + i * (h + GAP) - top
            if y > vp.height() or y + h < 0:
                continue
            img = self.images.pop(i, None)
            if img is None:
                img = printing.page_image(self.tab.doc, self.tab.ws, self.lay, page, self.tab.zoom * dpr, self.model, self.tab.ctl.file._name())
                img.setDevicePixelRatio(dpr)
            self.images[i] = img
            p.drawImage(x, y, img)
            p.setPen(QPen(QColor(c["border"]), 1))
            p.drawRect(QRect(x, y, w, h))
        while len(self.images) > KEEP:
            self.images.pop(next(iter(self.images)))
        p.end()
