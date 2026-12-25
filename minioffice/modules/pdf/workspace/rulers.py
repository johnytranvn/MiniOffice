"""Rulers above and beside the pages, in centimetres from the corner of the current page."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QColor, QPainter, QPen
from PySide6.QtWidgets import QWidget

from minioffice.ui.theme import current_theme

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.pdf.widget import PdfTab

SIZE = 18
CM = 72 / 2.54


class Ruler(QWidget):
    def __init__(self, tab: "PdfTab", horizontal: bool) -> None:
        super().__init__()
        self.tab, self.horizontal = tab, horizontal
        self.setFixedHeight(SIZE) if horizontal else self.setFixedWidth(SIZE)

    def paintEvent(self, _e: Any) -> None:  # noqa: N802 - Qt API
        dark = current_theme() == "dark"
        p = QPainter(self)
        p.fillRect(self.rect(), QColor("#2B2F36" if dark else "#F4F5F7"))
        r = self.tab.view.page_rect(self.tab.view.current_page())
        off, size = (r.x(), r.width()) if self.horizontal else (r.y(), r.height())
        length = self.width() if self.horizontal else self.height()
        a, b = max(0, int(off)), min(length, int(off + size))
        paper = QColor("#3A3F48" if dark else "#FFFFFF")
        p.fillRect(a, 3, b - a, SIZE - 6, paper) if self.horizontal else p.fillRect(3, a, SIZE - 6, b - a, paper)
        p.setPen(QPen(QColor("#AEB6C2" if dark else "#6B7280"), 1))
        f = p.font()
        f.setPixelSize(9)
        p.setFont(f)
        cm = CM * self.tab.view.scale()
        step = next((s for s in (1, 2, 5, 10, 20, 50) if cm * s >= 26), 100)
        for i in range(0, int(size / cm) + 1, step):
            x = off + i * cm
            if not -20 < x < length + 20:
                continue
            if self.horizontal:
                p.drawText(int(x) - 10, 0, 20, SIZE, Qt.AlignmentFlag.AlignCenter, str(i))
            else:
                p.save()
                p.translate(SIZE / 2, x)
                p.rotate(-90)
                p.drawText(-10, -SIZE // 2, 20, SIZE, Qt.AlignmentFlag.AlignCenter, str(i))
                p.restore()
            h = x + cm * step / 2
            if h < off + size:
                p.drawLine(QPointF(h, SIZE / 2 - 2), QPointF(h, SIZE / 2 + 2)) if self.horizontal else p.drawLine(QPointF(SIZE / 2 - 2, h), QPointF(SIZE / 2 + 2, h))
        p.end()
