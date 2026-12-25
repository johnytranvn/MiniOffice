"""Rulers above and beside the slide; dragging out of a ruler makes a guide."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QColor, QPainter, QPen
from PySide6.QtWidgets import QWidget

from minioffice.ui.theme import current_theme

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.widget import SlidesTab

CM = 96 / 2.54
SIZE = 18


class Ruler(QWidget):
    def __init__(self, tab: "SlidesTab", horizontal: bool) -> None:
        super().__init__()
        self.tab, self.horizontal = tab, horizontal
        self.mark: float | None = None
        self.setFixedHeight(SIZE) if horizontal else self.setFixedWidth(SIZE)

    def _offset(self) -> float:
        """Position of the slide's origin along this ruler."""
        q = self.tab.canvas.viewport().mapTo(self.tab.center, self.tab.canvas.mapFromScene(QPointF(0, 0)))
        mine = self.mapTo(self.tab.center, self.rect().topLeft())
        return q.x() - mine.x() if self.horizontal else q.y() - mine.y()

    def paintEvent(self, _e: Any) -> None:  # noqa: N802 - Qt API
        dark = current_theme() == "dark"
        p = QPainter(self)
        p.fillRect(self.rect(), QColor("#2B2F36" if dark else "#F4F5F7"))
        z, off = self.tab.canvas.zoom(), self._offset()
        paper = self.tab.scene.paper.rect()
        total = paper.width() if self.horizontal else paper.height()
        length = self.width() if self.horizontal else self.height()
        page = QColor("#3A3F48" if dark else "#FFFFFF")
        a, b = max(0, int(off)), min(length, int(off + total * z))
        p.fillRect(a, 3, b - a, SIZE - 6, page) if self.horizontal else p.fillRect(3, a, SIZE - 6, b - a, page)
        p.setPen(QPen(QColor("#AEB6C2" if dark else "#6B7280"), 1))
        f = p.font()
        f.setPixelSize(9)
        p.setFont(f)
        step = 1
        while CM * z * step < 26:
            step *= 2
        n = int(total / CM) + 1
        for i in range(0, n + 1):
            x = off + i * CM * z
            if i % step == 0:
                text = str(i)
                if self.horizontal:
                    p.drawText(int(x) - 10, 0, 20, SIZE, Qt.AlignmentFlag.AlignCenter, text)
                else:
                    p.save()
                    p.translate(SIZE / 2, x)
                    p.rotate(-90)
                    p.drawText(-10, -SIZE // 2, 20, SIZE, Qt.AlignmentFlag.AlignCenter, text)
                    p.restore()
            if step == 1:
                h = x + CM * z / 2
                if h < off + total * z:
                    p.drawLine(QPointF(h, SIZE / 2 - 2), QPointF(h, SIZE / 2 + 2)) if self.horizontal else p.drawLine(QPointF(SIZE / 2 - 2, h), QPointF(SIZE / 2 + 2, h))
        if self.mark is not None:
            x = off + self.mark * z
            p.setPen(QPen(QColor("#D9572B"), 1))
            p.drawLine(QPointF(x, 0), QPointF(x, SIZE)) if self.horizontal else p.drawLine(QPointF(0, x), QPointF(SIZE, x))
        p.end()

    def mouseReleaseEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        c = self.tab.canvas
        q = c.viewport().mapFromGlobal(e.globalPosition().toPoint())
        if c.viewport().rect().contains(q):
            at = c.mapToScene(q)
            self.tab.ctl.view.add_guide("h" if self.horizontal else "v", at.y() if self.horizontal else at.x())
