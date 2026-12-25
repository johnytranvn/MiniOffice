"""Row and column headers: highlight of the selection, resize as one undo step, double-click to fit."""
from __future__ import annotations

from typing import TYPE_CHECKING

from PySide6.QtCore import QRect, QSize, Qt, Signal
from PySide6.QtGui import QColor, QPainter, QPen
from PySide6.QtWidgets import QHeaderView

from minioffice.ui.theme import PALETTES, current_theme

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.workspace.grid_view import GridView


class GridHeader(QHeaderView):
    resizeDone = Signal(int, int)   # section, new size on screen
    fitRequested = Signal(int)

    def __init__(self, orientation: Qt.Orientation, view: "GridView") -> None:
        super().__init__(orientation, view)
        self.view = view
        self.setSectionsClickable(True)
        self.setHighlightSections(True)
        self.setMinimumSectionSize(2)
        self.setDefaultAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._resized: tuple[int, int] | None = None
        self.sectionResized.connect(self._remember)
        self.sectionHandleDoubleClicked.connect(self.fitRequested)

    def _remember(self, index: int, _old: int, new: int) -> None:
        if self._pressed:
            self._resized = (index, new)

    _pressed = False

    def mousePressEvent(self, e) -> None:  # noqa: N802 - Qt API
        self._pressed, self._resized = True, None
        self.view.activated_pane()
        super().mousePressEvent(e)

    def mouseReleaseEvent(self, e) -> None:  # noqa: N802 - Qt API
        super().mouseReleaseEvent(e)
        self._pressed = False
        if self._resized is not None:
            done, self._resized = self._resized, None
            self.resizeDone.emit(*done)

    def sizeHint(self) -> QSize:  # noqa: N802 - Qt API
        s = super().sizeHint()
        z = self.view.zoom
        if self.orientation() == Qt.Orientation.Horizontal:
            return QSize(s.width(), max(18, round(21 * z)))
        rows = self.model().rowCount() if self.model() is not None else 100
        return QSize(max(34, round((14 + 7.5 * len(str(rows))) * max(0.7, z))), s.height())

    def paintSection(self, p: QPainter, rect: QRect, index: int) -> None:  # noqa: N802 - Qt API
        if not rect.isValid():
            return
        c = PALETTES[current_theme()]
        horizontal = self.orientation() == Qt.Orientation.Horizontal
        state = self.view.header_state(horizontal, index)
        p.save()
        p.fillRect(rect, QColor(c["selection"] if state == 2 else (c["panel2"] if state else c["panel"])))
        p.setPen(QPen(QColor(c["border"]), 1))
        p.drawLine(rect.bottomLeft(), rect.bottomRight())
        p.drawLine(rect.topRight(), rect.bottomRight())
        if state:
            p.setPen(QPen(QColor(c["accent"]), 2))
            if horizontal:
                p.drawLine(rect.left(), rect.bottom(), rect.right(), rect.bottom())
            else:
                p.drawLine(rect.right(), rect.top(), rect.right(), rect.bottom())
        f = self.font()
        f.setPointSizeF(max(6.0, 9 * min(1.6, self.view.zoom)))
        f.setBold(state == 2)
        p.setFont(f)
        p.setPen(QColor(c["accent"] if state else c["text"]))
        p.drawText(rect, int(Qt.AlignmentFlag.AlignCenter),
                   str(self.model().headerData(index, self.orientation(), Qt.ItemDataRole.DisplayRole)))
        level = self.view.outline_level(horizontal, index)
        if level:  # small bars show the outline level of grouped rows/columns
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor("#E69500"))
            for k in range(min(level, 4)):
                if horizontal:
                    p.drawRect(rect.left(), rect.top() + 1 + 3 * k, rect.width(), 2)
                else:
                    p.drawRect(rect.left() + 1 + 3 * k, rect.top(), 2, rect.height())
        p.restore()
