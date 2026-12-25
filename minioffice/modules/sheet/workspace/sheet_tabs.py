"""Sheet tab row: navigation arrows, tabs with colours, drag to reorder, add button and menu."""
from __future__ import annotations

from typing import TYPE_CHECKING

from PySide6.QtCore import QSize, Qt
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import QHBoxLayout, QMenu, QTabBar, QToolButton, QWidget

from minioffice.i18n import tr
from minioffice.modules.sheet.resources.icons import icon
from minioffice.modules.sheet.styles import resolve_color, theme_of

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.widget import SheetTab


class SheetTabBar(QTabBar):
    """One tab per sheet, hidden sheets included as invisible tabs, so indexes match the workbook."""

    def __init__(self, tab: "SheetTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("SheetTabs")
        self.setShape(QTabBar.Shape.RoundedSouth)
        self.setExpanding(False)
        self.setMovable(True)
        self.setDrawBase(False)
        self.setUsesScrollButtons(True)
        self.setElideMode(Qt.TextElideMode.ElideNone)
        self.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self._moved = False
        self.tabMoved.connect(self._on_moved)

    def reload(self) -> None:
        wb = self.tab.doc.wb
        self.blockSignals(True)
        while self.count():
            self.removeTab(0)
        for ws in wb.worksheets:
            i = self.addTab(ws.title.replace("&", "&&"))
            self.setTabVisible(i, ws.sheet_state == "visible")
            self.setTabToolTip(i, ws.title)
        self.setCurrentIndex(wb.worksheets.index(self.tab.ws))
        self.blockSignals(False)

    def _on_moved(self, _a: int, _b: int) -> None:
        self._moved = True

    def mouseReleaseEvent(self, e) -> None:  # noqa: N802 - Qt API
        super().mouseReleaseEvent(e)
        if self._moved:
            self._moved = False
            self.tab.ctl.cells.tabs_reordered([self.tabToolTip(i) for i in range(self.count())])

    def paintEvent(self, e) -> None:  # noqa: N802 - Qt API
        super().paintEvent(e)
        p = QPainter(self)
        theme = theme_of(self.tab.doc.wb)
        for i, ws in enumerate(self.tab.doc.wb.worksheets):
            color = resolve_color(ws.sheet_properties.tabColor, theme) if i < self.count() and self.isTabVisible(i) else None
            if color is not None:
                r = self.tabRect(i)
                p.fillRect(r.left() + 6, r.bottom() - 3, r.width() - 14, 3, QColor(color))
        p.end()


class SheetTabRow(QWidget):
    def __init__(self, tab: "SheetTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("SheetTabRow")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        h = QHBoxLayout(self)
        h.setContentsMargins(6, 0, 6, 0)
        h.setSpacing(2)
        self.prev = self._button("prev", tr("Trang tính trước (Ctrl+PageUp)"), lambda: tab.ctl.cells.step_sheet(-1))
        self.next = self._button("next", tr("Trang tính sau (Ctrl+PageDown)"), lambda: tab.ctl.cells.step_sheet(1))
        self.list = self._button("nav", tr("Danh sách trang tính"), None)
        self.menu = QMenu(self)
        self.menu.aboutToShow.connect(self._fill)
        self.list.setMenu(self.menu)
        self.list.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        self.bar = SheetTabBar(tab)
        self.add = self._button("plus", tr("Thêm trang tính (Shift+F11)"), lambda: tab.ctl.cells.add_sheet())
        for w in (self.prev, self.next, self.add, self.list, self.bar):
            h.addWidget(w)
        h.addStretch(1)

    def _button(self, ic: str, tip: str, slot) -> QToolButton:
        b = QToolButton(self)
        b.setIcon(icon(ic))
        b.setIconSize(QSize(14, 14))
        b.setAutoRaise(True)
        b.setToolTip(tip)
        if slot is not None:
            b.clicked.connect(lambda _=False: slot())
        return b

    def _fill(self) -> None:
        self.menu.clear()
        for ws in self.tab.doc.wb.worksheets:
            a = self.menu.addAction(ws.title.replace("&", "&&") + ("" if ws.sheet_state == "visible" else "  " + tr("(đang ẩn)")),
                                    lambda ws=ws: self.tab.show_sheet(ws))
            a.setCheckable(True)
            a.setChecked(ws is self.tab.ws)
