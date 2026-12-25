"""Header bar of MiniSpreadsheet: MiniOffice mark, file name, quick commands, editing mode and window options."""
from __future__ import annotations

from typing import TYPE_CHECKING

from PySide6.QtCore import QRectF, QSize, Qt
from PySide6.QtGui import QColor, QPainter, QPen
from PySide6.QtWidgets import QComboBox, QHBoxLayout, QLabel, QMenu, QToolButton, QWidget

from minioffice.i18n import tr
from minioffice.modules.sheet.resources.icons import icon

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.widget import SheetTab


class SheetMark(QWidget):
    """The MiniSpreadsheet mark (original artwork: a rounded green square with a small grid)."""

    def __init__(self) -> None:
        super().__init__()
        self.setFixedSize(26, 26)
        self.setToolTip("MiniOffice MiniSpreadsheet")

    def paintEvent(self, _e) -> None:  # noqa: N802 - Qt API
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor("#1F9D61"))
        p.drawRoundedRect(QRectF(1, 1, 24, 24), 6, 6)
        p.setBrush(QColor("#A9E5C6"))
        p.drawRect(QRectF(6, 7, 14, 4))
        p.setBrush(Qt.BrushStyle.NoBrush)
        p.setPen(QPen(QColor("#FFFFFF"), 1.4))
        p.drawRect(QRectF(6, 7, 14, 12))
        for a, b, c, d in ((6, 11, 20, 11), (6, 15, 20, 15), (11, 7, 11, 19)):
            p.drawLine(a, b, c, d)
        p.end()


class HeaderBar(QWidget):
    def __init__(self, tab: "SheetTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("DocHeader")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        self.setFixedHeight(36)
        h = QHBoxLayout(self)
        h.setContentsMargins(10, 3, 8, 3)
        h.setSpacing(4)
        h.addWidget(SheetMark())
        brand = QLabel("MiniSpreadsheet")
        brand.setObjectName("HeaderBrand")
        h.addWidget(brand)
        h.addSpacing(10)
        self.buttons: dict[str, QToolButton] = {}
        for cid in ("file.save", "home.undo", "home.redo", "file.print", "file.search"):
            self.buttons[cid] = self._button(cid)
            h.addWidget(self.buttons[cid])
        h.addStretch(1)
        self.name = QLabel()
        self.name.setObjectName("HeaderDocName")
        self.name.setAlignment(Qt.AlignmentFlag.AlignCenter)
        h.addWidget(self.name)
        h.addStretch(1)
        self.mode = QComboBox()
        self.mode.setObjectName("HeaderMode")
        self.mode.addItem(tr("Chỉnh sửa"), "edit")
        self.mode.addItem(tr("Chỉ xem"), "view")
        self.mode.setToolTip(tr("Chế độ: chỉnh sửa hoặc chỉ xem (khóa chỉnh sửa)"))
        self.mode.currentIndexChanged.connect(lambda _i: tab.set_read_only(self.mode.currentData() == "view"))
        h.addWidget(self.mode)
        self.options = QToolButton()
        self.options.setAutoRaise(True)
        self.options.setIcon(icon("options"))
        self.options.setIconSize(QSize(18, 18))
        self.options.setToolTip(tr("Tùy chọn giao diện"))
        self.options.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        menu = QMenu(self)
        for cid in ("view.formula_bar", "view.gridlines", "view.headings", "view.nav", "view.right_panel", "view.collapse", None, "view.theme"):
            if cid is None:
                menu.addSeparator()
            else:
                menu.addAction(tab.commands.action(cid))
        self.options.setMenu(menu)
        h.addWidget(self.options)
        for cid in ("view.full", "view.collapse"):
            self.buttons[cid] = self._button(cid)
            h.addWidget(self.buttons[cid])

    def _button(self, cid: str) -> QToolButton:
        b = QToolButton()
        b.setAutoRaise(True)
        b.setIconSize(QSize(18, 18))
        b.setDefaultAction(self.tab.commands.action(cid))
        b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
        return b

    def sync(self) -> None:
        self.name.setText(self.tab.display_name())
        self.mode.blockSignals(True)
        self.mode.setCurrentIndex(1 if self.tab.read_only else 0)
        self.mode.blockSignals(False)
