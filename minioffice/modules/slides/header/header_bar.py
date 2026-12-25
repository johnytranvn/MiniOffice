"""Header bar of MiniPresentation: MiniOffice mark, file name, quick commands, editing mode and window options."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QRectF, QSize, Qt
from PySide6.QtGui import QColor, QPainter
from PySide6.QtWidgets import QComboBox, QHBoxLayout, QLabel, QMenu, QToolButton, QWidget

from minioffice.i18n import tr
from minioffice.modules.slides.resources.icons import icon

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.widget import SlidesTab


class SlidesMark(QWidget):
    """The MiniPresentation mark (original artwork: a rounded orange square with a screen and two bars)."""

    def __init__(self) -> None:
        super().__init__()
        self.setFixedSize(26, 26)
        self.setToolTip("MiniOffice MiniPresentation")

    def paintEvent(self, _e: Any) -> None:  # noqa: N802 - Qt API
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor("#D9622B"))
        p.drawRoundedRect(QRectF(1, 1, 24, 24), 6, 6)
        p.setBrush(QColor("#FFFFFF"))
        p.drawRoundedRect(QRectF(5, 6, 16, 11), 1.5, 1.5)
        p.drawRect(QRectF(12, 17, 2, 3))
        p.setBrush(QColor("#F2B48F"))
        p.drawRect(QRectF(8, 11, 3, 4))
        p.setBrush(QColor("#D9622B"))
        p.drawRect(QRectF(12, 8.5, 3, 6.5))
        p.end()


class HeaderBar(QWidget):
    def __init__(self, tab: "SlidesTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("DocHeader")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        self.setFixedHeight(36)
        h = QHBoxLayout(self)
        h.setContentsMargins(10, 3, 8, 3)
        h.setSpacing(4)
        h.addWidget(SlidesMark())
        brand = QLabel("MiniPresentation")
        brand.setObjectName("HeaderBrand")
        h.addWidget(brand)
        h.addSpacing(10)
        self.buttons: dict[str, QToolButton] = {}
        for cid in ("file.save", "home.undo", "home.redo", "file.print", "home.find"):
            h.addWidget(self._button(cid))
        h.addStretch(1)
        self.name = QLabel()
        self.name.setObjectName("HeaderDocName")
        self.name.setAlignment(Qt.AlignmentFlag.AlignCenter)
        h.addWidget(self.name)
        h.addStretch(1)
        h.addWidget(self._button("show.start"))
        self.mode = QComboBox()
        self.mode.setObjectName("HeaderMode")
        for text, key in ((tr("Chỉnh sửa"), "edit"), (tr("Chỉ xem"), "view"), (tr("Trình chiếu##show"), "show")):
            self.mode.addItem(text, key)
        self.mode.setToolTip(tr("Chế độ: chỉnh sửa, chỉ xem hoặc trình chiếu"))
        self.mode.activated.connect(self._mode)
        h.addWidget(self.mode)
        self.options = QToolButton()
        self.options.setAutoRaise(True)
        self.options.setIcon(icon("options"))
        self.options.setIconSize(QSize(18, 18))
        self.options.setToolTip(tr("Tùy chọn giao diện"))
        self.options.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        menu = QMenu(self)
        for cid in ("view.nav", "view.notes", "view.right_panel", "view.ruler", "view.grid", "view.guides", "view.collapse", None, "view.theme"):
            if cid is None:
                menu.addSeparator()
            else:
                menu.addAction(tab.commands.action(cid))
        self.options.setMenu(menu)
        h.addWidget(self.options)
        for cid in ("view.full", "view.collapse"):
            h.addWidget(self._button(cid))

    def _button(self, cid: str) -> QToolButton:
        b = QToolButton()
        b.setAutoRaise(True)
        b.setIconSize(QSize(18, 18))
        b.setDefaultAction(self.tab.commands.action(cid))
        b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
        self.buttons[cid] = b
        return b

    def _mode(self, _i: int) -> None:
        key = self.mode.currentData()
        if key == "show":
            self.sync()
            self.tab.ctl.show.from_current()
        else:
            self.tab.set_read_only(key == "view")
            self.sync()

    def sync(self) -> None:
        self.name.setText(self.tab.display_name())
        self.mode.setCurrentIndex(1 if self.tab.read_only else 0)
