"""Header bar of MiniPDF: mark, quick commands, file name, search box, user and settings."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QRectF, QSize, Qt
from PySide6.QtGui import QColor, QPainter, QPainterPath
from PySide6.QtWidgets import QComboBox, QHBoxLayout, QLabel, QMenu, QToolButton, QWidget

from minioffice.i18n import tr
from minioffice.modules.pdf.resources.icons import icon

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.pdf.widget import PdfTab


class PdfMark(QWidget):
    """The MiniPDF mark (original artwork: a sheet with a folded corner and three lines on a rounded red square)."""

    def __init__(self) -> None:
        super().__init__()
        self.setFixedSize(26, 26)
        self.setToolTip("MiniOffice MiniPDF")

    def paintEvent(self, _e: Any) -> None:  # noqa: N802 - Qt API
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor("#B8323A"))
        p.drawRoundedRect(QRectF(1, 1, 24, 24), 6, 6)
        sheet = QPainterPath()
        sheet.moveTo(7, 5)
        for x, y in ((15, 5), (19, 9), (19, 21), (7, 21)):
            sheet.lineTo(x, y)
        sheet.closeSubpath()
        p.setBrush(QColor("#FFFFFF"))
        p.drawPath(sheet)
        fold = QPainterPath()
        fold.moveTo(15, 5)
        fold.lineTo(19, 9)
        fold.lineTo(15, 9)
        fold.closeSubpath()
        p.setBrush(QColor("#EBA9AD"))
        p.drawPath(fold)
        p.setBrush(QColor("#B8323A"))
        for y, w in ((11.5, 8), (14.5, 8), (17.5, 5)):
            p.drawRect(QRectF(9, y, w, 1.4))
        p.end()


class HeaderBar(QWidget):
    def __init__(self, tab: "PdfTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("DocHeader")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        self.setFixedHeight(36)
        h = QHBoxLayout(self)
        h.setContentsMargins(10, 3, 8, 3)
        h.setSpacing(4)
        h.addWidget(PdfMark())
        brand = QLabel("MiniPDF")
        brand.setObjectName("HeaderBrand")
        h.addWidget(brand)
        h.addSpacing(10)
        for cid in ("file.save", "home.undo", "home.redo", "file.open", "file.print", "home.find"):
            h.addWidget(self._button(cid))
        h.addStretch(1)
        self.name = QLabel()
        self.name.setObjectName("HeaderDocName")
        self.name.setAlignment(Qt.AlignmentFlag.AlignCenter)
        h.addWidget(self.name)
        h.addStretch(1)
        self.mode = QComboBox()
        self.mode.setObjectName("HeaderMode")
        self.mode.addItem(tr("Chỉnh sửa"), False)
        self.mode.addItem(tr("Chỉ xem"), True)
        self.mode.setToolTip(tr("Chế độ: chỉnh sửa hoặc chỉ xem"))
        self.mode.activated.connect(lambda _i: tab.set_read_only(self.mode.currentData()))
        h.addWidget(self.mode)
        self.user = QToolButton()
        self.user.setObjectName("HeaderUser")
        self.user.setAutoRaise(True)
        self.user.setToolTip(tr("Tên ghi vào nhận xét và con dấu; nhấn để đổi"))
        self.user.clicked.connect(tab.ctl.file.settings)
        h.addWidget(self.user)
        self.options = QToolButton()
        self.options.setAutoRaise(True)
        self.options.setIcon(icon("options"))
        self.options.setIconSize(QSize(18, 18))
        self.options.setToolTip(tr("Tùy chọn giao diện"))
        self.options.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        menu = QMenu(self)
        for cid in ("view.nav", "view.right_panel", "view.rulers", "view.collapse", None, "view.theme", "plugins.settings", "ai.settings"):
            menu.addSeparator() if cid is None else menu.addAction(tab.commands.action(cid))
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
        return b

    def sync(self) -> None:
        self.name.setText(self.tab.display_name())
        self.mode.setCurrentIndex(1 if self.tab.read_only else 0)
        self.user.setText(self.tab.ctl.annot.author())


class FindBar(QWidget):
    """Search in the document, above the pages."""

    def __init__(self, tab: "PdfTab") -> None:
        super().__init__()
        from PySide6.QtWidgets import QLineEdit

        self.tab = tab
        self.setObjectName("PdfFindBar")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        h = QHBoxLayout(self)
        h.setContentsMargins(8, 4, 8, 4)
        self.box = QLineEdit()
        self.box.setPlaceholderText(tr("Tìm trong PDF..."))
        self.box.setMaximumWidth(280)
        self.box.setClearButtonEnabled(True)
        self.box.returnPressed.connect(tab.ctl.view.find_next)
        self.box.textChanged.connect(lambda t: tab.ctl.view.end_search() if not t else None)
        h.addWidget(self.box)
        for cid in ("home.find_prev", "home.find_next"):
            b = QToolButton()
            b.setDefaultAction(tab.commands.action(cid))
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
            b.setAutoRaise(True)
            h.addWidget(b)
        self.count = QLabel()
        self.count.setObjectName("Muted")
        h.addWidget(self.count)
        for key, text in (("case", tr("Phân biệt hoa thường")), ("whole", tr("Cả từ")), ("accents", tr("Phân biệt dấu")), ("regex", tr("Biểu thức chính quy"))):
            b = QToolButton()
            b.setText(text)
            b.setCheckable(True)
            b.setAutoRaise(True)
            b.setChecked(tab.ctl.view.options[key])
            b.toggled.connect(lambda on, key=key: tab.ctl.view.set_option(key, on))
            h.addWidget(b)
        h.addStretch(1)
        x = QToolButton()
        x.setAutoRaise(True)
        x.setIcon(icon("close"))
        x.setIconSize(QSize(13, 13))
        x.setToolTip(tr("Đóng##bar"))
        x.clicked.connect(self.close_bar)
        h.addWidget(x)
        self.hide()

    def keyPressEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        if e.key() == Qt.Key.Key_Escape:
            self.close_bar()
        else:
            super().keyPressEvent(e)

    def close_bar(self) -> None:
        self.hide()
        self.tab.ctl.view.end_search()
        self.tab.view.setFocus()

    def sync(self) -> None:
        v = self.tab.view
        self.count.setText(f"{v.current_hit + 1} / {len(v.hits)}" if v.hits else (tr("Không có kết quả") if self.box.text().strip() and self.tab.ctl.view.searched() else ""))
