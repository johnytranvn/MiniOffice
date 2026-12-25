"""Header bar of MiniWriter: MiniOffice mark, document name, quick commands and the editing mode."""
from __future__ import annotations

from typing import TYPE_CHECKING

from PySide6.QtCore import QRectF, QSize, Qt
from PySide6.QtGui import QColor, QFont, QPainter, QPainterPath
from PySide6.QtWidgets import QComboBox, QHBoxLayout, QLabel, QToolButton, QWidget

from minioffice.i18n import tr
from minioffice.ui.icons import line_icon

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.writer.widget import WriterTab


class MiniOfficeMark(QWidget):
    """The MiniOffice Writer mark (original artwork: a rounded blue square with a folded page and 'W')."""

    def __init__(self) -> None:
        super().__init__()
        self.setFixedSize(26, 26)
        self.setToolTip("MiniOffice Writer")

    def paintEvent(self, _e) -> None:  # noqa: N802 - Qt API
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        r = QRectF(1, 1, 24, 24)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor("#2F6FDE"))
        p.drawRoundedRect(r, 6, 6)
        fold = QPainterPath()
        fold.moveTo(17, 1)
        fold.lineTo(25, 9)
        fold.lineTo(17, 9)
        fold.closeSubpath()
        p.setBrush(QColor("#9CC0FF"))
        p.drawPath(fold)
        f = QFont()
        f.setBold(True)
        f.setPixelSize(13)
        p.setFont(f)
        p.setPen(QColor("#FFFFFF"))
        p.drawText(QRectF(1, 5, 22, 20), Qt.AlignmentFlag.AlignCenter, "W")
        p.end()


class HeaderBar(QWidget):
    def __init__(self, tab: "WriterTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("DocHeader")
        self.setFixedHeight(36)
        h = QHBoxLayout(self)
        h.setContentsMargins(10, 3, 8, 3)
        h.setSpacing(4)
        h.addWidget(MiniOfficeMark())
        brand = QLabel("MiniOffice")
        brand.setObjectName("HeaderBrand")
        h.addWidget(brand)
        h.addSpacing(10)
        self.buttons: dict[str, QToolButton] = {}
        for key, icon in (("save", "save"), ("undo", "undo"), ("redo", "redo"), ("search", "search"),
                          ("print", "print")):
            b = QToolButton()
            b.setAutoRaise(True)
            b.setIconSize(QSize(18, 18))
            b.setDefaultAction(tab.commands.commands[f"header.{key}"].action)
            b.setIcon(line_icon(icon))
            h.addWidget(b)
            self.buttons[key] = b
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
        self.mode.currentIndexChanged.connect(self._mode_changed)
        h.addWidget(self.mode)
        self.collapse = QToolButton()
        self.collapse.setAutoRaise(True)
        self.collapse.setCheckable(True)
        self.collapse.setText("⌃")
        self.collapse.setToolTip(tr("Thu gọn / mở rộng ribbon"))
        self.collapse.toggled.connect(lambda on: tab.set_ribbon_hidden(on))
        h.addWidget(self.collapse)

    def _mode_changed(self, _i: int) -> None:
        locked = self.mode.currentData() == "view"
        if self.tab.act_lock.isChecked() != locked:
            self.tab.act_lock.trigger()

    def sync(self) -> None:
        self.name.setText(self.tab.display_name())
        locked = self.tab.act_lock.isChecked()
        self.mode.blockSignals(True)
        self.mode.setCurrentIndex(1 if locked else 0)
        self.mode.blockSignals(False)
        self.collapse.blockSignals(True)
        self.collapse.setChecked(self.tab.ribbon.collapsed)
        self.collapse.setText("⌄" if self.tab.ribbon.collapsed else "⌃")
        self.collapse.blockSignals(False)
