"""Name box and formula bar."""
from __future__ import annotations

from typing import TYPE_CHECKING

from PySide6.QtCore import QEvent, QSize, Qt
from PySide6.QtGui import QKeyEvent
from PySide6.QtWidgets import QFrame, QHBoxLayout, QLineEdit, QMenu, QToolButton, QWidget

from minioffice.i18n import tr
from minioffice.modules.sheet.formula_bar.references import ReferenceEdit
from minioffice.modules.sheet.resources.icons import icon

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.widget import SheetTab


class FormulaEdit(ReferenceEdit):
    """The formula line. Enter commits, Esc cancels, Tab commits and moves right."""

    def focusInEvent(self, e) -> None:  # noqa: N802 - Qt API
        super().focusInEvent(e)
        self.tab.edit_started(self)

    def keyPressEvent(self, e: QKeyEvent) -> None:  # noqa: N802 - Qt API
        if e.key() == Qt.Key.Key_Escape:
            self.tab.cancel_formula()
            return
        if e.key() in (Qt.Key.Key_Tab, Qt.Key.Key_Backtab):
            self.tab.commit_formula(0, 1 if e.key() == Qt.Key.Key_Tab else -1)
            return
        super().keyPressEvent(e)

    def event(self, e: QEvent) -> bool:
        if e.type() == QEvent.Type.KeyPress and e.key() in (Qt.Key.Key_Tab, Qt.Key.Key_Backtab):
            self.keyPressEvent(e)
            return True
        return super().event(e)


class FormulaBar(QWidget):
    def __init__(self, tab: "SheetTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("FormulaBar")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        h = QHBoxLayout(self)
        h.setContentsMargins(6, 3, 8, 3)
        h.setSpacing(3)
        self.name_box = QLineEdit()
        self.name_box.setObjectName("NameBox")
        self.name_box.setFixedWidth(110)
        self.name_box.setToolTip(tr("Địa chỉ ô đang chọn. Gõ ô, vùng (B2:D9) hoặc tên đã đặt rồi Enter để đi tới; gõ tên mới để đặt tên cho vùng chọn"))
        self.name_box.returnPressed.connect(lambda: tab.ctl.fml.name_box_entered(self.name_box.text()))
        h.addWidget(self.name_box)
        self.names = self._button("down", tr("Các tên đã đặt"))
        self.names.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        self.menu = QMenu(self)
        self.menu.aboutToShow.connect(self._fill)
        self.names.setMenu(self.menu)
        h.addWidget(self.names)
        line = QFrame()
        line.setObjectName("RibbonSeparator")
        line.setFrameShape(QFrame.Shape.VLine)
        h.addWidget(line)
        self.cancel = self._button("close", tr("Hủy (Esc)"))
        self.cancel.clicked.connect(lambda: tab.cancel_formula())
        self.enter = self._button("check", tr("Nhập (Enter)"))
        self.enter.clicked.connect(lambda: tab.commit_formula(0, 0))
        self.fx = self._button("fx", tr("Chèn hàm (Shift+F3)"))
        self.fx.clicked.connect(lambda: tab.commands.action("formula.insert").trigger())
        for b in (self.cancel, self.enter, self.fx):
            h.addWidget(b)
        self.edit = FormulaEdit(tab)
        self.edit.setObjectName("FormulaEdit")
        self.edit.setPlaceholderText(tr("Nhập giá trị hoặc công thức, ví dụ =SUM(A1:A10)"))
        self.edit.returnPressed.connect(lambda: tab.commit_formula(1, 0))
        h.addWidget(self.edit, 1)
        self.set_editing(False)

    def _button(self, ic: str, tip: str) -> QToolButton:
        b = QToolButton(self)
        b.setIcon(icon(ic))
        b.setIconSize(QSize(15, 15))
        b.setAutoRaise(True)
        b.setToolTip(tip)
        b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
        return b

    def set_editing(self, on: bool) -> None:
        self.cancel.setEnabled(on)
        self.enter.setEnabled(on)

    def _fill(self) -> None:
        self.menu.clear()
        names = self.tab.doc.names()
        for n in sorted(names, key=str.lower):
            self.menu.addAction(f"{n}   {names[n]}".replace("&", "&&"), lambda n=n: self.tab.ctl.fml.goto_name(n))
        if not names:
            self.menu.addAction(tr("(chưa có tên nào)")).setEnabled(False)
        self.menu.addSeparator()
        self.menu.addAction(self.tab.commands.action("formula.names"))
