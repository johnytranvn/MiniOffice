"""Small helpers shared by the spreadsheet dialogs."""
from __future__ import annotations

from typing import Any, Iterable

from PySide6.QtCore import QSize, Qt
from PySide6.QtGui import QColor, QIcon, QPixmap
from PySide6.QtWidgets import QColorDialog, QComboBox, QDialog, QDialogButtonBox, QLabel, QPushButton, QTableWidget, QTableWidgetItem, QWidget

from minioffice.i18n import tr


def buttons(dlg: QDialog, ok: str = "", close_only: bool = False) -> QDialogButtonBox:
    b = QDialogButtonBox()
    if close_only:
        b.addButton(tr("Đóng"), QDialogButtonBox.ButtonRole.RejectRole)
    else:
        b.addButton(ok or tr("Đồng ý"), QDialogButtonBox.ButtonRole.AcceptRole).setDefault(True)
        b.addButton(tr("Hủy"), QDialogButtonBox.ButtonRole.RejectRole)
    b.accepted.connect(dlg.accept)
    b.rejected.connect(dlg.reject)
    return b


def combo(items: dict[Any, str] | Iterable[tuple[Any, str]], current: Any = None) -> QComboBox:
    w = QComboBox()
    for k, text in (items.items() if isinstance(items, dict) else items):
        w.addItem(text, k)
    if current is not None:
        w.setCurrentIndex(max(0, w.findData(current)))
    return w


def hint(text: str) -> QLabel:
    lab = QLabel(text)
    lab.setWordWrap(True)
    lab.setObjectName("Muted")
    return lab


def swatch(rgb: str | None, size: int = 16) -> QIcon:
    pm = QPixmap(size, size)
    pm.fill(QColor("#" + rgb) if rgb else Qt.GlobalColor.transparent)
    return QIcon(pm)


class ColorButton(QPushButton):
    """Shows a colour; a click opens the colour dialog. ``rgb`` is RRGGBB or None (automatic / no fill)."""

    def __init__(self, rgb: str | None, none_text: str = "", parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.rgb, self.none_text, self.changed = rgb, none_text or tr("Tự động"), False
        self.setIconSize(QSize(18, 14))
        self.clicked.connect(self.choose)
        self._show()

    def _show(self) -> None:
        self.setText("#" + self.rgb if self.rgb else self.none_text)
        self.setIcon(swatch(self.rgb))

    def set(self, rgb: str | None) -> None:
        self.rgb, self.changed = rgb, True
        self._show()

    def choose(self) -> None:
        c = QColorDialog.getColor(QColor("#" + (self.rgb or "000000")), self, tr("Chọn màu"))
        if c.isValid():
            self.set(c.name()[1:].upper())


def table(headers: list[str], rows: Iterable[Iterable[Any]]) -> QTableWidget:
    """A read-only list with whole-row selection."""
    rows = [list(map(str, r)) for r in rows]
    t = QTableWidget(len(rows), len(headers))
    t.setHorizontalHeaderLabels(headers)
    t.verticalHeader().hide()
    t.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
    t.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
    t.setAlternatingRowColors(True)
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            t.setItem(i, j, QTableWidgetItem(v))
    t.resizeColumnsToContents()
    t.horizontalHeader().setStretchLastSection(True)
    return t
