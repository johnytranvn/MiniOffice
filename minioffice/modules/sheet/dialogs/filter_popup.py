"""The panel under a filter button: sort, search, value list and a condition."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QDialog, QHBoxLayout, QLineEdit, QListWidget, QListWidgetItem, QPushButton, QVBoxLayout, QWidget

from minioffice.i18n import tr
from minioffice.modules.sheet import filters
from minioffice.modules.sheet.dialogs.common import buttons, combo
from minioffice.modules.sheet.resources.icons import icon


class FilterPopup(QDialog):
    def __init__(self, title: str, values: list[str], now: Any | None, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Lọc: {v}", v=title))
        self.resize(280, 400)
        self.action = "apply"
        lay = QVBoxLayout(self)
        for key, text, ic in (("asc", tr("Sắp xếp tăng dần"), "sortaz"), ("desc", tr("Sắp xếp giảm dần"), "sortza"),
                              ("clear", tr("Bỏ lọc cột này"), "clearfilter")):
            b = QPushButton(icon(ic), text)
            b.setFlat(True)
            b.setStyleSheet("text-align:left; padding:4px 6px;")
            b.setEnabled(key != "clear" or now is not None)
            b.clicked.connect(lambda _c=False, key=key: self._done(key))
            lay.addWidget(b)
        self.kind = combo(filters.CONDITIONS, "")
        self.text = QLineEdit()
        self.text.setPlaceholderText(tr("Giá trị so sánh"))
        self.text.hide()
        row = QHBoxLayout()
        row.addWidget(self.kind)
        row.addWidget(self.text)
        lay.addLayout(row)
        self.search = QLineEdit()
        self.search.setPlaceholderText(tr("Tìm trong danh sách"))
        self.search.setClearButtonEnabled(True)
        lay.addWidget(self.search)
        self.list = QListWidget()
        lay.addWidget(self.list, 1)
        self.all = QListWidgetItem(tr("(Chọn tất cả)"))
        self.all.setFlags(self.all.flags() | Qt.ItemFlag.ItemIsUserCheckable)
        self.list.addItem(self.all)
        active = {str(x).lower() for x in now.filters.filter} if now is not None and now.filters is not None else None
        for v in values:
            i = QListWidgetItem(v or tr("(Trống)"))
            i.setData(Qt.ItemDataRole.UserRole, v)
            i.setFlags(i.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            on = active is None or (v.lower() in active if v else bool(now.filters.blank))
            i.setCheckState(Qt.CheckState.Checked if on else Qt.CheckState.Unchecked)
            self.list.addItem(i)
        self._sync_all()
        self.list.itemChanged.connect(self._changed)
        self.search.textChanged.connect(self._filter)
        self.kind.currentIndexChanged.connect(self._mode)
        lay.addWidget(buttons(self, tr("Lọc")))
        if now is not None and now.customFilters is not None:
            cf = now.customFilters.customFilter[0]
            self.kind.setCurrentIndex(max(0, self.kind.findData(cf.operator or "equal")))
            self.text.setText(str(cf.val or ""))

    def _done(self, action: str) -> None:
        self.action = action
        self.accept()

    def _mode(self) -> None:
        on = bool(self.kind.currentData())
        self.text.setVisible(on)
        self.list.setEnabled(not on)
        self.search.setEnabled(not on)

    def _items(self, shown: bool = False) -> list[QListWidgetItem]:
        return [self.list.item(i) for i in range(1, self.list.count()) if not (shown and self.list.item(i).isHidden())]

    def _filter(self, t: str) -> None:
        for i in self._items():
            i.setHidden(t.lower() not in i.text().lower())
        self._sync_all()

    def _changed(self, item: QListWidgetItem) -> None:
        self.list.blockSignals(True)
        if item is self.all:
            for i in self._items(True):
                i.setCheckState(self.all.checkState())
        self.list.blockSignals(False)
        self._sync_all()

    def _sync_all(self) -> None:
        self.list.blockSignals(True)
        on = [i.checkState() == Qt.CheckState.Checked for i in self._items(True)]
        self.all.setCheckState(Qt.CheckState.Checked if all(on) else (Qt.CheckState.PartiallyChecked if any(on) else Qt.CheckState.Unchecked))
        self.list.blockSignals(False)

    def chosen(self) -> set[str]:
        """Checked values; while searching, only the values that are shown count."""
        return {i.data(Qt.ItemDataRole.UserRole) for i in self._items(bool(self.search.text())) if i.checkState() == Qt.CheckState.Checked}

    def accept(self) -> None:
        if self.action == "apply" and not self.kind.currentData() and not self.chosen():
            return
        super().accept()

    def criteria(self, col_id: int) -> Any | None:
        if self.kind.currentData():
            return filters.by_condition(col_id, self.kind.currentData(), self.text.text().strip())
        got = self.chosen()
        return None if len(got) == self.list.count() - 1 else filters.by_values(col_id, got)
