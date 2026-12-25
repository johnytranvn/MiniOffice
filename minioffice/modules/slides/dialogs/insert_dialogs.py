"""Dialogs of the Insert tab: diagrams, date, links."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import QSize, Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (QCheckBox, QDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit, QListWidget, QListWidgetItem, QPlainTextEdit, QStackedWidget, QToolButton, QVBoxLayout, QWidget)

from minioffice.i18n import tr
from minioffice.modules.sheet.dialogs.common import buttons, combo, hint
from minioffice.modules.slides.oox import to_qcolor
from minioffice.modules.slides.ribbon.menus import swatch
from minioffice.modules.writer import smartart_lib as lib
from minioffice.modules.writer.dialogs import date_formats


class SmartArtDialog(QDialog):
    """Layout, text and colour of a diagram. *spec* is given when an existing one is edited."""

    def __init__(self, layout: str, spec: dict[str, Any] | None, theme: Any, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Sửa sơ đồ") if spec else tr("Chèn SmartArt"))
        self.resize(860, 500)
        lay = QVBoxLayout(self)
        row = QHBoxLayout()
        self.cat = QListWidget()
        self.cat.setFixedWidth(130)
        cats = [c for c in lib.CATEGORIES if c != "picture"]        # those need pictures in every box
        for c in cats:
            it = QListWidgetItem(lib.CATEGORIES[c])
            it.setData(Qt.ItemDataRole.UserRole, c)
            self.cat.addItem(it)
        self.kinds = QListWidget()
        self.kinds.setViewMode(QListWidget.ViewMode.IconMode)
        self.kinds.setMovement(QListWidget.Movement.Static)
        self.kinds.setResizeMode(QListWidget.ResizeMode.Adjust)
        self.kinds.setIconSize(QSize(84, 56))
        self.kinds.setGridSize(QSize(112, 92))
        self.kinds.setWordWrap(True)
        self.kinds.setFixedWidth(250)
        row.addWidget(self.cat)
        row.addWidget(self.kinds)
        right = QVBoxLayout()
        self.hint = hint("")
        self.text = QPlainTextEdit()
        self.picture = QLabel()
        self.picture.setFixedHeight(210)
        self.picture.setAlignment(Qt.AlignmentFlag.AlignCenter)
        right.addWidget(self.picture)
        right.addWidget(QLabel(tr("Nội dung, mỗi dòng một mục:")))
        right.addWidget(self.text, 1)
        right.addWidget(self.hint)
        colors = QHBoxLayout()
        colors.addWidget(QLabel(tr("Màu:")))
        self.color = to_qcolor("accent1", theme)
        for i in range(1, 7):
            b = QToolButton()
            c = to_qcolor(f"accent{i}", theme)
            b.setIcon(swatch(c, 18, 18))
            b.setToolTip(tr("Màu nhấn {n}", n=i))
            b.clicked.connect(lambda _c=False, c=c: self._color(c))
            colors.addWidget(b)
        colors.addStretch(1)
        right.addLayout(colors)
        row.addLayout(right, 1)
        lay.addLayout(row, 1)
        lay.addWidget(buttons(self, tr("Áp dụng") if spec else tr("Chèn")))
        self.touched = spec is not None
        if spec:
            self.text.setPlainText("\n".join(spec.get("items", [])))
            if spec.get("color"):
                self.color = QColor(spec["color"])
        self.layout_key = layout if layout in lib.LAYOUTS else next(iter(lib.LAYOUTS))
        self.cat.currentRowChanged.connect(lambda _i: self._category())
        self.kinds.currentItemChanged.connect(lambda it, _o: it is not None and self._pick(it.data(Qt.ItemDataRole.UserRole)))
        self.text.textChanged.connect(self._typed)
        self._busy = False
        cat = lib.LAYOUTS[self.layout_key][0]
        self.cat.setCurrentRow(cats.index(cat) if cat in cats else 0)

    def _category(self) -> None:
        self.kinds.clear()
        for k in lib.by_category(self.cat.currentItem().data(Qt.ItemDataRole.UserRole)):
            it = QListWidgetItem(lib.thumbnail(k), lib.label(k))
            it.setData(Qt.ItemDataRole.UserRole, k)
            self.kinds.addItem(it)
        rows = [self.kinds.item(i).data(Qt.ItemDataRole.UserRole) for i in range(self.kinds.count())]
        self.kinds.setCurrentRow(rows.index(self.layout_key) if self.layout_key in rows else 0)

    def _pick(self, key: str) -> None:
        self.layout_key = key
        if not self.touched:
            self._busy = True
            self.text.setPlainText("\n".join(lib.default_items(key)))
            self._busy = False
        self.hint.setText(lib.hint(key))
        self._show()

    def _typed(self) -> None:
        if not self._busy:
            self.touched = True
        self._show()

    def _color(self, c: QColor) -> None:
        self.color = c
        self._show()

    def _show(self) -> None:
        spec = lib.default_spec(self.layout_key)
        spec.update(items=self.values()[1], color=self.color.name())
        from PySide6.QtGui import QPixmap

        pm = QPixmap.fromImage(lib.render(spec))
        pm.setDevicePixelRatio(1)
        self.picture.setPixmap(pm.scaled(400, 206, Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))

    def values(self) -> tuple[str, list[str], QColor]:
        return self.layout_key, [s.rstrip() for s in self.text.toPlainText().split("\n") if s.strip()] or [" "], self.color


class DateDialog(QDialog):
    def __init__(self, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Ngày giờ"))
        lay = QVBoxLayout(self)
        self.list = QListWidget()
        self.list.addItems(date_formats())
        self.list.setCurrentRow(0)
        self.list.itemDoubleClicked.connect(lambda _i: self.accept())
        lay.addWidget(self.list)
        self.live = QCheckBox(tr("Tự cập nhật khi mở tệp (dạng ngày ngắn)"))
        lay.addWidget(self.live)
        lay.addWidget(buttons(self, tr("Chèn")))

    def values(self) -> tuple[str, bool]:
        return (date_formats()[0] if self.live.isChecked() else self.list.currentItem().text()), self.live.isChecked()


class LinkDialog(QDialog):
    ACTIONS = {"nextslide": tr("Slide tiếp theo"), "previousslide": tr("Slide trước"), "firstslide": tr("Slide đầu"), "lastslide": tr("Slide cuối"), "endshow": tr("Kết thúc trình chiếu")}

    def __init__(self, info: tuple[str, str], doc: Any, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Liên kết"))
        self.setMinimumWidth(430)
        kind, target = info
        lay = QVBoxLayout(self)
        f = QFormLayout()
        mail = target.lower().startswith("mailto:")
        self.kind = combo({"url": tr("Trang web hoặc tệp"), "mail": tr("Thư điện tử"), "slide": tr("Slide trong bài"), "action": tr("Thao tác trình chiếu")}, "mail" if mail else kind or "url")
        f.addRow(tr("Liên kết tới:"), self.kind)
        self.stack = QStackedWidget()
        self.url, self.mail = QLineEdit(target if kind == "url" and not mail else "https://"), QLineEdit(target[7:] if mail else "")
        self.slide = combo({i: f"{i + 1}. {doc.slide_title(s)}" for i, s in enumerate(doc.slides)}, int(target) if kind == "slide" else None)
        self.action = combo(self.ACTIONS, target if kind == "action" else None)
        for w in (self.url, self.mail, self.slide, self.action):
            box = QWidget()
            h = QVBoxLayout(box)
            h.setContentsMargins(0, 0, 0, 0)
            h.addWidget(w)
            self.stack.addWidget(box)
        f.addRow(tr("Đích:"), self.stack)
        self.tip = QLineEdit()
        f.addRow(tr("Gợi ý khi rê chuột:"), self.tip)
        lay.addLayout(f)
        self.kind.currentIndexChanged.connect(self.stack.setCurrentIndex)
        self.stack.setCurrentIndex(self.kind.currentIndex())
        self.warn = hint("")
        lay.addWidget(self.warn)
        b = buttons(self)
        self.removed = False
        if kind:
            b.addButton(tr("Bỏ liên kết"), b.ButtonRole.DestructiveRole).clicked.connect(self._remove)
        lay.addWidget(b)

    def _remove(self) -> None:
        self.removed = True
        super().accept()

    def accept(self) -> None:
        k, t, _tip = self.values()
        if k == "url" and (not t or t in ("https://", "http://", "mailto:") or t.lower().startswith(("javascript:", "data:", "vbscript:"))):
            self.warn.setText(tr("Hãy nhập địa chỉ hợp lệ, ví dụ https://example.com"))
            return
        super().accept()

    def values(self) -> tuple[str, str, str]:
        k = self.kind.currentData()
        if self.removed:
            return "", "", ""
        if k == "mail":
            return "url", "mailto:" + self.mail.text().strip(), self.tip.text()
        if k == "url":
            t = self.url.text().strip()
            if t and "://" not in t and not t.lower().startswith(("mailto:", "file:", "javascript:", "data:", "vbscript:")) and "." in t and "\\" not in t and "/" not in t.split(".")[0]:
                t = "https://" + t
            return "url", t, self.tip.text()
        return k, str((self.slide if k == "slide" else self.action).currentData()), self.tip.text()
