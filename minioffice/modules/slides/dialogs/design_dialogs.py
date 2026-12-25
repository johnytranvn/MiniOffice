"""Dialogs of the Design tab: own theme, slide size, suggested arrangements and themes."""
from __future__ import annotations

import copy
import dataclasses
from typing import Any

from PySide6.QtCore import QSize
from PySide6.QtGui import QColor, QFont, QIcon, QPixmap
from PySide6.QtWidgets import (QCheckBox, QColorDialog, QDialog, QDoubleSpinBox, QFontComboBox, QFormLayout, QGridLayout, QHBoxLayout, QLabel, QLineEdit, QListWidget, QListWidgetItem, QToolButton,
                               QVBoxLayout)

from minioffice.i18n import tr
from minioffice.modules.sheet.dialogs.common import buttons, combo, hint
from minioffice.modules.slides import themes
from minioffice.modules.slides.ribbon.menus import swatch, theme_icon

SLOT_NAMES = (tr("Chữ tối"), tr("Nền sáng"), tr("Chữ phụ"), tr("Nền phụ"), tr("Nhấn 1"), tr("Nhấn 2"), tr("Nhấn 3"), tr("Nhấn 4"), tr("Nhấn 5"), tr("Nhấn 6"), tr("Liên kết"), tr("Liên kết đã mở"))


class ThemeDialog(QDialog):
    def __init__(self, t: themes.Theme, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Tạo chủ đề"))
        self.colors = list(t.colors)
        lay = QHBoxLayout(self)
        left = QVBoxLayout()
        f = QFormLayout()
        self.name = QLineEdit(tr("Chủ đề của tôi"))
        self.major, self.minor = QFontComboBox(), QFontComboBox()
        self.major.setCurrentFont(QFont(t.major))
        self.minor.setCurrentFont(QFont(t.minor))
        self.major.setEditText(t.major)
        self.minor.setEditText(t.minor)
        self.deco = combo({"": tr("Không"), "bar": tr("Dải dọc bên trái"), "band": tr("Dải ngang dưới"), "line": tr("Vạch trên"), "corner": tr("Góc phải"), "frame": tr("Khung")}, t.deco)
        self.dark = QCheckBox(tr("Nền tối, chữ sáng"))
        self.dark.setChecked(t.dark)
        for text, w in ((tr("Tên:"), self.name), (tr("Phông tiêu đề:"), self.major), (tr("Phông nội dung:"), self.minor), (tr("Trang trí:"), self.deco)):
            f.addRow(text, w)
        f.addRow(self.dark)
        left.addLayout(f)
        g = QGridLayout()
        self.cells = []
        for i, text in enumerate(SLOT_NAMES):
            b = QToolButton()
            b.setIconSize(QSize(30, 18))
            b.clicked.connect(lambda _c=False, i=i: self._pick(i))
            self.cells.append(b)
            g.addWidget(QLabel(text), i // 2, i % 2 * 2)
            g.addWidget(b, i // 2, i % 2 * 2 + 1)
        left.addLayout(g)
        self.whole = QCheckBox(tr("Áp cả nền và trang trí"))
        self.whole.setChecked(True)
        left.addWidget(self.whole)
        left.addWidget(buttons(self, tr("Áp dụng")))
        lay.addLayout(left)
        self.picture = QLabel()
        lay.addWidget(self.picture)
        for sig in (self.major.currentFontChanged, self.minor.currentFontChanged, self.deco.currentIndexChanged, self.dark.toggled):
            sig.connect(lambda _x: self._show())
        self._show()

    def _pick(self, i: int) -> None:
        c = QColorDialog.getColor(QColor("#" + self.colors[i]), self, SLOT_NAMES[i])
        if c.isValid():
            self.colors[i] = c.name()[1:].upper()
            self._show()

    def _show(self) -> None:
        for b, c in zip(self.cells, self.colors):
            b.setIcon(swatch(QColor("#" + c), 30, 18))
        self.picture.setPixmap(theme_icon(self.theme(), 320).pixmap(320, 180))

    def theme(self) -> themes.Theme:
        return themes.Theme(self.name.text().strip() or tr("Chủ đề của tôi"), list(self.colors), self.major.currentText(), self.minor.currentText(), self.dark.isChecked(), "bg1", self.deco.currentData())

    def look(self) -> bool:
        return self.whole.isChecked()


class SizeDialog(QDialog):
    PRESETS = {"16x9": (33.867, 19.05, "16:9"), "4x3": (25.4, 19.05, "4:3"), "16x10": (25.4, 15.875, "16:10"), "a4": (29.7, 21.0, "A4"), "a3": (42.0, 29.7, "A3"), "square": (19.05, 19.05, "1:1"),
               "story": (14.288, 25.4, "9:16")}

    def __init__(self, w: int, h: int, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Khổ slide"))
        f = QFormLayout(self)
        self.preset = combo({"": tr("Tùy chỉnh"), **{k: v[2] for k, v in self.PRESETS.items()}})
        self.w, self.h = QDoubleSpinBox(), QDoubleSpinBox()
        for b, v in ((self.w, w), (self.h, h)):
            b.setRange(2.54, 142)
            b.setDecimals(3)
            b.setSuffix(" cm")
            b.setValue(v / 360000)
        for k, (a, b, _n) in self.PRESETS.items():
            if abs(a - w / 360000) < 0.02 and abs(b - h / 360000) < 0.02:
                self.preset.setCurrentIndex(self.preset.findData(k))
        self.preset.activated.connect(self._preset)
        self.scale = QCheckBox(tr("Co giãn nội dung theo khổ mới"))
        self.scale.setChecked(True)
        f.addRow(tr("Mẫu:"), self.preset)
        f.addRow(tr("Rộng:"), self.w)
        f.addRow(tr("Cao:"), self.h)
        f.addRow(self.scale)
        f.addRow(buttons(self))

    def _preset(self, _i: int) -> None:
        got = self.PRESETS.get(self.preset.currentData())
        if got:
            self.w.setValue(got[0])
            self.h.setValue(got[1])

    def values(self) -> tuple[int, int, bool]:
        k = self.preset.currentData()
        exact = {"16x9": (12192000, 6858000), "4x3": (9144000, 6858000)}.get(k)
        if exact and abs(self.w.value() - exact[0] / 360000) < 0.01 and abs(self.h.value() - exact[1] / 360000) < 0.01:
            return (*exact, self.scale.isChecked())
        return round(self.w.value() * 360000), round(self.h.value() * 360000), self.scale.isChecked()


class _Gallery(QDialog):
    def __init__(self, title: str, text: str, items: list[tuple[str, QIcon]], size: QSize, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(title)
        self.resize(640, 460)
        lay = QVBoxLayout(self)
        lay.addWidget(hint(text))
        self.list = QListWidget()
        self.list.setViewMode(QListWidget.ViewMode.IconMode)
        self.list.setMovement(QListWidget.Movement.Static)
        self.list.setResizeMode(QListWidget.ResizeMode.Adjust)
        self.list.setIconSize(size)
        self.list.setGridSize(QSize(size.width() + 16, size.height() + 30))
        for name, ic in items:
            self.list.addItem(QListWidgetItem(ic, name))
        self.list.setCurrentRow(0)
        self.list.itemDoubleClicked.connect(lambda _i: self.accept())
        lay.addWidget(self.list, 1)
        lay.addWidget(buttons(self, tr("Áp dụng")))


class SuggestDialog(_Gallery):
    """Pictures of the slide in every suggested arrangement."""

    def __init__(self, found: list[tuple[str, dict[str, Any]]], tab: Any) -> None:
        items = [(name, QIcon(self._picture(tab, frames))) for name, frames in found]
        super().__init__(tr("Gợi ý bố cục"), tr("Các cách sắp xếp tính theo quy tắc có sẵn, không dùng AI và không gửi gì ra ngoài."), items, QSize(192, 108), tab)

    @staticmethod
    def _picture(tab: Any, frames: dict[str, Any]) -> QPixmap:
        from minioffice.modules.slides import objects

        s = tab.current_slide()
        swapped = []
        try:
            for sid, f in frames.items():       # stand-ins are moved, the real objects stay untouched
                el = objects.find(s, sid)
                new = copy.deepcopy(el)
                el.getparent().replace(el, new)
                swapped.append((el, new))
                objects.set_frame(new, dataclasses.replace(f))
            return QPixmap.fromImage(tab.renderer.render_image(s, 384))
        finally:
            for el, new in swapped:
                new.getparent().replace(new, el)

    def index(self) -> int:
        return self.list.currentRow()


class RecommendDialog(_Gallery):
    def __init__(self, keys: list[str], tab: Any) -> None:
        self.keys = keys
        super().__init__(tr("Gợi ý chủ đề"), tr("Chọn theo từ ngữ trong bài, tính ngay trên máy, không dùng AI."), [(themes.THEMES[k].name, theme_icon(themes.THEMES[k], 192)) for k in keys], QSize(192, 108), tab)

    def key(self) -> str:
        return self.keys[max(0, self.list.currentRow())]


