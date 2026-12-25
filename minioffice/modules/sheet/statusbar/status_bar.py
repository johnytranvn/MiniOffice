"""Status bar: state, statistics of the selection, view mode and zoom."""
from __future__ import annotations

from typing import TYPE_CHECKING

from PySide6.QtCore import QSize, Qt
from PySide6.QtWidgets import QHBoxLayout, QLabel, QMenu, QSlider, QToolButton, QWidget

from minioffice.i18n import tr
from minioffice.modules.sheet.resources.icons import icon

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.widget import SheetTab

STATS = {"count": tr("Đếm"), "average": tr("Trung bình"), "sum": tr("Tổng"), "min": tr("Nhỏ nhất"), "max": tr("Lớn nhất")}


class StatusBar(QWidget):
    def __init__(self, tab: "SheetTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("WriterStatus")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        h = QHBoxLayout(self)
        h.setContentsMargins(10, 1, 8, 1)
        h.setSpacing(12)
        self.state = QLabel(tr("Sẵn sàng"))
        self.selection = QLabel()
        self.selection.setObjectName("Muted")
        h.addWidget(self.state)
        h.addWidget(self.selection)
        h.addStretch(1)
        self.stats: dict[str, QLabel] = {}
        for key in STATS:
            lab = QLabel()
            lab.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            lab.hide()
            self.stats[key] = lab
            h.addWidget(lab)
        self.modes: dict[str, QToolButton] = {}
        box = QHBoxLayout()
        box.setSpacing(1)
        for cid in ("view.normal", "view.page", "view.breaks"):
            b = QToolButton()
            b.setDefaultAction(tab.commands.action(cid))
            b.setIconSize(QSize(16, 16))
            b.setAutoRaise(True)
            self.modes[cid] = b
            box.addWidget(b)
        h.addLayout(box)
        zoom = QHBoxLayout()
        zoom.setSpacing(2)
        minus, plus = self._button("minus", tr("Thu nhỏ")), self._button("plus", tr("Phóng to"))
        minus.clicked.connect(lambda: tab.ctl.view.zoom_out())
        plus.clicked.connect(lambda: tab.ctl.view.zoom_in())
        self.slider = QSlider(Qt.Orientation.Horizontal)
        self.slider.setRange(25, 400)
        self.slider.setFixedWidth(130)
        self.slider.setToolTip(tr("Kéo để thu phóng"))
        self.slider.valueChanged.connect(lambda v: tab.ctl.view.set_zoom(v / 100))
        self.percent = QToolButton()
        self.percent.setMinimumWidth(48)
        self.percent.setToolTip(tr("Mức thu phóng"))
        self.percent.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        menu = QMenu(self)
        for v in (50, 75, 90, 100, 125, 150, 200, 300):
            menu.addAction(f"{v}%", lambda v=v: tab.ctl.view.set_zoom(v / 100))
        menu.addSeparator()
        menu.addAction(tab.commands.action("view.zoom_sel"))
        self.percent.setMenu(menu)
        for w in (minus, self.slider, plus, self.percent):
            zoom.addWidget(w)
        h.addLayout(zoom)

    @staticmethod
    def _button(ic: str, tip: str) -> QToolButton:
        b = QToolButton()
        b.setIcon(icon(ic))
        b.setIconSize(QSize(13, 13))
        b.setAutoRaise(True)
        b.setToolTip(tip)
        return b

    def set_zoom(self, z: float) -> None:
        self.slider.blockSignals(True)
        self.slider.setValue(round(z * 100))
        self.slider.blockSignals(False)
        self.percent.setText(f"{round(z * 100)}%")

    def set_stats(self, values: dict[str, str]) -> None:
        for key, lab in self.stats.items():
            lab.setVisible(key in values)
            if key in values:
                lab.setText(f"{STATS[key]}: {values[key]}")
