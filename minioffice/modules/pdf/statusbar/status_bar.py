"""Status bar: page, page size, file size, zoom, view mode and navigation."""
from __future__ import annotations

from typing import TYPE_CHECKING

from PySide6.QtCore import QSize, Qt
from PySide6.QtWidgets import QHBoxLayout, QLabel, QLineEdit, QMenu, QSlider, QToolButton, QWidget

from minioffice.core.file_manager import human_size
from minioffice.i18n import tr
from minioffice.modules.pdf.pages import MM, PAPERS
from minioffice.modules.pdf.resources.icons import icon

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.pdf.widget import PdfTab


class StatusBar(QWidget):
    def __init__(self, tab: "PdfTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("WriterStatus")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        h = QHBoxLayout(self)
        h.setContentsMargins(10, 1, 8, 1)
        h.setSpacing(10)
        nav = QHBoxLayout()
        nav.setSpacing(1)
        v = tab.ctl.view
        for ic, tip, fn in (("first", tr("Trang đầu tiên"), v.first), ("prev", tr("Trang trước"), v.previous)):
            nav.addWidget(self._button(ic, tip, fn))
        self.page = QLineEdit()
        self.page.setFixedWidth(46)
        self.page.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.page.setToolTip(tr("Gõ số trang rồi nhấn Enter"))
        self.page.returnPressed.connect(self._go)
        self.page.editingFinished.connect(self.sync)
        self.total = QLabel()
        nav.addWidget(self.page)
        nav.addWidget(self.total)
        for ic, tip, fn in (("next", tr("Trang sau"), v.next), ("last", tr("Trang cuối"), v.last)):
            nav.addWidget(self._button(ic, tip, fn))
        h.addLayout(nav)
        self.size_label, self.bytes, self.state = QLabel(), QLabel(), QLabel()
        self.size_label.setToolTip(tr("Khổ trang"))
        self.bytes.setToolTip(tr("Dung lượng tệp"))
        self.state.setObjectName("Muted")
        for w in (self.size_label, self.bytes, self.state):
            h.addWidget(w)
        h.addStretch(1)
        modes = QHBoxLayout()
        modes.setSpacing(1)
        for cid in ("view.single", "view.continuous", "view.two", "view.two_cont"):
            b = QToolButton()
            b.setDefaultAction(tab.commands.action(cid))
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonIconOnly)
            b.setIconSize(QSize(16, 16))
            b.setAutoRaise(True)
            modes.addWidget(b)
        h.addLayout(modes)
        zoom = QHBoxLayout()
        zoom.setSpacing(2)
        self.slider = QSlider(Qt.Orientation.Horizontal)
        self.slider.setRange(10, 400)
        self.slider.setFixedWidth(120)
        self.slider.setToolTip(tr("Kéo để thu phóng"))
        self.slider.valueChanged.connect(lambda x: v.set_zoom(x / 100))
        self.percent = QToolButton()
        self.percent.setMinimumWidth(52)
        self.percent.setToolTip(tr("Mức thu phóng"))
        self.percent.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        menu = QMenu(self)
        for x in (25, 50, 75, 100, 125, 150, 200, 400, 800):
            menu.addAction(f"{x}%", lambda x=x: v.set_zoom(x / 100))
        menu.addSeparator()
        for cid in ("home.fit_width", "home.fit_page"):
            menu.addAction(tab.commands.action(cid))
        self.percent.setMenu(menu)
        for w in (self._button("minus", tr("Thu nhỏ"), v.zoom_out), self.slider, self._button("plus", tr("Phóng to"), v.zoom_in), self.percent):
            zoom.addWidget(w)
        h.addLayout(zoom)

    @staticmethod
    def _button(ic: str, tip: str, fn: object) -> QToolButton:
        b = QToolButton()
        b.setIcon(icon(ic))
        b.setIconSize(QSize(14, 14))
        b.setAutoRaise(True)
        b.setToolTip(tip)
        b.clicked.connect(lambda _c=False: fn())  # type: ignore[operator]
        return b

    def _go(self) -> None:
        text = self.page.text().strip()
        if text.isdigit():
            self.tab.ctl.view.go(int(text))
        self.sync()
        self.tab.view.setFocus()

    def set_zoom(self, z: float) -> None:
        self.slider.blockSignals(True)
        self.slider.setValue(round(z * 100))
        self.slider.blockSignals(False)
        self.percent.setText(f"{round(z * 100)}%")

    def sync(self) -> None:
        t = self.tab
        i = t.view.current_page()
        self.page.setText(str(i + 1))
        self.total.setText(f"/ {t.pdf.page_count}")
        w, h = t.view._sizes[i]
        name = next((k for k, (a, b) in PAPERS.items() if abs(min(w, h) - a) < 3 and abs(max(w, h) - b) < 3), "")
        self.size_label.setText(f"{name + '  ' if name else ''}{w / MM:.0f} × {h / MM:.0f} mm")
        self.bytes.setText(human_size(t.file_size) if t.file_size else tr("Chưa lưu"))
        text = []
        if t.pdf.security.encrypted:
            text.append(tr("Có bảo vệ"))
        if t.view.turn:
            text.append(tr("Khung nhìn xoay {n}°", n=t.view.turn))
        self.state.setText("   ".join(text))
        t.find_bar.sync()
