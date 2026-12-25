"""Status bar: slide number, size, language, comments, view mode and zoom."""
from __future__ import annotations

from typing import TYPE_CHECKING

from PySide6.QtCore import QSize, Qt
from PySide6.QtWidgets import QHBoxLayout, QLabel, QMenu, QSlider, QToolButton, QWidget

from minioffice.i18n import tr
from minioffice.modules.slides.resources.icons import icon

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.widget import SlidesTab

LANGUAGES = {"vi-VN": tr("Tiếng Việt"), "en-US": tr("Tiếng Anh (Mỹ)"), "en-GB": tr("Tiếng Anh (Anh)"), "fr-FR": tr("Tiếng Pháp"), "de-DE": tr("Tiếng Đức"), "ja-JP": tr("Tiếng Nhật"),
             "ko-KR": tr("Tiếng Hàn"), "zh-CN": tr("Tiếng Trung")}
_RATIOS = {round(16 / 9, 2): "16:9", round(4 / 3, 2): "4:3", round(16 / 10, 2): "16:10"}


class StatusBar(QWidget):
    def __init__(self, tab: "SlidesTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("WriterStatus")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        h = QHBoxLayout(self)
        h.setContentsMargins(10, 1, 8, 1)
        h.setSpacing(12)
        self.slide = QLabel()
        self.size = QToolButton()
        self.size.setAutoRaise(True)
        self.size.setToolTip(tr("Khổ slide"))
        self.size.clicked.connect(lambda: tab.commands.action("design.size_custom").trigger())
        self.language = QToolButton()
        self.language.setAutoRaise(True)
        self.language.setToolTip(tr("Ngôn ngữ của chữ (ghi vào tệp để phần mềm khác kiểm tra chính tả)"))
        self.language.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        menu = QMenu(self)
        for key, text in LANGUAGES.items():
            menu.addAction(text, lambda key=key: tab.ctl.txt.language(key))
        self.language.setMenu(menu)
        self.state = QLabel()
        self.state.setObjectName("Muted")
        for w in (self.slide, self.size, self.language, self.state):
            h.addWidget(w)
        h.addStretch(1)
        self.modes: dict[str, QToolButton] = {}
        box = QHBoxLayout()
        box.setSpacing(1)
        for cid in ("view.notes", "review.pane", None, "view.normal", "view.sorter", "view.reading", "show.current"):
            if cid is None:
                box.addSpacing(10)
                continue
            b = QToolButton()
            b.setDefaultAction(tab.commands.action(cid))
            b.setIconSize(QSize(16, 16))
            b.setAutoRaise(True)
            self.modes[cid] = b
            box.addWidget(b)
        h.addLayout(box)
        self.comments = self.modes["review.pane"]
        zoom = QHBoxLayout()
        zoom.setSpacing(2)
        minus, plus = self._button("minus", tr("Thu nhỏ")), self._button("plus", tr("Phóng to"))
        minus.clicked.connect(lambda: tab.ctl.view.zoom_out())
        plus.clicked.connect(lambda: tab.ctl.view.zoom_in())
        self.slider = QSlider(Qt.Orientation.Horizontal)
        self.slider.setRange(10, 400)
        self.slider.setFixedWidth(130)
        self.slider.setToolTip(tr("Kéo để thu phóng"))
        self.slider.valueChanged.connect(lambda v: tab.ctl.view.set_zoom(v / 100))
        self.percent = QToolButton()
        self.percent.setMinimumWidth(48)
        self.percent.setToolTip(tr("Mức thu phóng"))
        self.percent.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        menu = QMenu(self)
        for v in (25, 50, 75, 100, 150, 200, 400):
            menu.addAction(f"{v}%", lambda v=v: tab.ctl.view.set_zoom(v / 100))
        menu.addSeparator()
        menu.addAction(tab.commands.action("view.fit"))
        menu.addAction(tab.commands.action("view.zoom_sel"))
        self.percent.setMenu(menu)
        fit = QToolButton()
        fit.setDefaultAction(tab.commands.action("view.fit"))
        fit.setIconSize(QSize(16, 16))
        fit.setAutoRaise(True)
        for w in (minus, self.slider, plus, self.percent, fit):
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

    def sync(self) -> None:
        t = self.tab
        n = len(t.doc)
        self.slide.setText(tr("Slide {a} / {b}", a=t.current_index() + 1 if n else 0, b=n))
        w, h = t.doc.prs.slide_width, t.doc.prs.slide_height
        self.size.setText(_RATIOS.get(round(w / h, 2), f"{w / 360000:.4g} × {h / 360000:.4g} cm"))
        lang = t.ctl.txt.current_language()
        self.language.setText(LANGUAGES.get(lang, lang))
        c = t.ctl.review.count()
        text = [tr("{n} bình luận", n=c)] if c else []
        s = t.current_slide()
        if s is not None and t.doc.is_hidden(s):
            text.append(tr("Slide ẩn"))
        if t.ctl.review.tracking:
            text.append(tr("Đang theo dõi thay đổi"))
        self.state.setText("   ".join(text))
