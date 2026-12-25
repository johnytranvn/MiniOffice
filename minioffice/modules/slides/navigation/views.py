"""Reading view (the show inside the window) and further windows that show the same presentation."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QRectF, QSize, Qt
from PySide6.QtGui import QColor, QPainter, QPixmap
from PySide6.QtWidgets import QHBoxLayout, QLabel, QMainWindow, QSizePolicy, QToolButton, QVBoxLayout, QWidget

from minioffice.i18n import tr
from minioffice.modules.slides import showprops
from minioffice.modules.slides.render import RenderOptions
from minioffice.modules.slides.resources.icons import icon
from minioffice.modules.slides.show.engine import Show
from minioffice.modules.slides.show.windows import Screen

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.widget import SlidesTab


class ReadingView(QWidget):
    def __init__(self, tab: "SlidesTab") -> None:
        super().__init__()
        self.tab = tab
        self.show_: Show | None = None
        self.v = QVBoxLayout(self)
        self.v.setContentsMargins(0, 0, 0, 0)
        self.v.setSpacing(0)
        self.screen_: Screen | None = None
        bar = QHBoxLayout()
        bar.setContentsMargins(8, 3, 8, 3)
        self.label = QLabel()
        bar.addStretch(1)
        for ic, tip, name in (("p_prev", tr("Trước"), "previous"), ("p_next", tr("Tiếp"), "next"), ("p_stop", tr("Thoát xem đọc (Esc)"), "close")):
            b = QToolButton()
            b.setAutoRaise(True)
            b.setIcon(icon(ic))
            b.setToolTip(tip)
            b.setIconSize(QSize(18, 18))
            b.setFocusPolicy(Qt.FocusPolicy.NoFocus)
            b.clicked.connect(lambda _c=False, name=name: getattr(self.show_, name)() if self.show_ is not None else None)
            bar.addWidget(b)
            if name == "previous":
                bar.addWidget(self.label)
        bar.addStretch(1)
        self.v.addLayout(bar)

    def begin(self) -> None:
        self.end()
        order = self.tab.ctl.show.visible()
        i = self.tab.current_index()
        order = order if i in order else sorted([*order, i])
        s = self.show_ = Show(self.tab.doc, self.tab.renderer, order, order.index(i), max(640, self.tab.width()), animate=showprops.read(self.tab.doc).animate, timings=False)
        s.slideChanged.connect(self._sync)
        s.finished.connect(self._closed)
        self.screen_ = Screen(s)
        self.screen_.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.v.insertWidget(0, self.screen_, 1)
        self.screen_.setFocus()
        self._sync()

    def _sync(self) -> None:
        if self.show_ is not None:
            self.label.setText(tr("Slide {v} trên {n}", v=self.show_.index + 1, n=len(self.tab.doc)))

    def _closed(self) -> None:
        i = self.show_.index if self.show_ is not None else 0
        self._drop()
        self.tab.go_to(i)
        self.tab.set_view_mode("normal")

    def _drop(self) -> None:
        self.show_ = None
        if self.screen_ is not None:
            self.v.removeWidget(self.screen_)
            self.screen_.hide()
            self.screen_.deleteLater()
            self.screen_ = None

    def end(self) -> None:
        if self.show_ is not None:
            self.show_.finished.disconnect(self._closed)
            self.show_.close()
            self._drop()


class SlideWindow(QMainWindow):
    """A further window on the same presentation, to look at only; it follows every change."""

    def __init__(self, tab: "SlidesTab", number: int) -> None:
        super().__init__(tab.window())
        self.tab, self.index = tab, tab.current_index()
        self.setWindowTitle(tab.display_name() + " - " + tr("cửa sổ {n}", n=number))
        self.resize(860, 540)
        self.setAttribute(Qt.WidgetAttribute.WA_OpaquePaintEvent)
        self._pix: QPixmap | None = None

    def forget(self) -> None:
        self._pix = None
        self.index = min(self.index, max(0, len(self.tab.doc) - 1))
        self.update()

    def resizeEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        self._pix = None
        super().resizeEvent(e)

    def paintEvent(self, _e: Any) -> None:  # noqa: N802 - Qt API
        p = QPainter(self)
        p.fillRect(self.rect(), QColor("#3A3F47"))
        if not len(self.tab.doc):
            return
        w, h = self.tab.doc.size
        k = min((self.width() - 30) / w, (self.height() - 50) / h)
        r = QRectF((self.width() - w * k) / 2, 15, w * k, h * k)
        if self._pix is None:
            self._pix = QPixmap.fromImage(self.tab.renderer.render_image(self.tab.doc.slides[self.index], max(1, round(r.width() * self.devicePixelRatioF())), RenderOptions(edit_mode=False)))
        p.drawPixmap(r, self._pix, QRectF(self._pix.rect()))
        p.setPen(QColor("white"))
        p.drawText(QRectF(0, r.bottom(), self.width(), 28), Qt.AlignmentFlag.AlignCenter, tr("Slide {v} trên {n}", v=self.index + 1, n=len(self.tab.doc)))

    def _go(self, d: int) -> None:
        self.index = max(0, min(len(self.tab.doc) - 1, self.index + d))
        self.forget()

    def wheelEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        self._go(1 if e.angleDelta().y() < 0 else -1)

    def keyPressEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        k = e.key()
        if k in (Qt.Key.Key_Right, Qt.Key.Key_Down, Qt.Key.Key_PageDown, Qt.Key.Key_Space):
            self._go(1)
        elif k in (Qt.Key.Key_Left, Qt.Key.Key_Up, Qt.Key.Key_PageUp):
            self._go(-1)
        else:
            super().keyPressEvent(e)

    def closeEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        if self in self.tab.windows:
            self.tab.windows.remove(self)
        super().closeEvent(e)
        self.deleteLater()
