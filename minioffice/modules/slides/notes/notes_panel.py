"""Speaker notes under the slide and the notes page. What is typed goes into the presentation at once."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QRectF, QSize, Qt
from PySide6.QtGui import QColor, QPainter, QPixmap
from PySide6.QtWidgets import QHBoxLayout, QLabel, QPlainTextEdit, QSizePolicy, QToolButton, QVBoxLayout, QWidget

from minioffice.i18n import tr
from minioffice.modules.slides.render import RenderOptions
from minioffice.modules.slides.resources.icons import icon

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.widget import SlidesTab


class NotesEdit(QPlainTextEdit):
    """Edits the notes of the current slide."""

    def __init__(self, tab: "SlidesTab") -> None:
        super().__init__()
        self.tab, self._busy = tab, False
        self.setObjectName("NotesEdit")
        self.setPlaceholderText(tr('Ghi chú diễn giả...'))
        self.setTabChangesFocus(False)
        self.setUndoRedoEnabled(False)     # the presentation has one undo list
        self.textChanged.connect(self._typed)

    def _typed(self) -> None:
        s = self.tab.current_slide()
        if self._busy or s is None or not self.tab.may_edit():
            return
        with self.tab.change(tr("Ghi chú"), merge="notes" + str(self.tab.current_index())):
            self.tab.doc.set_notes_text(s, self.toPlainText())

    def sync(self) -> None:
        s = self.tab.current_slide()
        text = self.tab.doc.notes_text(s) if s is not None else ""
        self.setReadOnly(s is None or self.tab.read_only)
        if text != self.toPlainText():
            self._busy = True
            self.setPlainText(text)
            self._busy = False


class NotesPanel(QWidget):
    def __init__(self, tab: "SlidesTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("NotesPanel")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground)
        v = QVBoxLayout(self)
        v.setContentsMargins(10, 3, 6, 6)
        v.setSpacing(2)
        top = QHBoxLayout()
        lab = QLabel(tr("Ghi chú"))
        lab.setObjectName("PanelTitle")
        top.addWidget(lab, 1)
        for ic, tip, fn in (("trash", tr("Xóa ghi chú của slide này"), lambda: self.edit.clear() if tab.may_change() else None), ("close", tr("Đóng ngăn ghi chú"), lambda: tab.show_notes(False))):
            b = QToolButton()
            b.setAutoRaise(True)
            b.setIcon(icon(ic))
            b.setIconSize(QSize(14, 14))
            b.setToolTip(tip)
            b.clicked.connect(lambda _c=False, fn=fn: fn())
            top.addWidget(b)
        v.addLayout(top)
        self.edit = NotesEdit(tab)
        v.addWidget(self.edit, 1)
        self.setMinimumHeight(70)


class NotesPage(QWidget):
    """View > Notes Page: the slide above, its notes below, as they are printed."""

    def __init__(self, tab: "SlidesTab") -> None:
        super().__init__()
        self.tab = tab
        self.setObjectName("NotesPageView")
        v = QVBoxLayout(self)
        v.setContentsMargins(30, 20, 30, 20)
        self.page = QWidget()
        self.page.setObjectName("NotesSheet")
        self.page.setStyleSheet("#NotesSheet{background:white;border:1px solid #C9CDD3} QPlainTextEdit{background:white;color:#20242A;border:1px dashed #C9CDD3}")
        self.page.setMaximumWidth(720)
        self.page.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        w = QVBoxLayout(self.page)
        w.setContentsMargins(40, 30, 40, 30)
        self.image = _SlidePicture(tab)
        w.addWidget(self.image, 3)
        self.edit = NotesEdit(tab)
        f = self.edit.font()
        f.setPointSize(13)
        self.edit.setFont(f)
        w.addWidget(self.edit, 2)
        h = QHBoxLayout()
        h.addStretch(1)
        h.addWidget(self.page, 8)
        h.addStretch(1)
        v.addLayout(h)

    def sync(self) -> None:
        self.image.forget()
        self.edit.sync()


class _SlidePicture(QWidget):
    def __init__(self, tab: "SlidesTab") -> None:
        super().__init__()
        self.tab = tab
        self._pix: QPixmap | None = None

    def forget(self) -> None:
        self._pix = None
        self.update()

    def resizeEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        self._pix = None
        super().resizeEvent(e)

    def paintEvent(self, _e: Any) -> None:  # noqa: N802 - Qt API
        s = self.tab.current_slide()
        if s is None:
            return
        w, h = self.tab.doc.size
        k = min(self.width() / w, self.height() / h)
        r = QRectF((self.width() - w * k) / 2, (self.height() - h * k) / 2, w * k, h * k)
        if self._pix is None:
            self._pix = QPixmap.fromImage(self.tab.renderer.render_image(s, round(r.width() * self.devicePixelRatioF()), RenderOptions(edit_mode=False)))
        p = QPainter(self)
        p.drawPixmap(r, self._pix, QRectF(self._pix.rect()))
        p.setPen(QColor("#6B7280"))
        p.drawRect(r.adjusted(0.5, 0.5, -0.5, -0.5))
