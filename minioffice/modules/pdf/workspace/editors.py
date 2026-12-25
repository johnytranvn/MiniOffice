"""The box in which text is typed directly on the page."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any, Callable

from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QFont, QFontMetricsF
from PySide6.QtWidgets import QFrame, QPlainTextEdit

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.pdf.workspace.pdf_view import PdfView


class InlineEditor(QPlainTextEdit):
    """Calls *done* with the text once: on a click elsewhere or Ctrl+Enter (Enter for a single line). Escape gives None."""

    def __init__(self, view: "PdfView", page: int, rect: Any, text: str, done: Callable[[str | None], None], family: str = "", size: float = 12, bold: bool = False, italic: bool = False,
                 color: str = "000000", single: bool = False, grow: bool = True) -> None:
        super().__init__(view.viewport())
        self.view, self.page, self.area, self.done, self.single, self.grow, self.size = view, page, rect, done, single, grow, size
        self.over = False
        self.setObjectName("PdfInlineEditor")
        self.setFrameShape(QFrame.Shape.NoFrame)
        self.setStyleSheet(f"#PdfInlineEditor {{ background: #FFFFFF; color: #{color}; border: 1px solid #1A66FF; padding: 0; selection-background-color: #9CC2FF; selection-color: #000000; }}")
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff if grow else Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        self.document().setDocumentMargin(1)
        self.look = (family, bold, italic)
        self.setTabChangesFocus(True)
        self.setPlainText(text)
        self.textChanged.connect(self.place)
        self.place()
        self.show()
        self.selectAll()
        self.setFocus()

    def place(self) -> None:
        """Follow the page when it is scrolled or zoomed."""
        r = self.view.rect_in_window(self.page, self.area)
        f = QFont(self.look[0]) if self.look[0] else QFont()
        f.setPixelSize(max(6, round((self.size or 11) * self.view.scale())))
        f.setBold(self.look[1])
        f.setItalic(self.look[2])
        if self.font() != f:
            self.setFont(f)
        m = QFontMetricsF(f)
        w, h = r.width() + 4, r.height() + 4
        if self.grow:
            lines = self.toPlainText().split("\n")
            widest = max(m.horizontalAdvance(x) for x in lines) + 14
            if self.single:
                w = max(w, widest)
            h = max(h, (max(len(lines), self._rows(w)) * m.lineSpacing()) + 6)
        self.setGeometry(QRectF(r.x() - 2, r.y() - 2, max(24.0, w), max(18.0, h)).toRect())

    def _rows(self, width: float) -> int:
        m = QFontMetricsF(self.font())
        return sum(max(1, int(m.horizontalAdvance(x) // max(20.0, width - 8)) + 1) for x in self.toPlainText().split("\n"))

    def finish(self, keep: bool = True) -> None:
        if self.over:
            return
        self.over = True
        text = self.toPlainText() if keep else None
        if self.view.tools.editor is self:
            self.view.tools.editor = None
        self.hide()
        self.deleteLater()
        self.view.setFocus()
        self.done(text)

    def focusOutEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().focusOutEvent(e)
        if e.reason() not in (Qt.FocusReason.PopupFocusReason, Qt.FocusReason.ActiveWindowFocusReason, Qt.FocusReason.MenuBarFocusReason):
            self.finish()

    def keyPressEvent(self, e: Any) -> None:  # noqa: N802
        if e.key() == Qt.Key.Key_Escape:
            self.finish(False)
        elif e.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and (self.single or e.modifiers() & Qt.KeyboardModifier.ControlModifier):
            self.finish()
        else:
            super().keyPressEvent(e)
