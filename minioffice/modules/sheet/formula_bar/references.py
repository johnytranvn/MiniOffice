"""Line editor that colours the references of a formula; the grid draws frames in the same colours."""
from __future__ import annotations

import re
from typing import Any

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QInputMethodEvent, QKeyEvent, QTextCharFormat  # noqa: F401
from PySide6.QtWidgets import QApplication, QLineEdit

from minioffice.modules.sheet import formula as fx

REF_COLORS = ("#2F6FED", "#C0392B", "#7D3CB5", "#1E8449", "#B9770E", "#117A8B", "#C2185B")
_CELL = re.compile(r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)")


def cycle_absolute(ref: str) -> str:
    """A1 -> $A$1 -> A$1 -> $A1 -> A1 (each cell of a range)."""
    m = _CELL.search(ref)
    if not m:
        return ref
    state = (bool(m.group(1)), bool(m.group(3)))
    nxt = {(False, False): (True, True), (True, True): (False, True), (False, True): (True, False),
           (True, False): (False, False)}[state]
    return _CELL.sub(lambda k: ("$" if nxt[0] else "") + k.group(2) + ("$" if nxt[1] else "") + k.group(4), ref)


class ReferenceEdit(QLineEdit):
    def __init__(self, tab: Any, parent: Any = None) -> None:
        super().__init__(parent)
        self.tab = tab
        self.setProperty("formula_editor", True)
        self._pick: tuple[int, int] | None = None   # span of the reference being pointed at
        self._colouring = False
        self.textChanged.connect(self._changed)

    def spans(self) -> list[tuple[str, int, int, str]]:
        """(reference, start, end, colour) of the formula; the same reference keeps one colour."""
        text = self.text()
        if not text.startswith("="):
            return []
        seen: dict[str, str] = {}
        out = []
        for ref, a, b in fx.references(text):
            key = ref.replace("$", "").upper()
            color = seen.setdefault(key, REF_COLORS[len(seen) % len(REF_COLORS)])
            out.append((ref, a, b, color))
        return out

    def _changed(self, _text: str) -> None:
        if self._colouring:
            return
        spans = self.spans()
        attrs = []
        for _ref, a, b, color in spans:
            f = QTextCharFormat()
            f.setForeground(QColor(color).lighter(150) if self.palette().base().color().lightness() < 110 else QColor(color))
            attrs.append(QInputMethodEvent.Attribute(QInputMethodEvent.AttributeType.TextFormat, a - self.cursorPosition(),
                                                     b - a, f))
        self._colouring = True
        try:  # an input-method event with formats and no text only changes how the line is drawn
            QApplication.sendEvent(self, QInputMethodEvent("", attrs))
        finally:
            self._colouring = False
        self.tab.references_changed(spans)

    # ------------------------------------------------- pointing at cells
    def can_pick(self) -> bool:
        text, pos = self.text(), self.cursorPosition()
        if not text.startswith("=") or pos == 0:
            return False
        if self._pick is not None and self._pick[1] == pos:
            return True
        return text[:pos].rstrip()[-1:] in "=(,;+-*/^&<>:" and text[:pos].count('"') % 2 == 0

    def pick(self, ref: str) -> None:
        """Insert *ref* at the caret, replacing the reference pointed at just before."""
        text, pos = self.text(), self.cursorPosition()
        a, b = self._pick if self._pick is not None and self._pick[1] == pos else (pos, pos)
        self.setText(text[:a] + ref + text[b:])
        self.setCursorPosition(a + len(ref))
        self._pick = (a, a + len(ref))

    def keyPressEvent(self, e: QKeyEvent) -> None:  # noqa: N802 - Qt API
        if e.key() == Qt.Key.Key_F4 and self.text().startswith("="):
            pos = self.cursorPosition()
            for ref, a, b, _c in self.spans():
                if a <= pos <= b:
                    new = cycle_absolute(ref)
                    self.setText(self.text()[:a] + new + self.text()[b:])
                    self.setCursorPosition(a + len(new))
                    return
        self._pick = None
        super().keyPressEvent(e)
