"""What is selected on the slide: object ids, and the cells of a selected table."""
from __future__ import annotations

from PySide6.QtCore import QObject, Signal


class Selection(QObject):
    changed = Signal()

    def __init__(self, parent: QObject | None = None) -> None:
        super().__init__(parent)
        self.ids: list[str] = []
        self.cells: tuple[int, int, int, int] | None = None     # row 1, column 1, row 2, column 2

    def set(self, ids: list[str]) -> None:
        ids = list(dict.fromkeys(ids))
        if ids != self.ids or self.cells is not None:
            self.ids, self.cells = ids, None
            self.changed.emit()

    def toggle(self, sid: str) -> None:
        self.set([i for i in self.ids if i != sid] if sid in self.ids else [*self.ids, sid])

    def clear(self) -> None:
        self.set([])

    def set_cells(self, area: tuple[int, int, int, int] | None) -> None:
        if area is not None:
            a, b, c, d = area
            area = (min(a, c), min(b, d), max(a, c), max(b, d))
        if area != self.cells:
            self.cells = area
            self.changed.emit()

    def has_cell(self, r: int, c: int) -> bool:
        a = self.cells
        return a is not None and a[0] <= r <= a[2] and a[1] <= c <= a[3]

    def prune(self, existing: set[str]) -> None:
        """Forget objects that no longer exist."""
        left = [i for i in self.ids if i in existing]
        if left != self.ids:
            self.set(left)
