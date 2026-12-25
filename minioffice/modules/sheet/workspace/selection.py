"""The selection of the grid in 1-based (row, column) terms."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from openpyxl.utils.cell import get_column_letter
from PySide6.QtCore import QItemSelection, QItemSelectionModel

from minioffice.i18n import tr

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.widget import SheetTab

Area = tuple[int, int, int, int]
MAX_CELLS = 200_000


def area_text(a: Area, absolute: bool = False) -> str:
    d = "$" if absolute else ""
    one = f"{d}{get_column_letter(a[1])}{d}{a[0]}"
    return one if a[:2] == a[2:] else f"{one}:{d}{get_column_letter(a[3])}{d}{a[2]}"


class Selection:
    def __init__(self, tab: "SheetTab") -> None:
        self.tab = tab
        self._raw: list[Area] | None = None
        self.end: tuple[int, int] = (1, 1)   # the corner that moves when a selection is extended

    def changed(self) -> None:
        self._raw = None

    @property
    def _sm(self) -> Any:
        return self.tab.view.selectionModel()

    # ---------------------------------------------------------- reading
    def current(self) -> tuple[int, int]:
        i = self.tab.view.currentIndex()
        return (i.row() + 1, i.column() + 1) if i.isValid() else (1, 1)

    def raw(self) -> list[Area]:
        if self._raw is None:
            self._raw = [(r.top() + 1, r.left() + 1, r.bottom() + 1, r.right() + 1) for r in self._sm.selection()] \
                if self._sm is not None else []
        return self._raw or [self.current() * 2]

    def grow_merged(self, a: Area) -> Area:
        """*a* enlarged so that it does not cut a merged cell."""
        again = True
        ranges = self.tab.ws.merged_cells.ranges
        while again:
            again = False
            for m in ranges:
                if m.min_row <= a[2] and m.max_row >= a[0] and m.min_col <= a[3] and m.max_col >= a[1]:
                    b = (min(a[0], m.min_row), min(a[1], m.min_col), max(a[2], m.max_row), max(a[3], m.max_col))
                    if b != a:
                        a, again = b, True
        return a

    def areas(self) -> list[Area]:
        return [self.grow_merged(a) for a in self.raw()]

    def bounds(self) -> Area:
        a = self.areas()
        return min(x[0] for x in a), min(x[1] for x in a), max(x[2] for x in a), max(x[3] for x in a)

    def is_full_rows(self, a: Area) -> bool:
        return a[1] == 1 and a[3] >= self.tab.model().columnCount()

    def is_full_cols(self, a: Area) -> bool:
        return a[0] == 1 and a[2] >= self.tab.model().rowCount()

    def kind(self) -> str:
        """"cell", "range", "rows", "cols" or "all": decides the context menu."""
        a = self.raw()
        rows, cols = all(map(self.is_full_rows, a)), all(map(self.is_full_cols, a))
        if rows and cols:
            return "all"
        if rows or cols:
            return "rows" if rows else "cols"
        b = self.areas()
        one = len(b) == 1 and (b[0][:2] == b[0][2:] or any(m.bounds == (b[0][1], b[0][0], b[0][3], b[0][2])
                                                         for m in self.tab.ws.merged_cells.ranges))
        return "cell" if one else "range"

    def used(self, a: Area) -> Area:
        """Whole rows/columns cut down to the used part of the sheet."""
        ws = self.tab.ws
        r2 = max(a[0], min(a[2], ws.max_row)) if self.is_full_cols(a) else a[2]
        c2 = max(a[1], min(a[3], ws.max_column)) if self.is_full_rows(a) else a[3]
        return a[0], a[1], r2, c2

    def cells(self, limit: int = MAX_CELLS) -> list[tuple[int, int]]:
        """Selected cells; whole rows/columns only count their used part. Empty (with a message) above *limit*."""
        areas = [self.used(a) for a in self.areas()]
        if sum((a[2] - a[0] + 1) * (a[3] - a[1] + 1) for a in areas) > limit:
            self.tab.info(tr("Vùng chọn quá lớn (tối đa 200.000 ô cho thao tác này)."))
            return []
        out = [(r, c) for a in areas for r in range(a[0], a[2] + 1) for c in range(a[1], a[3] + 1)]
        return list(dict.fromkeys(out)) if len(areas) > 1 else out

    def rows(self) -> list[int]:
        return sorted({r for a in self.areas() for r in range(a[0], a[2] + 1)})

    def cols(self) -> list[int]:
        return sorted({c for a in self.areas() for c in range(a[1], a[3] + 1)})

    def region(self, r: int | None = None, c: int | None = None) -> Area:
        """The block of filled cells around a cell (what Excel calls the current region)."""
        if r is None or c is None:
            r, c = self.current()
        cells = self.tab.ws._cells
        filled = {k for k, v in cells.items() if v.value not in (None, "")}
        a = [r, c, r, c]
        if not filled:
            return r, c, r, c
        by_row: dict[int, list[int]] = {}
        for rr, cc in filled:
            by_row.setdefault(rr, []).append(cc)
        by_col: dict[int, list[int]] = {}
        for rr, cc in filled:
            by_col.setdefault(cc, []).append(rr)
        hit_r = lambda row: any(a[1] - 1 <= x <= a[3] + 1 for x in by_row.get(row, ()))  # noqa: E731
        hit_c = lambda col: any(a[0] - 1 <= x <= a[2] + 1 for x in by_col.get(col, ()))  # noqa: E731
        grown = True
        while grown:
            grown = False
            while hit_r(a[2] + 1):
                a[2] += 1
                grown = True
            while a[0] > 1 and hit_r(a[0] - 1):
                a[0] -= 1
                grown = True
            while hit_c(a[3] + 1):
                a[3] += 1
                grown = True
            while a[1] > 1 and hit_c(a[1] - 1):
                a[1] -= 1
                grown = True
        return tuple(a)  # type: ignore[return-value]

    def data_area(self) -> Area:
        """What sort, filter, table... work on: the selection, or the region around a single cell."""
        t = self.tab.model().table_at(*self.current())
        if self.kind() == "cell":
            if t is not None:
                from minioffice.modules.sheet.workbook_io import bounds

                return bounds(t.ref)
            return self.region()
        return self.used(self.bounds())

    # -------------------------------------------------------- changing
    def select(self, a: Area, current: tuple[int, int] | None = None, scroll: bool = True) -> None:
        self.select_many([a], current, scroll)

    def select_many(self, areas: list[Area], current: tuple[int, int] | None = None, scroll: bool = True) -> None:
        m = self.tab.model()
        cur = current or areas[0][:2]
        m.ensure_size(min(1_048_576, max(max(a[2] for a in areas), cur[0])), min(16_384, max(max(a[3] for a in areas), cur[1])))
        idx = m.index(cur[0] - 1, cur[1] - 1)
        F = QItemSelectionModel.SelectionFlag
        if len(areas) == 1 and areas[0][:2] == areas[0][2:]:
            self._sm.setCurrentIndex(idx, F.ClearAndSelect)
        else:
            sel = QItemSelection()
            for a in areas:
                sel.select(m.index(a[0] - 1, a[1] - 1), m.index(a[2] - 1, a[3] - 1))
            self._sm.setCurrentIndex(idx, F.NoUpdate)
            self._sm.select(sel, F.ClearAndSelect)
        last = areas[-1]
        self.end = (last[2] if cur[0] <= last[0] else last[0], last[3] if cur[1] <= last[1] else last[1])
        if scroll:
            self.tab.view.scrollTo(idx)
