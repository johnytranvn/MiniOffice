"""Undo for operations that change the structure of a workbook (rows, merges, sheets, objects, settings).

A snapshot keeps references to the existing cell objects plus the few fields that can change, so
restoring gives back exactly the same cells (also merged placeholders) without copying the workbook.
"""
from __future__ import annotations

import sys
from contextlib import contextmanager
from copy import copy, deepcopy
from functools import wraps
from typing import Any, Callable

from openpyxl.cell.cell import MergedCell
from openpyxl.worksheet.cell_range import CellRange
from PySide6.QtGui import QUndoCommand

MAX_CELLS = 300_000   # larger workbooks: structural steps are not undoable (memory), as in MiniOffice 1.9

_SETTINGS = ("print_options", "page_margins", "page_setup", "HeaderFooter", "sheet_properties", "protection",
             "data_validations", "views", "row_breaks", "col_breaks", "auto_filter", "scenarios", "sheet_format")


def _sheet_state(ws: Any, cells: bool) -> dict:
    st: dict[str, Any] = {"title": ws.title, "state": ws.sheet_state, "merged": [r.coord for r in ws.merged_cells.ranges],
                          "settings": {}}
    if cells:
        out = []
        for key, c in ws._cells.items():
            if isinstance(c, MergedCell):
                out.append((key, c, None, None, copy(c._style), None, None))
            else:
                out.append((key, c, c._value, c.data_type, copy(c._style), c._hyperlink, c._comment))
        st["cells"] = out
    st["rows"] = {k: copy(d) for k, d in ws.row_dimensions.items()}
    st["cols"] = {k: copy(d) for k, d in ws.column_dimensions.items()}
    for name in _SETTINGS:
        if hasattr(ws, name):
            st["settings"][name] = deepcopy(getattr(ws, name), {id(ws): ws})   # page_setup points back to its sheet
    st["cf"] = [(str(cf.sqref), list(cf.rules), [r.priority for r in cf.rules]) for cf in ws.conditional_formatting]
    st["tables"] = {k: deepcopy(t) for k, t in dict.items(ws.tables)}   # TableList.items() gives only the areas
    st["titles"] = (ws.print_title_rows, ws.print_title_cols, str(ws.print_area or ""))
    st["charts"] = [(o, deepcopy(o.anchor)) for o in ws._charts]
    st["images"] = [(o, deepcopy(o.anchor), o.width, o.height) for o in ws._images]
    return st


def _restore_sheet(ws: Any, st: dict) -> None:
    from openpyxl.formatting.formatting import ConditionalFormattingList

    ws.title = st["title"] if ws.title != st["title"] else ws.title
    ws.sheet_state = st["state"]
    if "cells" in st:
        ws._cells.clear()
        for key, c, value, dtype, style, link, comment in st["cells"]:
            c.row, c.column = key
            c._style = copy(style)
            if not isinstance(c, MergedCell):
                c._value, c.data_type = value, dtype
                c._hyperlink = link
                if link is not None:
                    link.ref = c.coordinate
                c._comment = comment
                if comment is not None:
                    comment._parent = c
            ws._cells[key] = c
    ws.merged_cells.ranges = {CellRange(c) for c in st["merged"]}
    for holder, saved in ((ws.row_dimensions, st["rows"]), (ws.column_dimensions, st["cols"])):
        holder.clear()
        for k, d in saved.items():
            holder[k] = copy(d)
    for name, val in st["settings"].items():
        setattr(ws, name, deepcopy(val, {id(ws): ws}))
    ws.conditional_formatting = ConditionalFormattingList()
    for ref, rules, prio in st["cf"]:
        for rule, p in zip(rules, prio):
            ws.conditional_formatting.add(ref, rule)
            rule.priority = p
    ws.tables.clear()
    for t in st["tables"].values():
        ws.tables.add(deepcopy(t))
    rows, cols, area = st["titles"]
    ws.print_title_rows, ws.print_title_cols = rows or None, cols or None
    ws.print_area = area.replace("$", "").split("!")[-1] if area and "," not in area else (area or None)
    ws._charts[:] = [o for o, _a in st["charts"]]
    for o, a in st["charts"]:
        o.anchor = deepcopy(a)
    ws._images[:] = [o for o, _a, _w, _h in st["images"]]
    for o, a, w, h in st["images"]:
        o.anchor, o.width, o.height = deepcopy(a), w, h


def capture(doc: Any, sheets: list[Any], cells: bool) -> dict:
    wb = doc.wb
    return {"order": list(wb._sheets), "names": {k: deepcopy(v) for k, v in wb.defined_names.items()},
            "security": deepcopy(wb.security), "cached": dict(doc.cached) if cells else None,
            "sheets": [(ws, _sheet_state(ws, cells)) for ws in sheets]}


def restore(doc: Any, st: dict) -> None:
    wb = doc.wb
    wb._sheets[:] = st["order"]
    if st["cached"] is not None:
        doc.cached = dict(st["cached"])
    # Titles are swapped through temporary names: openpyxl renames on a clash.
    for i, (ws, s) in enumerate(st["sheets"]):
        if ws.title != s["title"]:
            ws._WorkbookChild__title = f"\u0001{i}"
    for ws, s in st["sheets"]:
        _restore_sheet(ws, s)
    wb.defined_names.clear()
    for k, v in st["names"].items():
        wb.defined_names[k] = deepcopy(v)
    wb.security = deepcopy(st["security"])
    doc.has_formulas = True
    doc.refresh_names()
    doc.invalidate(force=True)


def guarded(fn: Callable) -> Callable:
    """Report an error in undo()/redo() like any other: Qt calls them from C++, where PySide cannot pass an
    exception on and the program would be closed."""
    @wraps(fn)
    def run(self: Any) -> None:
        try:
            fn(self)
        except Exception:  # noqa: BLE001 - handed to the application's error handler
            sys.excepthook(*sys.exc_info())

    return run


class SnapshotCommand(QUndoCommand):
    def __init__(self, doc: Any, text: str, before: dict, after: dict, done: Callable[[Any], None], sheet: Any) -> None:
        super().__init__(text)
        self.doc, self.before, self.after, self.done, self.sheet = doc, before, after, done, sheet
        self._first = True

    @guarded
    def redo(self) -> None:
        if self._first:
            self._first = False
            return
        restore(self.doc, self.after)
        self.done(self.sheet)

    @guarded
    def undo(self) -> None:
        restore(self.doc, self.before)
        self.done(self.sheet)


@contextmanager
def step(tab: Any, text: str, *, whole: bool = False, cells: bool = True):
    """Run a structural change of *tab*'s workbook as one undo step.

    *whole*: other sheets may change too (formulas that point here). *cells*: cell contents may change;
    False for settings, sizes and objects, which is cheaper."""
    doc = tab.doc
    sheets = list(doc.wb.worksheets) if whole else [tab.ws]
    size = sum(len(ws._cells) for ws in sheets) if cells else 0
    undoable = size <= MAX_CELLS
    before = capture(doc, sheets, cells) if undoable else None
    sheet = tab.ws
    yield
    if undoable:
        extra = [ws for ws in doc.wb.worksheets if whole and ws not in sheets]
        after = capture(doc, sheets + extra, cells)
        tab.undo.push(SnapshotCommand(doc, text, before, after, tab.after_restore, sheet))
    else:
        tab.undo.clear()
        tab._structural_dirty = True
