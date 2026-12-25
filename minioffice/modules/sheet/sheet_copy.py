"""Copy a whole worksheet inside a workbook or into another one (values, styles, sizes, tables, pictures, charts)."""
from __future__ import annotations

from copy import copy, deepcopy
from typing import Any

from openpyxl.cell.cell import MergedCell

from minioffice.modules.sheet.objects import keep_bytes, new_picture_like


def copy_sheet(src: Any, wb: Any, title: str) -> Any:
    same = src.parent is wb
    dst = wb.create_sheet(title)
    seen: dict[tuple, Any] = {}

    def style(obj: Any, to: Any) -> None:
        if same:
            to._style = copy(obj._style)
            return
        key = tuple(obj._style or ())
        if key not in seen:
            for k in ("font", "fill", "border", "alignment", "protection", "number_format"):
                setattr(to, k, copy(getattr(obj, k)))
            seen[key] = copy(to._style)
        to._style = copy(seen[key])

    for (r, c), cell in list(src._cells.items()):
        if isinstance(cell, MergedCell):
            continue
        new = dst.cell(r, c)
        new.value = copy(cell.value) if not isinstance(cell.value, (str, int, float)) else cell.value
        new.data_type = cell.data_type
        if cell.has_style:
            style(cell, new)
        if cell.hyperlink is not None:
            new._hyperlink = copy(cell.hyperlink)
            new._hyperlink.ref = new.coordinate
        if cell.comment is not None:
            new.comment = copy(cell.comment)
    for m in src.merged_cells.ranges:
        dst.merge_cells(m.coord)
        for (r, c), cell in list(src._cells.items()):
            if isinstance(cell, MergedCell) and (r, c) in dst._cells and m.min_row <= r <= m.max_row and m.min_col <= c <= m.max_col:
                style(cell, dst._cells[(r, c)])
    for a, b in ((src.row_dimensions, dst.row_dimensions), (src.column_dimensions, dst.column_dimensions)):
        for k, d in a.items():
            n = b[k]
            for f in ("height", "width", "hidden", "outlineLevel", "collapsed"):
                if hasattr(d, f) and f in d.__fields__ + ("width", "height"):
                    try:
                        setattr(n, f, getattr(d, f))
                    except AttributeError:
                        continue
            if d.has_style:
                style(d, n)
    for f in ("page_margins", "page_setup", "print_options", "sheet_properties", "HeaderFooter", "sheet_format", "data_validations",
              "row_breaks", "col_breaks", "protection", "views", "auto_filter"):
        setattr(dst, f, deepcopy(getattr(src, f)))
    dst.page_setup._parent = dst
    for cf in src.conditional_formatting:
        for rule in cf.rules:
            dst.conditional_formatting.add(str(cf.sqref), copy(rule))
    used = {t.name.lower() for w in wb.worksheets for t in w.tables.values()} | {n.lower() for n in wb.defined_names}
    for t in src.tables.values():
        n = deepcopy(t)
        i = 1
        while n.name.lower() in used:
            n.name = n.displayName = f"{t.name}_{i}"
            i += 1
        used.add(n.name.lower())
        n.id = max((x.id for w in wb.worksheets for x in w.tables.values()), default=0) + 1
        dst.add_table(n)
    for img in src._images:
        keep_bytes(img)
        dst._images.append(new_picture_like(img))
    for ch in src._charts:
        new_chart = deepcopy(ch)
        if hasattr(ch, "_mo_palette"):
            new_chart._mo_palette = ch._mo_palette
        _retarget(new_chart, src.title, title)
        dst._charts.append(new_chart)
    if src.print_title_rows:
        dst.print_title_rows = src.print_title_rows
    if src.print_title_cols:
        dst.print_title_cols = src.print_title_cols
    dst.sheet_state = "visible"
    return dst


def _retarget(chart: Any, old: str, new: str) -> None:
    """Point the series of a copied chart at the copied sheet."""
    from minioffice.modules.sheet.formula import split_sheet
    from minioffice.modules.sheet.objects import quote

    def fix(ref: Any) -> None:
        if ref is not None and ref.f:
            sheet, addr = split_sheet(ref.f)
            if sheet == old:
                ref.f = f"{quote(new)}!{addr}"

    for c in getattr(chart, "_charts", None) or [chart]:
        for s in c.series:
            if s.tx is not None:
                fix(s.tx.strRef)
            for src in (getattr(s, "cat", None), getattr(s, "xVal", None), getattr(s, "val", None), getattr(s, "yVal", None)):
                if src is not None:
                    fix(getattr(src, "numRef", None))
                    fix(getattr(src, "strRef", None))
