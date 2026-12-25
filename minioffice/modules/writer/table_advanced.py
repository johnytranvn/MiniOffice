"""Advanced table tools of MiniWriter (1.8): table styles, per-cell borders, shading, row heights, cell margins,
cell alignment, sorting, formulas, split table and the tabbed "Table – advanced settings" dialog.

Pure helpers work on QTextTable so they can be tested without the widget. Lengths are 96-DPI px at 100 % zoom
(the unit of QTextFormat lengths in MiniWriter); line widths are kept in points like Word.
"""
from __future__ import annotations

import re
from dataclasses import dataclass

from PySide6.QtCore import QPointF, QRectF, QSize, Qt, Signal
from PySide6.QtGui import (
    QBrush,
    QColor,
    QFont,
    QIcon,
    QPainter,
    QPen,
    QPixmap,
    QTextBlockFormat,
    QTextCharFormat,
    QTextCursor,
    QTextFormat,
    QTextFrameFormat,
    QTextLength,
    QTextTable,
    QTextTableCellFormat,
    QTextTableFormat,
)
from PySide6.QtWidgets import (
    QCheckBox,
    QColorDialog,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFormLayout,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QPushButton,
    QRadioButton,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from minioffice.i18n import tr
from minioffice.modules.writer.tables import PROP_TBL_EDITED, VALIGNS, cell_span

_U = QTextFormat.Property.UserProperty
PROP_CELL_BORDERS = _U + 20   # table: borders are kept per cell (the table's own border is off)
PROP_TBL_STYLE = _U + 21      # table: key of the MiniOffice table style last applied
PROP_TBL_LOOK = _U + 22       # table: style options (LOOK_* bits)
PROP_ROW_H = _U + 23          # cell: minimum height of its row (px)
PROP_ROW_EXTRA = _U + 24      # cell: px added to the bottom padding to reach that height (on screen only)
PROP_TBL_TITLE = _U + 25      # table: alternative text - title
PROP_TBL_DESCR = _U + 26      # table: alternative text - description
PROP_TBL_MAR = _U + 27        # table: default cell margins "top,left,bottom,right" (px)
PROP_STYLED = _U + 28         # char: bold / colour set by a table style (removed when the style changes)

LOOK_HEADER, LOOK_TOTAL, LOOK_BAND_ROWS, LOOK_FIRST_COL, LOOK_LAST_COL, LOOK_BAND_COLS = 1, 2, 4, 8, 16, 32
LOOK_DEFAULT = LOOK_HEADER | LOOK_BAND_ROWS | LOOK_FIRST_COL
LOOK_OPTIONS = (("header", LOOK_HEADER), ("total", LOOK_TOTAL), ("band_rows", LOOK_BAND_ROWS),
                ("first_col", LOOK_FIRST_COL), ("last_col", LOOK_LAST_COL), ("band_cols", LOOK_BAND_COLS))

SIDES = ("top", "left", "bottom", "right")
OPPOSITE = {"top": "bottom", "bottom": "top", "left": "right", "right": "left"}
BS = QTextFrameFormat.BorderStyle
LINE_STYLES = {"single": BS.BorderStyle_Solid, "dashed": BS.BorderStyle_Dashed, "dotted": BS.BorderStyle_Dotted,
               "double": BS.BorderStyle_Double, "dotdash": BS.BorderStyle_DotDash}
STYLE_NAMES = {v: k for k, v in LINE_STYLES.items()}
PEN_WIDTHS = (0.25, 0.5, 0.75, 1.0, 1.5, 2.25, 3.0, 4.5, 6.0)   # points, as in Word
BORDER_CHOICES = ("bottom", "top", "left", "right", "none", "all", "outside", "inside", "inside_h", "inside_v")
DOCX_LINE = {"single": "single", "dashed": "dashed", "dotted": "dotted", "double": "double", "dotdash": "dotDash"}
LINE_FROM_DOCX = {"single": "single", "thick": "single", "dashed": "dashed", "dashSmallGap": "dashed",
                  "dotted": "dotted", "double": "double", "dotDash": "dotdash", "dotDotDash": "dotdash",
                  "triple": "double", "thinThickSmallGap": "double", "thickThinSmallGap": "double"}


def line_style_labels() -> dict[str, str]:
    return {"single": tr("Nét liền"), "dashed": tr("Nét gạch"), "dotted": tr("Nét chấm"),
            "double": tr("Nét đôi"), "dotdash": tr("Gạch chấm")}


def border_choice_labels() -> dict[str, str]:
    return {"bottom": tr("Viền dưới"), "top": tr("Viền trên"), "left": tr("Viền trái"), "right": tr("Viền phải"),
            "none": tr("Không viền"), "all": tr("Tất cả viền"), "outside": tr("Viền ngoài"),
            "inside": tr("Viền trong"), "inside_h": tr("Viền ngang bên trong"), "inside_v": tr("Viền dọc bên trong")}


def pt_px(pt: float) -> float:
    return pt * 96 / 72


def px_pt(px: float) -> float:
    return px * 72 / 96


@dataclass
class Pen:
    """A border line: style key (LINE_STYLES, or "none"), width in points, colour "#RRGGBB"."""
    style: str = "single"
    width: float = 0.5
    color: str = "#000000"

    @property
    def visible(self) -> bool:
        return self.style != "none" and self.width > 0


NO_PEN = Pen("none", 0.0, "#000000")


# ------------------------------------------------------------------ cells
def origins(table: QTextTable, r0: int = 0, nr: int | None = None, c0: int = 0, nc: int | None = None):
    """The distinct cells (merged cells once) touching rows r0..r0+nr-1 × columns c0..c0+nc-1."""
    nr = table.rows() - r0 if nr is None else nr
    nc = table.columns() - c0 if nc is None else nc
    seen = set()
    out = []
    for r in range(r0, min(table.rows(), r0 + nr)):
        for c in range(c0, min(table.columns(), c0 + nc)):
            cell = table.cellAt(r, c)
            key = (cell.row(), cell.column())
            if key not in seen:
                seen.add(key)
                out.append(cell)
    return out


def cell_blocks(cell):
    block = cell.firstCursorPosition().block()
    last = cell.lastCursorPosition().block()
    while block.isValid():
        yield block
        if block == last:
            break
        block = block.next()


def cell_text(cell) -> str:
    cur = QTextCursor(cell.firstCursorPosition())
    cur.setPosition(cell.lastPosition(), QTextCursor.MoveMode.KeepAnchor)
    return cur.selectedText().replace("\u2029", "\n")


def has_merges(table: QTextTable) -> bool:
    return any(c.rowSpan() > 1 or c.columnSpan() > 1 for c in origins(table))


# ------------------------------------------------------------------ borders
def get_side(cell, side: str) -> Pen:
    f = cell.format().toTableCellFormat()
    width = getattr(f, side + "Border")()
    style = getattr(f, side + "BorderStyle")()
    brush = getattr(f, side + "BorderBrush")()
    if width <= 0 or style == BS.BorderStyle_None:
        return Pen("none", 0.0, brush.color().name() if brush.style() != Qt.BrushStyle.NoBrush else "#000000")
    return Pen(STYLE_NAMES.get(style, "single"), round(px_pt(width) * 4) / 4,
               brush.color().name() if brush.style() != Qt.BrushStyle.NoBrush else "#000000")


def _put_side(fmt: QTextTableCellFormat, side: str, pen: Pen) -> None:
    cap = side.capitalize()
    if pen.visible:
        getattr(fmt, f"set{cap}Border")(pt_px(pen.width))
        getattr(fmt, f"set{cap}BorderStyle")(LINE_STYLES.get(pen.style, BS.BorderStyle_Solid))
        getattr(fmt, f"set{cap}BorderBrush")(QBrush(QColor(pen.color)))
    else:
        getattr(fmt, f"set{cap}Border")(0)
        getattr(fmt, f"set{cap}BorderStyle")(BS.BorderStyle_None)


def set_sides(cell, pens: dict[str, Pen]) -> None:
    fmt = cell.format().toTableCellFormat()
    for side, pen in pens.items():
        _put_side(fmt, side, pen)
    cell.setFormat(fmt)


def table_pen(table: QTextTable) -> Pen:
    """The single border of a table that does not keep borders per cell."""
    fmt = table.format()
    if fmt.border() <= 0 or fmt.borderStyle() == BS.BorderStyle_None:
        return Pen("none", 0.0)
    brush = fmt.borderBrush()
    color = brush.color().name() if brush.style() != Qt.BrushStyle.NoBrush else "#000000"
    return Pen(STYLE_NAMES.get(fmt.borderStyle(), "single"), max(0.25, round(px_pt(fmt.border()) * 4) / 4), color)


def ensure_cell_borders(table: QTextTable) -> None:
    """Switch *table* to borders kept per cell (needed to change single lines). The look does not change."""
    fmt = table.format()
    if fmt.property(PROP_CELL_BORDERS):
        return
    pen = table_pen(table)
    for cell in origins(table):
        set_sides(cell, {s: pen for s in SIDES})
    fmt = table.format()
    fmt.setBorder(0)
    fmt.setBorderStyle(BS.BorderStyle_None)
    fmt.setBorderCollapse(True)
    fmt.setProperty(PROP_CELL_BORDERS, True)
    fmt.setProperty(PROP_TBL_EDITED, True)
    table.setFormat(fmt)


def set_edge(table: QTextTable, cell, side: str, pen: Pen) -> None:
    """Set one side of *cell* and the touching side of its neighbours (collapsed borders draw both)."""
    set_sides(cell, {side: pen})
    r, c, rs, cs = cell.row(), cell.column(), cell.rowSpan(), cell.columnSpan()
    if side in ("top", "bottom"):
        rr = r - 1 if side == "top" else r + rs
        if 0 <= rr < table.rows():
            for other in origins(table, rr, 1, c, cs):
                set_sides(other, {OPPOSITE[side]: pen})
    else:
        cc = c - 1 if side == "left" else c + cs
        if 0 <= cc < table.columns():
            for other in origins(table, r, rs, cc, 1):
                set_sides(other, {OPPOSITE[side]: pen})


def apply_borders(table: QTextTable, span: tuple[int, int, int, int], which: str, pen: Pen) -> int:
    """Apply *pen* to the *which* borders (BORDER_CHOICES) of the cells in span (row, rows, col, cols).

    "none" removes every line of those cells. Returns the number of cells touched."""
    ensure_cell_borders(table)
    r0, nr, c0, nc = span
    r1, c1 = r0 + nr - 1, c0 + nc - 1
    cells = origins(table, r0, nr, c0, nc)
    for cell in cells:
        top, left = cell.row() <= r0, cell.column() <= c0
        bottom, right = cell.row() + cell.rowSpan() - 1 >= r1, cell.column() + cell.columnSpan() - 1 >= c1
        edges = {"top": top, "left": left, "bottom": bottom, "right": right}   # True = outer edge of the span
        if which == "none":
            sides = {s: NO_PEN for s in SIDES}
        elif which == "all":
            sides = {s: pen for s in SIDES}
        elif which == "outside":
            sides = {s: pen for s in SIDES if edges[s]}
        elif which == "inside":
            sides = {s: pen for s in SIDES if not edges[s]}
        elif which == "inside_h":
            sides = {s: pen for s in ("top", "bottom") if not edges[s]}
        elif which == "inside_v":
            sides = {s: pen for s in ("left", "right") if not edges[s]}
        else:
            sides = {which: pen} if edges.get(which) else {}
        for side, p in sides.items():
            set_edge(table, cell, side, p)
    mark(table)
    return len(cells)


def mark(table: QTextTable) -> None:
    fmt = table.format()
    fmt.setProperty(PROP_TBL_EDITED, True)
    table.setFormat(fmt)


# ------------------------------------------------------------------ shading
def shade_cells(table: QTextTable, span: tuple[int, int, int, int], color: QColor | None) -> int:
    cells = origins(table, *span)
    for cell in cells:
        fmt = cell.format().toTableCellFormat()
        if color is None or not color.isValid():
            fmt.clearBackground()
        else:
            fmt.setBackground(QBrush(color))
        cell.setFormat(fmt)
    mark(table)
    return len(cells)


# ------------------------------------------------------------------ table styles
def styles() -> dict[str, dict]:
    """MiniOffice table styles (original colour sets; not copied from any other suite)."""
    def s(label, line, header=None, header_fg="#FFFFFF", band=None, inside_v=True, inside_h=True, first="#000000",
          head_line=None, outer=True):
        return {"label": label, "line": line, "header": header, "header_fg": header_fg, "band": band,
                "inside_v": inside_v, "inside_h": inside_h, "first": first, "head_line": head_line, "outer": outer}
    return {
        "grid": s(tr("Lưới thường"), "#000000", header_fg=None),
        "light": s(tr("Lưới nhạt"), "#BFBFBF", header_fg=None, band="#F2F2F2"),
        "plain": s(tr("Không viền"), None, header_fg=None),
        "minimal": s(tr("Tối giản (3 đường)"), "#000000", header_fg=None, inside_v=False, inside_h=False,
                     head_line="#000000"),
        "blue": s(tr("Tiêu đề xanh dương"), "#8EA9DB", "#3B6BC2", band="#DCE5F4"),
        "orange": s(tr("Tiêu đề cam"), "#F4B183", "#D9692A", band="#FBE4D5"),
        "green": s(tr("Tiêu đề xanh lá"), "#A9D08E", "#5A9A3A", band="#E2EFDA"),
        "gray": s(tr("Tiêu đề xám"), "#A6A6A6", "#525252", band="#EDEDED"),
        "navy": s(tr("Sọc xanh đậm"), "#FFFFFF", "#1F3864", band="#D6DCE5", inside_v=False, outer=False),
        "teal": s(tr("Sọc xanh ngọc"), "#7FC6C0", None, "#0F6B63", band="#E0F2F1", inside_v=False,
                  head_line="#0F6B63"),
    }


def _restyle_text(table: QTextTable) -> None:
    """Remove bold / colour that an earlier table style put on the text."""
    doc = table.document()
    cur = QTextCursor(doc)
    pos = table.firstPosition()
    end = table.lastPosition()
    block = doc.findBlock(pos)
    while block.isValid() and block.position() <= end:
        it = block.begin()
        while not it.atEnd():
            frag = it.fragment()
            cf = frag.charFormat()
            if frag.isValid() and cf.property(PROP_STYLED):
                cf.clearProperty(QTextFormat.Property.FontWeight)
                cf.clearProperty(QTextFormat.Property.ForegroundBrush)
                cf.clearProperty(PROP_STYLED)
                cur.setPosition(frag.position())
                cur.setPosition(frag.position() + frag.length(), QTextCursor.MoveMode.KeepAnchor)
                cur.setCharFormat(cf)
            it += 1
        bcf = block.charFormat()
        if bcf.property(PROP_STYLED):
            bcf.clearProperty(QTextFormat.Property.FontWeight)
            bcf.clearProperty(QTextFormat.Property.ForegroundBrush)
            bcf.clearProperty(PROP_STYLED)
            cur.setPosition(block.position())
            cur.setBlockCharFormat(bcf)
        block = block.next()


def _style_text(cell, bold: bool, color: str | None) -> None:
    cf = QTextCharFormat()
    cf.setProperty(PROP_STYLED, True)
    if bold:
        cf.setFontWeight(QFont.Weight.Bold)
    if color:
        cf.setForeground(QBrush(QColor(color)))
    cur = QTextCursor(cell.firstCursorPosition())
    cur.setPosition(cell.lastPosition(), QTextCursor.MoveMode.KeepAnchor)
    cur.mergeCharFormat(cf)
    for block in cell_blocks(cell):
        c = QTextCursor(block)
        c.mergeBlockCharFormat(cf)


def apply_style(table: QTextTable, key: str, look: int | None = None) -> None:
    """Colour the table with style *key* and the style options *look* (LOOK_* bits)."""
    st = styles().get(key)
    if st is None:
        return
    fmt = table.format()
    if look is None:
        look = int(fmt.property(PROP_TBL_LOOK)) if fmt.hasProperty(PROP_TBL_LOOK) else LOOK_DEFAULT
    ensure_cell_borders(table)
    _restyle_text(table)
    rows, cols = table.rows(), table.columns()
    line = Pen("single", 0.5, st["line"]) if st["line"] else NO_PEN
    strong = Pen("single", 1.0, st["head_line"]) if st["head_line"] else None
    for cell in origins(table):
        r, c = cell.row(), cell.column()
        last_r, last_c = r + cell.rowSpan() - 1, c + cell.columnSpan() - 1
        is_head = bool(look & LOOK_HEADER) and r == 0
        is_total = bool(look & LOOK_TOTAL) and last_r == rows - 1 and rows > 1
        is_first = bool(look & LOOK_FIRST_COL) and c == 0
        is_last = bool(look & LOOK_LAST_COL) and last_c == cols - 1 and cols > 1
        pens = {}
        for side in SIDES:
            outer = {"top": r == 0, "bottom": last_r == rows - 1, "left": c == 0, "right": last_c == cols - 1}[side]
            if outer:
                pen = line if st["outer"] or st["head_line"] and side in ("top", "bottom") else NO_PEN
                if st["head_line"] and side in ("top", "bottom"):
                    pen = strong
            elif side in ("left", "right"):
                pen = line if st["inside_v"] else NO_PEN
            else:
                pen = line if st["inside_h"] else NO_PEN
            pens[side] = pen
        if strong is not None and is_head:
            pens["bottom"] = strong
        if strong is not None and look & LOOK_HEADER and r == 1:
            pens["top"] = strong
        if is_total:
            pens["top"] = Pen("single", 1.0, st["head_line"] or st["line"] or "#000000")
        set_sides(cell, pens)
        cf = cell.format().toTableCellFormat()
        bg = None
        band_r = r - (1 if look & LOOK_HEADER else 0)
        band_c = c - (1 if look & LOOK_FIRST_COL else 0)
        if is_head and st["header"]:
            bg = st["header"]
        elif st["band"] and look & LOOK_BAND_ROWS and not is_head and not is_total and band_r % 2 == 0:
            bg = st["band"]
        elif st["band"] and look & LOOK_BAND_COLS and not is_head and not is_total and band_c % 2 == 0:
            bg = st["band"]
        if bg:
            cf.setBackground(QBrush(QColor(bg)))
        else:
            cf.clearBackground()
        cell.setFormat(cf)
        if is_head:
            _style_text(cell, True, st["header_fg"] if st["header"] else None)
        elif is_total or is_first or is_last:
            _style_text(cell, True, None)
    fmt = table.format()
    fmt.setProperty(PROP_TBL_STYLE, key)
    fmt.setProperty(PROP_TBL_LOOK, int(look))
    fmt.setProperty(PROP_TBL_EDITED, True)
    table.setFormat(fmt)


def table_look(table: QTextTable) -> int:
    fmt = table.format()
    return int(fmt.property(PROP_TBL_LOOK)) if fmt.hasProperty(PROP_TBL_LOOK) else LOOK_DEFAULT


def set_look(table: QTextTable, bit: int, on: bool) -> None:
    look = table_look(table)
    look = look | bit if on else look & ~bit
    key = table.format().property(PROP_TBL_STYLE)
    if key:
        apply_style(table, str(key), look)
    else:
        fmt = table.format()
        fmt.setProperty(PROP_TBL_LOOK, look)
        table.setFormat(fmt)


def style_icon(key: str, size: QSize = QSize(56, 40)) -> QIcon:
    """A small picture of style *key* (4 rows × 4 columns)."""
    st = styles()[key]
    pm = QPixmap(size)
    pm.fill(QColor("#FFFFFF"))
    p = QPainter(pm)
    rows, cols = 4, 4
    cw, rh = (size.width() - 4) / cols, (size.height() - 4) / rows
    for r in range(rows):
        for c in range(cols):
            rect = QRectF(2 + c * cw, 2 + r * rh, cw, rh)
            bg = st["header"] if r == 0 and st["header"] else st["band"] if st["band"] and r % 2 == 1 else None
            if bg:
                p.fillRect(rect, QColor(bg))
            p.setPen(QPen(QColor(st["header_fg"] if r == 0 and st["header"] else "#8C8C8C"), 1))
            p.drawLine(QPointF(rect.left() + 3, rect.center().y()), QPointF(rect.right() - 3, rect.center().y()))
    if st["line"]:
        p.setPen(QPen(QColor(st["line"]), 1))
        for r in range(rows + 1):
            if st["inside_h"] or r in (0, rows) and st["outer"]:
                p.drawLine(QPointF(2, 2 + r * rh), QPointF(2 + cols * cw, 2 + r * rh))
        for c in range(cols + 1):
            if st["inside_v"] and 0 < c < cols or c in (0, cols) and st["outer"]:
                p.drawLine(QPointF(2 + c * cw, 2), QPointF(2 + c * cw, 2 + rows * rh))
    if st["head_line"]:
        p.setPen(QPen(QColor(st["head_line"]), 1.6))
        for y in (2, 2 + rh, 2 + rows * rh):
            p.drawLine(QPointF(2, y), QPointF(2 + cols * cw, y))
    p.end()
    return QIcon(pm)


def clear_style(table: QTextTable) -> None:
    """Plain grid: thin black lines, no shading, no style text."""
    ensure_cell_borders(table)
    _restyle_text(table)
    pen = Pen("single", 0.5, "#000000")
    for cell in origins(table):
        set_sides(cell, {s: pen for s in SIDES})
        cf = cell.format().toTableCellFormat()
        cf.clearBackground()
        cell.setFormat(cf)
    fmt = table.format()
    fmt.clearProperty(PROP_TBL_STYLE)
    fmt.setProperty(PROP_TBL_EDITED, True)
    table.setFormat(fmt)


# ------------------------------------------------------------------ row heights
def row_height(table: QTextTable, row: int) -> float:
    """The minimum height set for *row* (px), 0 = automatic."""
    best = 0.0
    for cell in origins(table, row, 1):
        if cell.row() == row:
            v = cell.format().property(PROP_ROW_H)
            if v:
                best = max(best, float(v))
    return best


def set_row_height(table: QTextTable, rows: range | list[int], px: float) -> None:
    for r in rows:
        for cell in origins(table, r, 1):
            if cell.row() != r:
                continue
            fmt = cell.format().toTableCellFormat()
            if px > 0:
                fmt.setProperty(PROP_ROW_H, float(px))
            else:
                fmt.clearProperty(PROP_ROW_H)
            cell.setFormat(fmt)
    mark(table)


def _content_height(cell, z: float) -> float:
    lay = cell.firstCursorPosition().document().documentLayout()
    return sum(lay.blockBoundingRect(b).height() for b in cell_blocks(cell)) / max(0.01, z)


def _bottom_base(fmt: QTextTableCellFormat, table_fmt: QTextTableFormat) -> float:
    pad = fmt.bottomPadding() if fmt.hasProperty(QTextFormat.Property.TableCellBottomPadding) \
        else table_fmt.cellPadding()
    return max(0.0, pad - float(fmt.property(PROP_ROW_EXTRA) or 0.0))


def natural_row_height(table: QTextTable, row: int, z: float = 1.0) -> float:
    """Height of *row* without the space added for its minimum height (px)."""
    tf = table.format()
    best = 0.0
    for cell in origins(table, row, 1):
        if cell.row() != row or cell.rowSpan() > 1:
            continue
        fmt = cell.format().toTableCellFormat()
        top = fmt.topPadding() if fmt.hasProperty(QTextFormat.Property.TableCellTopPadding) else tf.cellPadding()
        best = max(best, _content_height(cell, z) + top + _bottom_base(fmt, tf))
    return best


def apply_row_heights(table: QTextTable, z: float = 1.0) -> bool:
    """Show the minimum row heights: extra bottom padding fills each short row. True if anything changed.

    Qt has no row height of its own, so MiniWriter adds the missing space under the text of the row's
    cells; DOCX gets a real w:trHeight (the added space is not written)."""
    changed = False
    tf = table.format()
    for r in range(table.rows()):
        target = row_height(table, r)
        cells = [c for c in origins(table, r, 1) if c.row() == r and c.rowSpan() == 1]
        if not target and not any(c.format().property(PROP_ROW_EXTRA) for c in cells):
            continue
        need = max(0.0, target - natural_row_height(table, r, z)) if target else 0.0
        need = round(need, 1)
        for cell in cells:
            fmt = cell.format().toTableCellFormat()
            old = float(fmt.property(PROP_ROW_EXTRA) or 0.0)
            if abs(old - need) < 0.6:
                continue
            base = _bottom_base(fmt, tf)
            fmt.setBottomPadding(base + need)
            if need:
                fmt.setProperty(PROP_ROW_EXTRA, need)
            else:
                fmt.clearProperty(PROP_ROW_EXTRA)
            cell.setFormat(fmt)
            changed = True
    return changed


def distribute_rows(table: QTextTable, rows: list[int], z: float = 1.0) -> float:
    """Give *rows* the same minimum height: the tallest of them. Returns that height (px)."""
    if not rows:
        return 0.0
    h = max(max(natural_row_height(table, r, z), row_height(table, r)) for r in rows)
    set_row_height(table, rows, h)
    return h


# ------------------------------------------------------------------ cell margins / alignment
def table_margins(table: QTextTable) -> tuple[float, float, float, float]:
    """Default cell margins (top, left, bottom, right) in px."""
    v = table.format().property(PROP_TBL_MAR)
    if v:
        try:
            t, left, b, r = (float(x) for x in str(v).split(","))
            return t, left, b, r
        except ValueError:
            pass
    p = table.format().cellPadding()
    return p, p, p, p


def cell_margins(table: QTextTable, cell) -> tuple[float, float, float, float]:
    t, left, b, r = table_margins(table)
    fmt = cell.format().toTableCellFormat()
    out = []
    for side, default in (("top", t), ("left", left), ("bottom", b), ("right", r)):
        prop = getattr(QTextFormat.Property, f"TableCell{side.capitalize()}Padding")
        v = getattr(fmt, side + "Padding")() if fmt.hasProperty(prop) else default
        if side == "bottom":
            v -= float(fmt.property(PROP_ROW_EXTRA) or 0.0)
        out.append(max(0.0, v))
    return tuple(out)


def set_cell_margins(table: QTextTable, cells, margins: tuple[float, float, float, float]) -> None:
    t, left, b, r = margins
    for cell in cells:
        fmt = cell.format().toTableCellFormat()
        extra = float(fmt.property(PROP_ROW_EXTRA) or 0.0)
        fmt.setTopPadding(t)
        fmt.setLeftPadding(left)
        fmt.setBottomPadding(b + extra)
        fmt.setRightPadding(r)
        cell.setFormat(fmt)
    mark(table)


def set_table_margins(table: QTextTable, margins: tuple[float, float, float, float]) -> None:
    """Default margins of every cell of the table."""
    set_cell_margins(table, origins(table), margins)
    fmt = table.format()
    fmt.setProperty(PROP_TBL_MAR, ",".join(f"{m:g}" for m in margins))
    fmt.setCellPadding(sum(margins) / 4)
    fmt.setProperty(PROP_TBL_EDITED, True)
    table.setFormat(fmt)


def align_cells(table: QTextTable, span: tuple[int, int, int, int], horizontal: str, vertical: str) -> int:
    """Text alignment inside the cells: horizontal left/center/right, vertical top/middle/bottom."""
    flag = {"left": Qt.AlignmentFlag.AlignLeft, "center": Qt.AlignmentFlag.AlignHCenter,
            "right": Qt.AlignmentFlag.AlignRight}[horizontal]
    cells = origins(table, *span)
    for cell in cells:
        fmt = cell.format().toTableCellFormat()
        fmt.setVerticalAlignment(VALIGNS[vertical])
        cell.setFormat(fmt)
        for block in cell_blocks(cell):
            cur = QTextCursor(block)
            bf = QTextBlockFormat()
            bf.setAlignment(flag)
            cur.mergeBlockFormat(bf)
    mark(table)
    return len(cells)


def cell_alignment(table: QTextTable, cell) -> tuple[str, str]:
    al = cell.firstCursorPosition().block().blockFormat().alignment()
    h = "center" if al & Qt.AlignmentFlag.AlignHCenter else "right" if al & Qt.AlignmentFlag.AlignRight else "left"
    va = cell.format().toTableCellFormat().verticalAlignment()
    v = {VALIGNS["middle"]: "middle", VALIGNS["bottom"]: "bottom"}.get(va, "top")
    return h, v


# ------------------------------------------------------------------ autofit
def autofit(table: QTextTable, mode: str, widths_px: list[float] | None = None) -> None:
    """"content": columns follow their text; "window": 100 % of the page; "fixed": current widths in px."""
    fmt = table.format()
    n = table.columns()
    if mode == "content":
        fmt.setWidth(QTextLength())
        fmt.setColumnWidthConstraints([QTextLength() for _ in range(n)])
    elif mode == "window":
        cons = fmt.columnWidthConstraints()
        raw = [c.rawValue() if c.type() != QTextLength.Type.VariableLength else 0 for c in cons] \
            if len(cons) == n else []
        if widths_px and len(widths_px) == n:
            raw = list(widths_px)
        if not raw or not all(raw):
            raw = [1.0] * n
        total = sum(raw)
        fmt.setWidth(QTextLength(QTextLength.Type.PercentageLength, 100))
        fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.PercentageLength, 100 * w / total) for w in raw])
    else:
        if not widths_px or len(widths_px) != n:
            return
        fmt.setWidth(QTextLength(QTextLength.Type.FixedLength, sum(widths_px)))
        fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.FixedLength, w) for w in widths_px])
    fmt.setProperty(PROP_TBL_EDITED, True)
    table.setFormat(fmt)


# ------------------------------------------------------------------ data: sort, formula, split
_NUM_RE = re.compile(r"[-+]?\d[\d\s.,]*")


def parse_number(text: str) -> float | None:
    """A number written the Vietnamese way (1.234,5) or the English way (1,234.5); None if there is none."""
    t = text.strip().replace("\u00a0", " ")
    m = _NUM_RE.search(t)
    if not m or m.start() > 2:
        return None
    s = m.group(0).replace(" ", "")
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        head, _, tail = s.rpartition(",")
        s = s.replace(",", "") if len(tail) == 3 and head.lstrip("+-").isdigit() and len(head.lstrip("+-")) <= 3 \
            else s.replace(",", ".")
    elif s.count(".") > 1 or (s.count(".") == 1 and len(s.rpartition(".")[2]) == 3 and len(s.lstrip("+-")) > 4):
        s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return None


def sort_rows(table: QTextTable, column: int, descending: bool = False, numeric: bool = False,
              header: bool = True) -> bool:
    """Sort the rows of a table without merged cells by *column*. Formatting of the text moves with it."""
    if has_merges(table) or table.rows() < 2:
        return False
    first = 1 if header else 0
    rows = list(range(first, table.rows()))

    def key(r):
        text = cell_text(table.cellAt(r, column)).strip()
        if numeric:
            n = parse_number(text)
            return (0, n) if n is not None else (1, 0.0)
        return (0, text.casefold())

    order = sorted(rows, key=key, reverse=descending)
    if numeric and descending:   # cells without a number stay at the end
        order = [r for r in order if key(r)[0] == 0] + [r for r in order if key(r)[0] == 1]
    if order == rows:
        return True
    frags = {}
    for r in rows:
        for c in range(table.columns()):
            cell = table.cellAt(r, c)
            cur = QTextCursor(cell.firstCursorPosition())
            cur.setPosition(cell.lastPosition(), QTextCursor.MoveMode.KeepAnchor)
            frags[(r, c)] = cur.selection()
    for dst, src in zip(rows, order):
        if dst == src:
            continue
        for c in range(table.columns()):
            cell = table.cellAt(dst, c)
            cur = QTextCursor(cell.firstCursorPosition())
            cur.setPosition(cell.lastPosition(), QTextCursor.MoveMode.KeepAnchor)
            cur.removeSelectedText()
            if not frags[(src, c)].isEmpty():
                cur.insertFragment(frags[(src, c)])
    return True


FORMULAS = ("SUM", "AVERAGE", "MIN", "MAX", "COUNT", "PRODUCT")
_FORMULA_RE = re.compile(r"^\s*=?\s*(SUM|AVERAGE|MIN|MAX|COUNT|PRODUCT)\s*\(\s*(ABOVE|LEFT|BELOW|RIGHT)\s*\)\s*$",
                         re.IGNORECASE)


def evaluate_formula(table: QTextTable, row: int, col: int, formula: str) -> float | None:
    """Value of =FUNC(ABOVE|LEFT|BELOW|RIGHT) for the cell (row, col). None if the formula is not understood."""
    m = _FORMULA_RE.match(formula)
    if not m:
        return None
    func, where = m.group(1).upper(), m.group(2).upper()
    cells = {"ABOVE": [(r, col) for r in range(row)], "BELOW": [(r, col) for r in range(row + 1, table.rows())],
             "LEFT": [(row, c) for c in range(col)], "RIGHT": [(row, c) for c in range(col + 1, table.columns())]}[where]
    seen = set()
    nums = []
    for r, c in cells:
        cell = table.cellAt(r, c)
        k = (cell.row(), cell.column())
        if k in seen or k == (row, col):
            continue
        seen.add(k)
        n = parse_number(cell_text(cell))
        if n is not None:
            nums.append(n)
    if func == "COUNT":
        return float(len(nums))
    if not nums:
        return 0.0
    if func == "SUM":
        return sum(nums)
    if func == "AVERAGE":
        return sum(nums) / len(nums)
    if func == "MIN":
        return min(nums)
    if func == "MAX":
        return max(nums)
    out = 1.0
    for n in nums:
        out *= n
    return out


def format_number(value: float, decimals: int | None = None, vietnamese: bool = True) -> str:
    text = f"{value:,.{2 if decimals is None else decimals}f}"
    if decimals is None and "." in text:
        text = text.rstrip("0").rstrip(".")
    if vietnamese:
        text = text.replace(",", "\x00").replace(".", ",").replace("\x00", ".")
    return text


def split_table(table: QTextTable, row: int) -> QTextTable | None:
    """Split *table* above *row*: rows row.. go to a new table after an empty paragraph. None if impossible."""
    if row <= 0 or row >= table.rows():
        return None
    for c in range(table.columns()):
        cell = table.cellAt(row, c)
        if cell.row() < row:      # a merged cell crosses the split line
            return None
    doc = table.document()
    n = table.rows() - row
    frags = []
    cell_fmts = []
    for r in range(row, table.rows()):
        for c in range(table.columns()):
            cell = table.cellAt(r, c)
            if cell.row() != r or cell.column() != c:
                continue
            cur = QTextCursor(cell.firstCursorPosition())
            cur.setPosition(cell.lastPosition(), QTextCursor.MoveMode.KeepAnchor)
            frags.append((r - row, c, cell.rowSpan(), cell.columnSpan(), cur.selection()))
            cell_fmts.append((r - row, c, cell.format()))
    fmt = table.format()
    fmt.clearProperty(QTextFormat.UserProperty + 3)   # PROP_TBL: the new table has no original in the file
    fmt.setProperty(PROP_TBL_EDITED, True)
    fmt.setHeaderRowCount(0)
    cur = QTextCursor(doc)
    cur.setPosition(table.lastPosition() + 1)        # the paragraph after the table
    cur.insertBlock()
    cur.movePosition(QTextCursor.MoveOperation.PreviousBlock)
    new = cur.insertTable(n, table.columns(), fmt)
    for r, c, rs, cs, _frag in frags:
        if rs > 1 or cs > 1:
            new.mergeCells(r, c, rs, cs)
    for r, c, cf in cell_fmts:
        new.cellAt(r, c).setFormat(cf)
    for r, c, _rs, _cs, frag in frags:
        if not frag.isEmpty():
            new.cellAt(r, c).firstCursorPosition().insertFragment(frag)
    table.removeRows(row, n)
    return new


# ------------------------------------------------------------------ dialogs
class BorderPreview(QWidget):
    """Clickable picture of the selection's borders (outer sides + inner lines), as in office suites."""

    toggled = Signal(str)
    PARTS = ("top", "bottom", "left", "right", "inside_h", "inside_v")

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setMinimumSize(170, 130)
        self.setToolTip(tr("Bấm vào một cạnh để bật/tắt đường viền đó"))
        self.state: dict[str, Pen | None] = {k: None for k in self.PARTS}   # None = leave unchanged
        self.inner = True

    def _rect(self) -> QRectF:
        return QRectF(18, 14, self.width() - 36, self.height() - 28)

    def _lines(self) -> dict[str, tuple[QPointF, QPointF]]:
        r = self._rect()
        c = r.center()
        out = {"top": (r.topLeft(), r.topRight()), "bottom": (r.bottomLeft(), r.bottomRight()),
               "left": (r.topLeft(), r.bottomLeft()), "right": (r.topRight(), r.bottomRight())}
        if self.inner:
            out["inside_h"] = (QPointF(r.left(), c.y()), QPointF(r.right(), c.y()))
            out["inside_v"] = (QPointF(c.x(), r.top()), QPointF(c.x(), r.bottom()))
        return out

    def paintEvent(self, _e) -> None:  # noqa: N802 - Qt API
        p = QPainter(self)
        p.fillRect(self.rect(), QColor("#FFFFFF"))
        r = self._rect()
        p.setPen(QPen(QColor("#C8CED8"), 1, Qt.PenStyle.DotLine))
        for a, b in self._lines().values():
            p.drawLine(a, b)
        p.setPen(QPen(QColor("#9AA4B2"), 1))
        for corner in (r.topLeft(), r.topRight(), r.bottomLeft(), r.bottomRight()):
            p.drawLine(corner + QPointF(-6, 0), corner + QPointF(-2, 0))
        for key, (a, b) in self._lines().items():
            pen = self.state.get(key)
            if pen is None or not pen.visible:
                continue
            qpen = QPen(QColor(pen.color), max(1.0, pt_px(pen.width)))
            qpen.setStyle({"dashed": Qt.PenStyle.DashLine, "dotted": Qt.PenStyle.DotLine,
                           "dotdash": Qt.PenStyle.DashDotLine}.get(pen.style, Qt.PenStyle.SolidLine))
            p.setPen(qpen)
            p.drawLine(a, b)
        p.setPen(QColor("#8C8C8C"))
        p.drawText(QRectF(r.left() + 6, r.top() + 4, r.width() / 2 - 10, 16), tr("Chữ"))
        p.end()

    def part_at(self, pt: QPointF) -> str | None:
        best, dist = None, 9.0
        for key, (a, b) in self._lines().items():
            if a.x() == b.x():
                d = abs(pt.x() - a.x()) if min(a.y(), b.y()) - 4 <= pt.y() <= max(a.y(), b.y()) + 4 else 99
            else:
                d = abs(pt.y() - a.y()) if min(a.x(), b.x()) - 4 <= pt.x() <= max(a.x(), b.x()) + 4 else 99
            if d < dist:
                best, dist = key, d
        return best

    def mousePressEvent(self, e) -> None:  # noqa: N802 - Qt API
        key = self.part_at(e.position())
        if key:
            self.toggled.emit(key)


class _ColorButton(QPushButton):
    def __init__(self, color: str | None, none_text: str = "", parent=None) -> None:
        super().__init__(parent)
        self.color = color
        self.none_text = none_text
        self.clicked.connect(self._pick)
        self._show()

    def _pick(self) -> None:
        c = QColorDialog.getColor(QColor(self.color or "#FFFFFF"), self, tr("Chọn màu"))
        if c.isValid():
            self.color = c.name()
            self._show()

    def set_color(self, color: str | None) -> None:
        self.color = color
        self._show()

    def _show(self) -> None:
        if self.color:
            self.setText(self.color.upper())
            self.setStyleSheet(f"QPushButton {{ border-left: 14px solid {self.color}; padding: 3px 8px; }}")
        else:
            self.setText(self.none_text or "—")
            self.setStyleSheet("")


def _cm_spin(value_px: float, lo: float = 0.0, hi: float = 50.0, special: str = "") -> QDoubleSpinBox:
    s = QDoubleSpinBox()
    s.setRange(lo, hi)
    s.setDecimals(2)
    s.setSingleStep(0.1)
    s.setSuffix(" cm")
    if special:
        s.setSpecialValueText(special)
    s.setValue(value_px * 2.54 / 96)
    return s


def cm_px(cm: float) -> float:
    return cm * 96 / 2.54


class TableAdvancedDialog(QDialog):
    """"Thuộc tính bảng": tabs Bảng, Hàng, Cột, Ô, Viền & nền, Văn bản thay thế.

    *span* is the selection (row, rows, col, cols); *widths* the current column widths in px; *z* the zoom."""

    def __init__(self, table: QTextTable, span: tuple[int, int, int, int], widths: list[float], z: float = 1.0,
                 body_px: float = 600.0, parent: QWidget | None = None, start: str = "table") -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Thuộc tính bảng"))
        self.table = table
        self.span = span
        self.widths = widths
        self.z = z
        self.body_px = body_px
        lay = QVBoxLayout(self)
        self.tabs = QTabWidget()
        lay.addWidget(self.tabs)
        self._build_table()
        self._build_row()
        self._build_column()
        self._build_cell()
        self._build_borders()
        self._build_alt()
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        keys = ["table", "row", "column", "cell", "borders", "alt"]
        self.tabs.setCurrentIndex(keys.index(start) if start in keys else 0)

    # ---- tab: table
    def _build_table(self) -> None:
        fmt = self.table.format()
        w = QWidget()
        form = QFormLayout(w)
        self.pref_width = QCheckBox(tr("Chiều rộng ưu tiên"))
        self.width_mode = QComboBox()
        self.width_mode.addItem(tr("Phần trăm trang"), "percent")
        self.width_mode.addItem(tr("Cố định (cm)"), "fixed")
        self.width_value = QDoubleSpinBox()
        self.width_value.setRange(1, 400)
        self.width_value.setDecimals(2)
        wl = fmt.width()
        self.pref_width.setChecked(wl.type() != QTextLength.Type.VariableLength)
        if wl.type() == QTextLength.Type.FixedLength:
            self.width_mode.setCurrentIndex(1)
            self.width_value.setValue(wl.rawValue() * 2.54 / 96)
        else:
            self.width_value.setValue(wl.rawValue() if wl.type() == QTextLength.Type.PercentageLength else 100)
        row = QHBoxLayout()
        row.addWidget(self.pref_width)
        row.addWidget(self.width_mode)
        row.addWidget(self.width_value)
        form.addRow(tr("Kích thước:"), row)
        self.autofit = QCheckBox(tr("Tự động đổi kích thước cho vừa nội dung"))
        self.autofit.setChecked(wl.type() == QTextLength.Type.VariableLength)
        form.addRow("", self.autofit)
        self.align = QComboBox()
        for label, key in ((tr("Trái"), "left"), (tr("Giữa"), "center"), (tr("Phải"), "right")):
            self.align.addItem(label, key)
        al = fmt.alignment()
        self.align.setCurrentIndex(1 if al & Qt.AlignmentFlag.AlignHCenter else 2 if al & Qt.AlignmentFlag.AlignRight
                                   else 0)
        form.addRow(tr("Căn bảng:"), self.align)
        self.indent = _cm_spin(fmt.leftMargin(), -10, 20)
        form.addRow(tr("Thụt lề từ trái:"), self.indent)
        t, left, b, r = table_margins(self.table)
        box = QGroupBox(tr("Lề ô mặc định"))
        g = QGridLayout(box)
        self.mar = {}
        for i, (key, label, v) in enumerate((("top", tr("Trên:"), t), ("left", tr("Trái:"), left),
                                             ("bottom", tr("Dưới:"), b), ("right", tr("Phải:"), r))):
            g.addWidget(QLabel(label), i // 2, (i % 2) * 2)
            self.mar[key] = _cm_spin(v, 0, 5)
            g.addWidget(self.mar[key], i // 2, (i % 2) * 2 + 1)
        form.addRow(box)
        self.spacing_on = QCheckBox(tr("Cho phép khoảng cách giữa các ô"))
        self.spacing = _cm_spin(fmt.cellSpacing(), 0, 2)
        self.spacing_on.setChecked(fmt.cellSpacing() > 0)
        sr = QHBoxLayout()
        sr.addWidget(self.spacing_on)
        sr.addWidget(self.spacing)
        form.addRow(sr)
        self.header_rows = QSpinBox()
        self.header_rows.setRange(0, max(1, self.table.rows()))
        self.header_rows.setValue(max(0, fmt.headerRowCount()))
        self.header_rows.setToolTip(tr("Các hàng đầu được lặp lại ở đầu mỗi trang khi bảng sang trang mới"))
        form.addRow(tr("Hàng tiêu đề lặp lại:"), self.header_rows)
        self.tabs.addTab(w, tr("Bảng"))

    # ---- tab: row
    def _build_row(self) -> None:
        r0, nr = self.span[0], self.span[1]
        w = QWidget()
        form = QFormLayout(w)
        form.addRow(QLabel(tr("Hàng {a} đến {b}", a=r0 + 1, b=r0 + nr)))
        h = max(row_height(self.table, r) for r in range(r0, r0 + nr))
        self.row_h_on = QCheckBox(tr("Chiều cao tối thiểu"))
        self.row_h_on.setChecked(h > 0)
        self.row_h = _cm_spin(h or natural_row_height(self.table, r0, self.z), 0.1, 30)
        rr = QHBoxLayout()
        rr.addWidget(self.row_h_on)
        rr.addWidget(self.row_h)
        form.addRow(rr)
        self.row_header = QCheckBox(tr("Lặp lại làm hàng tiêu đề ở đầu mỗi trang"))
        self.row_header.setChecked(r0 == 0 and self.table.format().headerRowCount() >= nr)
        self.row_header.setEnabled(r0 == 0)
        form.addRow(self.row_header)
        note = QLabel(tr("Chiều cao được hiển thị bằng cách thêm khoảng trống dưới chữ của hàng; file DOCX nhận "
                         "chiều cao hàng thật (tối thiểu)."))
        note.setWordWrap(True)
        note.setStyleSheet("color: #6B7280;")
        form.addRow(note)
        self.tabs.addTab(w, tr("Hàng"))

    # ---- tab: column
    def _build_column(self) -> None:
        c0, nc = self.span[2], self.span[3]
        w = QWidget()
        form = QFormLayout(w)
        form.addRow(QLabel(tr("Cột {a} đến {b}", a=c0 + 1, b=c0 + nc)))
        cur = self.widths[c0] if c0 < len(self.widths) else 100.0
        self.col_w_on = QCheckBox(tr("Chiều rộng ưu tiên"))
        self.col_w = _cm_spin(cur, 0.3, 50)
        cr = QHBoxLayout()
        cr.addWidget(self.col_w_on)
        cr.addWidget(self.col_w)
        form.addRow(cr)
        self.col_w_on.setEnabled(bool(self.widths))
        self.tabs.addTab(w, tr("Cột"))

    # ---- tab: cell
    def _build_cell(self) -> None:
        cell = self.table.cellAt(self.span[0], self.span[2])
        w = QWidget()
        form = QFormLayout(w)
        self.cell_own = QCheckBox(tr("Dùng lề riêng cho các ô đang chọn"))
        t, left, b, r = cell_margins(self.table, cell)
        self.cell_own.setChecked((t, left, b, r) != table_margins(self.table))
        form.addRow(self.cell_own)
        box = QGroupBox(tr("Lề ô"))
        g = QGridLayout(box)
        self.cmar = {}
        for i, (key, label, v) in enumerate((("top", tr("Trên:"), t), ("left", tr("Trái:"), left),
                                             ("bottom", tr("Dưới:"), b), ("right", tr("Phải:"), r))):
            g.addWidget(QLabel(label), i // 2, (i % 2) * 2)
            self.cmar[key] = _cm_spin(v, 0, 5)
            g.addWidget(self.cmar[key], i // 2, (i % 2) * 2 + 1)
        form.addRow(box)
        h, v = cell_alignment(self.table, cell)
        self.cell_h = QComboBox()
        for label, key in ((tr("Trái"), "left"), (tr("Giữa"), "center"), (tr("Phải"), "right")):
            self.cell_h.addItem(label, key)
        self.cell_h.setCurrentIndex(self.cell_h.findData(h))
        self.cell_v = QComboBox()
        for label, key in ((tr("Trên"), "top"), (tr("Giữa"), "middle"), (tr("Dưới"), "bottom")):
            self.cell_v.addItem(label, key)
        self.cell_v.setCurrentIndex(self.cell_v.findData(v))
        form.addRow(tr("Căn chữ ngang:"), self.cell_h)
        form.addRow(tr("Căn chữ dọc:"), self.cell_v)
        self._cell_align0 = (h, v)
        self.tabs.addTab(w, tr("Ô"))

    # ---- tab: borders & background
    def _build_borders(self) -> None:
        w = QWidget()
        lay = QHBoxLayout(w)
        left = QFormLayout()
        self.b_style = QComboBox()
        for key, label in line_style_labels().items():
            self.b_style.addItem(label, key)
        self.b_width = QComboBox()
        for pt in PEN_WIDTHS:
            self.b_width.addItem(f"{pt:g} pt", pt)
        self.b_width.setCurrentIndex(1)
        self.b_color = _ColorButton("#000000")
        left.addRow(tr("Kiểu nét:"), self.b_style)
        left.addRow(tr("Độ dày:"), self.b_width)
        left.addRow(tr("Màu viền:"), self.b_color)
        self.b_scope = QComboBox()
        self.b_scope.addItem(tr("Các ô đang chọn"), "selection")
        self.b_scope.addItem(tr("Cả bảng"), "table")
        left.addRow(tr("Áp dụng cho:"), self.b_scope)
        presets = QHBoxLayout()
        for key, label in (("none", tr("Không")), ("all", tr("Tất cả")), ("outside", tr("Ngoài")),
                           ("inside", tr("Trong"))):
            btn = QPushButton(label)
            btn.setObjectName(f"border_preset_{key}")
            btn.clicked.connect(lambda _c=False, k=key: self._preset(k))
            presets.addWidget(btn)
        left.addRow(tr("Mẫu:"), presets)
        cell = self.table.cellAt(self.span[0], self.span[2])
        bg = cell.format().background()
        self.cell_bg = _ColorButton(bg.color().name() if bg.style() != Qt.BrushStyle.NoBrush else None,
                                    tr("Không màu"))
        self.cell_bg_none = QCheckBox(tr("Không tô"))
        self.cell_bg_none.setChecked(self.cell_bg.color is None)
        cr = QHBoxLayout()
        cr.addWidget(self.cell_bg)
        cr.addWidget(self.cell_bg_none)
        left.addRow(tr("Nền ô:"), cr)
        tbg = self.table.format().background()
        self.table_bg = _ColorButton(tbg.color().name() if tbg.style() != Qt.BrushStyle.NoBrush else None,
                                     tr("Không màu"))
        self.table_bg_none = QCheckBox(tr("Không tô"))
        self.table_bg_none.setChecked(self.table_bg.color is None)
        tr_ = QHBoxLayout()
        tr_.addWidget(self.table_bg)
        tr_.addWidget(self.table_bg_none)
        left.addRow(tr("Nền bảng:"), tr_)
        self._bg0 = (self.cell_bg.color, self.table_bg.color)
        lay.addLayout(left, 1)
        self.preview = BorderPreview()
        self.preview.toggled.connect(self._toggle_part)
        self.b_scope.currentIndexChanged.connect(self._scope_changed)
        right = QVBoxLayout()
        right.addWidget(QLabel(tr("Bấm vào sơ đồ để đặt từng đường viền:")))
        right.addWidget(self.preview, 1)
        lay.addLayout(right, 1)
        self.border_parts: dict[str, Pen | None] = {k: None for k in BorderPreview.PARTS}
        self._load_preview()
        self.tabs.addTab(w, tr("Viền & nền").replace("&", "&&"))

    def _span_for_borders(self) -> tuple[int, int, int, int]:
        if self.b_scope.currentData() == "table":
            return 0, self.table.rows(), 0, self.table.columns()
        return self.span

    def _load_preview(self) -> None:
        """Show the current borders of the scope (outer sides from its corner cells, inner from inside)."""
        r0, nr, c0, nc = self._span_for_borders()
        t = self.table
        cell_mode = bool(t.format().property(PROP_CELL_BORDERS))
        state = {}
        if not cell_mode:
            pen = table_pen(t)
            state = {k: pen for k in BorderPreview.PARTS}
        else:
            state["top"] = get_side(t.cellAt(r0, c0), "top")
            state["left"] = get_side(t.cellAt(r0, c0), "left")
            state["bottom"] = get_side(t.cellAt(r0 + nr - 1, c0), "bottom")
            state["right"] = get_side(t.cellAt(r0, c0 + nc - 1), "right")
            state["inside_h"] = get_side(t.cellAt(r0, c0), "bottom") if nr > 1 else None
            state["inside_v"] = get_side(t.cellAt(r0, c0), "right") if nc > 1 else None
        self.preview.inner = nr > 1 or nc > 1
        self.preview.state = state
        self.preview.update()
        self.border_parts = {k: None for k in BorderPreview.PARTS}

    def _scope_changed(self) -> None:
        self._load_preview()

    def pen(self) -> Pen:
        return Pen(self.b_style.currentData(), float(self.b_width.currentData()), self.b_color.color or "#000000")

    def _toggle_part(self, key: str) -> None:
        cur = self.preview.state.get(key)
        new = NO_PEN if cur is not None and cur.visible else self.pen()
        self.preview.state[key] = new
        self.border_parts[key] = new
        self.preview.update()

    def _preset(self, key: str) -> None:
        parts = {"none": BorderPreview.PARTS, "all": BorderPreview.PARTS, "outside": ("top", "bottom", "left", "right"),
                 "inside": ("inside_h", "inside_v")}[key]
        pen = NO_PEN if key == "none" else self.pen()
        for k in parts:
            self.preview.state[k] = pen
            self.border_parts[k] = pen
        self.preview.update()

    # ---- tab: alternative text
    def _build_alt(self) -> None:
        w = QWidget()
        form = QFormLayout(w)
        fmt = self.table.format()
        self.alt_title = QLineEdit(str(fmt.property(PROP_TBL_TITLE) or ""))
        self.alt_descr = QPlainTextEdit(str(fmt.property(PROP_TBL_DESCR) or ""))
        self.alt_descr.setMaximumHeight(110)
        form.addRow(tr("Tiêu đề:"), self.alt_title)
        form.addRow(tr("Mô tả:"), self.alt_descr)
        hint = QLabel(tr("Văn bản thay thế giúp người dùng trình đọc màn hình hiểu nội dung của bảng."))
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #6B7280;")
        form.addRow(hint)
        self.tabs.addTab(w, tr("Văn bản thay thế"))

    # ---- apply
    def apply(self) -> dict:
        """Apply every tab to the table. Returns {"col_width": px or None} for the caller (needs the layout)."""
        t = self.table
        fmt = t.format()
        if self.autofit.isChecked() and not self.pref_width.isChecked():
            fmt.setWidth(QTextLength())
            fmt.setColumnWidthConstraints([QTextLength() for _ in range(t.columns())])
        elif self.pref_width.isChecked():
            if self.width_mode.currentData() == "percent":
                fmt.setWidth(QTextLength(QTextLength.Type.PercentageLength, min(100.0, self.width_value.value())))
            else:
                fmt.setWidth(QTextLength(QTextLength.Type.FixedLength, cm_px(self.width_value.value())))
        fmt.setAlignment({"left": Qt.AlignmentFlag.AlignLeft, "center": Qt.AlignmentFlag.AlignHCenter,
                          "right": Qt.AlignmentFlag.AlignRight}[self.align.currentData()])
        fmt.setLeftMargin(cm_px(self.indent.value()))
        sp = cm_px(self.spacing.value()) if self.spacing_on.isChecked() else 0.0
        fmt.setCellSpacing(sp)
        fmt.setBorderCollapse(sp == 0)
        heads = self.header_rows.value()
        if self.row_header.isEnabled() and self.row_header.isChecked():
            heads = max(heads, self.span[0] + self.span[1])
        elif self.row_header.isEnabled() and not self.row_header.isChecked() and heads and \
                heads <= self.span[0] + self.span[1] and heads == fmt.headerRowCount():
            heads = 0
        fmt.setHeaderRowCount(heads)
        for prop, value in ((PROP_TBL_TITLE, self.alt_title.text().strip()),
                            (PROP_TBL_DESCR, self.alt_descr.toPlainText().strip())):
            if value:
                fmt.setProperty(prop, value)
            else:
                fmt.clearProperty(prop)
        if self.table_bg_none.isChecked() or not self.table_bg.color:
            fmt.clearBackground()
        else:
            fmt.setBackground(QBrush(QColor(self.table_bg.color)))
        fmt.setProperty(PROP_TBL_EDITED, True)
        t.setFormat(fmt)
        mars = tuple(cm_px(self.mar[k].value()) for k in ("top", "left", "bottom", "right"))
        if any(abs(a - b) > 0.3 for a, b in zip(mars, table_margins(t))):
            set_table_margins(t, mars)
        cells = origins(t, *self.span)
        if self.cell_own.isChecked():
            set_cell_margins(t, cells, tuple(cm_px(self.cmar[k].value()) for k in ("top", "left", "bottom", "right")))
        align = (self.cell_h.currentData(), self.cell_v.currentData())
        if align != self._cell_align0:
            align_cells(t, self.span, *align)
        rows = range(self.span[0], self.span[0] + self.span[1])
        if self.row_h_on.isChecked():
            set_row_height(t, rows, cm_px(self.row_h.value()))
        elif any(row_height(t, r) for r in rows):
            set_row_height(t, rows, 0)
        # borders: each changed part of the preview
        changed = {k: v for k, v in self.border_parts.items() if v is not None}
        if changed:
            span = self._span_for_borders()
            for key, pen in changed.items():
                which = {"inside_h": "inside_h", "inside_v": "inside_v"}.get(key, key)
                apply_borders(t, span, which, pen)
        new_bg = None if self.cell_bg_none.isChecked() else self.cell_bg.color
        if new_bg != self._bg0[0]:
            shade_cells(t, self.span, QColor(new_bg) if new_bg else None)
        col = cm_px(self.col_w.value()) if self.col_w_on.isChecked() else None
        return {"col_width": col}


class CellMarginsDialog(QDialog):
    """Default cell margins of the table + spacing between cells."""

    def __init__(self, table: QTextTable, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Lề ô"))
        form = QFormLayout(self)
        t, left, b, r = table_margins(table)
        self.mar = {}
        g = QGridLayout()
        for i, (key, label, v) in enumerate((("top", tr("Trên:"), t), ("left", tr("Trái:"), left),
                                             ("bottom", tr("Dưới:"), b), ("right", tr("Phải:"), r))):
            g.addWidget(QLabel(label), i // 2, (i % 2) * 2)
            self.mar[key] = _cm_spin(v, 0, 5)
            g.addWidget(self.mar[key], i // 2, (i % 2) * 2 + 1)
        form.addRow(QLabel(tr("Lề ô mặc định")))
        form.addRow(g)
        self.spacing_on = QCheckBox(tr("Cho phép khoảng cách giữa các ô"))
        self.spacing_on.setChecked(table.format().cellSpacing() > 0)
        self.spacing = _cm_spin(table.format().cellSpacing(), 0, 2)
        sr = QHBoxLayout()
        sr.addWidget(self.spacing_on)
        sr.addWidget(self.spacing)
        form.addRow(sr)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        form.addRow(bb)

    def apply(self, table: QTextTable) -> None:
        set_table_margins(table, tuple(cm_px(self.mar[k].value()) for k in ("top", "left", "bottom", "right")))
        fmt = table.format()
        sp = cm_px(self.spacing.value()) if self.spacing_on.isChecked() else 0.0
        fmt.setCellSpacing(sp)
        fmt.setBorderCollapse(sp == 0)
        table.setFormat(fmt)


class SortDialog(QDialog):
    def __init__(self, table: QTextTable, column: int, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Sắp xếp"))
        form = QFormLayout(self)
        self.header = QCheckBox(tr("Bảng có hàng tiêu đề (không sắp xếp hàng đầu)"))
        self.header.setChecked(table.format().headerRowCount() > 0 or bool(table_look(table) & LOOK_HEADER))
        self.column = QComboBox()
        for c in range(table.columns()):
            head = cell_text(table.cellAt(0, c)).strip().split("\n")[0][:24]
            self.column.addItem(tr("Cột {n}", n=c + 1) + (f" ({head})" if head else ""), c)
        self.column.setCurrentIndex(min(column, table.columns() - 1))
        self.kind = QComboBox()
        self.kind.addItem(tr("Văn bản"), "text")
        self.kind.addItem(tr("Số"), "number")
        self.asc = QRadioButton(tr("Tăng dần"))
        self.desc = QRadioButton(tr("Giảm dần"))
        self.asc.setChecked(True)
        order = QHBoxLayout()
        order.addWidget(self.asc)
        order.addWidget(self.desc)
        form.addRow(tr("Sắp xếp theo:"), self.column)
        form.addRow(tr("Kiểu dữ liệu:"), self.kind)
        form.addRow(tr("Thứ tự:"), order)
        form.addRow(self.header)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        form.addRow(bb)


class FormulaDialog(QDialog):
    def __init__(self, suggestion: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Công thức"))
        form = QFormLayout(self)
        self.formula = QLineEdit(suggestion)
        form.addRow(tr("Công thức:"), self.formula)
        self.paste = QComboBox()
        self.paste.addItem(tr("Chọn hàm để chèn..."), "")
        for f in FORMULAS:
            for where in ("ABOVE", "LEFT"):
                self.paste.addItem(f"={f}({where})", f"={f}({where})")
        self.paste.currentIndexChanged.connect(
            lambda _i: self.paste.currentData() and self.formula.setText(self.paste.currentData()))
        form.addRow(tr("Hàm có sẵn:"), self.paste)
        self.decimals = QComboBox()
        self.decimals.addItem(tr("Tự động"), None)
        for d in (0, 1, 2, 3):
            self.decimals.addItem(tr("{n} chữ số thập phân", n=d), d)
        form.addRow(tr("Định dạng số:"), self.decimals)
        self.vn = QCheckBox(tr("Kiểu Việt Nam (1.234,5)"))
        self.vn.setChecked(True)
        form.addRow("", self.vn)
        note = QLabel(tr("Kết quả được ghi vào ô dưới dạng chữ, không tự tính lại khi số liệu thay đổi "
                         "(bấm Công thức lần nữa để tính lại)."))
        note.setWordWrap(True)
        note.setStyleSheet("color: #6B7280;")
        form.addRow(note)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        form.addRow(bb)


def selection_span(table: QTextTable, cursor: QTextCursor) -> tuple[int, int, int, int]:
    return cell_span(table, cursor)

