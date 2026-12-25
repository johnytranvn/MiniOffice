"""Text columns of MiniWriter (Layout > Columns).

Qt's text layout has no multi-column mode, so a run of text set in columns is kept in a borderless
"column table": one cell per column, the text flowing from one cell to the next in reading order
(row by row, left to right).  After every edit the text is re-flowed line by line, so the columns stay
balanced the way a continuous section break balances them in Word.  When the text reaches the bottom
of a page the next part of the flow goes into a new row, which starts on the next page, so the reading
order is column 1, column 2... of page 1, then of page 2.

A paragraph cut between two columns is stored as two blocks: the second one carries PROP_COL_CONT and
is joined back to the first one before every re-flow, on saving and when the columns are removed.
Saving to DOCX writes real Word columns (a continuous section with w:cols)."""
from __future__ import annotations

from dataclasses import dataclass, field

from PySide6.QtCore import QUrl, Qt
from PySide6.QtGui import (
    QBrush,
    QColor,
    QTextBlockFormat,
    QTextCharFormat,
    QTextCursor,
    QTextDocument,
    QTextFormat,
    QTextFrameFormat,
    QTextLength,
    QTextTable,
    QTextTableCellFormat,
    QTextTableFormat,
)
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFormLayout,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QSpinBox,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from minioffice.i18n import tr

_U = QTextFormat.Property.UserProperty
PROP_COLS = _U + 40           # table: column settings ("n;gap;line;w1,w2...") - marks a column table
PROP_COL_CONT = _U + 41       # block: rest of the paragraph that starts at the end of the previous column
PROP_COL_ORIG_BOTTOM = _U + 42  # block: its real space after (set to 0 while it continues in the next column)
PROP_COL_PAD = _U + 43        # block: placeholder of a column that has no text
PROP_COL_SECT = _U + 44       # table: id of the original w:sectPr of a section read from a DOCX file
PROP_COL_HYPH = _U + 47       # char: hyphen shown where a word is cut at a soft hyphen between two columns
SHY = "\u00ad"

MAX_COLUMNS = 6
DEFAULT_GAP = 48.0            # px (1.27 cm, as in Word)
EPS = 0.5


@dataclass
class ColumnSettings:
    n: int = 2
    gap: float = DEFAULT_GAP              # px between two columns (96 DPI)
    line: bool = False                    # vertical line between the columns
    widths: list[float] = field(default_factory=list)   # fractions of the text width (sum 1); [] = equal

    def fractions(self) -> list[float]:
        if len(self.widths) == self.n and all(w > 0 for w in self.widths):
            s = sum(self.widths)
            return [w / s for w in self.widths]
        return [1.0 / self.n] * self.n

    def equal(self) -> bool:
        f = self.fractions()
        return max(f) - min(f) < 1e-3

    def encode(self) -> str:
        w = "" if self.equal() else ",".join(f"{v:.4f}" for v in self.fractions())
        return f"{self.n};{self.gap:.2f};{int(self.line)};{w}"

    @classmethod
    def decode(cls, text) -> "ColumnSettings":
        try:
            n, gap, line, w = str(text).split(";")
            out = cls(max(1, min(MAX_COLUMNS, int(n))), max(0.0, float(gap)), line == "1",
                      [float(v) for v in w.split(",") if v])
            return out
        except (ValueError, TypeError):
            return cls()


PRESETS = {"two": ColumnSettings(2), "three": ColumnSettings(3),
           "left": ColumnSettings(2, widths=[1 / 3, 2 / 3]), "right": ColumnSettings(2, widths=[2 / 3, 1 / 3])}


def preset_labels() -> dict[str, str]:
    return {"one": tr("Một cột"), "two": tr("Hai cột"), "three": tr("Ba cột"), "left": tr("Trái (cột trái hẹp)"),
            "right": tr("Phải (cột phải hẹp)")}


# ------------------------------------------------------------------ queries
def is_column_table(table) -> bool:
    return table is not None and isinstance(table, QTextTable) and bool(table.format().property(PROP_COLS))


def column_table_at(cursor: QTextCursor) -> QTextTable | None:
    """The column table that holds *cursor* (directly or inside a table nested in it)."""
    frame = cursor.currentFrame()
    while frame is not None:
        if is_column_table(frame):
            return frame
        frame = frame.parentFrame()
    return None


def user_table(cursor: QTextCursor) -> QTextTable | None:
    """The table at *cursor* as the user sees it: column tables are page layout, not tables."""
    t = cursor.currentTable()
    return None if is_column_table(t) else t


def settings_of(table: QTextTable) -> ColumnSettings:
    return ColumnSettings.decode(table.format().property(PROP_COLS))


def column_tables(doc: QTextDocument) -> list[QTextTable]:
    return [f for f in doc.rootFrame().childFrames() if is_column_table(f)]


def reading_cells(table: QTextTable) -> list:
    return [table.cellAt(r, c) for r in range(table.rows()) for c in range(table.columns())]


def _cell_first_block(cell):
    cur = cell.firstCursorPosition()
    return cur.block()


def _is_pad(cell) -> bool:
    if cell.firstPosition() != cell.lastPosition():
        return False
    return bool(_cell_first_block(cell).blockFormat().property(PROP_COL_PAD))


def _content_cursor(cell) -> QTextCursor:
    cur = cell.firstCursorPosition()
    cur.setPosition(cell.lastPosition(), QTextCursor.MoveMode.KeepAnchor)
    return cur


def flat_text(table: QTextTable) -> str:
    """The text of the columns as one flow (paragraphs cut between columns joined again)."""
    out = []
    for cell in reading_cells(table):
        if _is_pad(cell):
            continue
        cc = _content_cursor(cell)
        text = cc.selectedText().replace("\u2029", "\n")
        last = cell.lastCursorPosition()
        if last.positionInBlock() > 0 and last.charFormat().property(PROP_COL_HYPH):
            text = text[:-1]
        if out and _cell_first_block(cell).blockFormat().property(PROP_COL_CONT):
            out[-1] += text
        else:
            out.append(text)
    return "\n".join(out)


# ------------------------------------------------------------------ formats
def _pct(settings: ColumnSettings, body_w: float) -> list[float]:
    fr = settings.fractions()
    n = settings.n
    text_w = max(10.0, body_w - settings.gap * (n - 1))
    pads = [_pads(settings, i) for i in range(n)]
    return [max(1.0, (fr[i] * text_w + pads[i][0] + pads[i][1]) / body_w * 100) for i in range(n)]


def _pads(settings: ColumnSettings, i: int) -> tuple[float, float]:
    half = settings.gap / 2
    return (0.0 if i == 0 else half, 0.0 if i == settings.n - 1 else half)


def table_format(settings: ColumnSettings, body_w: float, old: QTextTableFormat | None = None) -> QTextTableFormat:
    fmt = QTextTableFormat(old) if old is not None else QTextTableFormat()
    fmt.setBorder(0)
    fmt.setBorderStyle(QTextFrameFormat.BorderStyle.BorderStyle_None)
    fmt.setBorderCollapse(True)
    fmt.setCellSpacing(0)
    fmt.setCellPadding(0)
    fmt.setMargin(0)
    fmt.setPadding(0)
    fmt.setWidth(QTextLength(QTextLength.Type.PercentageLength, 100))
    fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.PercentageLength, p) for p in _pct(settings, body_w)])
    fmt.setHeaderRowCount(0)
    fmt.setProperty(PROP_COLS, settings.encode())
    return fmt


def format_cells(table: QTextTable, settings: ColumnSettings) -> None:
    pen = QBrush(QColor("#7F7F7F"))
    for r in range(table.rows()):
        for c in range(table.columns()):
            cell = table.cellAt(r, c)
            cf = QTextTableCellFormat()
            left, right = _pads(settings, c)
            cf.setLeftPadding(left)
            cf.setRightPadding(right)
            cf.setTopPadding(0)
            cf.setBottomPadding(0)
            none = QTextFrameFormat.BorderStyle.BorderStyle_None
            for side in ("Top", "Bottom", "Right", "Left"):
                getattr(cf, f"set{side}BorderStyle")(none)
                getattr(cf, f"set{side}Border")(0)
            if settings.line and c > 0:
                cf.setLeftBorderStyle(QTextFrameFormat.BorderStyle.BorderStyle_Solid)
                cf.setLeftBorder(0.75)
                cf.setLeftBorderBrush(pen)
            cell.setFormat(cf)


def apply_settings(table: QTextTable, settings: ColumnSettings, body_w: float) -> None:
    """Change the number/width of the columns of an existing column table (the text re-flows later)."""
    cur = QTextCursor(table.document())
    cur.beginEditBlock()
    _merge(table)
    if table.rows() > 1:
        table.removeRows(1, table.rows() - 1)
    have = table.columns()
    if settings.n > have:
        table.insertColumns(have, settings.n - have)
    elif settings.n < have:
        table.removeColumns(settings.n, have - settings.n)
    table.setFormat(table_format(settings, body_w, table.format()))
    format_cells(table, settings)
    for cell in reading_cells(table)[1:]:
        _mark_pad(cell)
    cur.endEditBlock()


# ------------------------------------------------------------------ create / remove
def make_columns(doc: QTextDocument, start: int, end: int, settings: ColumnSettings, body_w: float) -> QTextTable:
    """Put the whole paragraphs between positions *start* and *end* (top-level text) into columns."""
    c = QTextCursor(doc)
    c.setPosition(start)
    c.movePosition(QTextCursor.MoveOperation.StartOfBlock)
    first = c.block()
    c2 = QTextCursor(doc)
    c2.setPosition(end)
    c2.movePosition(QTextCursor.MoveOperation.EndOfBlock)
    c.beginEditBlock()
    first_fmt = QTextBlockFormat(first.blockFormat())
    first_char = c.charFormat()
    c.setPosition(c2.position(), QTextCursor.MoveMode.KeepAnchor)
    frag = c.selection()
    c.removeSelectedText()
    # c is now in an empty paragraph: the table goes in front of it, the paragraph stays after the table
    c.setBlockFormat(QTextBlockFormat())
    table = c.insertTable(1, settings.n, table_format(settings, body_w))
    format_cells(table, settings)
    cell = table.cellAt(0, 0)
    cc = cell.firstCursorPosition()
    cc.setBlockFormat(first_fmt)
    cc.setCharFormat(first_char)
    cc.insertFragment(frag)
    cc.setPosition(cell.firstPosition())
    cc.setBlockFormat(first_fmt)
    for other in reading_cells(table)[1:]:
        _mark_pad(other)
    _drop_empty_paragraph_before(table)
    c.endEditBlock()
    return table


def _drop_empty_paragraph_before(table: QTextTable) -> None:
    """insertTable leaves the (empty) paragraph that held the cursor before the table: remove it."""
    doc = table.document()
    pos = table.firstPosition() - 1          # the frame start character
    if pos <= 0:
        return
    before = doc.findBlock(pos - 1)
    if before.isValid() and not before.text() and before.length() == 1 and \
            QTextCursor(before).currentTable() is None and before.position() + 1 == pos:
        prev = before.previous()
        if prev.isValid() and QTextCursor(prev).currentFrame() is not doc.rootFrame():
            return                            # keep the paragraph that separates two tables
        c = QTextCursor(doc)
        c.setPosition(before.position())
        c.deleteChar()


def remove_columns(table: QTextTable) -> tuple[int, int]:
    """Back to one column: the text replaces the column table. Returns its (start, end) positions."""
    doc = table.document()
    c = QTextCursor(doc)
    c.beginEditBlock()
    _merge(table)
    cell = table.cellAt(0, 0)
    first_fmt = QTextBlockFormat(_cell_first_block(cell).blockFormat())
    _clean_fmt(first_fmt)
    content = _content_cursor(cell)
    frag = content.selection()
    empty = cell.firstPosition() == cell.lastPosition()
    start = table.firstPosition() - 1
    c.setPosition(start)
    c.setPosition(table.lastPosition() + 1, QTextCursor.MoveMode.KeepAnchor)
    c.removeSelectedText()
    c.setPosition(start)
    if not empty:              # removing the table leaves one empty paragraph where it was
        c.setBlockFormat(first_fmt)
        c.insertFragment(frag)
        end = c.position()
        c.setPosition(start)
        c.setBlockFormat(first_fmt)
    else:
        end = start
    c.endEditBlock()
    return start, end


def _clean_fmt(fmt: QTextBlockFormat) -> None:
    for p in (PROP_COL_CONT, PROP_COL_ORIG_BOTTOM, PROP_COL_PAD):
        fmt.clearProperty(p)


def _mark_pad(cell) -> None:
    cur = _content_cursor(cell)
    if cur.hasSelection():
        cur.removeSelectedText()
    bf = QTextBlockFormat()
    bf.setProperty(PROP_COL_PAD, True)
    cur.setBlockFormat(bf)


def _cont_format(head: QTextBlockFormat) -> QTextBlockFormat:
    f = QTextBlockFormat(head)
    f.setTopMargin(0)
    f.setTextIndent(0)
    f.setHeadingLevel(0)
    f.setPageBreakPolicy(QTextFormat.PageBreakFlag.PageBreak_Auto)
    _clean_fmt(f)
    f.setProperty(PROP_COL_CONT, True)
    for p in (QTextFormat.Property.ObjectIndex,):
        f.clearProperty(p)                     # not a new list item
    return f


def _drop_split_hyphen(cur: QTextCursor) -> None:
    """Remove the hyphen shown at the end of the block at *cur* (added when a word was cut between columns)."""
    end = QTextCursor(cur)
    end.movePosition(QTextCursor.MoveOperation.EndOfBlock)
    if end.positionInBlock() == 0:
        return
    if end.charFormat().property(PROP_COL_HYPH):      # the character just before *end*
        end.deletePreviousChar()


def _restore_head(cur: QTextCursor) -> None:
    """The block at *cur* gets back the space after it had before it was continued in the next column."""
    _drop_split_hyphen(cur)
    bf = cur.blockFormat()
    orig = bf.property(PROP_COL_ORIG_BOTTOM)
    if orig is None:
        return
    bf.setBottomMargin(float(orig))
    bf.clearProperty(PROP_COL_ORIG_BOTTOM)
    cur.setBlockFormat(bf)


def _merge(table: QTextTable) -> None:
    """Move the text of every column into the first cell (paragraphs cut between columns are joined)."""
    doc = table.document()
    cells = reading_cells(table)
    if not cells:
        return
    first = table.cellAt(0, 0)
    if _is_pad(first):
        bf = QTextBlockFormat()
        first.firstCursorPosition().setBlockFormat(bf)
        has_text = False
    else:
        has_text = True
    for k in range(1, len(cells)):
        r, col = divmod(k, table.columns())
        cell = table.cellAt(r, col)
        if _is_pad(cell):
            continue
        fmt = QTextBlockFormat(_cell_first_block(cell).blockFormat())
        cont = bool(fmt.property(PROP_COL_CONT))
        cur = _content_cursor(cell)
        frag = cur.selection()
        empty = not cur.hasSelection()
        if not empty:
            cur.removeSelectedText()
        _mark_pad(table.cellAt(r, col))
        dst = table.cellAt(0, 0).lastCursorPosition()
        if not has_text:
            _clean_fmt(fmt)
            dst.setBlockFormat(fmt)
            if not empty:
                dst.insertFragment(frag)
            dst2 = table.cellAt(0, 0).firstCursorPosition()
            dst2.setBlockFormat(fmt)
            has_text = True
            continue
        if cont:
            _restore_head(dst)
            if not empty:
                dst.insertFragment(frag)
        else:
            _clean_fmt(fmt)
            dst.insertBlock(fmt)
            at = dst.position()
            if not empty:
                dst.insertFragment(frag)
            fix = QTextCursor(doc)
            fix.setPosition(at)
            fix.setBlockFormat(fmt)
    # a head left without continuation (its tail was deleted)
    cur = table.cellAt(0, 0).lastCursorPosition()
    _restore_head(cur)


# ------------------------------------------------------------------ re-flow
@dataclass
class _Item:
    pos: int        # flat offset where the item (a line) starts
    top: float      # its top in the scratch layout
    h: float = 0.0


def _scratch(table: QTextTable, width: float, device) -> tuple[QTextDocument, list[int | None]]:
    """A document holding the columns' text as one flow, laid out at *width* (device units).
    Also returns the flat start offset of every cell (None for empty columns)."""
    doc = table.document()
    sd = QTextDocument()
    sd.setDefaultFont(doc.defaultFont())
    sd.setDocumentMargin(0)
    sd.setIndentWidth(doc.indentWidth())
    if device is not None:
        sd.documentLayout().setPaintDevice(device)
    starts: list[int | None] = []
    c = QTextCursor(sd)
    first = True
    for cell in reading_cells(table):
        if _is_pad(cell):
            starts.append(None)
            continue
        fmt = QTextBlockFormat(_cell_first_block(cell).blockFormat())
        cont = bool(fmt.property(PROP_COL_CONT))
        frag = _content_cursor(cell).selection()
        c.movePosition(QTextCursor.MoveOperation.End)
        if first:
            starts.append(0)
            c.setBlockFormat(fmt)
            c.insertFragment(frag)
            fix = QTextCursor(sd)
            fix.setBlockFormat(fmt)
            first = False
        elif cont:
            _drop_split_hyphen(c)
            c.movePosition(QTextCursor.MoveOperation.End)
            bf = c.blockFormat()
            orig = bf.property(PROP_COL_ORIG_BOTTOM)
            if orig is not None:
                bf.setBottomMargin(float(orig))
                c.setBlockFormat(bf)
            starts.append(c.position())
            c.insertFragment(frag)
        else:
            c.insertBlock(fmt)
            at = c.position()
            starts.append(at)
            c.insertFragment(frag)
            fix = QTextCursor(sd)
            fix.setPosition(at)
            fix.setBlockFormat(fmt)
    # pictures whose size comes from the picture itself need the resource
    b = sd.begin()
    while b.isValid():
        it = b.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid() and frag.charFormat().isImageFormat():
                name = frag.charFormat().toImageFormat().name()
                res = doc.resource(QTextDocument.ResourceType.ImageResource, QUrl(name))
                if res is not None:
                    sd.addResource(QTextDocument.ResourceType.ImageResource, QUrl(name), res)
            it += 1
        b = b.next()
    sd.setTextWidth(max(10.0, width))
    return sd, starts


def _items(sd: QTextDocument) -> tuple[list[_Item], float]:
    """Lines of the flow (top-level only; a nested table is kept with the line before it)."""
    lay = sd.documentLayout()
    items: list[_Item] = []
    it = sd.rootFrame().begin()
    after_frame = False
    while not it.atEnd():
        frame = it.currentFrame()
        if frame is not None:
            after_frame = True
            if not items:
                items.append(_Item(0, lay.frameBoundingRect(frame).top()))
        else:
            b = it.currentBlock()
            if b.isValid():
                rect = lay.blockBoundingRect(b)
                tl = b.layout()
                n = tl.lineCount()
                for i in range(max(1, n)):
                    if i == 0:
                        top = rect.top()
                        pos = b.position()
                        if after_frame and items:
                            after_frame = False
                            continue            # no column may start right after a nested table
                    else:
                        ln = tl.lineAt(i)
                        top = tl.position().y() + ln.y()
                        pos = b.position() + ln.textStart()
                    items.append(_Item(pos, top))
                after_frame = False
        it += 1
    bottom = lay.documentSize().height()
    for i, item in enumerate(items):
        item.h = (items[i + 1].top if i + 1 < len(items) else bottom) - item.top
    return items, bottom


def _start_index(items: list[_Item], s: int) -> int:
    """Index of the item that holds flat offset *s*."""
    lo, hi = 0, len(items) - 1
    ans = 0
    while lo <= hi:
        mid = (lo + hi) // 2
        if items[mid].pos <= s:
            ans = mid
            lo = mid + 1
        else:
            hi = mid - 1
    return ans


def _fill(items: list[_Item], s: int, limit: float, end_pos: int) -> int:
    """Take lines from offset *s* while they fit in *limit*; returns the offset where the column ends."""
    j = _start_index(items, s)
    used = 0.0
    taken = 0
    while j < len(items):
        h = items[j].h
        if taken and used + h > limit - 0.75:
            return items[j].pos
        used += h
        taken += 1
        j += 1
    return end_pos


def plan(item_lists: list[list[_Item]], end_pos: int, first_avail: float, page_body: float,
         row_gap_page) -> list[int | None]:
    """Start offset of every cell in reading order (None = empty column).

    *item_lists*: the lines laid out at the width of each column. *first_avail*: room left on the page
    for the first row; *page_body*: height of a page body (rows after the first start on a new page);
    *row_gap_page*(i, used) gives the room of row i (lets callers model the page position)."""
    n = len(item_lists)
    starts: list[int | None] = []
    s = 0
    row = 0
    if end_pos <= 0 or not any(item_lists):
        return [0] + [None] * (n - 1)
    while True:
        avail = row_gap_page(row)
        # does the rest fit in this row?
        ends = []
        cur = s
        for k in range(n):
            cur = _fill(item_lists[k], cur, avail, end_pos) if cur < end_pos else end_pos
            ends.append(cur)
        if ends[-1] >= end_pos:
            # last row: the smallest height that still holds everything (balanced columns)
            j0 = _start_index(item_lists[0], s)
            heights = [it.h for it in item_lists[0][j0:]]
            hi = min(avail, sum(heights) + EPS)
            lo = min(heights) if heights else 0.0
            for _ in range(40):
                if hi - lo < 0.25:
                    break
                mid = (lo + hi) / 2
                cur = s
                for k in range(n):
                    cur = _fill(item_lists[k], cur, mid, end_pos) if cur < end_pos else end_pos
                if cur >= end_pos:
                    hi = mid
                else:
                    lo = mid
            cur = s
            for k in range(n):
                if cur < end_pos:
                    starts.append(cur)
                    cur = _fill(item_lists[k], cur, hi, end_pos)
                else:
                    starts.append(None)
            return starts
        cur = s
        for k in range(n):
            if cur < end_pos:
                starts.append(cur)
                cur = _fill(item_lists[k], cur, avail, end_pos)
            else:
                starts.append(None)
        s = cur
        row += 1
        if row > 500:                   # safety net: never loop forever on odd layouts
            return starts


def _metrics_rooms(table: QTextTable, metrics: dict | None):
    """room(row) -> height available to that row of the column table."""
    if not metrics or metrics.get("ph", 0) <= 0:
        return lambda _row: 1e9
    ph, top, bottom = metrics["ph"], metrics["top"], metrics["bottom"]
    body = max(20.0, ph - top - bottom)
    lay = table.document().documentLayout()
    y0 = lay.frameBoundingRect(table).top()
    page = int(y0 // ph)
    y_in = y0 - page * ph
    first = (ph - bottom) - max(y_in, top)
    min_line = metrics.get("min_line", 16.0)
    if first < min_line:
        first = body
    return lambda row: first if row == 0 else body


def current_starts(table: QTextTable) -> list[int | None]:
    return _scratch(table, 100, None)[1]


def column_widths_dev(table: QTextTable, z: float) -> list[float]:
    """Text width of every column in layout (device) units."""
    st = settings_of(table)
    lay = table.document().documentLayout()
    w = lay.frameBoundingRect(table).width()
    out = []
    for i, p in enumerate(table.format().columnWidthConstraints()):
        l, r = _pads(st, i)
        out.append(max(10.0, p.rawValue() / 100 * w - (l + r) * z))
    return out


def rebalance(table: QTextTable, metrics: dict | None = None, caret: QTextCursor | None = None) -> bool:
    """Re-flow the text of *table* over its columns. Returns True when the document was changed.
    *metrics*: {"ph", "top", "bottom", "z", "device"} of the paged editor (None: no pages).
    *caret*: the editor cursor, kept on the same character."""
    st = settings_of(table)
    n = table.columns()
    if n != st.n or n < 1:
        return False
    device = metrics.get("device") if metrics else None
    z = metrics.get("z", 1.0) if metrics else 1.0
    widths = column_widths_dev(table, z)
    if len(widths) != n:
        return False
    lists = []
    sd0 = None
    cur_starts: list[int | None] = []
    end_pos = 0
    cache: dict[int, list[_Item]] = {}
    for w in widths:
        key = round(w)
        if key not in cache:
            sd, cur_starts = _scratch(table, w, device)
            cache[key] = _items(sd)[0]
            end_pos = sd.characterCount() - 1
            sd0 = sd
        lists.append(cache[key])
    if sd0 is None:
        return False
    rooms = _metrics_rooms(table, metrics)
    want = plan(lists, end_pos, 0, 0, rooms)
    rows = max(1, (len(want) + n - 1) // n)
    want += [None] * (rows * n - len(want))
    if want == cur_starts and rows == table.rows():
        return False
    apply_plan(table, want, sd0, caret)
    return True


def _flat_of(table: QTextTable, pos: int) -> int | None:
    """Flat offset of document position *pos* (None when it is not in the columns)."""
    starts = current_starts(table)
    for k, cell in enumerate(reading_cells(table)):
        if cell.firstPosition() <= pos <= cell.lastPosition():
            s = starts[k]
            if s is None:
                prev = [x for x in starts[:k] if x is not None]
                return None if not prev else _flat_end(table)
            return s + (pos - cell.firstPosition())
    return None


def _flat_end(table: QTextTable) -> int:
    total = 0
    for cell in reading_cells(table):
        if _is_pad(cell):
            continue
        cont = _cell_first_block(cell).blockFormat().property(PROP_COL_CONT)
        if total and not cont:
            total += 1
        total += cell.lastPosition() - cell.firstPosition()
    return total


def _pos_of(table: QTextTable, flat: int) -> int:
    starts = current_starts(table)
    cells = reading_cells(table)
    best = None
    for k, s in enumerate(starts):
        if s is not None and s <= flat:
            best = k
    if best is None:
        return cells[0].firstPosition()
    cell = cells[best]
    return min(cell.lastPosition(), cell.firstPosition() + flat - starts[best])


def apply_plan(table: QTextTable, want: list[int | None], scratch: QTextDocument,
               caret: QTextCursor | None = None) -> None:
    doc = table.document()
    n = table.columns()
    keep = None
    if caret is not None and not caret.isNull() and column_table_at(caret) is table:
        a = _flat_of(table, caret.anchor())
        p = _flat_of(table, caret.position())
        if p is not None:
            keep = (a if a is not None else p, p)
    edit = QTextCursor(doc)
    edit.beginEditBlock()
    _merge(table)
    rows = max(1, len(want) // n)
    if table.rows() > rows:
        table.removeRows(rows, table.rows() - rows)
    elif table.rows() < rows:
        table.insertRows(table.rows(), rows - table.rows())
        format_cells(table, settings_of(table))
    for k in range(len(want) - 1, 0, -1):
        s = want[k]
        r, col = divmod(k, n)
        target = table.cellAt(r, col)
        if s is None:
            _mark_pad(target)
            continue
        base = table.cellAt(0, 0).firstPosition()
        p = base + s
        c = QTextCursor(doc)
        c.setPosition(p)
        if c.positionInBlock() > 0:
            head = c.blockFormat()
            cont = _cont_format(head)
            lst = c.block().textList()
            c.insertBlock(cont)
            if lst is not None:
                lst.remove(c.block())
                cf = c.blockFormat()
                cf.setIndent(lst.format().indent())
                c.setBlockFormat(cf)
            hc = QTextCursor(doc)
            hc.setPosition(p)
            hf = hc.blockFormat()
            if hf.property(PROP_COL_ORIG_BOTTOM) is None:
                hf.setProperty(PROP_COL_ORIG_BOTTOM, hf.bottomMargin())
            hf.setBottomMargin(0)
            hc.setBlockFormat(hf)
            if doc.characterAt(p - 1) == SHY:
                # Qt shows a soft hyphen only at a line break, not at the end of a paragraph: show one
                hy_fmt = QTextCharFormat(hc.charFormat())
                hy_fmt.setProperty(PROP_COL_HYPH, True)
                hc.insertText("-", hy_fmt)
                p += 1
            sep = p
            p += 1
            fmt0 = c.blockFormat()
        else:
            fmt0 = QTextBlockFormat(c.blockFormat())
            sep = p - 1
        end = table.cellAt(0, 0).lastPosition()
        c.setPosition(p)
        c.setPosition(end, QTextCursor.MoveMode.KeepAnchor)
        frag = c.selection()
        c.setPosition(sep)
        c.setPosition(end, QTextCursor.MoveMode.KeepAnchor)
        c.removeSelectedText()
        dst = table.cellAt(r, col).firstCursorPosition()
        dst.setBlockFormat(fmt0)
        dst.insertFragment(frag)
        fix = table.cellAt(r, col).firstCursorPosition()
        fix.setBlockFormat(fmt0)
    edit.endEditBlock()
    if keep is not None and caret is not None:
        a, p = keep
        caret.setPosition(_pos_of(table, a))
        if a != p:
            caret.setPosition(_pos_of(table, p), QTextCursor.MoveMode.KeepAnchor)


# ------------------------------------------------------------------ editing helpers
def next_cell(table: QTextTable, cell, step: int):
    """The cell before/after *cell* in reading order that holds text (None at the ends)."""
    cells = reading_cells(table)
    k = next(i for i, c in enumerate(cells) if c.row() == cell.row() and c.column() == cell.column())
    k += step
    while 0 <= k < len(cells):
        if not _is_pad(cells[k]):
            return cells[k]
        k += step
    return None


def join_with_previous(table: QTextTable, cell) -> bool:
    """Backspace at the start of a column: delete the character (or paragraph break) before it."""
    prev = next_cell(table, cell, -1)
    if prev is None:
        return False
    first = cell.firstCursorPosition()
    bf = first.blockFormat()
    if bf.property(PROP_COL_CONT):
        end = prev.lastCursorPosition()
        if end.positionInBlock() == 0 and prev.firstPosition() == prev.lastPosition():
            return False
        end.deletePreviousChar()
        return True
    # the paragraph break between the two columns: the paragraph continues the previous one
    tail = prev.lastCursorPosition()
    head = tail.blockFormat()
    first.setBlockFormat(_cont_format(head))
    hf = tail.blockFormat()
    if hf.property(PROP_COL_ORIG_BOTTOM) is None:
        hf.setProperty(PROP_COL_ORIG_BOTTOM, hf.bottomMargin())
    hf.setBottomMargin(0)
    tail.setBlockFormat(hf)
    return True


def delete_at_end(table: QTextTable, cell) -> bool:
    """Delete at the end of a column: delete the first character (or paragraph break) of the next one."""
    nxt = next_cell(table, cell, 1)
    if nxt is None:
        return False
    first = nxt.firstCursorPosition()
    if first.blockFormat().property(PROP_COL_CONT):
        if nxt.firstPosition() == nxt.lastPosition():
            return False
        first.deleteChar()
        return True
    return join_with_previous(table, nxt)


# ------------------------------------------------------------------ dialog
class ColumnsDialog(QDialog):
    """Layout > Columns > More columns: number, width and spacing, line between, apply to."""

    def __init__(self, current: ColumnSettings | None, body_w: float, can_selection: bool, in_columns: bool,
                 parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Cột"))
        self.body_w = body_w
        st = current or ColumnSettings(1)
        lay = QVBoxLayout(self)
        presets = QHBoxLayout()
        self.preset_buttons = {}
        for key, label in preset_labels().items():
            b = QToolButton()
            b.setText(label)
            b.setIcon(preset_icon(key))
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
            b.clicked.connect(lambda _c=False, k=key: self.use_preset(k))
            presets.addWidget(b)
            self.preset_buttons[key] = b
        box = QGroupBox(tr("Cài sẵn"))
        box.setLayout(presets)
        lay.addWidget(box)
        form = QFormLayout()
        self.count = QSpinBox()
        self.count.setRange(1, MAX_COLUMNS)
        self.count.setValue(st.n)
        form.addRow(tr("Số cột:"), self.count)
        self.line = QCheckBox(tr("Đường kẻ giữa các cột"))
        self.line.setChecked(st.line)
        form.addRow("", self.line)
        lay.addLayout(form)
        grid_box = QGroupBox(tr("Độ rộng và khoảng cách"))
        self.grid = QGridLayout(grid_box)
        self.grid.addWidget(QLabel(tr("Cột")), 0, 0)
        self.grid.addWidget(QLabel(tr("Độ rộng")), 0, 1)
        self.grid.addWidget(QLabel(tr("Khoảng cách")), 0, 2)
        self.width_spins: list[QDoubleSpinBox] = []
        self.gap_spins: list[QDoubleSpinBox] = []
        for i in range(MAX_COLUMNS):
            lab = QLabel(f"{i + 1}:")
            w = QDoubleSpinBox()
            w.setRange(0.5, 50)
            w.setDecimals(2)
            w.setSingleStep(0.1)
            w.setSuffix(" cm")
            g = QDoubleSpinBox()
            g.setRange(0, 10)
            g.setDecimals(2)
            g.setSingleStep(0.1)
            g.setSuffix(" cm")
            w.valueChanged.connect(lambda _v, i=i: self._width_changed(i))
            g.valueChanged.connect(lambda _v, i=i: self._gap_changed(i))
            self.grid.addWidget(lab, i + 1, 0)
            self.grid.addWidget(w, i + 1, 1)
            self.grid.addWidget(g, i + 1, 2)
            self.width_spins.append(w)
            self.gap_spins.append(g)
        self.equal = QCheckBox(tr("Các cột rộng bằng nhau"))
        self.equal.setChecked(st.equal())
        self.grid.addWidget(self.equal, MAX_COLUMNS + 1, 0, 1, 3)
        lay.addWidget(grid_box)
        self.apply_to = QComboBox()
        if in_columns:
            self.apply_to.addItem(tr("Khối cột này"), "this")
        if can_selection:
            self.apply_to.addItem(tr("Văn bản đã chọn"), "selection")
        self.apply_to.addItem(tr("Toàn bộ văn bản"), "all")
        self.apply_to.addItem(tr("Từ điểm này trở đi"), "forward")
        f2 = QFormLayout()
        f2.addRow(tr("Áp dụng cho:"), self.apply_to)
        lay.addLayout(f2)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self._busy = False
        self._gap = st.gap
        self._fracs = st.fractions()
        self.count.valueChanged.connect(self._count_changed)
        self.equal.toggled.connect(lambda _v: self._refresh())
        self._refresh()

    # px <-> cm
    @staticmethod
    def _cm(px: float) -> float:
        return px * 2.54 / 96

    @staticmethod
    def _px(cm: float) -> float:
        return cm * 96 / 2.54

    def _text_w(self) -> float:
        n = self.count.value()
        return max(10.0, self.body_w - self._gap * (n - 1))

    def use_preset(self, key: str) -> None:
        st = PRESETS.get(key, ColumnSettings(1))
        self._busy = True
        self.count.setValue(st.n)
        self._gap = DEFAULT_GAP
        self._fracs = st.fractions()
        self.equal.setChecked(st.equal())
        self._busy = False
        self._refresh()

    def _count_changed(self, n: int) -> None:
        if self._busy:
            return
        self._fracs = [1.0 / n] * n
        self._refresh()

    def _refresh(self) -> None:
        n = self.count.value()
        if len(self._fracs) != n:
            self._fracs = [1.0 / n] * n
        if self.equal.isChecked():
            self._fracs = [1.0 / n] * n
        self._busy = True
        tw = self._text_w()
        for i in range(MAX_COLUMNS):
            on = i < n
            for wdg in (self.width_spins[i], self.gap_spins[i], self.grid.itemAtPosition(i + 1, 0).widget()):
                wdg.setVisible(on)
            if on:
                self.width_spins[i].setValue(self._cm(self._fracs[i] * tw))
                self.width_spins[i].setEnabled(i == 0 or not self.equal.isChecked())
                self.gap_spins[i].setValue(self._cm(self._gap) if i < n - 1 else 0)
                self.gap_spins[i].setEnabled(i < n - 1 and (i == 0 or not self.equal.isChecked()))
        self.line.setEnabled(n > 1)
        self.equal.setEnabled(n > 1)
        self._busy = False

    def _width_changed(self, i: int) -> None:
        if self._busy:
            return
        n = self.count.value()
        tw = self._text_w()
        if self.equal.isChecked():
            w = self._px(self.width_spins[0].value())
            self._gap = max(0.0, (self.body_w - w * n) / max(1, n - 1)) if n > 1 else 0
            self._fracs = [1.0 / n] * n
        else:
            want = min(self._px(self.width_spins[i].value()), tw - 20 * (n - 1))
            rest = [j for j in range(n) if j != i]
            others = sum(self._fracs[j] for j in rest) or 1
            left = max(0.0, tw - want)
            new = [0.0] * n
            new[i] = want / tw
            for j in rest:
                new[j] = self._fracs[j] / others * left / tw
            self._fracs = new
        self._refresh()

    def _gap_changed(self, i: int) -> None:
        if self._busy:
            return
        self._gap = self._px(self.gap_spins[i].value())
        self._refresh()

    def settings(self) -> ColumnSettings:
        n = self.count.value()
        return ColumnSettings(n, self._gap, self.line.isChecked() and n > 1,
                              [] if self.equal.isChecked() else list(self._fracs))

    def scope(self) -> str:
        return self.apply_to.currentData()


def preset_icon(key: str):
    """Small drawing of a column preset (lines of text in columns)."""
    from PySide6.QtGui import QIcon, QPainter, QPixmap

    pm = QPixmap(32, 32)
    pm.fill(Qt.GlobalColor.transparent)
    p = QPainter(pm)
    p.setPen(QColor("#5A6372"))
    p.drawRect(3, 2, 26, 28)
    fr = {"one": [1.0], "two": [.5, .5], "three": [1 / 3] * 3, "left": [1 / 3, 2 / 3], "right": [2 / 3, 1 / 3]}[key]
    x = 6.0
    total = 20.0 - 2 * (len(fr) - 1)
    for f in fr:
        w = total * f
        for y in range(6, 28, 3):
            p.drawLine(int(x), y, int(x + w), y)
        x += w + 2
    p.end()
    return QIcon(pm)
