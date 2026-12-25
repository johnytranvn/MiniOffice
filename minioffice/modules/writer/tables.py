"""Table tools of MiniWriter: advanced settings, draw/erase, text <-> table, spreadsheet import, selection.

Pure helpers work on QTextTable / QTextCursor so they can be tested without the widget.
"""
from __future__ import annotations

import csv
from pathlib import Path

from PySide6.QtCore import QPointF, QRectF, Qt, Signal
from PySide6.QtGui import (
    QBrush,
    QColor,
    QPainter,
    QPen,
    QTextCharFormat,
    QTextCursor,
    QTextFormat,
    QTextLength,
    QTextTable,
    QTextTableFormat,
)
from PySide6.QtWidgets import (
    QButtonGroup,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QRadioButton,
    QSpinBox,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from minioffice.i18n import tr

# table property: its layout was changed in MiniWriter (write it to DOCX even if the table came from Word)
PROP_TBL_EDITED = QTextFormat.Property.UserProperty + 11

MAX_IMPORT_ROWS = 500
MAX_IMPORT_COLS = 40
SEPARATORS = {"tab": "\t", "comma": ",", "semicolon": ";"}
VALIGNS = {
    "top": QTextCharFormat.VerticalAlignment.AlignTop,
    "middle": QTextCharFormat.VerticalAlignment.AlignMiddle,
    "bottom": QTextCharFormat.VerticalAlignment.AlignBottom,
}


def default_format(cols: int, widths: list[float] | None = None) -> QTextTableFormat:
    tf = QTextTableFormat()
    tf.setBorder(1)
    tf.setBorderBrush(QBrush(QColor("#9aa4b2")))
    tf.setBorderCollapse(True)
    tf.setCellPadding(4)
    tf.setCellSpacing(0)
    tf.setWidth(QTextLength(QTextLength.Type.PercentageLength, 100))
    if widths and len(widths) == cols:
        total = sum(widths) or 1
        tf.setColumnWidthConstraints([QTextLength(QTextLength.Type.PercentageLength, 100 * w / total)
                                      for w in widths])
    return tf


def mark_edited(table: QTextTable) -> None:
    fmt = table.format()
    fmt.setProperty(PROP_TBL_EDITED, True)
    table.setFormat(fmt)


# ------------------------------------------------------------------ selection
def cell_span(table: QTextTable, cursor: QTextCursor) -> tuple[int, int, int, int]:
    """(first row, rows, first column, columns) of the cells covered by *cursor*."""
    if cursor.hasComplexSelection():
        r, nr, c, nc = cursor.selectedTableCells()
        return r, nr, c, nc
    cell = table.cellAt(cursor)
    return cell.row(), cell.rowSpan(), cell.column(), cell.columnSpan()


def select(table: QTextTable, cursor: QTextCursor, what: str) -> QTextCursor:
    """A cursor selecting the current cell, row, column or the whole table."""
    cell = table.cellAt(cursor)
    r, c = cell.row(), cell.column()
    if what == "cell":
        r0, r1, c0, c1 = r, r + cell.rowSpan() - 1, c, c + cell.columnSpan() - 1
    elif what == "row":
        r0, r1, c0, c1 = r, r + cell.rowSpan() - 1, 0, table.columns() - 1
    elif what == "column":
        r0, r1, c0, c1 = 0, table.rows() - 1, c, c + cell.columnSpan() - 1
    else:
        r0, r1, c0, c1 = 0, table.rows() - 1, 0, table.columns() - 1
    out = QTextCursor(table.document())
    out.setPosition(table.cellAt(r0, c0).firstPosition())
    out.setPosition(table.cellAt(r1, c1).lastPosition(), QTextCursor.MoveMode.KeepAnchor)
    return out


# ------------------------------------------------------------------ layout ops
def distribute_columns(table: QTextTable) -> None:
    fmt = table.format()
    n = table.columns()
    fmt.setColumnWidthConstraints([QTextLength(QTextLength.Type.PercentageLength, 100 / n) for _ in range(n)])
    if fmt.width().type() == QTextLength.Type.VariableLength:
        fmt.setWidth(QTextLength(QTextLength.Type.PercentageLength, 100))
    fmt.setProperty(PROP_TBL_EDITED, True)
    table.setFormat(fmt)


def set_vertical_alignment(table: QTextTable, cursor: QTextCursor, where: str) -> int:
    """Vertical text alignment of the selected cells (or the current one). Returns the number of cells changed."""
    r0, nr, c0, nc = cell_span(table, cursor)
    done = set()
    for r in range(r0, r0 + nr):
        for c in range(c0, c0 + nc):
            cell = table.cellAt(r, c)
            key = (cell.row(), cell.column())
            if key in done:
                continue
            done.add(key)
            fmt = cell.format().toTableCellFormat()
            fmt.setVerticalAlignment(VALIGNS[where])
            cell.setFormat(fmt)
    return len(done)


def merge_with_neighbour(table: QTextTable, row: int, col: int, direction: str) -> bool:
    """Erase the line right of (or below) a cell: merge it with its neighbour. False if there is none."""
    cell = table.cellAt(row, col)
    r, c, rs, cs = cell.row(), cell.column(), cell.rowSpan(), cell.columnSpan()
    if direction == "right":
        if c + cs >= table.columns():
            return False
        other = table.cellAt(r, c + cs)
        if other.row() != r or other.rowSpan() != rs:
            return False
        table.mergeCells(r, c, rs, cs + other.columnSpan())
    else:
        if r + rs >= table.rows():
            return False
        other = table.cellAt(r + rs, c)
        if other.column() != c or other.columnSpan() != cs:
            return False
        table.mergeCells(r, c, rs + other.rowSpan(), cs)
    return True


# ------------------------------------------------------------------ text <-> table
def split_rows(text: str, sep: str) -> list[list[str]]:
    lines = [ln for ln in text.replace("\u2029", "\n").replace("\u2028", "\n").split("\n")]
    while lines and not lines[-1].strip():
        lines.pop()
    if sep == ",":
        return [row for row in csv.reader(lines)] if lines else []
    return [ln.split(sep) for ln in lines]


def guess_separator(text: str) -> str:
    first = text.replace("\u2029", "\n").split("\n", 1)[0]
    for key in ("tab", "semicolon", "comma"):
        if SEPARATORS[key] in first:
            return key
    return "tab"


def fill_table(table: QTextTable, rows: list[list[str]]) -> None:
    for r, row in enumerate(rows[:table.rows()]):
        for c, value in enumerate(row[:table.columns()]):
            table.cellAt(r, c).firstCursorPosition().insertText(str(value).strip())


def text_to_table(cursor: QTextCursor, sep: str) -> QTextTable | None:
    """Replace the selected paragraphs with a table (one row per paragraph, columns split at *sep*)."""
    if not cursor.hasSelection():
        return None
    doc = cursor.document()
    start = doc.findBlock(cursor.selectionStart())
    end = doc.findBlock(cursor.selectionEnd() - 1 if cursor.selectionEnd() > cursor.selectionStart() else
                        cursor.selectionEnd())
    edit = QTextCursor(doc)
    edit.setPosition(start.position())
    edit.setPosition(end.position() + end.length() - 1, QTextCursor.MoveMode.KeepAnchor)
    rows = split_rows(edit.selectedText(), sep)
    if not rows:
        return None
    ncols = max(len(r) for r in rows)
    edit.beginEditBlock()
    try:
        edit.removeSelectedText()
        table = edit.insertTable(len(rows), ncols, default_format(ncols))
        fill_table(table, rows)
    finally:
        edit.endEditBlock()
    return table


def table_to_text(table: QTextTable, sep: str) -> str:
    """Replace *table* with paragraphs (cells joined by *sep*). Returns the text."""
    lines = []
    for r in range(table.rows()):
        cells = []
        for c in range(table.columns()):
            cell = table.cellAt(r, c)
            if cell.row() != r or cell.column() != c:
                continue
            cur = QTextCursor(table.document())
            cur.setPosition(cell.firstPosition())
            cur.setPosition(cell.lastPosition(), QTextCursor.MoveMode.KeepAnchor)
            cells.append(cur.selectedText().replace("\u2029", " ").replace(sep, " "))
        lines.append(sep.join(cells))
    text = "\n".join(lines)
    cur = QTextCursor(table.document())
    cur.setPosition(table.firstPosition() - 1)
    cur.setPosition(table.lastPosition() + 1, QTextCursor.MoveMode.KeepAnchor)
    cur.beginEditBlock()
    cur.removeSelectedText()
    cur.insertText(text)
    cur.endEditBlock()
    return text


# ------------------------------------------------------------------ spreadsheet import
def spreadsheet_rows(path: str | Path) -> list[list[str]]:
    """Values of the first sheet of an XLSX/XLSM/CSV file (formulas as their saved results), size-limited."""
    path = Path(path)
    ext = path.suffix.lower()
    rows: list[list[str]] = []
    if ext in (".csv", ".tsv", ".txt"):
        raw = path.read_bytes()[: 8 * 1024 * 1024]
        text = raw.decode("utf-8-sig", errors="replace")
        delim = "\t" if ext == ".tsv" else (";" if text.split("\n", 1)[0].count(";") > text.split("\n", 1)[0].count(",")
                                           else ",")
        for row in csv.reader(text.splitlines(), delimiter=delim):
            rows.append([c for c in row[:MAX_IMPORT_COLS]])
            if len(rows) >= MAX_IMPORT_ROWS:
                break
    else:
        import openpyxl

        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)  # never runs macros
        try:
            ws = wb.worksheets[0]
            for row in ws.iter_rows(max_col=MAX_IMPORT_COLS, values_only=True):
                rows.append(["" if v is None else (f"{v:g}" if isinstance(v, float) else str(v)) for v in row])
                if len(rows) >= MAX_IMPORT_ROWS:
                    break
        finally:
            wb.close()
    while rows and not any(str(v).strip() for v in rows[-1]):
        rows.pop()
    if rows:
        width = max(len(r) for r in rows)
        last = max((i for i in range(width) if any(i < len(r) and str(r[i]).strip() for r in rows)), default=0)
        rows = [(r + [""] * width)[: last + 1] for r in rows]
    return rows


# ------------------------------------------------------------------ dialogs
class SplitCellDialog(QDialog):
    def __init__(self, max_rows: int, max_cols: int, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Tách ô"))
        form = QFormLayout(self)
        self.rows, self.cols = QSpinBox(), QSpinBox()
        self.rows.setRange(1, max(1, max_rows))
        self.cols.setRange(1, max(1, max_cols))
        form.addRow(tr("Số hàng:"), self.rows)
        form.addRow(tr("Số cột:"), self.cols)
        note = QLabel(tr("Ô được tách theo lưới của bảng (tối đa {r} hàng × {c} cột cho ô này).", r=max_rows, c=max_cols))
        note.setWordWrap(True)
        note.setObjectName("Muted")
        form.addRow(note)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        form.addRow(bb)


def split_cell(table: QTextTable, row: int, col: int, rows: int, cols: int) -> bool:
    """Split a cell into rows × cols pieces. Cells not wider/taller than that get new grid lines added."""
    cell = table.cellAt(row, col)
    r, c, rs, cs = cell.row(), cell.column(), cell.rowSpan(), cell.columnSpan()
    if rows < 1 or cols < 1 or (rows == 1 and cols == 1 and rs == 1 and cs == 1):
        return False
    if cols > cs:  # add columns to the grid and keep the other rows' cells whole
        extra = cols - cs
        table.insertColumns(c + cs, extra)
        for rr in range(table.rows()):
            if r <= rr < r + rs:
                continue
            other = table.cellAt(rr, c)
            if other.row() == rr:
                table.mergeCells(other.row(), other.column(), other.rowSpan(), other.columnSpan() + extra)
        cs = cols
        table.mergeCells(r, c, rs, cs)
    if rows > rs:
        extra = rows - rs
        table.insertRows(r + rs, extra)
        for cc in range(table.columns()):
            if c <= cc < c + cs:
                continue
            other = table.cellAt(r, cc)
            if other.column() == cc:
                table.mergeCells(other.row(), other.column(), other.rowSpan() + extra, other.columnSpan())
        rs = rows
        table.mergeCells(r, c, rs, cs)
    # now the cell spans at least rows × cols grid units: split, then merge back into equal pieces
    table.splitCell(r, c, 1, 1)
    hr, wc = rs // rows, cs // cols
    for i in range(rows):
        for j in range(cols):
            nr = hr if i < rows - 1 else rs - hr * (rows - 1)
            nc = wc if j < cols - 1 else cs - wc * (cols - 1)
            if nr > 1 or nc > 1:
                table.mergeCells(r + i * hr, c + j * wc, nr, nc)
    return True


class TextToTableDialog(QDialog):
    def __init__(self, text: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Chuyển văn bản thành bảng"))
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(tr("Tách cột tại:")))
        self.group = QButtonGroup(self)
        self.radios = {}
        for key, label in (("tab", tr("Dấu Tab")), ("comma", tr("Dấu phẩy")), ("semicolon", tr("Dấu chấm phẩy")),
                           ("other", tr("Ký tự khác:"))):
            rb = QRadioButton(label)
            self.group.addButton(rb)
            self.radios[key] = rb
            if key == "other":
                row = QHBoxLayout()
                row.addWidget(rb)
                self.other = QLineEdit("|")
                self.other.setMaxLength(3)
                self.other.setFixedWidth(60)
                row.addWidget(self.other)
                row.addStretch(1)
                lay.addLayout(row)
            else:
                lay.addWidget(rb)
        self.radios[guess_separator(text)].setChecked(True)
        self.preview = QLabel()
        self.preview.setObjectName("Muted")
        lay.addWidget(self.preview)
        self.text = text
        for rb in self.radios.values():
            rb.toggled.connect(self._update)
        self.other.textChanged.connect(self._update)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self._update()

    def separator(self) -> str:
        for key, rb in self.radios.items():
            if rb.isChecked():
                return (self.other.text() or "|") if key == "other" else SEPARATORS[key]
        return "\t"

    def _update(self) -> None:
        rows = split_rows(self.text, self.separator())
        cols = max((len(r) for r in rows), default=0)
        self.preview.setText(tr("Bảng {r} hàng × {c} cột", r=len(rows), c=cols))


# ------------------------------------------------------------------ draw table
class TableCanvas(QWidget):
    """Drag the outer box, then draw row/column lines inside it; the eraser removes a line."""

    changed = Signal()

    def __init__(self) -> None:
        super().__init__()
        self.setFixedSize(520, 320)
        self.setCursor(Qt.CursorShape.CrossCursor)
        self.box: QRectF | None = None
        self.rows: list[float] = []  # y fractions 0..1 of horizontal lines
        self.cols: list[float] = []  # x fractions of vertical lines
        self.tool = "pen"
        self._start: QPointF | None = None
        self._now: QPointF | None = None

    def paintEvent(self, _e) -> None:  # noqa: N802 - Qt API
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.fillRect(self.rect(), QColor("#FFFFFF"))
        p.setPen(QPen(QColor("#E3E7EE"), 1, Qt.PenStyle.DotLine))
        for x in range(20, self.width(), 20):
            p.drawLine(x, 0, x, self.height())
        for y in range(20, self.height(), 20):
            p.drawLine(0, y, self.width(), y)
        pen = QPen(QColor("#1F2937"), 1.6)
        p.setPen(pen)
        if self.box is not None:
            p.drawRect(self.box)
            for f in self.rows:
                y = self.box.top() + f * self.box.height()
                p.drawLine(QPointF(self.box.left(), y), QPointF(self.box.right(), y))
            for f in self.cols:
                x = self.box.left() + f * self.box.width()
                p.drawLine(QPointF(x, self.box.top()), QPointF(x, self.box.bottom()))
        if self._start is not None and self._now is not None and self.tool == "pen":
            p.setPen(QPen(QColor("#2F6FED"), 1.4, Qt.PenStyle.DashLine))
            if self.box is None:
                p.drawRect(QRectF(self._start, self._now).normalized())
            else:
                p.drawLine(self._start, self._now)
        p.end()

    def mousePressEvent(self, e) -> None:  # noqa: N802 - Qt API
        if self.tool == "eraser":
            self.erase_at(e.position())
            return
        self._start = self._now = e.position()

    def mouseMoveEvent(self, e) -> None:  # noqa: N802 - Qt API
        if self._start is not None:
            self._now = e.position()
            self.update()

    def mouseReleaseEvent(self, e) -> None:  # noqa: N802 - Qt API
        if self._start is None:
            return
        a, b = self._start, e.position()
        self._start = self._now = None
        self.add_stroke(a, b)

    def add_stroke(self, a: QPointF, b: QPointF) -> None:
        if self.box is None:
            box = QRectF(a, b).normalized()
            if box.width() >= 20 and box.height() >= 12:
                self.box = box
        else:
            dx, dy = abs(b.x() - a.x()), abs(b.y() - a.y())
            mid = QPointF((a.x() + b.x()) / 2, (a.y() + b.y()) / 2)
            if not self.box.contains(mid) or max(dx, dy) < 10:
                self.update()
                return
            if dx >= dy:  # horizontal stroke -> row line
                f = round((mid.y() - self.box.top()) / self.box.height(), 4)
                if 0.03 < f < 0.97 and all(abs(f - o) > 0.03 for o in self.rows):
                    self.rows = sorted(self.rows + [f])
            else:
                f = round((mid.x() - self.box.left()) / self.box.width(), 4)
                if 0.03 < f < 0.97 and all(abs(f - o) > 0.03 for o in self.cols):
                    self.cols = sorted(self.cols + [f])
        self.update()
        self.changed.emit()

    def erase_at(self, pt: QPointF) -> bool:
        if self.box is None:
            return False
        best = None
        for kind, lst in (("r", self.rows), ("c", self.cols)):
            for f in lst:
                d = abs(pt.y() - (self.box.top() + f * self.box.height())) if kind == "r" else \
                    abs(pt.x() - (self.box.left() + f * self.box.width()))
                if d <= 6 and (best is None or d < best[0]):
                    best = (d, kind, f)
        if best is None:
            # the outer box itself: erase everything
            if self.box.adjusted(-6, -6, 6, 6).contains(pt) and not self.box.adjusted(6, 6, -6, -6).contains(pt):
                self.clear()
                return True
            return False
        (self.rows if best[1] == "r" else self.cols).remove(best[2])
        self.update()
        self.changed.emit()
        return True

    def clear(self) -> None:
        self.box = None
        self.rows, self.cols = [], []
        self.update()
        self.changed.emit()

    def grid(self) -> tuple[int, list[float]]:
        """(number of rows, relative column widths)."""
        edges = [0.0] + self.cols + [1.0]
        return len(self.rows) + 1, [edges[i + 1] - edges[i] for i in range(len(edges) - 1)]


class DrawTableDialog(QDialog):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Vẽ bảng"))
        lay = QVBoxLayout(self)
        bar = QHBoxLayout()
        self.canvas = TableCanvas()
        self.pen_btn = QToolButton()
        self.pen_btn.setText("✏ " + tr("Bút vẽ bảng"))
        self.eraser_btn = QToolButton()
        self.eraser_btn.setText("⌫ " + tr("Tẩy"))
        group = QButtonGroup(self)
        for b, tool in ((self.pen_btn, "pen"), (self.eraser_btn, "eraser")):
            b.setCheckable(True)
            b.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextOnly)
            group.addButton(b)
            b.clicked.connect(lambda _c=False, t=tool: self.set_tool(t))
            bar.addWidget(b)
        self.pen_btn.setChecked(True)
        clear = QPushButton(tr("Xóa hết"))
        clear.clicked.connect(self.canvas.clear)
        bar.addWidget(clear)
        bar.addStretch(1)
        lay.addLayout(bar)
        lay.addWidget(self.canvas, 0, Qt.AlignmentFlag.AlignHCenter)
        self.info = QLabel()
        self.info.setObjectName("Muted")
        self.info.setWordWrap(True)
        lay.addWidget(self.info)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        self.ok = bb.button(QDialogButtonBox.StandardButton.Ok)
        self.ok.setText(tr("Chèn"))
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self.canvas.changed.connect(self._update)
        self._update()

    def set_tool(self, tool: str) -> None:
        self.canvas.tool = tool
        self.canvas.setCursor(Qt.CursorShape.PointingHandCursor if tool == "eraser" else Qt.CursorShape.CrossCursor)

    def _update(self) -> None:
        if self.canvas.box is None:
            self.info.setText(tr("Kéo chuột để vẽ khung bảng, rồi kẻ đường ngang (hàng) và đường dọc (cột) bên trong. "
                                 "Dùng Tẩy để xóa một đường."))
            self.ok.setEnabled(False)
        else:
            rows, widths = self.canvas.grid()
            self.info.setText(tr("Bảng {r} hàng × {c} cột. Độ rộng cột theo vị trí các đường dọc bạn kẻ.",
                                 r=rows, c=len(widths)))
            self.ok.setEnabled(True)
