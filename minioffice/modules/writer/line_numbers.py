"""Line numbers in the left margin (Layout > Line Numbers), on screen, when printing and in DOCX."""
from __future__ import annotations

from dataclasses import dataclass

from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QColor, QFont, QTextCursor, QTextDocument, QTextFormat
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFormLayout,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from minioffice.i18n import tr
from minioffice.modules.writer.columns import PROP_COL_PAD, column_table_at, is_column_table

PROP_NO_LN = QTextFormat.Property.UserProperty + 45   # block: "suppress line numbers" for this paragraph

MODES = ("none", "continuous", "page", "section")
AUTO_DISTANCE_MM = 6.35          # Word's "Auto" distance from text (0.25")


def mode_labels() -> dict[str, str]:
    return {"none": tr("Không"), "continuous": tr("Liên tục"), "page": tr("Bắt đầu lại mỗi trang"),
            "section": tr("Bắt đầu lại mỗi phần")}


@dataclass
class LineNumbering:
    mode: str = "none"
    start: int = 1
    count_by: int = 1
    distance_mm: float = 0.0     # 0 = auto

    @property
    def on(self) -> bool:
        return self.mode != "none"

    def distance_px(self) -> float:
        from minioffice.modules.writer.docx_session import mm_to_px

        return mm_to_px(self.distance_mm if self.distance_mm > 0 else AUTO_DISTANCE_MM)


def get(page) -> LineNumbering:
    return LineNumbering(getattr(page, "ln_mode", "none") or "none", int(getattr(page, "ln_start", 1) or 1),
                         max(1, int(getattr(page, "ln_count_by", 1) or 1)), float(getattr(page, "ln_distance_mm", 0)
                                                                                 or 0))


def put(page, ln: LineNumbering) -> None:
    page.ln_mode, page.ln_start, page.ln_count_by, page.ln_distance_mm = ln.mode, ln.start, ln.count_by, \
        ln.distance_mm
    page.ln_changed = True


def _counted(block, cache: dict) -> tuple[bool, object]:
    """(numbered?, section key) of *block*: text in ordinary tables is not numbered (as in Word)."""
    if block.length() == 1 and block.document().characterAt(block.position()) in ("\ufdd0", "\ufdd1"):
        return False, None                           # start / end of a table frame, not a line of text
    if block.length() == 1 and block.position() > 0 and block.document().characterAt(block.position() - 1) == "\ufdd1":
        return False, None                           # the empty paragraph Qt keeps right after a table
    cur = QTextCursor(block)
    table = cur.currentTable()
    if table is not None and not is_column_table(table):
        return False, None
    bf = block.blockFormat()
    if bf.property(PROP_NO_LN) or bf.property(PROP_COL_PAD):
        return False, None
    col = column_table_at(cur)
    if col is not None:
        cell = col.cellAt(block.position())
        if not cell.isValid() or not (cell.firstPosition() <= block.position() <= cell.lastPosition()):
            return False, None                       # the table's own frame characters
    return True, (col.firstPosition() if col is not None else None)


def marks(doc: QTextDocument, ln: LineNumbering, page_h: float, z: float = 1.0) -> list[tuple]:
    """[(page index, x of the number's right edge, line top, line height, number)] in layout coordinates.
    Only the lines that get a visible number (every *count_by*-th) are listed."""
    if not ln.on:
        return []
    out = []
    lay = doc.documentLayout()
    number = ln.start - 1
    last_page = None
    last_section = object()
    dist = ln.distance_px() * z
    block = doc.begin()
    cache: dict = {}
    first_x: dict = {}
    while block.isValid():
        ok, section = _counted(block, cache)
        if ok and block.isVisible():
            if ln.mode == "section" and section != last_section:
                number = ln.start - 1
            last_section = section
            tl = block.layout()
            if section is not None:
                first_x.setdefault(section, lay.blockBoundingRect(block).left())
            bf = block.blockFormat()
            rect = lay.blockBoundingRect(block)          # document coordinates (also inside table cells)
            oy = rect.top() - tl.boundingRect().top()
            base_x = rect.left()                         # left edge of the text column (page or column)
            gap = dist
            if section is not None and base_x > first_x.get(section, base_x) + 1:
                gap = min(dist, 4 * z)                   # next columns: the number sits in the column gap
            for i in range(tl.lineCount()):
                line = tl.lineAt(i)
                top = oy + line.y()
                page = int((top + 0.5) // page_h) if page_h > 0 else 0
                if ln.mode == "page" and page != last_page:
                    number = ln.start - 1
                last_page = page
                number += 1
                if number % ln.count_by == 0:
                    out.append((page, base_x - gap, top, line.height(), number))
        block = block.next()
    return out


def draw(painter, items, font: QFont, offset_x: float = 0.0, offset_y: float = 0.0,
         color: str = "#5A5A5A", page: int | None = None) -> None:
    painter.save()
    painter.setFont(font)
    painter.setPen(QColor(color))
    for pg, x, top, h, n in items:
        if page is not None and pg != page:
            continue
        rect = QRectF(offset_x + x - 60, offset_y + top, 60, h)
        painter.drawText(rect, int(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter), str(n))
    painter.restore()


class LineNumbersDialog(QDialog):
    """Line numbering options: start at, from text, count by, numbering."""

    def __init__(self, ln: LineNumbering, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Đánh số dòng"))
        lay = QVBoxLayout(self)
        self.enabled = QCheckBox(tr("Thêm số dòng"))
        self.enabled.setChecked(ln.on)
        lay.addWidget(self.enabled)
        form = QFormLayout()
        self.start = QSpinBox()
        self.start.setRange(1, 32767)
        self.start.setValue(ln.start)
        form.addRow(tr("Bắt đầu từ:"), self.start)
        self.distance = QDoubleSpinBox()
        self.distance.setRange(0, 50)
        self.distance.setDecimals(2)
        self.distance.setSingleStep(0.1)
        self.distance.setSuffix(" cm")
        self.distance.setSpecialValueText(tr("Tự động"))
        self.distance.setValue(ln.distance_mm / 10)
        form.addRow(tr("Cách chữ:"), self.distance)
        self.count = QSpinBox()
        self.count.setRange(1, 100)
        self.count.setValue(ln.count_by)
        form.addRow(tr("Đếm cách:"), self.count)
        self.mode = QComboBox()
        for key in MODES[1:]:
            self.mode.addItem(mode_labels()[key], key)
        self.mode.setCurrentIndex(max(0, self.mode.findData(ln.mode if ln.on else "continuous")))
        form.addRow(tr("Đánh số:"), self.mode)
        lay.addLayout(form)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def value(self) -> LineNumbering:
        mode = self.mode.currentData() if self.enabled.isChecked() else "none"
        return LineNumbering(mode, self.start.value(), self.count.value(), self.distance.value() * 10)
