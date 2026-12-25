"""Dialogs used by the MiniWriter ribbon."""
from __future__ import annotations

import datetime as _dt

from PySide6.QtCore import QLocale, Qt, Signal
from PySide6.QtGui import QFont, QTextBlockFormat
from PySide6.QtWidgets import (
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
    QListWidget,
    QPlainTextEdit,
    QPushButton,
    QRadioButton,
    QTextBrowser,
    QToolButton,
    QVBoxLayout,
    QWidget,
    QWidgetAction,
)

from minioffice.i18n import language, tr
from minioffice.modules.writer.docx_session import PAPER_SIZES_MM, PageSetup

PX_PER_CM = 96 / 2.54
PX_PER_PT = 96 / 72


def _buttons(dlg: QDialog) -> QDialogButtonBox:
    bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
    bb.accepted.connect(dlg.accept)
    bb.rejected.connect(dlg.reject)
    return bb


def _spin(lo: float, hi: float, value: float, suffix: str, step: float = 0.1, decimals: int = 2) -> QDoubleSpinBox:
    s = QDoubleSpinBox()
    s.setRange(lo, hi)
    s.setDecimals(decimals)
    s.setSingleStep(step)
    s.setValue(value)
    s.setSuffix(suffix)
    return s


# ------------------------------------------------------------------ paragraph
LINE_SPACINGS = (100, 115, 150, 200, 250, 300)


class ParagraphDialog(QDialog):
    def __init__(self, bf: QTextBlockFormat, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Đoạn văn"))
        form = QFormLayout(self)
        self.align = QComboBox()
        for text, flag in ((tr("Trái"), Qt.AlignmentFlag.AlignLeft), (tr("Giữa"), Qt.AlignmentFlag.AlignHCenter),
                           (tr("Phải"), Qt.AlignmentFlag.AlignRight), (tr("Đều hai bên"), Qt.AlignmentFlag.AlignJustify)):
            self.align.addItem(text, flag)
        al = bf.alignment()
        for i in range(self.align.count()):
            if al & self.align.itemData(i):
                self.align.setCurrentIndex(i)
        form.addRow(tr("Căn lề:"), self.align)
        self.left = _spin(0, 30, bf.leftMargin() / PX_PER_CM, " cm")
        self.right = _spin(0, 30, bf.rightMargin() / PX_PER_CM, " cm")
        self.first = _spin(-10, 10, bf.textIndent() / PX_PER_CM, " cm")
        form.addRow(tr("Thụt lề trái:"), self.left)
        form.addRow(tr("Thụt lề phải:"), self.right)
        form.addRow(tr("Thụt dòng đầu (âm = treo):"), self.first)
        self.before = _spin(0, 200, bf.topMargin() / PX_PER_PT, " pt", 1, 1)
        self.after = _spin(0, 200, bf.bottomMargin() / PX_PER_PT, " pt", 1, 1)
        form.addRow(tr("Khoảng cách trước:"), self.before)
        form.addRow(tr("Khoảng cách sau:"), self.after)
        self.line = QComboBox()
        self.line.addItem(tr("Đơn (1,0)"), 100)
        for v in LINE_SPACINGS[1:]:
            self.line.addItem(f"{v / 100:.2f}".rstrip("0").rstrip("."), v)
        lh = bf.lineHeight() if bf.lineHeightType() == QTextBlockFormat.LineHeightTypes.ProportionalHeight.value else 100
        idx = self.line.findData(int(round(lh)))
        if idx < 0:
            self.line.addItem(f"{lh / 100:g}", int(round(lh)))
            idx = self.line.count() - 1
        self.line.setCurrentIndex(idx)
        form.addRow(tr("Giãn dòng:"), self.line)
        form.addRow(_buttons(self))

    def apply_to(self, bf: QTextBlockFormat) -> QTextBlockFormat:
        bf.setAlignment(self.align.currentData())
        bf.setLeftMargin(self.left.value() * PX_PER_CM)
        bf.setRightMargin(self.right.value() * PX_PER_CM)
        bf.setTextIndent(self.first.value() * PX_PER_CM)
        bf.setTopMargin(self.before.value() * PX_PER_PT)
        bf.setBottomMargin(self.after.value() * PX_PER_PT)
        bf.setLineHeight(float(self.line.currentData()), QTextBlockFormat.LineHeightTypes.ProportionalHeight.value)
        return bf


# ---------------------------------------------------------------- page setup
MARGIN_PRESETS = {  # name -> (top, bottom, left, right) in mm
    "normal": (25.4, 25.4, 25.4, 25.4),
    "narrow": (12.7, 12.7, 12.7, 12.7),
    "moderate": (25.4, 25.4, 19.1, 19.1),
    "wide": (25.4, 25.4, 50.8, 50.8),
    "vn_admin": (20.0, 20.0, 30.0, 15.0),
}


def margin_preset_label(key: str) -> str:
    return {
        "normal": tr("Thường (2,54 cm)"),
        "narrow": tr("Hẹp (1,27 cm)"),
        "moderate": tr("Vừa (trái/phải 1,91 cm)"),
        "wide": tr("Rộng (trái/phải 5,08 cm)"),
        "vn_admin": tr("Văn bản hành chính VN (trên/dưới 2, trái 3, phải 1,5 cm)"),
    }[key]


class PageSetupDialog(QDialog):
    def __init__(self, page: PageSetup, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Thiết lập trang"))
        lay = QVBoxLayout(self)
        size_box = QGroupBox(tr("Khổ giấy"))
        sf = QFormLayout(size_box)
        self.paper = QComboBox()
        for name in PAPER_SIZES_MM:
            w, h = PAPER_SIZES_MM[name]
            self.paper.addItem(f"{name} ({w:g} × {h:g} mm)", name)
        self.paper.addItem(tr("Tùy chỉnh"), "")
        self.width = _spin(50, 1000, page.width_mm, " mm", 1, 1)
        self.height = _spin(50, 1000, page.height_mm, " mm", 1, 1)
        idx = self.paper.findData(page.paper_name())
        self.paper.setCurrentIndex(idx if idx >= 0 else self.paper.count() - 1)
        sf.addRow(tr("Khổ:"), self.paper)
        sf.addRow(tr("Rộng:"), self.width)
        sf.addRow(tr("Cao:"), self.height)
        orient = QHBoxLayout()
        self.portrait = QRadioButton(tr("Dọc"))
        self.landscape = QRadioButton(tr("Ngang"))
        (self.landscape if page.landscape else self.portrait).setChecked(True)
        orient.addWidget(self.portrait)
        orient.addWidget(self.landscape)
        sf.addRow(tr("Hướng:"), orient)
        lay.addWidget(size_box)
        m_box = QGroupBox(tr("Lề"))
        mf = QFormLayout(m_box)
        self.top = _spin(0, 100, page.top_mm / 10, " cm")
        self.bottom = _spin(0, 100, page.bottom_mm / 10, " cm")
        self.left = _spin(0, 100, page.left_mm / 10, " cm")
        self.right = _spin(0, 100, page.right_mm / 10, " cm")
        mf.addRow(tr("Trên:"), self.top)
        mf.addRow(tr("Dưới:"), self.bottom)
        mf.addRow(tr("Trái:"), self.left)
        mf.addRow(tr("Phải:"), self.right)
        lay.addWidget(m_box)
        lay.addWidget(_buttons(self))
        self.paper.activated.connect(self._paper_changed)
        self.portrait.toggled.connect(self._orientation_changed)

    def _paper_changed(self) -> None:
        name = self.paper.currentData()
        if name:
            w, h = PAPER_SIZES_MM[name]
            if self.landscape.isChecked():
                w, h = h, w
            self.width.setValue(w)
            self.height.setValue(h)

    def _orientation_changed(self) -> None:
        w, h = self.width.value(), self.height.value()
        if (self.landscape.isChecked() and w < h) or (self.portrait.isChecked() and w > h):
            self.width.setValue(h)
            self.height.setValue(w)

    def apply_to(self, page: PageSetup) -> None:
        page.width_mm, page.height_mm = self.width.value(), self.height.value()
        page.top_mm, page.bottom_mm = self.top.value() * 10, self.bottom.value() * 10
        page.left_mm, page.right_mm = self.left.value() * 10, self.right.value() * 10
        page.changed = True


PAGE_NUMBER_PLACES = (
    (tr("Không đánh số"), "none"),
    (tr("Đầu trang, trái"), "header-left"),
    (tr("Đầu trang, giữa"), "header-center"),
    (tr("Đầu trang, phải"), "header-right"),
    (tr("Chân trang, trái"), "footer-left"),
    (tr("Chân trang, giữa"), "footer-center"),
    (tr("Chân trang, phải"), "footer-right"),
)


class HeaderFooterDialog(QDialog):
    def __init__(self, page: PageSetup, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Đầu trang và chân trang"))
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(tr("Đầu trang (mỗi dòng một đoạn):")))
        self.header = QPlainTextEdit(page.header_text)
        self.header.setFixedHeight(70)
        lay.addWidget(self.header)
        lay.addWidget(QLabel(tr("Chân trang:")))
        self.footer = QPlainTextEdit(page.footer_text)
        self.footer.setFixedHeight(70)
        lay.addWidget(self.footer)
        row = QHBoxLayout()
        row.addWidget(QLabel(tr("Số trang:")))
        self.numbers = QComboBox()
        for text, key in PAGE_NUMBER_PLACES:
            self.numbers.addItem(text, key)
        place = page.page_number_place()
        self.numbers.setCurrentIndex(max(0, self.numbers.findData(f"{place[0]}-{place[1]}" if place else "none")))
        row.addWidget(self.numbers, 1)
        self.number_format = QComboBox()
        self.number_format.addItem(tr("1, 2, 3"), "plain")
        self.number_format.addItem(tr("Trang 1 / N"), "of")
        self.number_format.setCurrentIndex(max(0, self.number_format.findData(page.page_number_format)))
        row.addWidget(self.number_format)
        lay.addLayout(row)
        note = QLabel(tr("Đầu/chân trang hiển thị khi in và xuất PDF, và được lưu vào DOCX."))
        note.setObjectName("Muted")
        note.setWordWrap(True)
        lay.addWidget(note)
        lay.addWidget(_buttons(self))

    def apply_to(self, page: PageSetup) -> None:
        page.header_text = self.header.toPlainText().rstrip()
        page.footer_text = self.footer.toPlainText().rstrip()
        page.page_numbers = self.numbers.currentData()
        page.page_number_format = self.number_format.currentData()
        page.hf_changed = True


# -------------------------------------------------------------------- symbols
SYMBOLS = (
    "©®™°±×÷≈≠≤≥∞√∑∏∫∂∆πΩµαβγδελσφω½¼¾⅓²³‰%€£¥₫$¢§¶•·…–—‘’“”«»‹›"
    "←→↑↓↔⇐⇒⇔↵✓✔✗✘★☆♠♣♥♦☎✉☺☹♪♫⌘⌥⌫☐☑☒▲▼◄►■□●○◆◇"
)


class SymbolDialog(QDialog):
    picked = Signal(str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Chèn ký hiệu"))
        lay = QVBoxLayout(self)
        grid = QGridLayout()
        grid.setSpacing(2)
        f = QFont()
        f.setPointSize(14)
        for i, ch in enumerate(SYMBOLS):
            b = QToolButton()
            b.setText(ch)
            b.setFont(f)
            b.setFixedSize(34, 34)
            b.setToolTip(f"U+{ord(ch):04X}")
            b.clicked.connect(lambda _c=False, ch=ch: self.picked.emit(ch))
            grid.addWidget(b, i // 16, i % 16)
        lay.addLayout(grid)
        row = QHBoxLayout()
        row.addWidget(QLabel(tr("Mã Unicode (hex):")))
        self.code = QLineEdit()
        self.code.setPlaceholderText("2665")
        self.code.setMaxLength(6)
        row.addWidget(self.code)
        ins = QPushButton(tr("Chèn"))
        ins.clicked.connect(self._insert_code)
        row.addWidget(ins)
        lay.addLayout(row)
        close = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        close.rejected.connect(self.reject)
        lay.addWidget(close)

    def _insert_code(self) -> None:
        try:
            cp = int(self.code.text().strip(), 16)
            ch = chr(cp)
        except (ValueError, OverflowError):
            self.code.selectAll()
            return
        if ch.isprintable():
            self.picked.emit(ch)


# --------------------------------------------------------------- date & time
def date_formats(now: _dt.datetime | None = None) -> list[str]:
    now = now or _dt.datetime.now()
    loc = QLocale(QLocale.Language.English if language() == "en" else QLocale.Language.Vietnamese)
    out = [
        now.strftime("%d/%m/%Y"),
        now.strftime("%Y-%m-%d"),
        now.strftime("%d/%m/%Y %H:%M"),
        now.strftime("%H:%M"),
        tr("ngày {d} tháng {m} năm {y}", d=f"{now.day:02d}", m=f"{now.month:02d}", y=now.year),
        loc.toString(now.date(), QLocale.FormatType.LongFormat),
        now.strftime("%m/%d/%Y"),
    ]
    seen, result = set(), []
    for s in out:
        if s not in seen:
            seen.add(s)
            result.append(s)
    return result


class DateTimeDialog(QDialog):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Chèn ngày giờ"))
        lay = QVBoxLayout(self)
        self.list = QListWidget()
        self.list.addItems(date_formats())
        self.list.setCurrentRow(0)
        self.list.itemDoubleClicked.connect(lambda _i: self.accept())
        lay.addWidget(self.list)
        lay.addWidget(_buttons(self))

    def value(self) -> str:
        item = self.list.currentItem()
        return item.text() if item else ""


# -------------------------------------------------------------- word count
class StatsDialog(QDialog):
    def __init__(self, rows: list[tuple[str, str]], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Thống kê văn bản"))
        form = QFormLayout(self)
        for label, value in rows:
            v = QLabel(value)
            v.setAlignment(Qt.AlignmentFlag.AlignRight)
            form.addRow(label, v)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        bb.rejected.connect(self.reject)
        form.addRow(bb)


class CompareDialog(QDialog):
    def __init__(self, title: str, html_body: str, ins: int, dele: int, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(title)
        self.resize(820, 620)
        lay = QVBoxLayout(self)
        summary = QLabel(tr("Thêm {ins} từ, xóa {dele} từ. Xanh gạch chân = có trong văn bản đang mở, "
                            "đỏ gạch ngang = chỉ có trong file so sánh.", ins=ins, dele=dele))
        summary.setWordWrap(True)
        lay.addWidget(summary)
        view = QTextBrowser()
        view.setOpenLinks(False)
        view.setHtml(f"<div style='font-size:11pt; line-height:140%'>{html_body}</div>")
        lay.addWidget(view, 1)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)


# -------------------------------------------------------- table grid picker
class TableGridPicker(QWidget):
    """Hover-to-size grid shown in the Table menu (up to 10 × 8)."""

    chosen = Signal(int, int)

    def __init__(self, parent: QWidget | None = None, rows: int = 8, cols: int = 10) -> None:
        super().__init__(parent)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(6, 6, 6, 6)
        self.label = QLabel(tr("Chọn kích thước bảng"))
        lay.addWidget(self.label)
        grid = QGridLayout()
        grid.setSpacing(2)
        self.cells: list[list[QToolButton]] = []
        for r in range(rows):
            row = []
            for c in range(cols):
                b = QToolButton()
                b.setFixedSize(18, 18)
                b.setCheckable(True)
                b.setAutoRaise(False)
                b.setMouseTracking(True)
                b.installEventFilter(self)
                b.setProperty("rc", (r, c))
                b.clicked.connect(lambda _c=False, r=r, c=c: self.chosen.emit(r + 1, c + 1))
                grid.addWidget(b, r, c)
                row.append(b)
            self.cells.append(row)
        lay.addLayout(grid)

    def eventFilter(self, obj, event) -> bool:
        from PySide6.QtCore import QEvent

        if event.type() == QEvent.Type.Enter and obj.property("rc") is not None:
            r0, c0 = obj.property("rc")
            for r, row in enumerate(self.cells):
                for c, b in enumerate(row):
                    b.setChecked(r <= r0 and c <= c0)
            self.label.setText(tr("Bảng {c} × {r}", c=c0 + 1, r=r0 + 1))
        return False

    def as_action(self, parent: QWidget) -> QWidgetAction:
        act = QWidgetAction(parent)
        act.setDefaultWidget(self)
        return act


__all__ = [
    "CompareDialog", "DateTimeDialog", "HeaderFooterDialog", "LINE_SPACINGS", "MARGIN_PRESETS", "PageSetupDialog",
    "ParagraphDialog", "StatsDialog", "SymbolDialog", "TableGridPicker", "date_formats", "margin_preset_label",
]


class CommentDialog(QDialog):
    """Write or edit the text of a comment."""

    def __init__(self, quote: str, text: str = "", author: str = "", parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Nhận xét"))
        self.resize(420, 260)
        lay = QVBoxLayout(self)
        if quote:
            q = QLabel("“" + (quote[:160] + ("…" if len(quote) > 160 else "")) + "”")
            q.setObjectName("Muted")
            q.setWordWrap(True)
            lay.addWidget(q)
        if author:
            lay.addWidget(QLabel(tr("Người nhận xét: {v}", v=author)))
        self.text = QPlainTextEdit(text)
        self.text.setPlaceholderText(tr("Nhập nhận xét..."))
        lay.addWidget(self.text, 1)
        lay.addWidget(_buttons(self))

    def value(self) -> str:
        return self.text.toPlainText().strip()


class PropertiesDialog(QDialog):
    """Document properties (saved in the DOCX core properties) and statistics."""

    FIELDS = (("title", "Tiêu đề:"), ("author", "Tác giả:"), ("subject", "Chủ đề:"), ("keywords", "Từ khóa:"),
              ("comments", "Ghi chú:"))

    def __init__(self, core: dict, stats: list[tuple[str, str]], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Thuộc tính tài liệu"))
        self.resize(460, 420)
        form = QFormLayout(self)
        labels = {"title": tr("Tiêu đề:"), "author": tr("Tác giả:"), "subject": tr("Chủ đề:"),
                  "keywords": tr("Từ khóa:"), "comments": tr("Ghi chú:")}
        self.edits = {}
        for key, _vi in self.FIELDS:
            e = QLineEdit(core.get(key, ""))
            self.edits[key] = e
            form.addRow(labels[key], e)
        for k, v in stats:
            lab = QLabel(v)
            lab.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            lab.setWordWrap(True)
            form.addRow(k + ":", lab)
        form.addRow(_buttons(self))

    def values(self) -> dict[str, str]:
        return {k: e.text().strip() for k, e in self.edits.items()}


class PluginDialog(QDialog):
    """Plugin manager. MiniOffice has no plugin system yet and never downloads or runs plugins by itself."""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Quản lý tiện ích"))
        self.resize(460, 320)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(tr("Tiện ích đã cài đặt:")))
        self.list = QListWidget()
        item_text = tr("(Chưa có tiện ích nào)")
        self.list.addItem(item_text)
        self.list.item(0).setFlags(Qt.ItemFlag.NoItemFlags)
        lay.addWidget(self.list, 1)
        note = QLabel(tr("MiniOffice chưa có hệ thống tiện ích (plugin). Theo chính sách an toàn, MiniOffice không tự "
                         "tải, cài hay chạy mã bên ngoài. Khi có hệ thống tiện ích, mọi tiện ích sẽ phải được bạn "
                         "cài và bật thủ công."))
        note.setWordWrap(True)
        note.setObjectName("Muted")
        lay.addWidget(note)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        bb.rejected.connect(self.reject)
        bb.accepted.connect(self.accept)
        lay.addWidget(bb)
