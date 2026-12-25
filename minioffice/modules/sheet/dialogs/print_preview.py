"""Print preview: real pages drawn by the same code that prints, with the page settings beside them."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import QSize, Qt
from PySide6.QtGui import QPixmap
from PySide6.QtWidgets import QDialog, QFormLayout, QHBoxLayout, QLabel, QPushButton, QScrollArea, QToolButton, QVBoxLayout, QWidget

from minioffice.i18n import tr
from minioffice.modules.sheet import printing
from minioffice.modules.sheet.dialogs.common import combo
from minioffice.modules.sheet.resources.icons import icon


class PrintPreviewDialog(QDialog):
    FIT = {"none": tr("Cỡ thật (100%)"), "sheet": tr("Vừa một trang"), "width": tr("Vừa chiều rộng"), "height": tr("Vừa chiều cao"), "keep": tr("Tùy chỉnh")}

    def __init__(self, tab: Any) -> None:
        super().__init__(tab)
        self.tab, self.page = tab, 0
        self.setWindowTitle(tr("Xem trước khi in"))
        self.resize(940, 700)
        lay = QHBoxLayout(self)
        side = QWidget()
        side.setFixedWidth(230)
        v = QVBoxLayout(side)
        v.setContentsMargins(0, 0, 8, 0)
        self.print, self.pdf = QPushButton(icon("print"), tr("In...")), QPushButton(icon("pdf"), tr("Xuất PDF"))
        self.print.clicked.connect(lambda: (self.accept(), tab.ctl.file.print()))
        self.pdf.clicked.connect(lambda: (self.accept(), tab.ctl.file.export_pdf()))
        v.addWidget(self.print)
        v.addWidget(self.pdf)
        f = QFormLayout()
        ps = tab.ws.page_setup
        self.what = combo({"sheet": tr("Trang tính đang mở"), "all": tr("Tất cả trang tính")}, "sheet")
        self.orient = combo({"portrait": tr("Dọc"), "landscape": tr("Ngang")}, ps.orientation or "portrait")
        self.paper = combo({k: x[0] for k, x in printing.PAPERS.items()}, int(ps.paperSize or 9))
        m = tab.ws.page_margins
        now = (m.left, m.right, m.top, m.bottom, m.header, m.footer)
        key = next((k for k, x in printing.MARGINS.items() if all(abs(a - b) < 0.01 for a, b in zip(x[1], now))), "custom")
        self.margin = combo({**{k: x[0] for k, x in printing.MARGINS.items()}, "custom": tr("Tùy chỉnh")}, key)
        self.fit = combo(self.FIT, self._fit_now())
        for text, w in ((tr("Nội dung:"), self.what), (tr("Hướng:"), self.orient), (tr("Khổ giấy:"), self.paper), (tr("Lề:"), self.margin), (tr("Tỷ lệ:"), self.fit)):
            f.addRow(text, w)
        v.addLayout(f)
        setup = QPushButton(tr("Thiết lập trang..."))
        setup.clicked.connect(lambda: (tab.ctl.page.dialog(), self.reload()))
        v.addWidget(setup)
        v.addStretch(1)
        close = QPushButton(tr("Đóng"))
        close.clicked.connect(self.reject)
        v.addWidget(close)
        for w in (self.orient, self.paper, self.margin, self.fit, setup):
            w.setEnabled(not tab.read_only)
        lay.addWidget(side)
        right = QVBoxLayout()
        self.image = QLabel()
        self.image.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.area = QScrollArea()
        self.area.setObjectName("PreviewArea")
        self.area.setWidgetResizable(True)
        self.area.setWidget(self.image)
        right.addWidget(self.area, 1)
        nav = QHBoxLayout()
        self.label = QLabel()
        for name, d in (("prev", -1), ("next", 1)):
            b = QToolButton()
            b.setIcon(icon(name))
            b.setIconSize(QSize(16, 16))
            b.setAutoRaise(True)
            b.setToolTip(tr("Trang trước") if d < 0 else tr("Trang sau"))
            b.clicked.connect(lambda _c=False, d=d: self.go(self.page + d))
            nav.addWidget(b) if d > 0 else (nav.addStretch(1), nav.addWidget(b), nav.addWidget(self.label))
        nav.addStretch(1)
        right.addLayout(nav)
        lay.addLayout(right, 1)
        ctl = tab.ctl.page
        self.what.currentIndexChanged.connect(self.reload)
        self.orient.currentIndexChanged.connect(lambda _i: (ctl.orientation(self.orient.currentData()), self.reload()))
        self.paper.currentIndexChanged.connect(lambda _i: (ctl.paper(self.paper.currentData()), self.reload()))
        self.margin.currentIndexChanged.connect(lambda _i: (self.margin.currentData() != "custom" and ctl.margins(self.margin.currentData()), self.reload()))
        self.fit.currentIndexChanged.connect(self._set_fit)
        self.reload()

    def _fit_now(self) -> str:
        ps, props = self.tab.ws.page_setup, self.tab.ws.sheet_properties.pageSetUpPr
        if props and props.fitToPage:
            w, h = 1 if ps.fitToWidth is None else int(ps.fitToWidth), 1 if ps.fitToHeight is None else int(ps.fitToHeight)
            return {(1, 1): "sheet", (1, 0): "width", (0, 1): "height"}.get((w, h), "keep")
        return "none" if int(ps.scale or 100) == 100 else "keep"

    def _set_fit(self, _i: int) -> None:
        ctl = self.tab.ctl.page
        k = self.fit.currentData()
        if k == "none":
            ctl.scale(100)
        elif k != "keep":
            ctl.fit(*{"sheet": (1, 1), "width": (1, 0), "height": (0, 1)}[k])
        self.reload()

    def reload(self, *_a: Any) -> None:
        self.jobs = printing.jobs(self.tab.doc, self.tab.ctl.file.sheets_to_print(self.what.currentData()))
        self.pages = [(ws, lay, model, p) for ws, lay, model in self.jobs for p in lay.pages]
        self.go(min(self.page, max(0, len(self.pages) - 1)))
        self.print.setEnabled(bool(self.pages))
        self.pdf.setEnabled(bool(self.pages))

    def go(self, i: int) -> None:
        if not self.pages:
            self.image.setText(tr("Trang tính trống, không có gì để in"))
            self.label.setText("0 / 0")
            return
        self.page = max(0, min(len(self.pages) - 1, i))
        ws, lay, model, page = self.pages[self.page]
        k = max(0.3, min(1.4, (self.area.viewport().height() - 24) / lay.paper[1], (self.area.viewport().width() - 24) / lay.paper[0]))
        dpr = self.devicePixelRatioF()
        img = printing.page_image(self.tab.doc, ws, lay, page, k * dpr, model, self.tab.ctl.file._name(), len(self.pages))
        pm = QPixmap.fromImage(img)
        pm.setDevicePixelRatio(dpr)
        self.image.setPixmap(pm)
        self.label.setText(tr("Trang {i} / {n}", i=self.page + 1, n=len(self.pages)))

    def resizeEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().resizeEvent(e)
        self.go(self.page)

    def showEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().showEvent(e)
        self.go(self.page)
