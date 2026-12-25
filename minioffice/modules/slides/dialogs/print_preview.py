"""Print preview: real pages drawn by the same code that prints, with the settings beside them."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import QRectF, QSize, Qt
from PySide6.QtGui import QPainter, QPixmap
from PySide6.QtWidgets import QCheckBox, QDialog, QFormLayout, QHBoxLayout, QLabel, QLineEdit, QPushButton, QScrollArea, QToolButton, QVBoxLayout, QWidget

from minioffice.i18n import tr
from minioffice.modules.sheet.dialogs.common import combo, hint
from minioffice.modules.slides import printing
from minioffice.modules.slides.resources.icons import icon


class PrintPreviewDialog(QDialog):
    def __init__(self, tab: Any) -> None:
        super().__init__(tab)
        self.tab, self.page = tab, 0
        self.pages: printing.Pages | None = None
        self.setWindowTitle(tr("Xem trước khi in"))
        self.resize(940, 700)
        lay = QHBoxLayout(self)
        side = QWidget()
        side.setFixedWidth(240)
        v = QVBoxLayout(side)
        v.setContentsMargins(0, 0, 8, 0)
        self.print, self.pdf = QPushButton(icon("print"), tr("In...")), QPushButton(icon("pdf"), tr("Xuất PDF"))
        self.print.clicked.connect(lambda: (self.accept(), tab.ctl.file.print(*self.values())))
        self.pdf.clicked.connect(lambda: (self.accept(), tab.ctl.file.export_pdf(*self.values())))
        v.addWidget(self.print)
        v.addWidget(self.pdf)
        f = QFormLayout()
        self.what, self.mode = combo(printing.LAYOUTS), combo(printing.COLORS)
        self.range = QLineEdit()
        self.range.setPlaceholderText(tr("Tất cả, hoặc 1-3, 7"))
        self.frame = QCheckBox(tr("Viền quanh slide"))
        f.addRow(tr("Kiểu:"), self.what)
        f.addRow(tr("Màu:"), self.mode)
        f.addRow(tr("Slide:"), self.range)
        f.addRow(self.frame)
        v.addLayout(f)
        self.warn = hint("")
        v.addWidget(self.warn)
        v.addStretch(1)
        close = QPushButton(tr("Đóng"))
        close.clicked.connect(self.reject)
        v.addWidget(close)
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
        nav.addStretch(1)
        for name, d in (("prev", -1), ("next", 1)):
            b = QToolButton()
            b.setIcon(icon(name))
            b.setIconSize(QSize(16, 16))
            b.setAutoRaise(True)
            b.setToolTip(tr("Trang trước") if d < 0 else tr("Trang sau"))
            b.clicked.connect(lambda _c=False, d=d: self.go(self.page + d))
            nav.addWidget(b)
            if d < 0:
                nav.addWidget(self.label)
        nav.addStretch(1)
        right.addLayout(nav)
        lay.addLayout(right, 1)
        self.what.currentIndexChanged.connect(self.reload)
        self.mode.currentIndexChanged.connect(self.reload)
        self.range.textChanged.connect(self.reload)
        self.frame.toggled.connect(self.reload)
        self.reload()

    def values(self) -> tuple[str, str, str, bool]:
        return self.what.currentData(), self.mode.currentData(), self.range.text(), self.frame.isChecked()

    def reload(self, *_a: Any) -> None:
        layout, mode, spec, frame = self.values()
        self.warn.clear()
        try:
            self.pages = printing.Pages(self.tab.doc, self.tab.renderer, layout, printing.indices(self.tab.doc, spec), mode, frame)
        except ValueError as exc:
            self.pages = None
            self.warn.setText(str(exc))
        ok = self.pages is not None and self.pages.count > 0
        self.print.setEnabled(ok)
        self.pdf.setEnabled(ok)
        self.go(self.page)

    def go(self, i: int) -> None:
        if self.pages is None or not self.pages.count:
            self.image.setText(tr("Không có slide nào để in"))
            self.label.setText("0 / 0")
            return
        self.page = max(0, min(self.pages.count - 1, i))
        r = 1 / self.pages.ratio()       # width / height
        vw, vh = max(200, self.area.viewport().width() - 24), max(200, self.area.viewport().height() - 24)
        w = min(vw, vh * r)
        dpr = self.devicePixelRatioF()
        pm = QPixmap(round(w * dpr), round(w / r * dpr))
        pm.fill(Qt.GlobalColor.white)
        p = QPainter(pm)
        p.setRenderHints(QPainter.RenderHint.Antialiasing | QPainter.RenderHint.SmoothPixmapTransform)
        self.pages.paint(p, self.page, QRectF(pm.rect()))
        p.end()
        pm.setDevicePixelRatio(dpr)
        self.image.setPixmap(pm)
        self.label.setText(tr("Trang {i} / {n}", i=self.page + 1, n=self.pages.count))

    def resizeEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().resizeEvent(e)
        self.go(self.page)

    def showEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().showEvent(e)
        self.go(self.page)
