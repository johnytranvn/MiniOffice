"""Dialogs about slides: choosing slides, footers, exporting pictures, settings of the window."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import QSize
from PySide6.QtGui import QIcon, QPixmap
from PySide6.QtWidgets import QCheckBox, QDialog, QDoubleSpinBox, QFormLayout, QHBoxLayout, QLineEdit, QListWidget, QListWidgetItem, QPushButton, QRadioButton, QSpinBox, QVBoxLayout

from minioffice.i18n import tr
from minioffice.modules.sheet.dialogs.common import buttons, combo, hint
from minioffice.modules.slides.render import SlideRenderer, placeholder
from minioffice.modules.writer.dialogs import date_formats


class PickSlidesDialog(QDialog):
    """Thumbnails of a presentation to choose from."""

    def __init__(self, doc: Any, title: str, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(title)
        self.resize(760, 520)
        lay = QVBoxLayout(self)
        self.list = QListWidget()
        self.list.setViewMode(QListWidget.ViewMode.IconMode)
        self.list.setMovement(QListWidget.Movement.Static)
        self.list.setResizeMode(QListWidget.ResizeMode.Adjust)
        self.list.setSelectionMode(QListWidget.SelectionMode.MultiSelection)
        self.list.setIconSize(QSize(208, 156))
        self.list.setGridSize(QSize(224, 186))
        r = SlideRenderer(doc.prs)
        for i, s in enumerate(doc.slides):
            it = QListWidgetItem(QIcon(QPixmap.fromImage(r.render_image(s, 208))), f"{i + 1}. {doc.slide_title(s)}"[:34])
            self.list.addItem(it)
        lay.addWidget(self.list, 1)
        row = QHBoxLayout()
        every = QPushButton(tr("Chọn tất cả"))
        every.setAutoDefault(False)
        every.clicked.connect(self.list.selectAll)
        row.addWidget(every)
        row.addWidget(buttons(self, tr("Chèn")), 1)
        lay.addLayout(row)

    def chosen(self) -> list[int]:
        return sorted(self.list.row(i) for i in self.list.selectedItems())


class HeaderFooterDialog(QDialog):
    def __init__(self, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Đầu trang và chân trang"))
        self.setMinimumWidth(420)
        now: dict[str, str] = {}
        s = tab.current_slide()
        for sh in s.shapes if s is not None else ():
            ph = placeholder(sh._element)
            kind = ph.get("type", "obj") if ph is not None else ""
            if kind in ("dt", "ftr", "sldNum"):
                now[kind] = sh.text_frame.text if sh.has_text_frame else ""
                if kind == "dt":
                    now["live"] = "1" if sh._element.xpath(".//a:fld") else ""
        lay = QVBoxLayout(self)
        f = QFormLayout()
        lay.addLayout(f)
        self.date = QCheckBox(tr("Ngày giờ"))
        self.live, self.fixed = QRadioButton(tr("Tự cập nhật")), QRadioButton(tr("Cố định:"))
        self.text = QLineEdit(now.get("dt") or date_formats()[0])
        (self.fixed if "dt" in now and not now.get("live") else self.live).setChecked(True)
        f.addRow(self.date)
        f.addRow("", self.live)
        f.addRow(self.fixed, self.text)
        self.number = QCheckBox(tr("Số slide"))
        f.addRow(self.number)
        self.footer, self.footer_text = QCheckBox(tr("Chân trang:")), QLineEdit(now.get("ftr", ""))
        f.addRow(self.footer, self.footer_text)
        self.skip = QCheckBox(tr("Không hiện trên slide tiêu đề"))
        f.addRow(self.skip)
        for key, b in (("dt", self.date), ("sldNum", self.number), ("ftr", self.footer)):
            b.setChecked(key in now)
        self.footer_text.textEdited.connect(lambda t: self.footer.setChecked(bool(t)))
        self.everywhere = True
        box = buttons(self, tr("Áp dụng cho tất cả"))
        one = box.addButton(tr("Slide đang chọn"), box.ButtonRole.ActionRole)
        one.clicked.connect(self._one)
        lay.addWidget(box)

    def _one(self) -> None:
        self.everywhere = False
        self.accept()

    def values(self) -> dict[str, Any]:
        """Arguments of InsertController.set_footer."""
        live = self.live.isChecked()
        return {"date": (date_formats()[0] if live else self.text.text()) if self.date.isChecked() else None, "live": live, "number": self.number.isChecked(),
                "footer": self.footer_text.text() if self.footer.isChecked() else None, "skip_title": self.skip.isChecked(), "everywhere": self.everywhere}


class ImagesDialog(QDialog):
    def __init__(self, count: int, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Xuất ảnh"))
        f = QFormLayout(self)
        self.what = combo({"all": tr("Tất cả {n} slide", n=count), "current": tr("Slide hiện tại")})
        self.ext = combo({"png": "PNG", "jpg": "JPEG"})
        self.width = QSpinBox()
        self.width.setRange(320, 7680)
        self.width.setSingleStep(160)
        self.width.setValue(1920)
        self.width.setSuffix(" px")
        f.addRow(tr("Xuất:"), self.what)
        f.addRow(tr("Loại ảnh:"), self.ext)
        f.addRow(tr("Chiều rộng:"), self.width)
        f.addRow(buttons(self, tr("Chọn thư mục...")))

    def values(self) -> tuple[str, int, str]:
        return self.ext.currentData(), self.width.value(), self.what.currentData()


class SettingsDialog(QDialog):
    """Settings of this window."""

    def __init__(self, tab: Any) -> None:
        super().__init__(tab)
        self.tab = tab
        self.setWindowTitle(tr("Cài đặt MiniPresentation"))
        f = QFormLayout(self)
        self.author = QLineEdit(tab.author())
        f.addRow(tr("Tên khi bình luận:"), self.author)
        self.boxes: dict[str, QCheckBox] = {}
        for key, text in (("smart", tr("Bám theo mép và tâm của đối tượng khác")), ("snap_grid", tr("Bám theo lưới")), ("ruler", tr("Hiện thước kẻ")), ("comments", tr("Hiện dấu bình luận trên slide"))):
            b = self.boxes[key] = QCheckBox(text)
            b.setChecked(tab.opts[key])
            f.addRow(b)
        self.grid = QDoubleSpinBox()
        self.grid.setRange(0.1, 10)
        self.grid.setSingleStep(0.25)
        self.grid.setSuffix(" cm")
        self.grid.setValue(tab.grid / 96 * 2.54)
        f.addRow(tr("Khoảng cách lưới:"), self.grid)
        self.presenter = QCheckBox(tr("Mở chế độ diễn giả khi trình chiếu"))
        self.presenter.setChecked(tab.ctl.show.presenter)
        f.addRow(self.presenter)
        f.addRow(hint(tr("Các lựa chọn này áp dụng cho cửa sổ đang mở. Giao diện sáng/tối, ngôn ngữ và sao lưu nằm trong Cài đặt chung của MiniOffice.")))
        more = QPushButton(tr("Mở Cài đặt chung..."))
        more.setAutoDefault(False)
        more.clicked.connect(self._general)
        f.addRow(more)
        f.addRow(buttons(self))

    def _general(self) -> None:
        self.reject()
        w = self.tab.window()
        if hasattr(w, "open_settings"):
            w.open_settings()

    def apply(self) -> None:
        self.tab.set_author(self.author.text())
        for key, b in self.boxes.items():
            self.tab.opts[key] = b.isChecked()
        self.tab.grid = self.grid.value() / 2.54 * 96
        self.tab.ctl.show.presenter = self.presenter.isChecked()
        self.tab.options_changed()
