"""Page tools. They work on the pages chosen among the thumbnails, or on the current page."""
from __future__ import annotations

from pathlib import Path
from typing import Any

import pymupdf
from PySide6.QtWidgets import QFileDialog

from minioffice.core.file_manager import safe_save
from minioffice.i18n import tr
from minioffice.modules.pdf import pages, pdf_io
from minioffice.modules.pdf.controllers.base import Controller
from minioffice.modules.pdf.pdf_io import PdfError

PDF_FILES = "PDF (*.pdf)"


class PageController(Controller):
    def chosen(self) -> list[int]:
        return self.tab.chosen_pages()

    def _go(self, i: int) -> None:
        self.view.go_to(i)
        self.tab.nav.select_pages([i])

    # ------------------------------------------------- insert, delete
    def insert_blank(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import BlankDialog

        if not self.tab.may_change("assemble"):
            return
        r = self.doc[self.pno].rect
        dlg = BlankDialog((r.width, r.height), self.tab)
        if self.tab.run(dlg):
            size, count, before = dlg.values()
            self.add_blank(self.pno + (0 if before else 1), count, size)

    def add_blank(self, at: int, count: int = 1, size: tuple[float, float] | None = None) -> bool:
        ok = self.do(tr("Chèn trang trống"), lambda: pages.insert_blank(self.doc, at, count, size), None, "assemble")
        if ok:
            self._go(at)
        return ok

    def open_source(self, path: Path) -> pymupdf.Document | None:
        """Another PDF to take pages from; asks for its password when it has one."""
        try:
            src = pdf_io.load(path)
        except (PdfError, OSError) as exc:
            self.problem(path.name, exc)
            return None
        if src.needs_password and not self.tab.ask_password(src):
            src.close()
            return None
        if not src.security.allows("assemble") and not src.security.allows("copy"):
            self.tab.info(tr("{name} không cho phép lấy trang ra khỏi tệp.", name=path.name))
            src.close()
            return None
        return src.doc

    def insert_file(self) -> None:
        p = self.ask_open(tr("Chọn PDF"), PDF_FILES) if self.tab.may_change("assemble") else None
        src = self.open_source(p) if p is not None else None
        if src is None:
            return
        from minioffice.modules.pdf.dialogs.page_dialogs import InsertDialog

        dlg = InsertDialog(p.name, src.page_count, self.tab)
        if self.tab.run(dlg):
            which, before = dlg.values()
            self.insert_pages(src, which, self.pno + (0 if before else 1))
        src.close()

    def insert_pages(self, src: pymupdf.Document, which: list[int], at: int) -> bool:
        ok = self.do(tr("Chèn trang từ tệp"), lambda: pages.insert_from(self.doc, src, at, which), None, "assemble")
        if ok:
            self._go(at)
        return ok

    def delete(self) -> None:
        got = self.chosen()
        if len(got) > 1 and not self.tab.ask(tr("Xóa trang"), tr("Xóa {n} trang đã chọn?", n=len(got))):
            return
        self.delete_pages(got)

    def delete_pages(self, which: list[int]) -> bool:
        ok = self.do(tr("Xóa trang"), lambda: pages.delete(self.doc, which), None, "assemble")
        if ok:
            self._go(max(0, min(min(which), self.doc.page_count - 1)))
            self.say(tr("Đã xóa {n} trang. Nhấn Ctrl+Z để lấy lại.", n=len(which)))
        return ok

    def replace(self) -> None:
        p = self.ask_open(tr("Chọn PDF có trang thay thế"), PDF_FILES) if self.tab.may_change("assemble") else None
        src = self.open_source(p) if p is not None else None
        if src is None:
            return
        from minioffice.modules.pdf.dialogs.page_dialogs import InsertDialog

        got = self.chosen()
        dlg = InsertDialog(p.name, src.page_count, self.tab, replacing=got)
        if self.tab.run(dlg):
            which = dlg.values()[0]
            if self.do(tr("Thay trang"), lambda: pages.replace(self.doc, got, src, which), None, "assemble"):
                self._go(min(min(got), self.doc.page_count - 1))
        src.close()

    # ------------------------------------------------ extract and split
    def extract(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import RangeDialog

        if not self.tab.allowed("assemble"):
            return
        dlg = RangeDialog(tr("Trích trang"), self.doc.page_count, self.chosen(), self.tab, tr("Mở tệp mới sau khi lưu"))
        if self.tab.run(dlg):
            p = self.ask_save(tr("Lưu trang trích ra"), self.start("_trich.pdf"), PDF_FILES, "pdf")
            if p is not None and self.write_pages(dlg.pages(), p) and dlg.option.isChecked():
                self.hub.file.open_path(str(p))

    def write_pages(self, which: list[int], path: Path) -> bool:
        data = self.tab.pdf.snapshot()

        def work(_progress: Any) -> None:
            with pymupdf.open(stream=data, filetype="pdf") as doc, pages.extract(doc, which) as part:
                out = part.tobytes(garbage=3, deflate=True)
            safe_save(path, lambda tmp: tmp.write_bytes(out))
        if self.work(tr("Trích trang"), lambda pr: (work(pr), True)[1]) is None:
            return False
        self.say(tr("Đã lưu {n} trang vào {path}", n=len(which), path=path))
        return True

    def split(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import SplitDialog

        if not self.tab.allowed("assemble"):
            return
        dlg = SplitDialog(self.doc.page_count, self.tab)
        if not self.tab.run(dlg):
            return
        folder = QFileDialog.getExistingDirectory(self.tab, tr("Chọn thư mục lưu các file tách"), self.folder())
        if folder:
            made = self.write_split(dlg.groups(), Path(folder))
            if made:
                self.tab.info(tr("Đã tạo {n} tệp trong:\n{folder}", n=len(made), folder=folder))

    def write_split(self, groups: list[list[int]], folder: Path) -> list[Path] | None:
        data, stem = self.tab.pdf.snapshot(), self.name()
        width = len(str(self.doc.page_count))

        def work(progress: Any) -> list[Path]:
            made = []
            with pymupdf.open(stream=data, filetype="pdf") as doc:
                for k, g in enumerate(groups):
                    progress(k, len(groups))
                    tail = f"{g[0] + 1:0{width}d}" + (f"-{g[-1] + 1:0{width}d}" if len(g) > 1 else "")
                    p = folder / f"{stem}_{tail}.pdf"
                    n = 2
                    while p.exists():                       # never over a file that is there
                        p, n = folder / f"{stem}_{tail} ({n}).pdf", n + 1
                    with pages.extract(doc, g) as part:
                        out = part.tobytes(garbage=3, deflate=True)
                    safe_save(p, lambda tmp, out=out: tmp.write_bytes(out), backup=False)
                    made.append(p)
            return made
        return self.work(tr("Tách tệp"), work)

    # --------------------------------------------------------- order
    def rotate(self, degrees: int) -> bool:
        return self.rotate_pages(self.chosen(), degrees)

    def rotate_all(self) -> None:
        self.rotate_pages(list(range(self.doc.page_count)), 90)

    def rotate_pages(self, which: list[int], degrees: int) -> bool:
        return self.do(tr("Xoay trang"), lambda: self.tab.pdf.rotate(which, degrees), which, "assemble")

    def duplicate(self) -> None:
        got = self.chosen()
        made: list[int] = []
        if self.do(tr("Nhân đôi trang"), lambda: made.extend(pages.duplicate(self.doc, got)), None, "assemble"):
            self._go(made[0])

    def shift(self, d: int) -> None:
        """The chosen pages one place forward or back."""
        got = sorted(self.chosen())
        if d < 0 and got[0] == 0 or d > 0 and got[-1] == self.doc.page_count - 1:
            return
        self.move(got, got[0] - 1 if d < 0 else got[-1] + 2)

    def move(self, which: list[int], to: int) -> bool:
        """The pages stand in front of page *to* afterwards."""
        n = self.doc.page_count
        which = sorted(set(which))
        rest = [i for i in range(n) if i not in which]
        at = sum(1 for i in rest if i < to)
        order = rest[:at] + which + rest[at:]
        if order == list(range(n)):
            return False
        ok = self.do(tr("Sắp xếp trang"), lambda: pages.reorder(self.doc, order), None, "assemble")
        if ok:
            self.view.go_to(at)
            self.tab.nav.select_pages(list(range(at, at + len(which))))
        return ok

    def reorder(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import ReorderDialog

        if not self.tab.may_change("assemble"):
            return
        dlg = ReorderDialog(self.tab)
        if self.tab.run(dlg) and dlg.order() != list(range(self.doc.page_count)):
            self.do(tr("Sắp xếp trang"), lambda: pages.reorder(self.doc, dlg.order()), None, "assemble")

    # ------------------------------------------------------- size, crop
    def crop_tool(self) -> None:
        if self.tools.crop:
            self.apply_crop()
        elif self.tab.may_change("modify"):
            self.tools.use("crop")

    def apply_crop(self) -> None:
        if self.tools.crop is None:
            return
        i, r = self.tools.crop
        if self.do(tr("Cắt trang"), lambda: pages.crop(self.doc, [i], rect=r), [i]):
            self.tools.use("select")
            self.say(tr("Đã cắt trang. Phần bị cắt được ẩn đi, không bị xóa khỏi tệp."))

    def crop(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import CropDialog

        if not self.tab.may_change("modify"):
            return
        dlg = CropDialog(self.doc.page_count, self.chosen(), self.tab)
        if self.tab.run(dlg):
            which = dlg.pages()
            if dlg.undo_crop.isChecked():
                self.do(tr("Bỏ cắt trang"), lambda: pages.uncrop(self.doc, which), which)
            else:
                self.do(tr("Cắt trang"), lambda: pages.crop(self.doc, which, margins=dlg.margins()), which)

    def resize(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import ResizeDialog

        if not self.tab.may_change("modify"):
            return
        r = self.doc[self.pno].rect
        dlg = ResizeDialog(self.doc.page_count, self.chosen(), (r.width, r.height), self.tab)
        if self.tab.run(dlg):
            which = dlg.pages()
            self.do(tr("Đổi khổ trang"), lambda: pages.resize(self.doc, which, dlg.size(), dlg.fit.isChecked()), which)

    # ---------------------------------------------------------- layers
    def _layer(self, cls: Any, text: str, fn: Any, tags: set[str]) -> None:
        if not self.tab.may_change("modify"):
            return
        dlg = cls(self.doc.page_count, self.chosen(), self.tab)
        if self.tab.run(dlg):
            which = dlg.pages()

            def work() -> None:
                if dlg.fresh.isChecked():
                    pages.remove_layers(self.doc, which, tags)
                fn(dlg, which)
            self.do(text, work, which)

    def numbers(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import NumbersDialog

        self._layer(NumbersDialog, tr("Đánh số trang"), lambda d, w: pages.add_texts(self.doc, w, d.texts(), d.style(), d.margin(), d.first(), "number", self.name()), {"number"})

    def header_footer(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import HeaderDialog

        self._layer(HeaderDialog, tr("Đầu và chân trang"), lambda d, w: pages.add_texts(self.doc, w, d.texts(), d.style(), d.margin(), d.first(), "header", self.name()), {"header"})

    def watermark(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import WatermarkDialog

        self._layer(WatermarkDialog, tr("Hình mờ"), lambda d, w: pages.watermark(self.doc, w, **d.values()), {"watermark"})

    def background(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import BackgroundDialog

        self._layer(BackgroundDialog, tr("Nền trang"), lambda d, w: pages.background(self.doc, w, **d.values()), {"background"})

    def remove_layers(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import LayersDialog

        dlg = LayersDialog(self.doc.page_count, list(range(self.doc.page_count)), self.tab)
        if not self.tab.may_change("modify") or not self.tab.run(dlg):
            return
        n: list[int] = []
        which = dlg.pages()
        if self.do(tr("Gỡ lớp đã thêm"), lambda: n.append(pages.remove_layers(self.doc, which, dlg.tags())), which):
            self.say(tr("Đã gỡ {n} lớp", n=n[0]) if n[0] else tr("Không có lớp nào do MiniPDF thêm trên các trang này"))
