"""Converting to and from PDF, combining files, OCR and scanning. New documents open in a tab of their own."""
from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

import pymupdf
from PySide6.QtGui import QGuiApplication, QImage
from PySide6.QtWidgets import QFileDialog

from minioffice.i18n import tr
from minioffice.modules.pdf import convert_in, convert_out, engines, ocr, pages, pdf_io, tasks, textbox
from minioffice.modules.pdf.controllers.base import Controller
from minioffice.modules.pdf.controllers.edit_controller import png_of
from minioffice.modules.pdf.pdf_io import PdfError


class ConvertController(Controller):
    # -------------------------------------------------------- from PDF
    def to(self, ext: str) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import RangeDialog

        if not self.tab.allowed("copy"):
            return
        pattern, title, _fn = convert_out.ENGINES[ext]
        dlg = RangeDialog(tr("PDF sang {name}", name=title), self.doc.page_count, list(range(self.doc.page_count)), self.tab, tr("Mở tệp sau khi xong"))
        if not self.tab.run(dlg):
            return
        p = self.ask_save(tr("Lưu thành"), self.start("." + ext), pattern, ext)
        if p is not None and self.write(ext, dlg.pages(), p) is not None and dlg.option.isChecked():
            self.hub.file.open_path(str(p))

    def write(self, ext: str, which: list[int], path: Path) -> dict[str, int] | None:
        data = self.tab.pdf.snapshot()
        made = self.work(tr("Đang chuyển sang {name}", name=convert_out.ENGINES[ext][1]), lambda pr: convert_out.run(data, ext, which, path, pr))
        if made is not None:
            self.say(tr("Đã tạo {path}", path=path))
        return made

    def to_images(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import ImagesDialog

        if not self.tab.allowed("copy"):
            return
        dlg = ImagesDialog(self.doc.page_count, self.hub.page.chosen(), self.tab)
        if self.tab.run(dlg):
            folder = QFileDialog.getExistingDirectory(self.tab, tr("Chọn thư mục để lưu ảnh"), self.folder())
            if folder:
                got = self.write_images(dlg.pages(), Path(folder), *dlg.values())
                if got:
                    self.say(tr("Đã xuất {n} ảnh vào {folder}", n=len(got), folder=folder))

    def write_images(self, which: list[int], folder: Path, ext: str = "png", dpi: int = 150) -> list[Path] | None:
        data, stem = self.tab.pdf.snapshot(), self.name()

        def work(progress: Any) -> list[Path]:
            with pymupdf.open(stream=data, filetype="pdf") as doc:
                return convert_out.to_images(doc, which, folder, stem, ext, dpi, progress)
        return self.work(tr("Đang xuất ảnh"), work)

    # ---------------------------------------------------------- to PDF
    def _show(self, data: bytes | None, name: str) -> bool:
        """The new PDF as an unsaved document in a tab of its own."""
        if not data:
            return False
        return self.tab.open_new(pdf_io.from_bytes(data, name + ".pdf"), name)

    def one(self, path: Path) -> bytes | None:
        """Any supported file as PDF."""
        ext = path.suffix.lower()
        try:
            if ext == ".pdf":
                src = self.hub.page.open_source(path)
                if src is None:
                    return None
                with src:
                    return src.tobytes(garbage=3)
            if ext in convert_in.IMAGES:
                raw = path.read_bytes()
                return self.work(tr("Đang đọc {name}", name=path.name), lambda _p: convert_in.images_to_pdf([raw]), False)
            if ext in convert_in.OFFICE:
                return self._office(path)
            raise PdfError(tr("Không chuyển được loại tệp này sang PDF"))
        except Exception as exc:  # noqa: BLE001
            self.problem(path.name, exc)
            return None

    def _office(self, path: Path) -> bytes | None:
        if convert_in.libreoffice_ready() and engines.setting("office_engine", "own") == "libreoffice":
            return self.work(tr("Đang chuyển {name}", name=path.name), lambda _p: convert_in.with_libreoffice(path), False)
        from minioffice.office_compatibility.document_importer import import_document

        got = self.work(tr("Đang đọc {name}", name=path.name), lambda _p: import_document(path), False)
        if got is None:
            return None
        with tasks.Steps(self.tab, tr("Đang chuyển {name}", name=path.name) + "...", False) as step:
            step(0, 0)
            return convert_in.with_minioffice(got)

    def _ask_files(self, title: str, kinds: set[str]) -> list[Path]:
        return [Path(p) for p in QFileDialog.getOpenFileNames(self.tab, title, self.folder(), tr("Tệp hỗ trợ") + f" ({convert_in.pattern(kinds)})")[0]]

    def from_file(self) -> None:
        self.make([p for p in self._ask_files(tr("Chọn tệp"), convert_in.ALL)])

    def from_office(self) -> None:
        self.make(self._ask_files(tr("Chọn tài liệu Office"), convert_in.OFFICE))

    def make(self, files: list[Path]) -> int:
        """A new PDF for each file."""
        n = 0
        for p in files:
            data = self.one(p)
            n += bool(data and self._show(data, p.stem))
        return n

    def from_images(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import FromImagesDialog

        files = self._ask_files(tr("Chọn hình ảnh"), convert_in.IMAGES)
        if files:
            dlg = FromImagesDialog(files, self.tab)
            if self.tab.run(dlg):
                self.make_images(dlg.files(), *dlg.values())

    def make_images(self, files: list[Path], paper: tuple[float, float] | None = None, margin: float = 0) -> bool:
        return self._show(self.work(tr("Đang tạo PDF từ hình ảnh"), lambda _p: convert_in.images_to_pdf([p.read_bytes() for p in files], paper, margin), False), files[0].stem)

    def from_clipboard(self) -> bool:
        data = QGuiApplication.clipboard().mimeData()
        name = tr("Bộ nhớ tạm")
        if data.hasImage():
            im = QImage(QGuiApplication.clipboard().image())
            if not im.isNull():
                return self._show(convert_in.images_to_pdf([png_of(im)]), name)
        if data.hasText() and data.text().strip():
            return self._show(self.text_pdf(data.text()), name)
        self.say(tr("Bộ nhớ tạm không có chữ hoặc hình ảnh"))
        return False

    @staticmethod
    def text_pdf(text: str) -> bytes:
        """Plain text on A4 pages."""
        st = textbox.TextStyle(size=11, pad=0, spacing=1.35)
        (w, h), m = pages.PAPERS["A4"], 56
        lines = textbox.wrap(text, st, w - 2 * m)
        per = int((h - 2 * m) // (st.size * st.spacing))
        doc = pymupdf.open()
        for k in range(0, max(1, len(lines)), per):
            page = doc.new_page(width=w, height=h)
            part = "\n".join("".join(t for t, _f in pieces) for pieces, _w in lines[k:k + per])
            textbox.draw(page, pymupdf.Rect(m, m, w - m + 4, h - m), part, st)
        doc.subset_fonts()
        return doc.tobytes(garbage=3, deflate=True)

    def combine(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import CombineDialog

        dlg = CombineDialog([self.tab.path] if self.tab.path else [], self.tab)
        if self.tab.run(dlg):
            self.combine_files(dlg.files(), dlg.marks.isChecked())

    def combine_files(self, files: list[Path], bookmarks: bool = True) -> bool:
        """All files one after the other in a new PDF; stops at the first one that cannot be read."""
        out = pymupdf.open()
        toc: list[list[Any]] = []
        for p in files:
            data = self.one(p)
            if data is None:
                self.say(tr("Đã dừng ghép vì không đọc được {name}", name=p.name))
                return False
            with pymupdf.open(stream=data, filetype="pdf") as src:
                first = out.page_count
                inner = src.get_toc()
                out.insert_pdf(src)
                if bookmarks:
                    toc.append([1, p.stem, first + 1])
                    toc += [[lv + 1, t, n + first if n > 0 else -1] for lv, t, n in inner]
        if toc:
            out.set_toc(toc)
        ok = self._show(out.tobytes(garbage=3, deflate=True), tr("Tệp ghép"))
        if ok:
            self.say(tr("Đã ghép {n} tệp, {p} trang. Hãy lưu tài liệu mới.", n=len(files), p=out.page_count))
        return ok

    # --------------------------------------------------------- scanner
    def from_scanner(self) -> None:
        if sys.platform != "win32":
            self.tab.info(tr("Quét dùng WIA, chỉ có trên Windows."))
            return
        data = self.work(tr("Đang chờ máy quét"), lambda _p: scan(), False)
        if data:
            self._show(convert_in.images_to_pdf([data]), tr("Bản quét"))

    # ------------------------------------------------------------- OCR
    def ocr(self) -> None:
        from minioffice.modules.pdf.dialogs.page_dialogs import OcrDialog

        if not engines.enabled("ocr"):
            self.tab.info(tr("Phần OCR đang tắt. Bật lại ở thẻ Tiện ích."))
            return
        if ocr.program() is None:
            self.tab.info(tr("Chưa thấy Tesseract OCR trên máy.\n\nTải bản miễn phí tại {url}, khi cài hãy chọn thêm tiếng Việt, rồi thử lại. Nếu đã cài ở chỗ khác, chỉ đường dẫn trong Cài đặt tiện ích.", url=ocr.DOWNLOAD))
            return
        scans = [i for i in range(self.doc.page_count) if ocr.is_scan(self.doc[i])]
        dlg = OcrDialog(self.doc.page_count, scans or self.hub.page.chosen(), ocr.languages(), bool(scans), self.tab)
        if self.tab.may_change("modify") and self.tab.run(dlg):
            n = self.run_ocr(dlg.pages(), dlg.language(), dlg.skip.isChecked())
            if n is not None:
                self.tab.info(tr("Đã nhận dạng {n} ký tự. Giờ bạn có thể tìm và sao chép chữ trong các trang này.", n=n) if n else tr("Không nhận ra chữ nào."))

    def run_ocr(self, which: list[int], lang: str, skip: bool = True) -> int | None:
        if skip:
            which = [i for i in which if not self.doc[i].get_text().strip()]
        if not which:
            return 0
        data = self.tab.pdf.snapshot()
        layers = self.work(tr("Đang nhận dạng chữ"), lambda pr: ocr.recognise(data, which, lang, progress=pr))
        if layers is None:
            return None
        n: list[int] = []
        return n[0] if self.do(tr("Nhận dạng chữ (OCR)"), lambda: n.append(ocr.apply(self.doc, layers)), which) else None


def scan() -> bytes:
    """One page from the scanner through the scan window of Windows (WIA)."""
    import shutil
    import subprocess
    import tempfile

    from minioffice.core.paths import temp_dir

    folder = Path(tempfile.mkdtemp(prefix="scan_", dir=temp_dir()))
    out = folder / "scan.png"
    script = ("$ErrorActionPreference='Stop'; $d = New-Object -ComObject WIA.CommonDialog; $i = $d.ShowAcquireImage(1, 1, 131072, '{B96B3CAF-0728-11D3-9D7B-0000F81EF32E}', $true, $true, $false); "
              "if ($i -ne $null) { $i.SaveFile($env:MO_SCAN) }")
    import os

    try:
        got = subprocess.run(["powershell", "-NoProfile", "-STA", "-Command", script], capture_output=True, timeout=600, creationflags=0x08000000, check=False, env={**os.environ, "MO_SCAN": str(out)})
        if out.exists():
            return out.read_bytes()
        if got.returncode:
            raise PdfError(tr("Không quét được. Kiểm tra máy quét đã bật và đã cài trình điều khiển."))
        return b""
    except subprocess.TimeoutExpired as exc:
        raise PdfError(tr("Máy quét không trả lời")) from exc
    finally:
        shutil.rmtree(folder, ignore_errors=True)
