"""Optional module: text recognition with Tesseract, a separate free program (Apache-2.0) that the user installs. Runs offline."""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

import pymupdf

from minioffice.core.paths import temp_dir
from minioffice.modules.pdf import content, engines
from minioffice.modules.pdf.pdf_io import PdfError

from minioffice.i18n import tr

DOWNLOAD = "https://github.com/UB-Mannheim/tesseract/wiki"
LANGUAGES = {"vie": tr("Tiếng Việt"), "eng": tr("Tiếng Anh"), "fra": tr("Tiếng Pháp"), "deu": tr("Tiếng Đức"), "jpn": tr("Tiếng Nhật"), "kor": tr("Tiếng Hàn"),
             "chi_sim": tr("Tiếng Trung")}


def program() -> Path | None:
    own = engines.setting("tesseract_path", "")
    candidates = [Path(own)] if own else []
    if sys.platform == "win32":
        for env in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
            if os.environ.get(env):
                candidates += [Path(os.environ[env]) / "Tesseract-OCR" / "tesseract.exe", Path(os.environ[env]) / "Programs" / "Tesseract-OCR" / "tesseract.exe"]
    found = shutil.which("tesseract")
    if found:
        candidates.append(Path(found))
    return next((c for c in candidates if c.is_file()), None)


def _run(args: list[str], timeout: int) -> subprocess.CompletedProcess:
    return subprocess.run(args, capture_output=True, timeout=timeout, creationflags=0x08000000 if sys.platform == "win32" else 0, check=False)


def languages() -> list[str]:
    exe = program()
    if exe is None:
        return []
    try:
        out = _run([str(exe), "--list-langs"], 20)
    except (OSError, subprocess.TimeoutExpired):
        return []
    return [x.strip() for x in out.stdout.decode("utf-8", "replace").splitlines()[1:] if x.strip() and x.strip() != "osd"]


def is_scan(page: pymupdf.Page) -> bool:
    """A page without letters that shows a picture."""
    return not page.get_text().strip() and bool(page.get_images())


def text_layer(png: bytes, lang: str, dpi: int) -> bytes:
    """A PDF page with only the recognised, invisible letters."""
    exe = program()
    if exe is None:
        raise PdfError(tr("Chưa có Tesseract OCR trên máy. Tải tại: {url}", url=DOWNLOAD))
    work = Path(tempfile.mkdtemp(prefix="ocr_", dir=temp_dir()))
    try:
        (work / "page.png").write_bytes(png)
        try:
            got = _run([str(exe), str(work / "page.png"), str(work / "out"), "-l", lang, "--dpi", str(dpi), "-c", "textonly_pdf=1", "pdf"], 300)
        except subprocess.TimeoutExpired as exc:
            raise PdfError(tr("Nhận dạng chữ quá lâu nên đã dừng")) from exc
        out = work / "out.pdf"
        if got.returncode or not out.exists():
            raise PdfError(tr("Tesseract báo lỗi: {err}", err=got.stderr.decode("utf-8", "replace").strip()[-300:]))
        return out.read_bytes()
    finally:
        shutil.rmtree(work, ignore_errors=True)


def recognise(data: bytes, pages: list[int], lang: str, dpi: int = 300, progress: Any = None) -> dict[int, bytes]:
    """Text layers for pages of a copy of the document; for a worker thread. *progress(done, total)* may raise to stop."""
    out = {}
    with pymupdf.open(stream=data, filetype="pdf") as doc:
        for k, i in enumerate(pages):
            if progress is not None:
                progress(k, len(pages))
            png = doc[i].get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY).tobytes("png")
            out[i] = text_layer(png, lang, dpi)
    return out


def apply(doc: pymupdf.Document, layers: dict[int, bytes]) -> int:
    """Lay the recognised letters over the pages. Returns how many letters there are."""
    n = 0
    for i, data in layers.items():
        with pymupdf.open(stream=data, filetype="pdf") as src:
            letters = len("".join(src[0].get_text().split()))
            if letters:
                page = doc[i]
                content.place(doc, i, src, (page.rect * page.derotation_matrix).normalize(), "ocr")
                n += letters
    return n
