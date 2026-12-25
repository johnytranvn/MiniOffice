"""MiniPDF: open, render, search, rotate, merge, split, extract, encrypted & corrupt files."""
from __future__ import annotations

import time

import pymupdf
import pytest
from pypdf import PdfReader

from minioffice.modules.pdf import pdf_io
from minioffice.modules.pdf.pdf_io import PdfError


def test_open_render_search(data_dir):
    pdf = pdf_io.load(data_dir / "multipage.pdf")
    assert pdf.page_count == 10 and not pdf.needs_password
    pix = pdf.render(0, 1.0)
    w, h = pdf.page_size(0)
    assert (pix.width, pix.height) == (round(w), round(h))
    hits = pdf.search("Trang chia het cho ba")
    assert [p for p, _ in hits] == [2, 5, 8]
    assert "MiniPDF trang 4" in pdf.text()


def test_rotate_and_save(work):
    pdf = pdf_io.load(work / "multipage.pdf")
    w, h = pdf.page_size(0)
    pdf.rotate([0, 2], 90)
    assert pdf.page_size(0) == (h, w)
    assert pdf.search("MiniPDF trang 1")  # search still works on rotated pages
    pdf.save(work / "multipage.pdf")  # overwrite the open file (opened from memory)
    doc = pymupdf.open(work / "multipage.pdf")
    assert doc[0].rotation == 90 and doc[1].rotation == 0 and doc[2].rotation == 90


def test_merge(work, tmp_path):
    out = tmp_path / "merged.pdf"
    n = pdf_io.merge_pdfs([work / "multipage.pdf", work / "second.pdf"], out)
    assert n == 13 and len(PdfReader(str(out)).pages) == 13
    assert "File thu hai trang 3" in pymupdf.open(out)[12].get_text()
    with pytest.raises(PdfError):
        pdf_io.merge_pdfs([work / "second.pdf"], out)


def test_split_and_extract(work, tmp_path):
    groups = pdf_io.parse_ranges("1-3, 5, 9-", 10)
    assert groups == [[0, 1, 2], [4], [8, 9]]
    outs = pdf_io.split_pdf(work / "multipage.pdf", groups, tmp_path)
    assert [len(PdfReader(str(o)).pages) for o in outs] == [3, 1, 2]
    each = pdf_io.split_each_page(work / "second.pdf", tmp_path)
    assert len(each) == 3
    pdf_io.extract_pages(work / "multipage.pdf", [9, 0], tmp_path / "x.pdf")
    doc = pymupdf.open(tmp_path / "x.pdf")
    assert "trang 10" in doc[0].get_text() and "trang 1\n" in doc[1].get_text() + "\n"
    for bad in ("0-2", "5-3", "abc", "11", ""):
        with pytest.raises(PdfError):
            pdf_io.parse_ranges(bad, 10)


def test_export_page_image(qapp, work, tmp_path):
    from PySide6.QtGui import QImage

    pdf = pdf_io.load(work / "multipage.pdf")
    out = tmp_path / "p1.png"
    pdf.export_page_image(0, out, dpi=72)
    img = QImage(str(out))
    assert img.width() == round(pdf.page_size(0)[0])


def test_encrypted_pdf(tmp_path):
    doc = pymupdf.open()
    doc.new_page().insert_text((72, 72), "Bi mat")
    p = tmp_path / "locked.pdf"
    doc.save(p, encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="123", owner_pw="456")
    pdf = pdf_io.load(p)
    assert pdf.needs_password
    assert not pdf.authenticate("sai")
    assert pdf.authenticate("123") and "Bi mat" in pdf.text()


def test_corrupt_pdf(data_dir):
    with pytest.raises(PdfError):
        pdf_io.load(data_dir / "corrupt.pdf")


@pytest.mark.slow
def test_large_pdf_performance(large_files):
    t0 = time.perf_counter()
    pdf = pdf_io.load(large_files / "large.pdf")
    open_ms = (time.perf_counter() - t0) * 1000
    t0 = time.perf_counter()
    pdf.render(299, 1.5)
    render_ms = (time.perf_counter() - t0) * 1000
    t0 = time.perf_counter()
    hits = pdf.search("Trang lon 300")
    search_ms = (time.perf_counter() - t0) * 1000
    assert pdf.page_count == 300 and hits and hits[0][0] == 299
    print(f"\nlarge.pdf (300 pages): open {open_ms:.0f}ms, render page {render_ms:.0f}ms, search all {search_ms:.0f}ms")
