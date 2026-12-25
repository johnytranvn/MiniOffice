"""MiniWriter: DOCX/TXT/HTML/DOC read -> edit -> save -> reopen -> compare."""
from __future__ import annotations

import time
import zipfile

import docx
import pytest
from PySide6.QtGui import QFont, QTextCharFormat, QTextCursor

from minioffice.modules.writer import writer_io
from minioffice.modules.writer.docx_reader import read_docx
from minioffice.modules.writer.docx_writer import write_docx
from minioffice.modules.writer.find_replace import replace_all
from minioffice.office_compatibility.format_detector import DocFormat


def paragraphs(path):
    return [p.text for p in docx.Document(str(path)).paragraphs]


def body_xml(path):
    with zipfile.ZipFile(path) as z:
        return z.read("word/document.xml").decode("utf-8")


def test_read_simple(qapp, data_dir):
    qdoc, session = read_docx(data_dir / "simple.docx")
    text = qdoc.toPlainText()
    assert "Báo cáo công việc tháng 12" in text
    assert "gọn nhẹ" in text and "Khởi động nhanh" in text
    b = qdoc.begin()
    assert b.blockFormat().headingLevel() == 1
    lists = [blk.textList() for blk in _blocks(qdoc) if blk.textList() is not None]
    assert len(lists) == 6


def _blocks(qdoc):
    b = qdoc.begin()
    while b.isValid():
        yield b
        b = b.next()


def _char_format_of(qdoc, word):
    cur = qdoc.find(word)
    assert not cur.isNull(), word
    return cur.charFormat()


def test_formatting_roundtrip(qapp, data_dir, tmp_path):
    qdoc, session = read_docx(data_dir / "simple.docx")
    assert _char_format_of(qdoc, "gọn nhẹ").fontWeight() == QFont.Weight.Bold
    out = tmp_path / "out.docx"
    write_docx(qdoc, session, out)
    d = docx.Document(str(out))
    runs = {r.text: r for p in d.paragraphs for r in p.runs}
    assert runs["gọn nhẹ"].bold is True
    assert runs["ngoại tuyến"].italic is True
    assert str(runs["ngoại tuyến"].font.color.rgb) == "C00000"
    assert runs["ngoại tuyến"].font.size.pt == 14
    styles = [p.style.name for p in d.paragraphs]
    assert styles[0] == "Heading 1"
    assert styles.count("List Bullet") == 3 and styles.count("List Number") == 3
    assert paragraphs(out)[:3] == paragraphs(data_dir / "simple.docx")[:3]


def test_edit_save_reopen(qapp, data_dir, tmp_path):
    qdoc, session = read_docx(data_dir / "simple.docx")
    cur = QTextCursor(qdoc)
    cur.movePosition(QTextCursor.MoveOperation.End)
    cur.insertBlock()
    fmt = QTextCharFormat()
    fmt.setFontWeight(QFont.Weight.Bold)
    cur.insertText("Đoạn mới thêm bởi MiniWriter", fmt)
    out = tmp_path / "edited.docx"
    write_docx(qdoc, session, out)
    q2, _ = read_docx(out)
    assert "Đoạn mới thêm bởi MiniWriter" in q2.toPlainText()
    assert q2.toPlainText().replace("Đoạn mới thêm bởi MiniWriter", "").strip() == qdoc.toPlainText().replace(
        "Đoạn mới thêm bởi MiniWriter", "").strip()
    last = [r for p in docx.Document(str(out)).paragraphs for r in p.runs][-1]
    assert last.text == "Đoạn mới thêm bởi MiniWriter" and last.bold


def test_tables_and_merges(qapp, data_dir, tmp_path):
    qdoc, session = read_docx(data_dir / "table.docx")
    out = tmp_path / "t.docx"
    write_docx(qdoc, session, out)
    d = docx.Document(str(out))
    assert len(d.tables) == 1
    t = d.tables[0]
    assert t.cell(0, 0).text == "Sản phẩm" and t.cell(2, 2).text == "12.000"
    assert t.cell(3, 0)._tc.grid_span == 2 and len(t.rows[3]._tr.tc_lst) == 2  # merge kept
    assert 'w:fill="D9E2F3"' in body_xml(out)  # shading kept
    assert "Đoạn sau bảng." in paragraphs(out)


def test_images_roundtrip(qapp, data_dir, tmp_path):
    qdoc, session = read_docx(data_dir / "images.docx")
    assert len(session.images) == 2
    out = tmp_path / "i.docx"
    write_docx(qdoc, session, out)
    d = docx.Document(str(out))
    assert len(d.inline_shapes) == 2
    src_sizes = [(s.width, s.height) for s in docx.Document(str(data_dir / "images.docx")).inline_shapes]
    assert [(s.width, s.height) for s in d.inline_shapes] == src_sizes


def test_preserves_header_footer_hyperlink_field_equation_sections(qapp, data_dir, tmp_path):
    qdoc, session = read_docx(data_dir / "complex.docx")
    assert session.objects  # field + equation + page break kept as objects
    out = tmp_path / "c.docx"
    write_docx(qdoc, session, out)
    d = docx.Document(str(out))
    assert d.sections[0].header.paragraphs[0].text == "HEADER MiniOffice"
    assert d.sections[0].footer.paragraphs[0].text == "FOOTER trang"
    assert len(d.sections) == 2 and d.sections[1].header.paragraphs[0].text == "HEADER phần 2"
    xml = body_xml(out)
    assert "<w:hyperlink" in xml and "example.com" in xml
    assert 'w:instr=" PAGE "' in xml
    assert "<m:oMath" in xml and "E=mc" in xml
    assert 'w:type="page"' in xml
    rels = zipfile.ZipFile(out).read("word/_rels/document.xml.rels").decode()
    assert "https://www.example.com/" in rels


def test_new_document_with_list_table_image(qapp, tmp_path):
    from PySide6.QtGui import QColor, QImage, QTextListFormat

    data = writer_io.new_document()
    cur = QTextCursor(data.qdoc)
    cur.insertText("Tiêu đề")
    cur.insertBlock()
    lf = QTextListFormat()
    lf.setStyle(QTextListFormat.Style.ListDecimal)
    cur.createList(lf)
    cur.insertText("Một")
    cur.insertBlock()
    cur.insertText("Hai")
    cur.insertBlock()
    cur.currentList().remove(cur.block())
    cur.insertTable(2, 2)
    cur.insertText("ô11")
    img = QImage(50, 40, QImage.Format.Format_RGB32)
    img.fill(QColor("red"))
    from minioffice.modules.writer.docx_session import ImageEntry
    from minioffice.modules.writer.docx_writer import _image_png_bytes
    from PySide6.QtCore import QUrl
    from PySide6.QtGui import QTextDocument, QTextImageFormat

    data.session.images["mo-new:1"] = ImageEntry(_image_png_bytes(img), "x.png", None, 50, 40)
    data.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl("mo-new:1"), img)
    end = QTextCursor(data.qdoc)
    end.movePosition(QTextCursor.MoveOperation.End)
    f = QTextImageFormat()
    f.setName("mo-new:1")
    f.setWidth(50)
    f.setHeight(40)
    end.insertImage(f)
    out = tmp_path / "new.docx"
    writer_io.save(data, out, DocFormat.DOCX)
    d = docx.Document(str(out))
    assert [p.text for p in d.paragraphs][:3] == ["Tiêu đề", "Một", "Hai"]
    assert d.paragraphs[1]._p.pPr.numPr is not None
    assert len(d.tables) == 1 and d.tables[0].cell(0, 0).text == "ô11"
    assert len(d.inline_shapes) == 1


def test_txt_and_html(qapp, data_dir, tmp_path):
    data = writer_io.load(data_dir / "notes.txt", DocFormat.TXT)
    assert "Dòng 2 có dấu tiếng Việt" in data.qdoc.toPlainText()
    out = tmp_path / "o.txt"
    writer_io.save(data, out, DocFormat.TXT)
    assert out.read_text(encoding="utf-8").splitlines()[:2] == ["Dòng 1", "Dòng 2 có dấu tiếng Việt"]
    qdoc, session = read_docx(data_dir / "simple.docx")
    html = tmp_path / "o.html"
    writer_io.save(writer_io.WriterData(qdoc, session), html, DocFormat.HTML)
    back = writer_io.load(html, DocFormat.HTML)
    assert "Khởi động nhanh" in back.qdoc.toPlainText()


def test_export_pdf(qapp, data_dir, tmp_path):
    import pymupdf

    qdoc, _ = read_docx(data_dir / "images.docx")
    out = tmp_path / "w.pdf"
    writer_io.export_pdf(qdoc, out)
    doc = pymupdf.open(out)
    assert doc.page_count >= 1
    assert "Tài liệu có hình ảnh" in doc[0].get_text()
    assert doc[0].get_images()  # pictures are in the PDF


def test_find_replace(qapp, data_dir):
    qdoc, _ = read_docx(data_dir / "simple.docx")
    n = replace_all(qdoc, "MiniOffice", "MO")
    assert n == 1 and "MO là bộ ứng dụng" in qdoc.toPlainText()
    qdoc.undo()
    assert "MiniOffice là" in qdoc.toPlainText()


def test_doc_and_rtf_via_libreoffice(qapp, has_lo, data_dir, tmp_path):
    if not has_lo:
        pytest.skip("LibreOffice not installed")
    from minioffice.office_compatibility import document_exporter as dx
    from minioffice.office_compatibility.document_importer import import_document

    imp = import_document(data_dir / "simple.doc")
    assert "Báo cáo công việc" in imp.payload.qdoc.toPlainText()
    out = tmp_path / "re.doc"
    dx.export("writer", imp.payload, out, DocFormat.DOC)
    back = import_document(out)
    assert "Khởi động nhanh" in back.payload.qdoc.toPlainText()
    rtf = tmp_path / "re.rtf"
    dx.export("writer", imp.payload, rtf, DocFormat.RTF)
    assert rtf.read_bytes().startswith(b"{\\rtf")


def test_safe_save_creates_backup_and_keeps_original_on_error(qapp, work):
    from minioffice.core.database import get_database
    from minioffice.office_compatibility import document_exporter as dx

    target = work / "simple.docx"
    original = target.read_bytes()
    qdoc, session = read_docx(target)
    dx.export("writer", writer_io.WriterData(qdoc, session), target, DocFormat.DOCX)
    backups = get_database().list_backups(str(target))
    assert backups and open(backups[0][1], "rb").read() == original

    class Boom:
        qdoc = None

    before = target.read_bytes()
    with pytest.raises(Exception):
        dx.export("writer", Boom(), target, DocFormat.DOCX)
    assert target.read_bytes() == before  # untouched after a failed save
    assert not list(work.glob(".~mo_*"))  # no temp leftovers


@pytest.mark.slow
def test_large_docx_performance(qapp, large_files, tmp_path):
    t0 = time.perf_counter()
    qdoc, session = read_docx(large_files / "large.docx")
    load_s = time.perf_counter() - t0
    assert qdoc.blockCount() >= 3000
    t0 = time.perf_counter()
    write_docx(qdoc, session, tmp_path / "big.docx")
    save_s = time.perf_counter() - t0
    print(f"\nlarge.docx (3000+ paragraphs): load {load_s:.2f}s, save {save_s:.2f}s")
    assert load_s < 30 and save_s < 30
