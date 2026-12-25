"""MiniWriter ribbon tools: page setup, header/footer, TOC, captions, text tools, every button."""
from __future__ import annotations

from pathlib import Path

import docx
import pytest
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QFont, QTextBlockFormat, QTextCharFormat, QTextCursor, QTextFormat

from minioffice.modules.writer import text_tools as tt
from minioffice.modules.writer import writer_io
from minioffice.modules.writer.docx_reader import read_docx
from minioffice.modules.writer.docx_session import PROP_TOC
from minioffice.modules.writer.docx_writer import write_docx
from minioffice.office_compatibility.format_detector import DocFormat


def _doc_with_headings():
    data = writer_io.new_document()
    c = QTextCursor(data.qdoc)
    c.insertText("Giới thiệu")
    for i, (level, title) in enumerate([(1, "Chương 1"), (2, "Mục 1.1"), (1, "Chương 2")]):
        c.insertBlock()
        bf = QTextBlockFormat()
        bf.setHeadingLevel(level)
        if i == 2:
            bf.setPageBreakPolicy(QTextFormat.PageBreakFlag.PageBreak_AlwaysBefore)
        c.setBlockFormat(bf)
        c.insertText(title)
        c.insertBlock(QTextBlockFormat())
        c.insertText("nội dung " * 30)
    return data


def test_page_setup_header_footer_roundtrip(qapp, tmp_path, has_lo):
    data = _doc_with_headings()
    page = data.session.page
    page.width_mm, page.height_mm = 297.0, 210.0  # A4 landscape
    page.top_mm, page.bottom_mm, page.left_mm, page.right_mm = 20, 20, 30, 15
    page.changed = True
    page.color, page.color_changed = "#EEF5FF", True
    page.header_text, page.footer_text, page.page_numbers, page.hf_changed = "Công ty ABC", "Lưu hành nội bộ", "center", True
    out = tmp_path / "page.docx"
    assert write_docx(data.qdoc, data.session, out) == []
    d = docx.Document(str(out))
    sec = d.sections[0]
    assert sec.orientation == 1 and abs(sec.page_width.mm - 297) < 0.5 and abs(sec.left_margin.mm - 30) < 0.5
    assert sec.header.paragraphs[0].text == "Công ty ABC"
    assert "PAGE" in sec.footer._element.xml
    _q, s2 = read_docx(out)
    p2 = s2.page
    assert p2.landscape and abs(p2.right_mm - 15) < 0.5 and p2.color == "#EEF5FF"
    assert p2.header_text == "Công ty ABC" and p2.footer_text == "Lưu hành nội bộ" \
        and p2.page_number_place() == ("footer", "center")
    # the PDF uses the paper size, header, footer and page numbers
    pdf = tmp_path / "page.pdf"
    pages = writer_io.export_pdf(data.qdoc, pdf, page)
    import pymupdf

    with pymupdf.open(pdf) as p:
        assert len(p) == pages == 2
        assert round(p[0].rect.width) == 842 and round(p[0].rect.height) == 595
        text = p[1].get_text()
        assert "Công ty ABC" in text and "Lưu hành nội bộ" in text and "2" in text
    if has_lo:  # the DOCX must also be valid for LibreOffice
        from minioffice.office_compatibility import conversion_manager as cm

        conv = cm.convert(out, "pdf", tmp_path / "lo")
        assert conv.exists() and conv.stat().st_size > 1000


def test_existing_header_kept_when_untouched(qapp, data_dir, tmp_path):
    qdoc, session = read_docx(data_dir / "complex.docx")
    assert session.page.header_text == "HEADER MiniOffice"
    out = tmp_path / "c.docx"
    write_docx(qdoc, session, out)
    d = docx.Document(str(out))
    assert len(d.sections) == 2
    assert d.sections[0].header.paragraphs[0].text == "HEADER MiniOffice"
    assert d.sections[1].header.paragraphs[0].text == "HEADER phần 2"
    assert abs(d.sections[0].page_width.mm - 215.9) < 0.5  # page size untouched


def test_paragraph_shading_and_highlight_removal(qapp, tmp_path):
    data = writer_io.new_document()
    c = QTextCursor(data.qdoc)
    c.insertText("Đoạn tô nền")
    bf = QTextBlockFormat()
    bf.setBackground(QColor("#FFF2CC"))
    c.mergeBlockFormat(bf)
    c.select(QTextCursor.SelectionType.BlockUnderCursor)
    cf = QTextCharFormat()
    cf.setBackground(QColor("#FFFF00"))
    c.mergeCharFormat(cf)
    out = tmp_path / "shade.docx"
    write_docx(data.qdoc, data.session, out)
    q2, s2 = read_docx(out)
    b = q2.begin()
    assert b.blockFormat().background().color().name().upper() == "#FFF2CC"
    assert "w:highlight" in docx.Document(str(out)).paragraphs[0]._p.xml
    # remove both, save again
    c2 = QTextCursor(b)
    bf2 = b.blockFormat()
    bf2.clearProperty(QTextFormat.Property.BackgroundBrush)
    c2.setBlockFormat(bf2)
    c2.select(QTextCursor.SelectionType.BlockUnderCursor)
    cf2 = QTextCharFormat()
    from PySide6.QtGui import QBrush

    cf2.setBackground(QBrush(Qt.BrushStyle.NoBrush))
    c2.mergeCharFormat(cf2)
    out2 = tmp_path / "shade2.docx"
    write_docx(q2, s2, out2)
    xml = docx.Document(str(out2)).paragraphs[0]._p.xml
    assert "w:highlight" not in xml and "w:shd" not in xml


def test_toc_insert_update_remove_roundtrip(qapp, tmp_path):
    data = _doc_with_headings()
    c = QTextCursor(data.qdoc)
    assert tt.insert_toc(c, data.session.page) == 3
    text = data.qdoc.toPlainText()
    assert text.startswith("Mục lục\nChương 1\t1\nMục 1.1\t1\nChương 2\t2")
    # rename a heading, update
    b = [h for h in tt.headings(data.qdoc)][2][2]
    cur = QTextCursor(b)
    cur.movePosition(QTextCursor.MoveOperation.EndOfBlock)
    cur.insertText(" mới")
    tt.insert_toc(QTextCursor(data.qdoc), data.session.page)
    assert "Chương 2 mới\t2" in data.qdoc.toPlainText()
    assert data.qdoc.toPlainText().count("Mục lục") == 1
    out = tmp_path / "toc.docx"
    write_docx(data.qdoc, data.session, out)
    assert 'w:leader="dot"' in docx.Document(str(out)).paragraphs[1]._p.xml
    q2, _s2 = read_docx(out)
    entries = [bl for bl in tt.toc_blocks(q2) if bl.blockFormat().property(PROP_TOC) == "entry"]
    assert len(entries) == 3  # recognised again after reopening, so "Update table" works
    assert tt.remove_toc(data.qdoc) == 4
    assert "Mục lục" not in data.qdoc.toPlainText()


def test_captions_are_numbered(qapp):
    data = writer_io.new_document()
    c = QTextCursor(data.qdoc)
    c.insertText("ảnh A")
    assert tt.insert_caption(QTextCursor(data.qdoc), "figure", "Sơ đồ") == 1
    c = QTextCursor(data.qdoc)
    c.movePosition(QTextCursor.MoveOperation.End)
    assert tt.insert_caption(c, "table", "Số liệu") == 1
    assert tt.insert_caption(QTextCursor(data.qdoc), "figure", "Đầu tiên") == 1  # inserted before -> renumbers
    lines = data.qdoc.toPlainText().split("\n")
    assert "Hình 1: Đầu tiên" in lines and "Hình 2: Sơ đồ" in lines and "Bảng 1: Số liệu" in lines


def test_change_case_keeps_formatting(qapp):
    data = writer_io.new_document()
    c = QTextCursor(data.qdoc)
    c.insertText("xin ")
    bold = QTextCharFormat()
    bold.setFontWeight(QFont.Weight.Bold)
    c.insertText("chào", bold)
    c.insertText(" thế giới", QTextCharFormat())
    c.select(QTextCursor.SelectionType.Document)
    assert tt.change_case(c, "upper")
    assert data.qdoc.toPlainText() == "XIN CHÀO THẾ GIỚI"
    probe = QTextCursor(data.qdoc)
    probe.setPosition(6)
    assert probe.charFormat().fontWeight() == QFont.Weight.Bold
    probe.setPosition(10)
    assert probe.charFormat().fontWeight() != QFont.Weight.Bold
    assert tt.convert_case("xin chào. thế giới!", "sentence") == "Xin chào. Thế giới!"
    assert tt.convert_case("xin chào", "title") == "Xin Chào"


def test_sort_and_cleanup_tools(qapp):
    data = writer_io.new_document()
    data.qdoc.setPlainText("Đào\nanh\nBình\n\n  \nCam")
    c = QTextCursor(data.qdoc)
    c.select(QTextCursor.SelectionType.Document)
    assert tt.remove_empty_paragraphs(data.qdoc) == 2
    c = QTextCursor(data.qdoc)
    c.select(QTextCursor.SelectionType.Document)
    assert tt.sort_paragraphs(c) == 4
    assert data.qdoc.toPlainText().split("\n") == ["anh", "Bình", "Cam", "Đào"]  # Vietnamese order
    data.qdoc.setPlainText("a   b  c   \n  d")
    assert tt.collapse_spaces(data.qdoc) >= 3
    assert data.qdoc.toPlainText() == "a b c\nd"
    data.qdoc.setPlainText("")
    QTextCursor(data.qdoc).insertText("dòng 1\u2028dòng 2")
    assert tt.line_breaks_to_paragraphs(data.qdoc) == 1
    assert data.qdoc.blockCount() == 2


def test_statistics_and_compare(qapp):
    data = _doc_with_headings()
    st = tt.statistics(data.qdoc, data.session.page)
    assert st.pages == 2 and st.words > 90 and st.paragraphs == 7
    html, ins, dele = tt.compare_html("Hôm nay trời mưa", "Hôm nay trời nắng đẹp")
    assert ins == 2 and dele == 1 and "line-through" in html


@pytest.fixture()
def silent_dialogs(monkeypatch, no_dialogs):
    """Every dialog returns 'cancel' immediately so each button can be pressed in a test."""
    from PySide6.QtWidgets import QColorDialog, QDialog, QFileDialog, QInputDialog, QMenu

    from PySide6.QtPrintSupport import QPrintDialog

    monkeypatch.setattr(QDialog, "exec", lambda self: 0)
    monkeypatch.setattr(QPrintDialog, "exec", lambda self: 0)
    from PySide6.QtWidgets import QMessageBox

    monkeypatch.setattr(QMessageBox, "exec", lambda self: QMessageBox.StandardButton.Cancel)
    monkeypatch.setattr(QMenu, "exec", lambda self, *a, **k: None)
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: ("", ""))
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: ("", ""))
    monkeypatch.setattr(QInputDialog, "getText", lambda *a, **k: ("", False))
    monkeypatch.setattr(QColorDialog, "getColor", lambda *a, **k: QColor())
    return no_dialogs


def test_every_ribbon_button_works(qapp, work, tmp_path, silent_dialogs, monkeypatch):
    """Press every button and every menu entry of the ribbon: none may raise or be a dead button."""
    from PySide6.QtWidgets import QMainWindow, QToolButton

    from minioffice.modules.writer.widget import WriterTab
    from minioffice.office_compatibility.document_importer import import_document

    win = QMainWindow()
    tab = WriterTab(import_document(work / "complex.docx"))
    win.setCentralWidget(tab)
    monkeypatch.setattr(win, "showFullScreen", lambda: None)
    c = tab.editor.textCursor()
    c.movePosition(QTextCursor.MoveOperation.Start)
    c.movePosition(QTextCursor.MoveOperation.EndOfBlock, QTextCursor.MoveMode.KeepAnchor)
    tab.editor.setTextCursor(c)
    tab.ribbon.build_all()  # tabs are built on first use
    buttons = tab.ribbon.findChildren(QToolButton)
    assert len(buttons) > 70
    pressed = 0
    for b in buttons:
        act = b.defaultAction()
        if act is None:
            continue
        menu = b.menu()
        has_slot = act.receivers("2triggered(bool)") > 0
        assert has_slot or menu is not None, f"dead button: {act.text()}"
        if not act.isEnabled():
            continue
        if act.isCheckable() and act in (tab.act_lock, tab.act_read):
            continue  # tested separately (they disable editing)
        act.trigger()
        if act.isCheckable() and act.isChecked():
            act.trigger()  # switch toggles back off
        pressed += 1
        if menu is not None:
            for sub in menu.actions():
                if sub.isSeparator() or sub.menu() is not None:
                    continue
                sub.trigger()
                pressed += 1
        tab.editor.setTextCursor(c)
    assert pressed > 120
    # still a valid document that saves
    out = tmp_path / "after_buttons.docx"
    assert writer_io.save(tab.data, out, DocFormat.DOCX) is not None
    assert docx.Document(str(out)).paragraphs


def test_lock_and_read_mode(qapp, no_dialogs):
    from minioffice.modules.writer.widget import WriterTab

    tab = WriterTab()
    tab.act_lock.trigger()
    assert tab.editor.isReadOnly() and not tab.act_bold.isEnabled() and not tab.font_box.isEnabled()
    tab.act_lock.trigger()
    assert not tab.editor.isReadOnly() and tab.act_bold.isEnabled()
    tab.act_read.trigger()
    assert tab.editor.isReadOnly() and tab.ribbon.collapsed
    tab.act_read.trigger()
    assert not tab.editor.isReadOnly() and not tab.ribbon.collapsed


def test_page_view_follows_page_setup(qapp, no_dialogs):
    from minioffice.modules.writer.widget import WriterTab

    tab = WriterTab()
    w_portrait = tab.editor.width()
    tab.set_orientation(True)
    assert tab.editor.width() > w_portrait + 300
    assert tab.is_modified()
    tab.ribbon.build_all()
    tab.set_margins(10, 10, 10, 10)
    assert abs(tab.margin_spins["left"].value() - 1.0) < 1e-6
    tab.set_web_layout(True)
    assert tab.editor.maximumWidth() > 10000
