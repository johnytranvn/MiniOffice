"""MiniWriter 1.7: header & footer on the page, floating text box / text art / pictures, on-picture crop,
table column markers and table handles."""
from __future__ import annotations

import docx
import pytest
from PySide6.QtCore import QPoint, Qt
from PySide6.QtGui import QColor, QImage, QPainter, QTextCursor
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QDialog

from minioffice.modules.writer import insert_objects as iobj
from minioffice.modules.writer import writer_io
from minioffice.modules.writer.commands import Status
from minioffice.modules.writer.docx_session import PageSetup, hf_resolve
from minioffice.office_compatibility.format_detector import DocFormat


@pytest.fixture()
def accept_dialogs(monkeypatch, no_dialogs):
    monkeypatch.setattr(QDialog, "exec", lambda self: 1)
    return no_dialogs


def _tab(lines: int = 40):
    from minioffice.modules.writer.widget import WriterTab

    tab = WriterTab()
    tab.resize(1400, 900)
    tab.show()
    tab.editor.setPlainText("\n".join(f"Dòng {i} của văn bản thử hình nổi trên trang." for i in range(lines)))
    QTest.qWait(20)
    c = tab.editor.textCursor()
    c.setPosition(0)
    tab.editor.setTextCursor(c)
    return tab


def _photo(w=400, h=300) -> QImage:
    img = QImage(w, h, QImage.Format.Format_RGB32)
    img.fill(QColor("#3388DD"))
    p = QPainter(img)
    p.fillRect(100, 80, 200, 140, QColor("#FFCC00"))
    p.end()
    return img


def _drag(widget, start: QPoint, end: QPoint, steps: int = 5) -> None:
    QTest.mousePress(widget, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, start)
    for i in range(1, steps + 1):
        QTest.mouseMove(widget, start + (end - start) * i / steps)
    QTest.mouseRelease(widget, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, end)


# ------------------------------------------------------------------ header & footer
def test_hf_variants_and_tokens():
    page = PageSetup()
    page.header_text, page.footer_text = "Chung {PAGE}/{NUMPAGES}", "Chân"
    page.title_pg, page.first_header_text = True, "BÌA"
    page.even_odd, page.even_header_text = True, "Chẵn {TITLE}"
    assert page.hf_text("header", 0) == "BÌA"
    assert page.hf_text("header", 1) == "Chẵn {TITLE}"   # page 2 is even
    assert page.hf_text("header", 2) == "Chung {PAGE}/{NUMPAGES}"
    assert hf_resolve("Chung {PAGE}/{NUMPAGES}", 3, 7) == "Chung 3/7"
    assert hf_resolve("{TITLE}", 1, 1, {"title": "Báo cáo"}) == "Báo cáo"


def test_hf_edit_on_page_and_contextual_tab(qapp, no_dialogs):
    tab = _tab()
    r = tab.ribbon
    assert not r.tabs.isTabVisible(tab.hf_tab_index)
    tab.edit_header_footer("header")
    assert r.tabs.isTabVisible(tab.hf_tab_index) and r.tabs.currentIndex() == tab.hf_tab_index
    ed = tab.hf_editors["header"]
    ed.insertPlainText("Công ty ABC ")
    tab.hf_insert("{PAGE}")
    QTest.keyClick(ed, Qt.Key.Key_Escape)
    page = tab.data.session.page
    assert page.header_text == "Công ty ABC {PAGE}"
    assert tab.hf_page is None and not r.tabs.isTabVisible(tab.hf_tab_index)
    assert tab.data.qdoc.isModified()
    # different first page: page 1 gets its own header
    tab.set_hf_flag("title_pg", True)
    tab.edit_header_footer("header", 0)
    tab.hf_editors["header"].insertPlainText("BÌA")
    tab.close_header_footer()
    assert page.first_header_text == "BÌA" and page.header_text == "Công ty ABC {PAGE}"
    tab.set_hf_distance("header", 2.0)
    assert abs(page.header_mm - 20) < 0.01
    tab.remove_header_footer("header")
    assert page.header_text == "" and page.first_header_text == ""
    # every button of the contextual tab is connected or explains itself
    for cid in ("hf.image", "hf.link_previous"):
        assert tab.commands.commands[cid].status == Status.NOT_IMPLEMENTED


def test_hf_double_click_opens_editor(qapp, no_dialogs):
    tab = _tab()
    g = tab.page_geometry()
    QTest.mouseDClick(tab.editor.viewport(), Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier,
                      QPoint(100, int(g["top"] / 2)))
    assert tab.hf_page == 0 and "header" in tab.hf_editors


def test_hf_docx_roundtrip(qapp, tmp_path):
    tab = _tab(80)
    page = tab.data.session.page
    page.header_text, page.footer_text = "Công ty ABC — {DATE}", "Trang {PAGE} trên {NUMPAGES}"
    page.title_pg, page.first_header_text = True, "BÌA"
    page.even_odd, page.even_header_text = True, "Chẵn"
    page.header_mm = 20
    page.hf_changed = True
    out = tmp_path / "hf.docx"
    assert writer_io.save(tab.data, out, DocFormat.DOCX) == []
    d = docx.Document(str(out))
    sec = d.sections[0]
    assert sec.different_first_page_header_footer and d.settings.odd_and_even_pages_header_footer
    assert "PAGE" in sec.footer._element.xml and "NUMPAGES" in sec.footer._element.xml
    back = writer_io.load(out, DocFormat.DOCX).session.page
    assert back.header_text == "Công ty ABC — {DATE}" and back.first_header_text == "BÌA"
    assert back.even_header_text == "Chẵn" and abs(back.header_mm - 20) < 0.2


# ------------------------------------------------------------------ floating objects
def test_textbox_insert_type_move_resize_rotate(qapp, no_dialogs):
    tab = _tab()
    L = tab.layer
    tab.insert_floating_textbox("shade")
    assert L.text_edit is not None    # typing starts right away
    L.text_edit.selectAll()
    L.text_edit.insertPlainText("Hộp chữ nổi")
    L.finish_text_edit()
    f = L.floats[0]
    assert tab.data.session.specs[f.name]["text"] == "Hộp chữ nổi"
    vp = tab.editor.viewport()
    r = L.rect(f)
    x0 = f.x
    _drag(vp, r.center().toPoint(), r.center().toPoint() + QPoint(120, 80))
    assert abs(f.x - x0 - 120) < 2
    assert f.anchor.blockNumber() > 0            # re-anchored to the paragraph it now stands on
    r = L.rect(f)
    _drag(vp, r.bottomRight().toPoint(), r.bottomRight().toPoint() + QPoint(60, 40))
    assert abs(f.w - 300) < 2 and abs(f.h - 136) < 2      # text boxes resize freely
    assert tab.data.session.specs[f.name]["w"] == 300     # drawn again at the new size
    r = L.rect(f)
    _drag(vp, QPoint(int(r.center().x()), int(r.top() - 22)), QPoint(int(r.right() + 60), int(r.center().y())))
    assert round(f.rot) == 90
    # keyboard: nudge, delete, undo
    QTest.keyClick(vp, Qt.Key.Key_Right)
    QTest.keyClick(tab.editor, Qt.Key.Key_Delete)
    assert not L.floats
    QTest.keyClick(tab.editor, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    assert L.floats == [f]


def test_textart_corner_keeps_ratio_and_context_menu(qapp, accept_dialogs):
    tab = _tab()
    L = tab.layer
    tab.insert_floating_textart(3)
    f = L.floats[-1]
    ratio = f.h / f.w
    r = L.rect(f)
    _drag(tab.editor.viewport(), r.bottomRight().toPoint(), r.bottomRight().toPoint() + QPoint(100, 0))
    assert abs(f.h / f.w - ratio) < 0.01 and f.w > r.width() + 50
    menu = tab.float_context_menu(tab.editor)
    titles = [a.text().replace("&", "") for a in menu.actions() if a.text()]
    for t in ("Cắt", "Sao chép", "Dán", "Sắp xếp", "Căn chỉnh", "Gộp hình", "Kiểu ngắt dòng", "Xoay",
              "Chèn chú thích", "Lưu thành ảnh...", "Liên kết...", "Sửa điểm", "Cài đặt nâng cao của hình..."):
        assert t in titles, t
    cmds = tab.commands.commands
    cmds["obj.wrap_behind"].action.trigger()
    assert f.behind
    cmds["obj.align_center"].action.trigger()
    assert abs(f.x - (tab.data.session.page.body_width_px - f.w) / 2) < 0.5
    cmds["obj.rotate_cw"].action.trigger()
    assert round(f.rot) == 90
    for cid in ("obj.link", "obj.edit_points", "image.merge_union"):
        assert cmds[cid].status == Status.NOT_IMPLEMENTED


def test_arrange_and_copy_paste(qapp, no_dialogs):
    tab = _tab()
    L = tab.layer
    a = L.add_float(_photo(80, 60), None)
    b = L.add_float(_photo(60, 60), None)
    L.select(a)
    L.arrange("front")
    assert L.floats[-1] is a
    L.arrange("back")
    assert L.floats[0] is a
    L.copy(a)
    L.paste()
    assert len(L.floats) == 3 and L.sel is not a and abs(L.sel.x - a.x - 16) < 0.01
    assert b in L.floats


def test_inline_picture_to_float_and_back(qapp, no_dialogs):
    tab = _tab()
    tab.insert_qimage(_photo(), "photo.png")
    cur = QTextCursor(tab.data.qdoc)
    cur.setPosition(0)
    cur.setPosition(1, QTextCursor.MoveMode.KeepAnchor)
    tab.editor.setTextCursor(cur)
    tab.commands.commands["image.wrap_front"].action.trigger()
    assert len(tab.layer.floats) == 1 and "\ufffc" not in tab.data.qdoc.toPlainText()
    tab.layer.to_inline(tab.layer.floats[0])
    assert not tab.layer.floats and "\ufffc" in tab.data.qdoc.toPlainText()


def test_inline_picture_resize_handles(qapp, no_dialogs):
    tab = _tab()
    tab.insert_qimage(_photo(), "photo.png")
    vp = tab.editor.viewport()
    cur = QTextCursor(tab.data.qdoc)
    cur.setPosition(0)
    cur.setPosition(1, QTextCursor.MoveMode.KeepAnchor)
    r = tab.layer.inline_rect(cur)
    QTest.mouseClick(vp, Qt.MouseButton.LeftButton, Qt.KeyboardModifier.NoModifier, r.center().toPoint())
    assert tab.layer.inline_sel is not None
    _drag(vp, r.bottomRight().toPoint(), r.bottomRight().toPoint() - QPoint(200, 0))
    fmt = tab.layer.inline_sel.charFormat().toImageFormat()
    assert abs(fmt.width() - 200) < 2 and abs(fmt.height() - 150) < 2   # corner keeps the proportions
    tab.editor.undo()
    probe = QTextCursor(tab.data.qdoc)
    probe.setPosition(1)
    assert abs(probe.charFormat().toImageFormat().width() - 400) < 1


def test_crop_on_picture_fill_fit(qapp, no_dialogs):
    tab = _tab()
    tab.insert_qimage(_photo(), "photo.png")
    cur = QTextCursor(tab.data.qdoc)
    cur.setPosition(0)
    cur.setPosition(1, QTextCursor.MoveMode.KeepAnchor)
    tab.editor.setTextCursor(cur)
    L = tab.layer
    assert L.start_crop()
    fr = L.crop["frame"]
    vp = tab.editor.viewport()
    _drag(vp, fr.topLeft().toPoint() + QPoint(2, 2), fr.topLeft().toPoint() + QPoint(62, 42))
    QTest.keyClick(tab.editor, Qt.Key.Key_Return)
    assert L.crop is None
    name = tab.selected_picture()[1]
    entry = tab.data.session.images[name]
    assert entry.crop == (60, 40, 340, 260) and entry.orig_blob
    assert QImage.fromData(entry.blob).size().width() == 340
    # crop again: the removed part comes back (original kept)
    assert L.start_crop()
    assert L.crop["rect"].width() == 340 and L.crop["orig"].width() == 400
    QTest.keyClick(tab.editor, Qt.Key.Key_Escape)
    assert L.crop is None
    # fill / fit against a frame of another shape
    sel = tab.selected_picture()
    fmt = sel[0].charFormat().toImageFormat()
    fmt.setWidth(200)
    fmt.setHeight(200)
    sel[0].setCharFormat(fmt)
    tab.editor.setTextCursor(sel[0])
    assert L.crop_fill_fit("fill")
    img = QImage.fromData(tab.data.session.images[tab.selected_picture()[1]].blob)
    assert img.width() == img.height() == 300          # centred square of the 400x300 original
    tab.editor.setTextCursor(tab.selected_picture()[0])
    assert L.crop_fill_fit("fit")
    img = QImage.fromData(tab.data.session.images[tab.selected_picture()[1]].blob)
    assert img.width() == img.height() == 400          # whole picture, transparent bands


def test_floats_docx_roundtrip_and_pdf(qapp, tmp_path):
    import fitz

    tab = _tab(30)
    L = tab.layer
    c = tab.editor.textCursor()
    c.setPosition(tab.data.qdoc.findBlockByNumber(2).position())
    tab.editor.setTextCursor(c)
    spec = iobj.default_spec("textbox", "shade")
    spec["text"] = "Hộp chữ nổi\nDòng hai"
    f1 = L.add_float(iobj.render_spec(spec), spec)
    f1.x, f1.y, f1.rot = 250, 10, 10
    art = iobj.default_spec("textart", 1)
    f2 = L.add_float(iobj.render_spec(art), art)
    f2.x, f2.y = 40, 120
    f3 = L.add_float(_photo(300, 200), None, behind=True)
    f3.x, f3.y = 100, 300
    out = tmp_path / "floats.docx"
    assert writer_io.save(tab.data, out, DocFormat.DOCX) == []
    xml = docx.Document(str(out)).element.body.xml
    assert xml.count("<wp:anchor") >= 4      # text box (+ fallback picture), text art, photo
    assert "w:txbxContent" in xml and "Hộp chữ nổi" in xml and 'behindDoc="1"' in xml
    back = writer_io.load(out, DocFormat.DOCX)
    got = [(f.anchor.blockNumber(), round(f.x), round(f.y), round(f.rot), f.behind,
            (back.session.specs.get(f.name) or {}).get("kind")) for f in back.session.floats]
    assert got == [(2, 250, 10, 10, False, "textbox"), (2, 40, 120, 0, False, "textart"),
                   (2, 100, 300, 0, True, None)]
    assert back.session.specs[back.session.floats[0].name]["text"] == "Hộp chữ nổi\nDòng hai"
    # saved again unchanged
    out2 = tmp_path / "floats2.docx"
    assert writer_io.save(back, out2, DocFormat.DOCX) == []
    assert len(writer_io.load(out2, DocFormat.DOCX).session.floats) == 3
    # PDF shows the objects
    pdf = tmp_path / "floats.pdf"
    writer_io.export_pdf(tab.data.qdoc, pdf, tab.data.session.page, tab._print_floats())
    doc = fitz.open(str(pdf))
    assert len(doc[0].get_images()) >= 3
    # formats that cannot hold them say so
    warn = writer_io.save(tab.data, tmp_path / "x.txt", DocFormat.TXT)
    assert warn and "DOCX" in warn[0]


# ------------------------------------------------------------------ tables
def test_table_ruler_markers_and_handles(qapp, no_dialogs):
    tab = _tab(6)
    c = tab.editor.textCursor()
    c.setPosition(tab.data.qdoc.findBlockByNumber(2).position())
    c.movePosition(QTextCursor.MoveOperation.EndOfBlock)
    tab.editor.setTextCursor(c)
    tab.insert_table_size(3, 4)
    QTest.qWait(10)
    T = tab.layer.tables
    table = tab.editor.textCursor().currentTable()
    xs = T.boundaries(table)
    assert len(xs) == 5
    marks = tab.hruler.table_marks()
    assert len(marks) == 5
    _drag(tab.hruler, QPoint(int(marks[1]), 8), QPoint(int(marks[1]) + 60, 8))
    table = tab.editor.textCursor().currentTable()
    nx = T.boundaries(table)
    assert abs((nx[1] - nx[0]) - (xs[1] - xs[0]) - 60) < 3      # first column wider
    assert abs((nx[2] - nx[1]) - (xs[2] - xs[1]) + 60) < 3      # second column narrower
    assert abs(nx[-1] - xs[-1]) < 3                              # table width unchanged
    vp = tab.editor.viewport()
    move, size = T.handles(table)
    _drag(vp, size.center().toPoint(), size.center().toPoint() - QPoint(200, 0))
    table = tab.editor.textCursor().currentTable()
    assert abs((T.boundaries(table)[-1] - T.boundaries(table)[0]) - (xs[-1] - xs[0] - 200)) < 6
    # move handle: drag the table below the last paragraph, one undo puts it back
    move, size = T.handles(table)
    before = tab.data.qdoc.toPlainText()
    last = QTextCursor(tab.data.qdoc.lastBlock())
    dest = tab.editor.cursorRect(last).center()
    _drag(vp, move.center().toPoint(), dest)
    assert tab.data.qdoc.toPlainText().startswith("Dòng 0") and tab.data.qdoc.toPlainText() != before
    assert tab.editor.textCursor().currentTable() is not None
    tab.editor.undo()
    assert tab.data.qdoc.toPlainText() == before


def test_textbox_editing_is_visible_and_keeps_focus(qapp, no_dialogs):
    """1.7.1: the drawn box hid the editor (no caret, typed text invisible) and focus loss ended editing."""
    tab = _tab(3)
    L = tab.layer
    tab.insert_floating_textbox("accent")
    f = L.floats[0]
    # the page overlay must not draw the box (or its handles) over the editor while typing
    img = QImage(tab.editor.size(), QImage.Format.Format_ARGB32)
    img.fill(QColor(0, 0, 0, 0))
    p = QPainter(img)
    L.paint_overlay(p, tab.editor.viewport().geometry().topLeft().toPointF())
    p.end()
    centre = L.rect(f).center().toPoint() + tab.editor.viewport().geometry().topLeft()
    assert img.pixelColor(centre).alpha() == 0
    # focus goes back to the page (a menu or ribbon button closing): keys still reach the text box
    from PySide6.QtWidgets import QApplication

    L.text_edit.selectAll()
    tab.editor.setFocus()
    assert L.text_edit is not None and not L.text_edit.hasFocus()
    for ch in "Abc":   # keys go to whatever has the keyboard, like a real keyboard
        QTest.keyClick(QApplication.focusWidget() or tab.editor, ch)
    assert L.text_edit.toPlainText() == "Abc"
    QTest.keyClick(tab.editor, Qt.Key.Key_Escape)
    assert L.text_edit is None and tab.data.session.specs[f.name]["text"] == "Abc"


def test_textbox_unused_keys_do_not_bounce(qapp, no_dialogs):
    """1.7.2: a key the box editor ignored went up to the page, which sent it back to the editor - endless
    recursion, the program closed."""
    tab = _tab(3)
    tab.insert_floating_textbox("border")
    ed = tab.layer.text_edit
    for key in (Qt.Key.Key_F5, Qt.Key.Key_F12, Qt.Key.Key_Launch0):
        QTest.keyClick(ed, key, Qt.KeyboardModifier.ControlModifier | Qt.KeyboardModifier.ShiftModifier)
    QTest.keyClick(tab.editor, Qt.Key.Key_F7, Qt.KeyboardModifier.AltModifier)
    assert tab.layer.text_edit is ed


def test_textbox_rich_formatting_from_home_tab(qapp, no_dialogs, tmp_path):
    from PySide6.QtGui import QTextCursor as C

    tab = _tab(3)
    L = tab.layer
    tab.insert_floating_textbox("accent")
    ed = L.text_edit
    ed.selectAll()
    ed.insertPlainText("Tiêu đề\nDòng đỏ")
    c = ed.textCursor()
    c.setPosition(0)
    c.movePosition(C.MoveOperation.EndOfBlock, C.MoveMode.KeepAnchor)
    ed.setTextCursor(c)
    tab.act_bold.trigger()
    tab._merge(size=18)
    tab._merge(family="Times New Roman")
    tab._align(Qt.AlignmentFlag.AlignHCenter)
    assert tab.act_bold.isChecked() and tab.size_box.currentText() == "18"
    c = ed.textCursor()
    c.movePosition(C.MoveOperation.End)
    c.movePosition(C.MoveOperation.StartOfBlock, C.MoveMode.KeepAnchor)
    ed.setTextCursor(c)
    tab._merge(color=QColor("#C00000"))
    tab._merge(italic=True)
    QTest.keyClick(ed, Qt.Key.Key_Escape)
    f = L.floats[0]
    spec = tab.data.session.specs[f.name]
    head, body = spec["rich"]
    assert head["align"] == "center" and body["align"] == "left"
    assert head["runs"][0]["b"] and head["runs"][0]["size"] == 18 and head["runs"][0]["font"] == "Times New Roman"
    assert body["runs"][0]["i"] and body["runs"][0]["color"] == "#c00000" and not body["runs"][0]["b"]
    assert spec["text"] == "Tiêu đề\nDòng đỏ"
    # a selected (not edited) box: the formatting goes to all its text
    L.select(f)
    tab._merge(underline=True)
    assert all(r["u"] for p in spec["rich"] for r in p["runs"])
    out = tmp_path / "rich.docx"
    assert writer_io.save(tab.data, out, DocFormat.DOCX) == []
    xml = docx.Document(str(out)).element.body.xml
    assert 'w:val="both"' not in xml and 'w:val="center"' in xml and "Times New Roman" in xml and "C00000" in xml
    back = writer_io.load(out, DocFormat.DOCX)
    assert back.session.specs[back.session.floats[0].name]["rich"] == spec["rich"]
