"""MiniWriter 1.9: Layout > Columns / Line Numbers / Hyphenation, and the contextual Picture Format tab."""
from __future__ import annotations

import zipfile

import pytest
from PySide6.QtCore import Qt
from PySide6.QtGui import QColor, QImage, QPainter, QTextCursor
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QDialog

from minioffice.modules.writer import columns as co
from minioffice.modules.writer import hyphenation as hy
from minioffice.modules.writer import line_numbers as lnum
from minioffice.modules.writer import picture_fx as pf
from minioffice.modules.writer import writer_io
from minioffice.modules.writer.commands import Status
from minioffice.office_compatibility.document_importer import import_document
from minioffice.office_compatibility.format_detector import DocFormat

LONG = "International communication requires extraordinary understanding of organizational responsibilities. "


def _tab():
    from minioffice.modules.writer.widget import WriterTab

    tab = WriterTab()
    tab.resize(1300, 1000)
    tab.show()
    QTest.qWait(10)
    return tab


def _reopen(tab, path):
    from minioffice.modules.writer.widget import WriterTab

    assert writer_io.save(tab.data, path, DocFormat.DOCX) == []
    new = WriterTab(import_document(path))
    new.resize(1300, 1000)
    new.show()
    QTest.qWait(60)
    return new


def _done(*tabs):
    for t in tabs:
        t.data.qdoc.setModified(False)
        t.hide()


def _text_tab(n=14):
    tab = _tab()
    paras = ["Heading"] + [f"Paragraph {i}. " + (LONG * (3 + i % 4)).strip() for i in range(n)] + ["Closing line."]
    tab.editor.setPlainText("\n".join(paras))
    QTest.qWait(10)
    return tab


def _select_blocks(tab, first, last):
    doc = tab.data.qdoc
    c = tab.editor.textCursor()
    c.setPosition(doc.findBlockByNumber(first).position())
    b = doc.findBlockByNumber(last)
    c.setPosition(b.position() + b.length() - 1, QTextCursor.MoveMode.KeepAnchor)
    tab.editor.setTextCursor(c)


# ------------------------------------------------------------------ columns
def test_layout_menus_are_real_commands(qapp, no_dialogs):
    tab = _tab()
    cmds = tab.commands.commands
    for cid in ("layout.columns_one", "layout.columns_two", "layout.columns_three", "layout.columns_left",
                "layout.columns_right", "layout.columns_more", "layout.ln_none", "layout.ln_continuous",
                "layout.ln_page", "layout.ln_section", "layout.ln_suppress", "layout.ln_options",
                "layout.hyph_none", "layout.hyph_auto", "layout.hyph_manual", "layout.hyph_options"):
        assert cmds[cid].status == Status.AVAILABLE, cid
    page = tab.ribbon.page_at(tab.ribbon_index["layout"])
    from PySide6.QtWidgets import QToolButton

    menus = [b.menu() for b in page.findChildren(QToolButton) if b.menu() is not None]
    ids = {a.property("mo_command") for m in menus for a in m.actions()}
    assert {"layout.columns_two", "layout.ln_continuous", "layout.hyph_auto"} <= ids
    _done(tab)


def test_two_columns_flow_balance_and_unwrap(qapp, no_dialogs):
    tab = _text_tab()
    doc = tab.data.qdoc
    orig = doc.toPlainText()
    _select_blocks(tab, 1, 14)
    tab.commands.trigger("layout.columns_two")
    QTest.qWait(150)
    tables = co.column_tables(doc)
    assert len(tables) == 1
    t = tables[0]
    assert co.settings_of(t).n == 2 and t.columns() == 2
    # the text stays in reading order and nothing is lost
    flat = co.flat_text(t).replace("\u00ad", "")
    assert flat.split("\n")[0].startswith("Paragraph 0.") and "Paragraph 13." in flat
    # balanced: both columns of the last row have text
    last = t.rows() - 1
    assert all(t.cellAt(last, c).firstCursorPosition().block().text().strip() for c in range(2))
    # the paragraph before / after stays in one column
    assert doc.begin().text() == "Heading"
    assert doc.lastBlock().text() == "Closing line."
    # back to one column: the original text again
    c = QTextCursor(t.cellAt(0, 0).firstCursorPosition())
    tab.editor.setTextCursor(c)
    tab.commands.trigger("layout.columns_one")
    QTest.qWait(100)
    assert not co.column_tables(doc)
    assert doc.toPlainText() == orig
    _done(tab)


def test_columns_rows_stay_within_pages_and_typing_reflows(qapp, no_dialogs):
    tab = _text_tab(40)
    doc = tab.data.qdoc
    _select_blocks(tab, 1, 40)
    tab.set_columns(co.ColumnSettings(3, 48, True))
    QTest.qWait(200)
    t = co.column_tables(doc)[0]
    assert t.columns() == 3 and t.rows() >= 2      # one row per page
    page_h = doc.pageSize().height()
    lay = doc.documentLayout()
    for r in range(t.rows()):
        top = lay.blockBoundingRect(t.cellAt(r, 0).firstCursorPosition().block()).top()
        assert int((top + 0.5) // page_h) >= r       # every row starts on its own page
    before = co.flat_text(t)
    cc = t.cellAt(0, 0).firstCursorPosition()
    cc.movePosition(QTextCursor.MoveOperation.EndOfBlock)
    tab.editor.setTextCursor(cc)
    QTest.keyClicks(tab.editor, " NEW WORDS")
    QTest.qWait(200)
    t = co.column_tables(doc)[0]
    assert "NEW WORDS" in co.flat_text(t)
    # Ctrl+Z removes the typing (the automatic re-flow is not a separate step for the user)
    QTest.keyClick(tab.editor, Qt.Key.Key_Z, Qt.KeyboardModifier.ControlModifier)
    QTest.qWait(200)
    assert co.flat_text(co.column_tables(doc)[0]) == before
    _done(tab)


def test_columns_dialog_and_settings_encoding(qapp, no_dialogs):
    st = co.ColumnSettings(3, 30, True, [0.5, 0.25, 0.25])
    again = co.ColumnSettings.decode(st.encode())
    assert again.n == 3 and again.line and abs(sum(again.fractions()) - 1) < 1e-6
    tab = _text_tab()
    _select_blocks(tab, 1, 6)
    tab.set_columns(co.ColumnSettings(2, 48, False), "selection")
    QTest.qWait(100)
    t = co.column_tables(tab.data.qdoc)[0]
    tab.editor.setTextCursor(t.cellAt(0, 0).firstCursorPosition())
    tab.set_columns(co.ColumnSettings(3, 48, True), "this")
    QTest.qWait(100)
    t = co.column_tables(tab.data.qdoc)[0]
    assert co.settings_of(t).n == 3 and co.settings_of(t).line
    _done(tab)


def test_columns_line_numbers_hyphenation_docx_round_trip(qapp, no_dialogs, tmp_path):
    pytest.importorskip("pyphen")
    tab = _text_tab()
    doc = tab.data.qdoc
    _select_blocks(tab, 1, 14)
    tab.set_columns(co.ColumnSettings(2, 48, True))
    QTest.qWait(100)
    tab.set_line_numbers("continuous")
    tab.set_hyphenation(True)
    QTest.qWait(100)
    assert "\u00ad" in doc.toPlainText()                 # soft hyphens were added
    marks = tab.line_number_marks()
    assert len(marks) > 20
    path = tmp_path / "cols.docx"
    new = _reopen(tab, path)
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode()
        settings = z.read("word/settings.xml").decode()
    assert '<w:cols w:num="2"' in xml or 'w:num="2"' in xml
    assert "lnNumType" in xml and "autoHyphenation" in settings
    assert "\u00ad" not in xml                          # automatic hyphens are not written as text
    ts = co.column_tables(new.data.qdoc)
    assert len(ts) == 1 and co.settings_of(ts[0]).n == 2 and co.settings_of(ts[0]).line
    strip = lambda s: s.replace("\u00ad", "").replace("-\n", "")  # noqa: E731
    assert strip(co.flat_text(ts[0])) == strip(co.flat_text(co.column_tables(doc)[0]))
    assert new.data.session.page.ln_mode == "continuous" and new.data.session.hyph_auto
    assert not new.data.qdoc.isModified() and not new.data.qdoc.isUndoAvailable()
    # PDF export draws the columns and line numbers without errors
    assert writer_io.export_pdf(doc, tmp_path / "cols.pdf", tab.data.session.page) >= 1
    # TXT export: one column, no soft hyphens
    writer_io.save(tab.data, tmp_path / "cols.txt", DocFormat.TXT)
    txt = (tmp_path / "cols.txt").read_text(encoding="utf-8")
    assert "\u00ad" not in txt and "Paragraph 13." in txt
    _done(tab, new)


# ------------------------------------------------------------------ line numbers
def test_line_numbers_modes_and_suppress(qapp, no_dialogs):
    tab = _text_tab(6)
    tab.commands.trigger("layout.ln_continuous")
    marks = tab.line_number_marks()
    assert marks
    n_all = len(marks)
    assert lnum.get(tab.data.session.page).mode == "continuous"
    # suppress the heading paragraph: fewer numbered lines
    c = tab.editor.textCursor()
    c.setPosition(0)
    tab.editor.setTextCursor(c)
    tab.commands.commands["layout.ln_suppress"].action.trigger()
    assert len(tab.line_number_marks()) == n_all - 1
    tab.commands.trigger("layout.ln_page")
    assert lnum.get(tab.data.session.page).mode == "page"
    tab.commands.trigger("layout.ln_none")
    assert not tab.line_number_marks()
    _done(tab)


# ------------------------------------------------------------------ hyphenation
def test_hyphenation_soft_hyphens_find_and_count(qapp, no_dialogs):
    pytest.importorskip("pyphen")
    tab = _text_tab(4)
    doc = tab.data.qdoc
    tab.commands.trigger("layout.hyph_auto")
    QTest.qWait(50)
    text = doc.toPlainText()
    assert "\u00ad" in text
    assert "\u00ad" not in hy.strip_auto_text(doc.findBlockByNumber(1))
    # Find still matches whole words across soft hyphens
    from minioffice.modules.writer import find_replace as fr

    assert doc.find(fr.pattern(doc, "organizational", False)).hasSelection()
    # Vietnamese words are never broken
    assert not hy.points("người", hy.HyphenSettings(True)) and hy.points("international", hy.HyphenSettings(True))
    tab.commands.trigger("layout.hyph_none")
    QTest.qWait(50)
    assert "\u00ad" not in doc.toPlainText()
    _done(tab)


# ------------------------------------------------------------------ picture format
def _picture_tab():
    tab = _tab()
    tab.editor.setPlainText("Picture test\nSecond line")
    img = QImage(300, 200, QImage.Format.Format_ARGB32)
    img.fill(QColor("white"))
    p = QPainter(img)
    p.fillRect(60, 40, 180, 120, QColor("#3B6BC2"))
    p.end()
    c = tab.editor.textCursor()
    c.movePosition(QTextCursor.MoveOperation.End)
    tab.editor.setTextCursor(c)
    tab.insert_qimage(img, "pic.png")
    return tab


def _select_picture(tab):
    c = tab.editor.textCursor()
    c.movePosition(QTextCursor.MoveOperation.End)
    c.movePosition(QTextCursor.MoveOperation.Left, QTextCursor.MoveMode.KeepAnchor)
    tab.editor.setTextCursor(c)
    QTest.qWait(5)


def _fx(tab):
    t = tab.picture_target()
    name = t[1].name if t[0] == "float" else t[2]
    return tab.data.session.images[name].fx


def test_picture_tab_shows_only_for_pictures(qapp, no_dialogs):
    tab = _picture_tab()
    r = tab.ribbon
    assert not r.tabs.isTabVisible(tab.picture_tab_index)
    _select_picture(tab)
    assert r.tabs.isTabVisible(tab.picture_tab_index)
    assert not r.tabs.isTabVisible(tab.shape_tab_index)
    assert r.tabs.currentIndex() == tab.picture_tab_index     # selecting a picture opens its tab
    qapp.processEvents()
    # the user may switch to another tab while the picture stays selected
    r.tabs.setCurrentIndex(tab.ribbon_index["insert"])
    tab.sync_picture_tab()
    assert r.tabs.currentIndex() == tab.ribbon_index["insert"]
    r.tabs.setCurrentIndex(tab.picture_tab_index)
    assert abs(tab.pic_w_spin.value() - 300 * 2.54 / 96) < 0.02
    c = tab.editor.textCursor()
    c.setPosition(0)
    tab.editor.setTextCursor(c)
    assert not r.tabs.isTabVisible(tab.picture_tab_index)
    assert r.tabs.currentIndex() == tab.ribbon_index["home"]
    # a text box keeps the Shape Format tab and does not show Picture Format
    tab.insert_floating_textbox("border")
    tab.layer.finish_text_edit()
    tab.layer.select(tab.layer.floats[0])
    assert r.tabs.isTabVisible(tab.shape_tab_index) and not r.tabs.isTabVisible(tab.picture_tab_index)
    # nothing selected: picture commands explain instead of doing nothing
    tab.layer.clear()
    n = len(no_dialogs)
    tab.commands.trigger("pic.sat_0")
    assert len(no_dialogs) == n + 1
    assert "pic.style_0" not in tab.commands.commands        # the picture style gallery was removed (1.9.1)
    _done(tab)


def test_picture_adjustments_effects_reset_and_undo(qapp, no_dialogs):
    tab = _picture_tab()
    _select_picture(tab)
    for cid in ("pic.sharpen_25", "pic.bc_20_-20", "pic.sat_0", "pic.recolor_2", "pic.art_pencil", "pic.trans_30",
                "pic.remove_bg_15"):
        tab.commands.trigger(cid)
    fx = _fx(tab)
    assert fx["sharpen"] == 25 and fx["brightness"] == 20 and fx["contrast"] == -20 and fx["saturation"] == 0
    assert fx["recolor"] == "sepia" and fx["artistic"] == "pencil" and fx["transparency"] == 30
    assert fx["bg_remove"] == 15
    w0, h0 = tab._pic_display_size(tab.picture_target())
    tab.pic_fx({"round": 0.12, "oval": False, "shadow": "outer_br"})   # shadow: the picture grows by its margin
    w1, h1 = tab._pic_display_size(tab.picture_target())
    assert w1 > w0 and h1 > h0 and _fx(tab)["sharpen"] == 25
    tab.pic_fx({"oval": True, "soft": 8.0})
    fx = _fx(tab)
    assert fx.get("oval") and fx["soft"] == 8.0 and fx["sharpen"] == 25
    tab.pic_border_color("#C00000")
    tab.pic_fx({"shadow": "outer_br", "glow": 3.0, "reflection": 0.2})
    assert _fx(tab)["border_color"] == "#C00000" and _fx(tab)["border"] > 0
    # the rendered picture has transparent corners (oval) and keeps its pixels
    t = tab.picture_target()
    img = tab.layer.image(t[2])
    assert not img.isNull() and img.pixelColor(0, 0).alpha() < 10
    # size changes keep the aspect ratio when locked
    tab.set_picture_size_cm("w", 4.0)
    w, h = tab._pic_display_size(tab.picture_target())
    assert abs(w - 4.0 * 96 / 2.54) < 0.6 and abs(h / w - h1 / w1) < 0.2
    tab.commands.trigger("pic.reset")
    assert _fx(tab) is None
    # undo brings the formatted picture back
    tab.smart_undo()
    _select_picture(tab)
    assert _fx(tab) and _fx(tab).get("oval")
    _done(tab)


def test_picture_float_wrap_position_and_save(qapp, no_dialogs, tmp_path):
    tab = _picture_tab()
    _select_picture(tab)
    tab.pic_fx({"round": 0.12})
    tab.commands.trigger("pic.wrap_front")
    f = tab.layer.sel
    assert f is not None and tab.picture_target()[0] == "float"
    assert _fx(tab)["round"] == 0.12                    # the effects follow the picture out of the line
    assert tab.commands.commands["pic.wrap_front"].action.isChecked()
    tab.commands.trigger("pic.art_blur")
    assert _fx(tab)["artistic"] == "blur" and _fx(tab)["round"] == 0.12
    tab.commands.trigger("pic.pos_top_right")
    assert abs(f.x + f.w - tab.data.session.page.body_width_px) < 1
    tab.commands.trigger("pic.rotate_cw")
    assert round(f.rot) == 90
    tab.layer.undo()
    assert round(f.rot) == 0
    n = len(no_dialogs)
    tab.commands.trigger("pic.layout")                  # not implemented: explains
    assert tab.commands.commands["pic.layout"].status == Status.NOT_IMPLEMENTED and len(no_dialogs) == n + 1
    new = _reopen(tab, tmp_path / "pic.docx")
    assert len(new.layer.floats) == 1
    blob = new.data.session.images[new.layer.floats[0].name].blob
    assert not QImage.fromData(blob).isNull()           # effects are baked into the saved picture
    _done(tab, new)


def test_picture_compress_and_dialog(qapp, no_dialogs, monkeypatch):
    tab = _tab()
    big = QImage(2400, 1600, QImage.Format.Format_RGB32)
    big.fill(QColor("#88AA44"))
    p = QPainter(big)
    for i in range(0, 2400, 40):
        p.fillRect(i, 0, 20, 1600, QColor("#224488"))
    p.end()
    tab.insert_qimage(big, "big.png")
    _select_picture(tab)
    before = len(tab.data.session.images[tab.picture_target()[2]].blob)
    monkeypatch.setattr(QDialog, "exec", lambda self: 1)
    tab.commands.trigger("pic.compress")
    after = len(tab.data.session.images[tab.picture_target()[2]].blob)
    assert after < before
    # Picture correction options: the dialog's values are applied
    monkeypatch.setattr(pf.AdjustDialog, "value", lambda self: {"brightness": 30, "contrast": 10, "sharpen": 0,
                                                                "saturation": 100, "temperature": 20,
                                                                "recolor": "gray", "artistic": "none",
                                                                "transparency": 0})
    tab.commands.trigger("pic.format_dialog")
    fx = _fx(tab)
    assert fx["brightness"] == 30 and fx["temperature"] == 20 and fx["recolor"] == "gray"
    _done(tab)


def test_picture_fx_render_pure():
    src = QImage(120, 80, QImage.Format.Format_ARGB32)
    src.fill(QColor("#FFFFFF"))
    p = QPainter(src)
    p.fillRect(30, 20, 60, 40, QColor("#C00000"))
    p.end()
    out, margins = pf.render(src, {})
    assert out.size() == src.size() and margins == (0, 0, 0, 0)
    out, _m = pf.render(src, {"bg_remove": 15})
    assert out.pixelColor(2, 2).alpha() == 0 and out.pixelColor(60, 40).alpha() == 255
    out, (ml, mt, mr, mb) = pf.render(src, {"shadow": "outer_br"})
    assert mr > 0 and mb > 0 and out.width() > src.width()
    gray, _m = pf.render(src, {"recolor": "gray"})
    c = gray.pixelColor(60, 40)
    assert c.red() == c.green() == c.blue()
    # soft edges, glow and background removal stay fast on photo-sized pictures (they used to hang)
    import time

    photo = QImage(1920, 1080, QImage.Format.Format_ARGB32)
    photo.fill(QColor("#557799"))
    for d in ({"soft": 12.0}, {"oval": True, "soft": 7.0}, {"glow": 6.0}, {"shadow": "center", "frame": 6.0},
              {"bg_remove": 35}, {"artistic": "paint"}):
        t0 = time.perf_counter()
        img, _m = pf.render(photo, d)
        assert not img.isNull() and time.perf_counter() - t0 < 3.0, d
