"""MiniWriter 1.8: advanced tables (Table Design / Table Layout tabs, Table Properties) and advanced text boxes
(Shape Format tab, effects, Selection pane, advanced settings)."""
from __future__ import annotations

import docx
import pytest
from lxml import etree
from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QImage, QPainter, QTextCursor
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QDialog

from minioffice.modules.writer import insert_objects as iobj
from minioffice.modules.writer import table_advanced as ta
from minioffice.modules.writer import writer_io
from minioffice.modules.writer.commands import Status
from minioffice.office_compatibility.document_importer import import_document
from minioffice.office_compatibility.format_detector import DocFormat

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


@pytest.fixture()
def accept_dialogs(monkeypatch, no_dialogs):
    monkeypatch.setattr(QDialog, "exec", lambda self: 1)
    return no_dialogs


def _tab():
    from minioffice.modules.writer.widget import WriterTab

    tab = WriterTab()
    tab.resize(1400, 900)
    tab.show()
    QTest.qWait(10)
    return tab


def _table_tab(rows=4, cols=3):
    tab = _tab()
    tab.editor.setPlainText("Trước bảng")
    c = tab.editor.textCursor()
    c.movePosition(QTextCursor.MoveOperation.End)
    tab.editor.setTextCursor(c)
    tab.insert_table_size(rows, cols)
    table = tab.editor.textCursor().currentTable()
    for r in range(rows):
        for col in range(cols):
            table.cellAt(r, col).firstCursorPosition().insertText(f"r{r}c{col}")
    tab.editor.setTextCursor(table.cellAt(0, 0).firstCursorPosition())
    for i in tab.table_tab_indexes:     # pages are built when first opened
        tab.ribbon.page_at(i)
    tab.sync_table_tabs()
    return tab, table


def _reopen(tab, path):
    from minioffice.modules.writer.widget import WriterTab

    assert writer_io.save(tab.data, path, DocFormat.DOCX) == []
    new = WriterTab(import_document(path))
    new.resize(1400, 900)
    new.show()
    QTest.qWait(10)
    return new


def _first_table(tab):
    block = tab.data.qdoc.begin()
    while block.isValid():
        t = QTextCursor(block).currentTable()
        if t is not None:
            return t
        block = block.next()
    return None


def _done(*tabs):
    for t in tabs:
        t.data.qdoc.setModified(False)
        t.hide()


# ------------------------------------------------------------------ table tabs
def test_contextual_tabs_are_not_hidden_behind_scroll_arrows(qapp, no_dialogs):
    """The tab bar fills the ribbon row, so tabs that appear later fit without scrolling."""
    tab, _table = _table_tab()
    bar = tab.ribbon.tabs
    tab.resize(1500, 900)
    qapp.processEvents()
    assert bar.width() >= tab.ribbon.width() - 300      # the whole row, minus the quick buttons
    assert bar.sizeHint().width() <= bar.width()        # all visible tabs, incl. the table ones, fit
    last = tab.table_tab_indexes[-1]
    assert bar.tabRect(last).right() <= bar.width()
    _done(tab)


def test_table_tabs_follow_the_caret(qapp, no_dialogs):
    tab, table = _table_tab()
    r = tab.ribbon
    assert all(r.tabs.isTabVisible(i) for i in tab.table_tab_indexes)
    assert [r.tabs.tabText(i) for i in tab.table_tab_indexes] == ["Thiết kế bảng", "Bố cục bảng"]
    r.tabs.setCurrentIndex(tab.table_tab_indexes[1])
    c = tab.editor.textCursor()
    c.setPosition(0)
    tab.editor.setTextCursor(c)       # out of the table: tabs hide, the ribbon goes back to Home
    assert not any(r.tabs.isTabVisible(i) for i in tab.table_tab_indexes)
    assert r.tabs.currentIndex() == tab.ribbon_index["home"]
    tab.editor.setTextCursor(table.cellAt(1, 1).firstCursorPosition())
    assert all(r.tabs.isTabVisible(i) for i in tab.table_tab_indexes)
    tab.commands.trigger("table.del_table")          # the table is gone: tabs hide
    assert not any(r.tabs.isTabVisible(i) for i in tab.table_tab_indexes)
    tab.editor.undo()                                 # table back; tabs follow the caret again
    qapp.processEvents()
    assert all(r.tabs.isTabVisible(i) for i in tab.table_tab_indexes) == \
        (tab.editor.textCursor().currentTable() is not None)
    # every button of the contextual pages is wired
    from PySide6.QtWidgets import QToolButton

    for i in tab.table_tab_indexes + [tab.shape_tab_index]:
        for b in r.page_at(i).findChildren(QToolButton):
            act = b.defaultAction()
            if act is not None:
                assert act.receivers("2triggered(bool)") > 0 or b.menu() is not None, act.text()
    _done(tab)


def test_table_styles_options_borders_shading(qapp, no_dialogs, tmp_path):
    tab, table = _table_tab()
    tab.commands.trigger("tbl.style_blue")
    head = table.cellAt(0, 1)
    assert head.format().background().color().name() == "#3b6bc2"
    frag_fmt = head.firstCursorPosition().charFormat()
    assert frag_fmt.fontWeight() >= 700 and frag_fmt.foreground().color().name() == "#ffffff"
    assert table.cellAt(1, 1).format().background().color().name() == "#dce5f4"   # banded row
    assert table.format().property(ta.PROP_CELL_BORDERS)
    # style options: banded rows off, total row on
    tab.commands.trigger("tbl.look_band_rows")
    assert table.cellAt(1, 1).format().background().style() == Qt.BrushStyle.NoBrush
    tab.commands.trigger("tbl.look_total")
    assert table.cellAt(3, 1).firstCursorPosition().charFormat().fontWeight() >= 700
    assert tab.commands.commands["tbl.look_total"].action.isChecked()
    # header off: the first row loses the style colours (and its bold/white text)
    tab.commands.trigger("tbl.look_header")
    assert table.cellAt(0, 1).firstCursorPosition().charFormat().foreground().color().name() != "#ffffff"
    tab.commands.trigger("tbl.look_header")
    # borders with the pen
    tab.editor.setTextCursor(table.cellAt(2, 1).firstCursorPosition())
    tab.tbl_style_combo.setCurrentIndex(tab.tbl_style_combo.findData("dashed"))
    tab.tbl_width_combo.setCurrentIndex(tab.tbl_width_combo.findData(1.5))
    tab.set_table_pen(color="#ff0000")
    tab.commands.trigger("tbl.border_outside")
    assert ta.get_side(table.cellAt(2, 1), "top") == ta.Pen("dashed", 1.5, "#ff0000")
    assert ta.get_side(table.cellAt(1, 1), "bottom") == ta.Pen("dashed", 1.5, "#ff0000")   # neighbour too
    assert tab.commands.commands["tbl.borders"].action.text() == "Viền ngoài"
    tab.commands.trigger("tbl.borders")   # repeats the last choice
    tab.commands.trigger("tbl.border_none")
    assert not ta.get_side(table.cellAt(2, 1), "left").visible
    tab.commands.trigger("tbl.border_all")
    # shading
    tab.shade_table_cells(QColor("#FFE699"))
    assert table.cellAt(2, 1).format().background().color().name() == "#ffe699"
    tab.commands.trigger("tbl.shading_none")
    assert table.cellAt(2, 1).format().background().style() == Qt.BrushStyle.NoBrush
    tab.shade_table_cells(QColor("#FFE699"))
    # one undo step per command
    before = ta.get_side(table.cellAt(2, 1), "top")
    tab.commands.trigger("tbl.border_none")
    tab.editor.undo()
    assert ta.get_side(table.cellAt(2, 1), "top") == before
    # DOCX
    again = _reopen(tab, tmp_path / "styled.docx")
    tbl = docx.Document(str(tmp_path / "styled.docx")).tables[0]._tbl
    xml = etree.tostring(tbl).decode()
    assert "tcBorders" in xml and 'w:val="dashed"' in xml and "tblLook" in xml
    assert tbl.tblPr.find(W + "tblBorders")[0].get(W + "val") == "nil"
    t2 = _first_table(again)
    assert t2.format().property(ta.PROP_CELL_BORDERS)
    assert ta.get_side(t2.cellAt(2, 1), "top") == ta.Pen("dashed", 1.5, "#ff0000")
    assert t2.cellAt(0, 1).format().background().color().name() == "#3b6bc2"
    assert t2.cellAt(2, 1).format().background().color().name() == "#ffe699"
    assert ta.table_look(t2) & ta.LOOK_TOTAL
    _done(tab, again)


def test_border_painter_and_gridlines(qapp, no_dialogs):
    tab, table = _table_tab()
    tab.commands.trigger("tbl.border_painter")
    assert tab.border_painter
    tab.set_table_pen("double", 2.25, "#00B050")
    rect = tab.layer.tables.cell_rect(table, 1, 1)
    assert rect is not None and rect.width() > 20 and rect.height() > 5
    assert tab.paint_border_at(QPointF(rect.center().x(), rect.bottom() - 1))
    assert ta.get_side(table.cellAt(1, 1), "bottom") == ta.Pen("double", 2.25, "#00b050")
    assert ta.get_side(table.cellAt(2, 1), "top") == ta.Pen("double", 2.25, "#00b050")
    QTest.keyClick(tab.editor, Qt.Key.Key_Escape)   # Esc leaves the painter
    assert not tab.border_painter
    tab.commands.trigger("tbl.border_none")
    tab.commands.commands["tbl.gridlines"].action.trigger()
    assert tab.table_gridlines
    img = QImage(tab.editor.size(), QImage.Format.Format_ARGB32)
    p = QPainter(img)
    tab.layer.tables.paint_gridlines(p, QPointF())
    p.end()
    tab.commands.commands["tbl.gridlines"].action.trigger()
    assert not tab.table_gridlines
    _done(tab)


def test_row_height_column_width_autofit_distribute(qapp, no_dialogs, tmp_path):
    tab, table = _table_tab()
    tab.editor.setTextCursor(table.cellAt(1, 0).firstCursorPosition())
    tab.tbl_height_spin.setValue(2.0)
    qapp.processEvents()
    assert abs(ta.row_height(table, 1) - ta.cm_px(2.0)) < 0.5
    assert table.cellAt(1, 2).format().property(ta.PROP_ROW_EXTRA) > 30   # shown as extra space
    rect = tab.layer.tables.cell_rect(table, 1, 0)
    assert abs(rect.height() - ta.cm_px(2.0)) < 6
    # typing more lines keeps the minimum (extra space shrinks), undo is not stuck
    steps = tab.data.qdoc.availableUndoSteps()
    tab.editor.textCursor().insertText("một\nhai\nba")
    qapp.processEvents()
    QTest.qWait(5)
    extra = float(table.cellAt(1, 0).format().property(ta.PROP_ROW_EXTRA) or 0)
    assert extra < table.cellAt(1, 2).format().property(ta.PROP_ROW_EXTRA) + 1 or extra == 0
    tab.editor.undo()
    qapp.processEvents()
    assert tab.data.qdoc.availableUndoSteps() <= steps + 1
    assert "một" not in ta.cell_text(table.cellAt(1, 0))
    # column width
    tab.tbl_width_spin.setValue(3.0)
    widths = tab.table_widths(table)
    assert abs(widths[0] - ta.cm_px(3.0)) < 3
    tab.commands.trigger("tbl.autofit_window")
    assert table.format().width().rawValue() == 100
    tab.commands.trigger("tbl.autofit_fixed")
    assert table.format().width().type() == table.format().width().Type.FixedLength
    tab.commands.trigger("tbl.autofit_content")
    assert table.format().width().type() == table.format().width().Type.VariableLength
    tab.commands.trigger("table.distribute_rows")
    hs = {round(ta.row_height(table, r)) for r in range(table.rows())}
    assert len(hs) == 1 and hs.pop() >= round(ta.cm_px(2.0))
    again = _reopen(tab, tmp_path / "rows.docx")
    trs = docx.Document(str(tmp_path / "rows.docx")).tables[0]._tbl.findall(W + "tr")
    h = trs[1].find(W + "trPr").find(W + "trHeight")
    assert h.get(W + "hRule") == "atLeast" and int(h.get(W + "val")) >= 1130
    t2 = _first_table(again)
    assert ta.row_height(t2, 1) >= ta.cm_px(2.0) - 1
    assert t2.cellAt(0, 1).format().property(ta.PROP_ROW_EXTRA)    # shown on open
    assert again.data.qdoc.availableUndoSteps() == 0 and not again.data.qdoc.isModified()
    _done(tab, again)


def test_alignment_margins_split_sort_formula_header(qapp, no_dialogs, monkeypatch, tmp_path):
    tab, table = _table_tab(5, 2)
    for r, v in enumerate(("Tên", "30", "1.200,5", "7", "")):
        cell = table.cellAt(r, 1)
        cur = QTextCursor(cell.firstCursorPosition())
        cur.setPosition(cell.lastPosition(), QTextCursor.MoveMode.KeepAnchor)
        cur.insertText(v)
    tab.editor.setTextCursor(table.cellAt(1, 1).firstCursorPosition())
    tab.commands.trigger("tbl.align_bottom_right")
    assert ta.cell_alignment(table, table.cellAt(1, 1)) == ("right", "bottom")
    # cell margins dialog

    def margins_exec(dlg):
        for k in ("top", "left", "bottom", "right"):
            dlg.mar[k].setValue(0.3)
        dlg.spacing_on.setChecked(True)
        dlg.spacing.setValue(0.1)
        return 1
    monkeypatch.setattr(ta.CellMarginsDialog, "exec", margins_exec)
    tab.commands.trigger("tbl.cell_margins")
    assert abs(ta.table_margins(table)[1] - ta.cm_px(0.3)) < 0.1
    assert table.format().cellSpacing() > 0
    # formula: sum of the numbers above (Vietnamese number style)

    def formula_exec(dlg):
        dlg.formula.setText("=SUM(ABOVE)")
        return 1
    monkeypatch.setattr(ta.FormulaDialog, "exec", formula_exec)
    tab.editor.setTextCursor(table.cellAt(4, 1).firstCursorPosition())
    tab.commands.trigger("tbl.formula")
    assert ta.cell_text(table.cellAt(4, 1)) == "1.237,5"
    assert tab.commands.commands["tbl.formula"].status == Status.PROTOTYPE

    def bad_exec(dlg):
        dlg.formula.setText("=A1+B2")
        return 1
    monkeypatch.setattr(ta.FormulaDialog, "exec", bad_exec)
    n = len(no_dialogs)
    tab.commands.trigger("tbl.formula")
    assert len(no_dialogs) == n + 1 and ta.cell_text(table.cellAt(4, 1)) == "1.237,5"
    # sort by column 2 as numbers, descending, header kept

    def sort_exec(dlg):
        dlg.column.setCurrentIndex(1)
        dlg.kind.setCurrentIndex(1)
        dlg.desc.setChecked(True)
        dlg.header.setChecked(True)
        return 1
    monkeypatch.setattr(ta.SortDialog, "exec", sort_exec)
    tab.commands.trigger("tbl.sort")
    assert [ta.cell_text(table.cellAt(r, 1)) for r in range(5)] == ["Tên", "1.237,5", "1.200,5", "30", "7"]
    # repeat header rows
    tab.editor.setTextCursor(table.cellAt(0, 0).firstCursorPosition())
    tab.commands.commands["tbl.repeat_header"].action.trigger()
    assert table.format().headerRowCount() == 1
    # split table above row 3
    tab.editor.setTextCursor(table.cellAt(3, 0).firstCursorPosition())
    tab.commands.trigger("tbl.split_table")
    t1 = _first_table(tab)
    t2 = tab.editor.textCursor().currentTable()
    assert t1.rows() == 3 and t2 is not None and t2.rows() == 2 and t2 is not t1
    assert ta.cell_text(t2.cellAt(0, 1)) == "30"
    again = _reopen(tab, tmp_path / "data.docx")
    d = docx.Document(str(tmp_path / "data.docx"))
    assert len(d.tables) == 2
    assert d.tables[0]._tbl.tblPr.find(W + "tblCellMar").find(W + "left").get(W + "w") == str(round(ta.cm_px(0.3) * 15))
    _done(tab, again)


def test_table_properties_dialog_all_tabs(qapp, no_dialogs, monkeypatch, tmp_path):
    tab, table = _table_tab()
    tab.editor.setTextCursor(table.cellAt(1, 1).firstCursorPosition())

    def props_exec(dlg):
        assert [dlg.tabs.tabText(i) for i in range(dlg.tabs.count())] == \
            ["Bảng", "Hàng", "Cột", "Ô", "Viền && nền", "Văn bản thay thế"]
        dlg.pref_width.setChecked(True)
        dlg.width_mode.setCurrentIndex(1)        # fixed
        dlg.width_value.setValue(12)
        dlg.align.setCurrentIndex(1)
        dlg.indent.setValue(0.5)
        dlg.row_h_on.setChecked(True)
        dlg.row_h.setValue(1.2)
        dlg.cell_own.setChecked(True)
        dlg.cmar["left"].setValue(0.5)
        dlg.cell_h.setCurrentIndex(1)
        dlg.cell_v.setCurrentIndex(1)
        dlg.b_style.setCurrentIndex(dlg.b_style.findData("dotted"))
        dlg.b_color.set_color("#7030a0")
        dlg._preset("outside")                    # outer lines of the selection with the pen
        dlg.cell_bg.set_color("#e2efda")
        dlg.cell_bg_none.setChecked(False)
        dlg.alt_title.setText("Bảng thử")
        dlg.alt_descr.setPlainText("Mô tả bảng")
        dlg.col_w_on.setChecked(True)
        dlg.col_w.setValue(4.0)
        return 1
    monkeypatch.setattr(ta.TableAdvancedDialog, "exec", props_exec)
    tab.commands.trigger("tbl.properties")
    fmt = table.format()
    assert fmt.property(ta.PROP_TBL_TITLE) == "Bảng thử" and abs(fmt.leftMargin() - ta.cm_px(0.5)) < 0.1
    assert abs(ta.row_height(table, 1) - ta.cm_px(1.2)) < 0.5
    assert ta.cell_alignment(table, table.cellAt(1, 1)) == ("center", "middle")
    assert ta.get_side(table.cellAt(1, 1), "top").style == "dotted"
    assert table.cellAt(1, 1).format().background().color().name() == "#e2efda"
    assert abs(ta.cell_margins(table, table.cellAt(1, 1))[1] - ta.cm_px(0.5)) < 0.1
    assert abs(tab.table_widths(table)[1] - ta.cm_px(4.0)) < 3
    # the context menu entry opens the same dialog
    tab.commands.trigger("table.settings")
    again = _reopen(tab, tmp_path / "props.docx")
    tblpr = docx.Document(str(tmp_path / "props.docx")).tables[0]._tbl.tblPr
    assert tblpr.find(W + "tblCaption").get(W + "val") == "Bảng thử"
    assert tblpr.find(W + "tblDescription").get(W + "val") == "Mô tả bảng"
    assert tblpr.find(W + "tblInd") is not None
    t2 = _first_table(again)
    assert t2.format().property(ta.PROP_TBL_TITLE) == "Bảng thử"
    assert abs(ta.cell_margins(t2, t2.cellAt(1, 1))[1] - ta.cm_px(0.5)) < 0.2
    assert ta.get_side(t2.cellAt(1, 1), "top").style == "dotted"
    _done(tab, again)


def test_not_implemented_table_commands_explain(qapp, no_dialogs):
    tab, _table = _table_tab()
    for cid in ("table.textdir_90", "table.textdir_270"):
        n = len(no_dialogs)
        tab.commands.trigger(cid)
        assert len(no_dialogs) == n + 1
    _done(tab)


# ------------------------------------------------------------------ text boxes / shape format
def _box_tab():
    tab = _tab()
    tab.editor.setPlainText("\n".join(f"Dòng {i}" for i in range(30)))
    tab.insert_floating_textbox("border")
    tab.layer.text_edit.selectAll()
    tab.layer.text_edit.insertPlainText("Hộp chữ nâng cao")
    tab.layer.finish_text_edit()
    f = tab.layer.floats[0]
    tab.ribbon.page_at(tab.shape_tab_index)
    tab.layer.select(f)
    return tab, f


def test_shape_tab_styles_fill_outline_effects(qapp, no_dialogs):
    tab, f = _box_tab()
    r = tab.ribbon
    assert r.tabs.isTabVisible(tab.shape_tab_index)
    spec = lambda: tab.data.session.specs[f.name]  # noqa: E731
    tab.commands.trigger("shp.style_6")            # dark blue, white text
    assert spec()["fill"] == "#3B6BC2" and spec()["color"] == "#FFFFFF" and not spec()["line"]
    assert all("color" not in run for p in spec()["rich"] for run in p["runs"])
    tab.commands.trigger("shp.text_style_2")       # white, blue outline, shadow
    assert spec()["text_outline"] == "#2F5597" and spec()["text_shadow"]
    assert tab.commands.commands["shp.text_shadow"].action.isChecked()
    tab.shape_fill(QColor("#FFF2CC"))
    tab.shape_gradient("linear_h")
    assert spec()["grad"] == "linear_h" and spec()["fill2"]
    tab.shape_transparency(25)
    assert spec()["fill_alpha"] == 75
    tab.shape_line(QColor("#C00000"))
    tab.shape_line_width(3.0)
    tab.shape_dash("dot")
    assert spec()["line"] == "#c00000" and spec()["line_w"] == 4.0 and spec()["dash"] == "dot"
    tab.shape_shadow("glow")
    tab.shape_round()
    assert spec()["shadow"] == "glow" and spec()["round"]
    tab.commands.trigger("shp.vert_vert270")
    tab.commands.trigger("shp.valign_middle")
    assert spec()["vert"] == "vert270" and spec()["valign"] == "middle"
    img = tab.layer.image(f.name)
    assert not img.isNull()
    # every change is one undo step
    tab.layer.undo()
    assert spec()["valign"] != "middle"
    # leaving the object hides the tab
    tab.layer.clear()
    assert not r.tabs.isTabVisible(tab.shape_tab_index)
    n = len(no_dialogs)
    tab.commands.trigger("shp.style_0")            # nothing selected: explains
    assert len(no_dialogs) == n + 1
    _done(tab)


def test_text_box_autofit_padding_and_effect_paint(qapp, no_dialogs):
    tab, f = _box_tab()
    tab.commands.trigger("shp.autofit")
    spec = tab.data.session.specs[f.name]
    assert spec["autofit"] == "shape" and f.h < 60   # one line of text: the box shrinks to it
    tab.layer.start_text_edit(f)
    tab.layer.text_edit.textCursor().insertText("\n2\n3\n4\n5")
    tab.layer.finish_text_edit()
    assert f.h > 80
    spec["pad"] = [20, 20, 20, 20]
    tab.layer.start_text_edit(f)
    ff = tab.layer.text_edit.document().rootFrame().frameFormat()
    assert ff.leftMargin() >= 18
    tab.layer.finish_text_edit()
    tab.shape_shadow("br")
    img = QImage(400, 300, QImage.Format.Format_ARGB32)
    img.fill(QColor("#FFFFFF"))
    p = QPainter(img)
    iobj.paint_object(p, QRectF(20, 20, 200, 100), tab.layer.image(f.name), tab.data.session.specs[f.name])
    p.end()
    assert img.pixelColor(224, 122) != QColor("#FFFFFF")    # shadow below right of the box
    _done(tab)


def test_position_size_selection_pane_and_hidden(qapp, no_dialogs, tmp_path):
    tab, f = _box_tab()
    hist = len(tab.layer.history)
    tab.commands.trigger("shp.pos_bottom_right")
    assert len(tab.layer.history) == hist + 1        # one undo step
    page = tab.data.session.page
    assert f.v_rel == "margin" and abs(f.x - (page.body_width_px - f.w)) < 1
    tab.shp_w_spin.setValue(8.0)
    assert abs(f.w - 8.0 * 96 / 2.54) < 1
    tab.shp_h_spin.setValue(3.0)
    assert abs(f.h - 3.0 * 96 / 2.54) < 1
    tab.layer.select(None)
    second = tab.layer.add_float(iobj.render_spec(iobj.default_spec("textbox", "shade")),
                                 iobj.default_spec("textbox", "shade"))
    tab.commands.trigger("shp.selection_pane")
    pane = tab.selection_pane
    assert pane.list.count() == 2 and pane.isVisible()
    pane.list.item(1).setCheckState(Qt.CheckState.Unchecked)   # the first box (listed last)
    assert f.hidden and tab.layer.float_at(tab.layer.rect(f).center(), allow_behind=True) is not f
    assert all(item[1] is not f for item in tab._print_floats())
    pane.list.setCurrentRow(0)
    assert tab.layer.sel is second
    again = _reopen(tab, tmp_path / "hidden.docx")
    xml = etree.tostring(docx.Document(str(tmp_path / "hidden.docx")).element.body).decode()
    assert 'hidden="1"' in xml
    assert sorted(x.hidden for x in again.layer.floats) == [False, True]
    pane._all(False)
    assert not f.hidden
    pane.close()
    _done(tab, again)


def test_shape_advanced_dialog_and_docx(qapp, no_dialogs, monkeypatch, tmp_path):
    from minioffice.modules.writer import shape_advanced as sa

    tab, f = _box_tab()

    def adv_exec(dlg):
        assert dlg.keys == ["size", "position", "wrap", "rotation", "fill", "text", "alt"]
        dlg.w.setValue(7.0)
        dlg.rot.setValue(15)
        dlg.fill_type.setCurrentIndex(dlg.fill_type.findData("gradient"))
        dlg.fill1.set_color("#FFFFFF")
        dlg.fill2.set_color("#3B6BC2")
        dlg.grad.setCurrentIndex(dlg.grad.findData("radial"))
        dlg.line_on.setChecked(True)
        dlg.line_color.set_color("#1F3864")
        dlg.dash.setCurrentIndex(dlg.dash.findData("dash"))
        dlg.shadow.setCurrentIndex(dlg.shadow.findData("b"))
        dlg.round.setChecked(True)
        dlg.pads["left"].setValue(0.5)
        dlg.vert.setCurrentIndex(dlg.vert.findData("vert"))
        dlg.valign.setCurrentIndex(dlg.valign.findData("bottom"))
        dlg.wrap_behind.setChecked(True)
        dlg.alt_title.setText("Ghi chú")
        dlg.alt_descr.setPlainText("Hộp chữ ghi chú")
        return 1
    monkeypatch.setattr(sa.ShapeAdvancedDialog, "exec", adv_exec)
    tab.commands.trigger("obj.settings")
    spec = tab.data.session.specs[f.name]
    assert abs(f.w - 7.0 * 96 / 2.54) < 1 and f.rot == 15 and f.behind
    assert spec["grad"] == "radial" and spec["dash"] == "dash" and spec["shadow"] == "b" and spec["round"]
    assert spec["vert"] == "vert" and spec["valign"] == "bottom" and abs(spec["pad"][0] - 18.9) < 0.2
    assert tab.data.session.images[f.name].title == "Ghi chú"
    tab.layer.undo()
    assert not tab.data.session.specs[f.name].get("round")
    tab.commands.trigger("obj.settings")
    out = tmp_path / "box.docx"
    again = _reopen(tab, out)
    body = etree.tostring(docx.Document(str(out)).element.body, encoding="unicode")
    for part in ('prst="roundRect"', "gradFill", 'path="circle"', 'prstDash val="dash"', "outerShdw",
                 'vert="vert"', 'anchor="b"', 'title="Ghi chú"', 'behindDoc="1"'):
        assert part in body, part
    f2 = again.layer.floats[0]
    s2 = again.data.session.specs[f2.name]
    assert s2["grad"] == "radial" and s2["vert"] == "vert" and s2["shadow"] == "b" and f2.behind
    assert again.data.session.images[f2.name].title == "Ghi chú"
    # the alt-text and position buttons open the dialog at their own tab
    seen = []
    monkeypatch.setattr(sa.ShapeAdvancedDialog, "exec", lambda dlg: seen.append(dlg.keys[dlg.tabs.currentIndex()]) or 0)
    again.layer.select(f2)
    for cid in ("shp.alt_text", "shp.position_more", "shp.wrap_more", "shp.rotate_more", "shp.margins",
                "shp.fill_more", "shp.size_more"):
        again.commands.trigger(cid)
    assert seen == ["alt", "position", "wrap", "rotation", "text", "fill", "size"]
    _done(tab, again)


def test_shape_not_implemented_commands_explain(qapp, no_dialogs):
    tab, _f = _box_tab()
    for cid in ("shp.link", "shp.group", "shp.wrap_square", "shp.wrap_tight", "shp.wrap_topbottom"):
        assert tab.commands.commands[cid].status == Status.NOT_IMPLEMENTED
        n = len(no_dialogs)
        tab.commands.trigger(cid)
        assert len(no_dialogs) == n + 1
    _done(tab)
