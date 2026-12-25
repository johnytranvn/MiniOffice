"""MiniWriter 1.5: style gallery toggling and table tools (insert menu, right-click menu, DOCX round trip)."""
from __future__ import annotations

import docx
import pytest
from PySide6.QtCore import QPointF
from PySide6.QtGui import QTextCharFormat, QTextCursor, QTextLength
from PySide6.QtWidgets import QDialog

from minioffice.modules.writer import tables as wt
from minioffice.modules.writer import writer_io
from minioffice.modules.writer.commands import Status
from minioffice.office_compatibility.document_importer import import_document
from minioffice.office_compatibility.format_detector import DocFormat


def _tab():
    from minioffice.modules.writer.widget import WriterTab

    return WriterTab()


def _checked(tab):
    return [lv for lv, b in tab.gallery.buttons.items() if b.isChecked()]


def _reopen(tab, path):
    assert writer_io.save(tab.data, path, DocFormat.DOCX) is not None
    from minioffice.modules.writer.widget import WriterTab

    return WriterTab(import_document(path))


def _first_table(tab):
    block = tab.data.qdoc.begin()
    while block.isValid():
        t = QTextCursor(block).currentTable()
        if t is not None:
            return t
        block = block.next()
    return None


# ------------------------------------------------------------------ style gallery
def test_heading_can_be_unselected(qapp, no_dialogs):
    tab = _tab()
    tab.editor.setPlainText("xin chào\ncập nhật heading 1")
    c = tab.editor.textCursor()
    c.movePosition(QTextCursor.MoveOperation.End)
    tab.editor.setTextCursor(c)
    tab.style_actions[1].trigger()
    assert c.block().blockFormat().headingLevel() == 1 and _checked(tab) == [1]
    tab.gallery.buttons[1].click()  # same style again -> back to Normal
    assert tab.editor.textCursor().blockFormat().headingLevel() == 0 and _checked(tab) == [0]
    tab.gallery.buttons[2].click()
    assert tab.editor.textCursor().blockFormat().headingLevel() == 2 and _checked(tab) == [2]
    tab.gallery.buttons[0].click()
    assert tab.editor.textCursor().blockFormat().headingLevel() == 0 and _checked(tab) == [0]
    # moving the caret only changes the highlight
    tab.gallery.buttons[3].click()
    c = tab.editor.textCursor()
    c.movePosition(QTextCursor.MoveOperation.Start)
    tab.editor.setTextCursor(c)
    assert _checked(tab) == [0]
    assert tab.data.qdoc.findBlockByNumber(1).blockFormat().headingLevel() == 3
    assert tab.data.qdoc.findBlockByNumber(0).blockFormat().headingLevel() == 0
    tab.set_unmodified()


# ------------------------------------------------------------------ insert menu
def test_insert_table_menu_items(qapp, no_dialogs):
    tab = _tab()
    page = tab.ribbon.page_at(tab.ribbon_index["insert"])
    from PySide6.QtWidgets import QToolButton

    btn = next(b for b in page.findChildren(QToolButton) if b.defaultAction() and b.defaultAction().text() == "Bảng")
    ids = [a.property("mo_command") for a in btn.menu().actions() if a.property("mo_command")]
    assert ids == ["table.custom", "table.draw", "table.erase", "table.text_to_table", "table.table_to_text",
                   "table.spreadsheet"]
    tab.set_unmodified()


def test_text_to_table_and_back(qapp, no_dialogs, monkeypatch):
    tab = _tab()
    tab.editor.setPlainText("Tên\tTuổi\tThành phố\nAn\t30\tHà Nội\nBình\t25\tHuế\nhết")
    c = tab.editor.textCursor()
    c.setPosition(0)
    c.setPosition(tab.data.qdoc.findBlockByNumber(2).position() + 3, QTextCursor.MoveMode.KeepAnchor)
    tab.editor.setTextCursor(c)
    monkeypatch.setattr(wt.TextToTableDialog, "exec", lambda self: 1)
    tab.commands.trigger("table.text_to_table")
    table = _first_table(tab)
    assert table is not None and (table.rows(), table.columns()) == (3, 3)
    assert tab.data.qdoc.toPlainText().endswith("hết")
    cur = QTextCursor(tab.data.qdoc)
    cur.setPosition(table.cellAt(2, 2).firstPosition())
    cur.movePosition(QTextCursor.MoveOperation.EndOfBlock, QTextCursor.MoveMode.KeepAnchor)
    assert cur.selectedText() == "Huế"
    tab.editor.setTextCursor(table.cellAt(0, 0).firstCursorPosition())
    tab.commands.trigger("table.table_to_text")
    assert _first_table(tab) is None
    assert tab.data.qdoc.toPlainText().split("\n")[:3] == ["Tên\tTuổi\tThành phố", "An\t30\tHà Nội", "Bình\t25\tHuế"]
    # no selection: explains instead of doing something
    n = len(no_dialogs)
    tab.editor.setTextCursor(QTextCursor(tab.data.qdoc))
    tab.commands.trigger("table.text_to_table")
    assert len(no_dialogs) == n + 1
    tab.set_unmodified()


def test_separators():
    assert wt.split_rows('a,"b,c",d\nx,y', ",") == [["a", "b,c", "d"], ["x", "y"]]
    assert wt.guess_separator("a;b;c\n1;2;3") == "semicolon"
    assert wt.guess_separator("a\tb") == "tab"


def test_insert_spreadsheet(qapp, no_dialogs, monkeypatch, tmp_path):
    import openpyxl
    from PySide6.QtWidgets import QFileDialog

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Mặt hàng", "Số lượng", "Giá"])
    ws.append(["Bút", 3, 1.5])
    ws.append(["Vở", 2, "=B3*2"])
    xlsx = tmp_path / "data.xlsx"
    wb.save(xlsx)
    csvf = tmp_path / "data.csv"
    csvf.write_text("a;b\n1;2\n", encoding="utf-8")
    assert wt.spreadsheet_rows(csvf) == [["a", "b"], ["1", "2"]]
    tab = _tab()
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: (str(xlsx), ""))
    tab.commands.trigger("table.spreadsheet")
    table = _first_table(tab)
    assert (table.rows(), table.columns()) == (3, 3)
    cur = QTextCursor(tab.data.qdoc)
    cur.setPosition(table.cellAt(1, 2).firstPosition())
    cur.movePosition(QTextCursor.MoveOperation.EndOfBlock, QTextCursor.MoveMode.KeepAnchor)
    assert cur.selectedText() == "1.5"
    bad = tmp_path / "bad.xlsx"
    bad.write_bytes(b"not a zip")
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: (str(bad), ""))
    tab.commands.trigger("table.spreadsheet")
    assert no_dialogs[-1][0] == "warning"
    tab.set_unmodified()


def test_draw_table_dialog(qapp, no_dialogs, monkeypatch):
    def fake_exec(dlg):
        cv = dlg.canvas
        cv.add_stroke(QPointF(20, 20), QPointF(420, 220))       # outer box
        cv.add_stroke(QPointF(30, 120), QPointF(410, 121))      # row line
        cv.add_stroke(QPointF(120, 30), QPointF(121, 210))      # column line at 25 %
        cv.add_stroke(QPointF(320, 30), QPointF(321, 210))      # column line at 75 %
        assert cv.erase_at(QPointF(320, 100))                   # erase that one again
        return 1

    monkeypatch.setattr(wt.DrawTableDialog, "exec", fake_exec)
    tab = _tab()
    tab.commands.trigger("table.draw")
    table = _first_table(tab)
    assert (table.rows(), table.columns()) == (2, 2)
    widths = [c.rawValue() for c in table.format().columnWidthConstraints()]
    assert abs(widths[0] - 25) < 1 and abs(widths[1] - 75) < 1
    tab.set_unmodified()


def test_eraser_merges_cells(qapp, no_dialogs):
    tab = _tab()
    tab.insert_table_size(3, 3)
    table = _first_table(tab)
    tab.commands.trigger("table.erase")
    assert tab.table_eraser
    cur = table.cellAt(0, 0).firstCursorPosition()
    assert tab.erase_table_line(cur, "right")
    assert table.cellAt(0, 0).columnSpan() == 2
    assert tab.erase_table_line(table.cellAt(1, 2).firstCursorPosition(), "down")
    assert table.cellAt(1, 2).rowSpan() == 2
    assert not tab.erase_table_line(table.cellAt(0, 2).firstCursorPosition(), "right")  # no neighbour
    tab.commands.trigger("table.erase")
    assert not tab.table_eraser
    tab.set_unmodified()


# ------------------------------------------------------------------ right-click menu
def test_context_menu_entries(qapp, no_dialogs):
    tab = _tab()
    tab.insert_table_size(3, 3)
    menu = tab.table_context_menu(tab.editor)
    texts = [a.text() for a in menu.actions() if a.text()]
    for label in ("Cắt", "Sao chép", "Dán", "In vùng chọn", "Chọn", "Chèn", "Xóa", "Gộp ô", "Tách ô...",
                  "Phân bố đều hàng", "Phân bố đều cột", "Căn chữ trong ô", "Hướng chữ", "Chèn chú thích",
                  "Cài đặt nâng cao của bảng...", "Thêm nhận xét", "Cài đặt nâng cao của đoạn văn...",
                  "Định dạng theo kiểu"):
        assert label in texts, label
    sub = {a.text(): a.menu() for a in menu.actions() if a.menu()}
    assert [a.text() for a in sub["Chọn"].actions()] == ["Chọn ô", "Chọn hàng", "Chọn cột", "Chọn bảng"]
    assert len(sub["Chèn"].actions()) == 4 and len(sub["Xóa"].actions()) == 3
    # not implemented entries explain themselves and change nothing
    assert tab.table_action("distribute_rows").property("mo_status") == Status.AVAILABLE.value
    for key in ("textdir_90", "textdir_270"):
        act = tab.table_action(key)
        assert act.property("mo_status") == Status.NOT_IMPLEMENTED.value
        n = len(no_dialogs)
        act.trigger()
        assert len(no_dialogs) == n + 1
    tab.set_unmodified()


def test_select_insert_delete_split(qapp, no_dialogs, monkeypatch):
    tab = _tab()
    tab.insert_table_size(2, 3)
    table = _first_table(tab)
    tab.editor.setTextCursor(table.cellAt(1, 1).firstCursorPosition())
    tab.commands.trigger("table.select_row")
    assert tab.editor.textCursor().selectedTableCells() == (1, 1, 0, 3)
    tab.editor.setTextCursor(table.cellAt(1, 1).firstCursorPosition())
    tab.commands.trigger("table.select_column")
    assert tab.editor.textCursor().selectedTableCells() == (0, 2, 1, 1)
    tab.commands.trigger("table.select_table")
    assert tab.editor.textCursor().selectedTableCells() == (0, 2, 0, 3)
    tab.commands.trigger("table.merge")  # whole table selected -> one cell
    assert table.cellAt(0, 0).rowSpan() == 2 and table.cellAt(0, 0).columnSpan() == 3
    # split it into 2 × 3 again via the dialog
    tab.editor.setTextCursor(table.cellAt(0, 0).firstCursorPosition())

    def split_exec(dlg):
        dlg.rows.setValue(2)
        dlg.cols.setValue(3)
        return 1

    monkeypatch.setattr(wt.SplitCellDialog, "exec", split_exec)
    tab.commands.trigger("table.split")
    assert table.cellAt(1, 2).rowSpan() == 1 and table.cellAt(1, 2).columnSpan() == 1
    # split a plain cell into two columns: the grid grows, other rows keep one cell
    tab.editor.setTextCursor(table.cellAt(0, 0).firstCursorPosition())

    def split2(dlg):
        dlg.rows.setValue(1)
        dlg.cols.setValue(2)
        return 1

    monkeypatch.setattr(wt.SplitCellDialog, "exec", split2)
    tab.commands.trigger("table.split")
    assert table.columns() == 4 and table.cellAt(1, 0).columnSpan() == 2
    tab.editor.setTextCursor(table.cellAt(0, 0).firstCursorPosition())
    tab.commands.trigger("table.row_below")
    assert table.rows() == 3
    tab.commands.trigger("table.del_table")
    assert _first_table(tab) is None
    tab.set_unmodified()


def test_layout_settings_roundtrip(qapp, no_dialogs, monkeypatch, tmp_path):
    tab = _tab()
    tab.editor.setPlainText("trước bảng")
    c = tab.editor.textCursor()
    c.movePosition(QTextCursor.MoveOperation.End)
    tab.editor.setTextCursor(c)
    tab.insert_table_size(3, 2)
    table = _first_table(tab)
    tab.editor.setTextCursor(table.cellAt(1, 1).firstCursorPosition())
    tab.editor.textCursor().insertText("giữa")
    tab.commands.trigger("table.valign_middle")
    assert table.cellAt(1, 1).format().verticalAlignment() == QTextCharFormat.VerticalAlignment.AlignMiddle

    from minioffice.modules.writer import table_advanced as ta

    def settings_exec(dlg):
        dlg.pref_width.setChecked(True)
        dlg.width_mode.setCurrentIndex(0)   # percent
        dlg.width_value.setValue(60)
        dlg.align.setCurrentIndex(1)
        dlg.b_scope.setCurrentIndex(1)      # whole table
        dlg._preset("none")
        dlg.header_rows.setValue(1)
        for k in ("top", "left", "bottom", "right"):
            dlg.mar[k].setValue(6 * 2.54 / 96)
        return 1

    monkeypatch.setattr(ta.TableAdvancedDialog, "exec", settings_exec)
    tab.commands.trigger("table.settings")
    fmt = table.format()
    assert fmt.width().type() == QTextLength.Type.PercentageLength and fmt.width().rawValue() == 60
    assert fmt.headerRowCount() == 1 and fmt.border() == 0
    assert not ta.get_side(table.cellAt(1, 1), "top").visible
    tab.commands.trigger("table.distribute_cols")
    out = tmp_path / "table.docx"
    again = _reopen(tab, out)
    d = docx.Document(str(out))
    tbl = d.tables[0]._tbl
    ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    assert tbl.tblPr.find(ns + "jc").get(ns + "val") == "center"
    assert tbl.tblPr.find(ns + "tblW").get(ns + "type") == "pct"
    assert tbl.tblPr.find(ns + "tblBorders")[0].get(ns + "val") == "nil"
    assert tbl.findall(ns + "tr")[0].find(ns + "trPr").find(ns + "tblHeader") is not None
    assert d.tables[0].cell(1, 1)._tc.tcPr.find(ns + "vAlign").get(ns + "val") == "center"
    t2 = _first_table(again)
    assert t2.format().headerRowCount() == 1 and t2.format().border() == 0
    assert not ta.get_side(t2.cellAt(1, 1), "top").visible
    assert t2.cellAt(1, 1).format().verticalAlignment() == QTextCharFormat.VerticalAlignment.AlignMiddle
    tab.set_unmodified()
    again.set_unmodified()


def test_table_caption_below(qapp, no_dialogs, monkeypatch, tmp_path):
    from PySide6.QtWidgets import QInputDialog

    tab = _tab()
    tab.editor.setPlainText("đoạn đầu\nđoạn sau")
    c = tab.editor.textCursor()
    c.setPosition(tab.data.qdoc.findBlockByNumber(0).length() - 1)
    tab.editor.setTextCursor(c)
    c.insertBlock()
    tab.editor.setTextCursor(c)
    tab.insert_table_size(2, 2)
    monkeypatch.setattr(QInputDialog, "getText", lambda *a, **k: ("Danh sách", True))
    tab.commands.trigger("table.caption")
    table = _first_table(tab)
    after = tab.data.qdoc.findBlock(table.lastPosition() + 1)
    assert after.text() == "Bảng 1: Danh sách"
    assert after.next().text() in ("", "đoạn sau")
    assert "đoạn sau" in tab.data.qdoc.toPlainText()
    tab.set_unmodified()


def test_print_selection_and_outside_table(qapp, no_dialogs, monkeypatch):
    from PySide6.QtPrintSupport import QPrintDialog

    monkeypatch.setattr(QPrintDialog, "exec", lambda self: 0)
    tab = _tab()
    tab.editor.setPlainText("abc")
    tab.editor.selectAll()
    tab.commands.trigger("table.print_selection")
    n = len(no_dialogs)
    tab.commands.trigger("table.select_row")  # caret not in a table: says so
    assert len(no_dialogs) == n + 1
    tab.set_unmodified()


@pytest.mark.parametrize("key", ["custom", "settings", "split"])
def test_dialogs_cancel_cleanly(qapp, no_dialogs, monkeypatch, key):
    monkeypatch.setattr(QDialog, "exec", lambda self: 0)
    tab = _tab()
    tab.insert_table_size(2, 2)
    before = tab.data.qdoc.toHtml()
    tab.commands.trigger("table." + key)
    assert tab.data.qdoc.toHtml() == before
    tab.set_unmodified()
