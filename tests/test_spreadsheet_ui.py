"""MiniSpreadsheet user interface: real mouse and keyboard events on the real widgets."""
from __future__ import annotations

from pathlib import Path

import pytest
from PySide6.QtCore import QEvent, QPoint, QPointF, Qt
from PySide6.QtGui import QHoverEvent, QWheelEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QInputDialog, QMenu, QToolButton

from minioffice.ui.theme import apply_theme

TABS = ["file", "home", "insert", "layout", "formula", "data", "review", "protect", "view", "plugins", "ai"]
LEFT, CTRL, SHIFT, NONE = (Qt.MouseButton.LeftButton, Qt.KeyboardModifier.ControlModifier, Qt.KeyboardModifier.ShiftModifier,
                           Qt.KeyboardModifier.NoModifier)


def make_tab():
    from minioffice.modules.sheet.widget import SheetTab

    t = SheetTab()
    rows = [["Tháng", "Doanh thu", "Chi phí", "Lợi nhuận"]] + [[f"T{i}", 1000 * i, 700 * i, f"=B{i + 1}-C{i + 1}"] for i in range(1, 7)]
    for r, row in enumerate(rows, 1):
        for c, v in enumerate(row, 1):
            t.ws.cell(r, c).value = v
    t.doc.has_formulas = True
    t._refresh_after(True)
    t.resize(1400, 820)
    t.show()
    QApplication.processEvents()
    return t


@pytest.fixture()
def tab(qapp, no_dialogs):
    apply_theme(qapp, "light")
    t = make_tab()
    yield t
    t.close_resources()
    t.close()
    t.deleteLater()
    qapp.sendPostedEvents(None, QEvent.Type.DeferredDelete)


def point(t, r, c) -> QPoint:
    return t.view.area_rect((r, c, r, c)).center().toPoint()


def click(t, r, c, mod=NONE) -> None:
    QTest.mouseClick(t.view.viewport(), LEFT, mod, point(t, r, c))


def drag(w, a: QPoint, b: QPoint, mod=NONE) -> None:
    QTest.mousePress(w, LEFT, mod, a)
    QTest.mouseMove(w, (a + b) / 2)
    QTest.mouseMove(w, b)
    QTest.mouseRelease(w, LEFT, mod, b)


def keys(t, text) -> None:
    QTest.keyClicks(QApplication.focusWidget() or t.view, text)


def val(t, r, c):
    return t.doc.value(t.ws, r, c)


# ------------------------------------------------------ window and ribbon
def test_opens_in_minioffice(qapp, no_dialogs):
    from minioffice.modules.sheet.widget import SheetTab
    from minioffice.ui.main_window import MainWindow

    w = MainWindow()
    w.show()
    w.new_document("sheet")
    t = w.tabs.currentWidget()
    assert isinstance(t, SheetTab)
    for part in (t.header, t.ribbon, t.formula_bar, t.name_box, t.left, t.workspace, t.tab_row, t.right, t.status):
        assert part.isVisible()
    w.new_document("writer")
    w.new_document("slides")
    assert w.tabs.count() == 4
    w.close()


def test_all_tabs_have_groups_and_commands(tab):
    assert list(tab.tab_index) == TABS and tab.ribbon.tabs.count() == 11
    assert not tab.ribbon.is_built(tab.tab_index["data"])  # built the first time it is opened
    used = set()
    for key, i in tab.tab_index.items():
        rect = tab.ribbon.tabs.tabRect(i)
        QTest.mouseClick(tab.ribbon.tabs, LEFT, NONE, rect.center())
        assert tab.ribbon.stack.currentIndex() == i
        page = tab.ribbon.page_at(i)
        titles = [w.text() for w in page.findChildren(object) if w.objectName() == "RibbonGroupTitle"]
        assert titles and all(titles), key
        buttons = page.findChildren(QToolButton)
        assert len(buttons) >= 7, key
        for b in buttons:
            assert b.toolTip(), (key, b.text())
            assert not b.icon().isNull() or b.text(), key
            assert b.menu() is not None or b.defaultAction() is not None, (key, b.text())
            used.add(b.defaultAction())
    assert len(used) > 120


def test_command_status_is_honest(tab, no_dialogs):
    from minioffice.modules.writer.commands.command_manager import Status

    todo = [c for c in tab.commands.commands.values() if c.status == Status.NOT_IMPLEMENTED]
    assert todo
    for c in todo:
        before, no_dialogs[:] = tab.undo.count(), []
        c.action.trigger()
        assert no_dialogs and tab.undo.count() == before  # says so, and changes nothing
        assert c.note or "chưa" in no_dialogs[0][1]
    for cid, path in tab.commands.paths.items():
        assert callable(tab.commands.resolve(path)), cid


def test_hover_and_pressed_states(tab):
    b = next(w for w in tab.ribbon.page_at(1).findChildren(QToolButton) if w.defaultAction() is tab.commands.action("home.cut"))
    c = b.rect().center()
    plain = b.grab().toImage()
    QTest.mouseMove(b, c)
    qe = QHoverEvent(QEvent.Type.HoverEnter, QPointF(c), QPointF(b.mapToGlobal(c)), QPointF(-1, -1))
    QApplication.sendEvent(b, qe)
    b.setAttribute(Qt.WidgetAttribute.WA_UnderMouse)
    assert b.grab().toImage() != plain
    QTest.mousePress(b, LEFT, NONE, c)
    assert b.isDown()
    QTest.mouseRelease(b, LEFT, NONE, b.rect().bottomRight() + QPoint(50, 50))
    assert not b.isDown()


def test_menus_open_and_close(tab):
    page = tab.ribbon.page_at(1)
    menus = [b for b in page.findChildren(QToolButton) if b.menu() is not None]
    assert len(menus) >= 8
    for b in menus:
        m = b.menu()
        m.popup(b.mapToGlobal(b.rect().bottomLeft()))
        assert m.isVisible() and m.actions()
        QTest.keyClick(m, Qt.Key.Key_Escape)
        assert not m.isVisible()


def test_collapse_ribbon_and_sidebars(tab):
    tab.commands.action("view.collapse").trigger()
    assert not tab.ribbon.stack.isVisible()
    tab.ribbon.tabs.tabBarDoubleClicked.emit(1)
    assert tab.ribbon.stack.isVisible() and not tab.commands.action("view.collapse").isChecked()
    for key in ("nav", "search", "sheets", "structure", "names", "comments"):
        tab.left.show_page(key)
        assert tab.left.panel.isVisible() and tab.left.current == key
    tab.left.show_page(None)
    assert not tab.left.panel.isVisible()
    assert tab.right.is_open()
    tab.commands.action("view.right_panel").trigger()
    assert not tab.right.is_open()
    for kind in ("cell", "table", "chart", "image", "shape"):
        tab.right.show_page(kind)
        assert tab.right.is_open() and tab.right.current == "cell"  # nothing else is selected to show
    tab.commands.action("view.formula_bar").trigger()
    assert not tab.formula_bar.isVisible()


def test_resize_window(tab):
    for size in ((820, 520), (1900, 1000), (1100, 650)):
        tab.resize(*size)
        QApplication.processEvents()
        assert tab.view.viewport().width() > 100 and tab.view.viewport().height() > 60
        assert tab.status.geometry().bottom() <= tab.height()


def test_light_dark(tab, qapp):
    light = tab.grab().toImage()
    apply_theme(qapp, "dark")
    QApplication.processEvents()
    dark = tab.grab().toImage()
    p = point(tab, 20, 6)
    p = tab.view.viewport().mapTo(tab, p)
    assert light.pixelColor(p).lightness() > 200 and dark.pixelColor(p).lightness() < 80
    apply_theme(qapp, "light")


# -------------------------------------------------------------- selection
def test_click_and_drag_selection(tab):
    click(tab, 3, 2)
    assert tab.sel.current() == (3, 2) and tab.name_box.text() == "B3" and tab.formula.text() == "2000"
    drag(tab.view.viewport(), point(tab, 2, 2), point(tab, 5, 3))
    assert tab.sel.bounds() == (2, 2, 5, 3)
    click(tab, 6, 4, CTRL)
    assert len(tab.sel.areas()) == 2
    click(tab, 2, 2)
    click(tab, 4, 4, SHIFT)
    assert tab.sel.bounds() == (2, 2, 4, 4)


def test_header_selection(tab):
    hh, vh = tab.view.horizontalHeader(), tab.view.verticalHeader()
    QTest.mouseClick(hh.viewport(), LEFT, NONE, QPoint(hh.sectionViewportPosition(1) + 20, 8))
    assert tab.sel.kind() == "cols" and tab.sel.cols() == [2]
    QTest.mouseClick(vh.viewport(), LEFT, NONE, QPoint(8, vh.sectionViewportPosition(3) + 8))
    assert tab.sel.kind() == "rows" and tab.sel.rows() == [4]
    tab.ctl.clip.select_all()
    assert tab.sel.bounds()[:2] == (1, 1)


def test_keyboard_navigation(tab):
    click(tab, 1, 1)
    v = tab.view
    QTest.keyClick(v, Qt.Key.Key_Right)
    QTest.keyClick(v, Qt.Key.Key_Down)
    assert tab.sel.current() == (2, 2)
    QTest.keyClick(v, Qt.Key.Key_Down, CTRL)
    assert tab.sel.current() == (7, 2)
    QTest.keyClick(v, Qt.Key.Key_Up, SHIFT)
    assert tab.sel.bounds() == (6, 2, 7, 2)
    QTest.keyClick(v, Qt.Key.Key_End, CTRL)
    assert tab.sel.current() == (7, 4)
    QTest.keyClick(v, Qt.Key.Key_Home)
    assert tab.sel.current() == (7, 1)
    QTest.keyClick(v, Qt.Key.Key_PageDown)
    assert tab.sel.current()[0] > 20


# ---------------------------------------------------------------- editing
def test_type_in_cell(tab):
    click(tab, 10, 1)
    QTest.keyClick(tab.view, "4")
    ed = tab.active_editor()
    assert ed is not None and ed.text() == "4" and tab.formula.text() == "4"
    QTest.keyClicks(ed, "2")
    QTest.keyClick(ed, Qt.Key.Key_Return)
    assert val(tab, 10, 1) == 42 and tab.sel.current() == (11, 1)
    tab.commands.action("home.undo").trigger()
    assert val(tab, 10, 1) is None
    tab.commands.action("home.redo").trigger()
    assert val(tab, 10, 1) == 42


def test_edit_cell_double_click_and_escape(tab):
    QTest.mouseDClick(tab.view.viewport(), LEFT, NONE, point(tab, 2, 1))
    ed = tab.active_editor()
    assert ed.text() == "T1"
    QTest.keyClicks(ed, "x")
    QTest.keyClick(ed, Qt.Key.Key_Escape)
    assert val(tab, 2, 1) == "T1" and tab.active_editor() is None
    QTest.keyClick(tab.view, Qt.Key.Key_F2)
    ed = tab.active_editor()
    QTest.keyClicks(ed, "!")
    QTest.keyClick(ed, Qt.Key.Key_Tab)
    assert val(tab, 2, 1) == "T1!" and tab.sel.current() == (2, 2)
    QTest.keyClick(tab.view, Qt.Key.Key_Delete)
    assert val(tab, 2, 2) is None and val(tab, 2, 4) == -700


def test_formula_in_cell_with_pointing(tab):
    click(tab, 9, 2)
    QTest.keyClick(tab.view, "=")
    ed = tab.active_editor()
    QTest.keyClicks(ed, "SUM(")
    drag(tab.view.viewport(), point(tab, 2, 2), point(tab, 7, 2))
    assert ed.text().startswith("=SUM(B2:B7"), ed.text()
    assert tab.ref_spans
    QTest.keyClick(ed, Qt.Key.Key_Return)
    assert tab.ws["B9"].value == "=SUM(B2:B7)" and val(tab, 9, 2) == 21000


def test_formula_bar_and_name_box(tab):
    click(tab, 9, 3)
    QTest.mouseClick(tab.formula, LEFT)
    tab.formula.setText("=MAX(C2:C7)")
    QTest.keyClick(tab.formula, Qt.Key.Key_Return)
    assert val(tab, 9, 3) == 4200 and tab.sel.current() == (10, 3)
    tab.name_box.setFocus()
    tab.name_box.setText("B2:C4")
    QTest.keyClick(tab.name_box, Qt.Key.Key_Return)
    assert tab.sel.bounds() == (2, 2, 4, 3)
    tab.name_box.setText("Thu")
    QTest.keyClick(tab.name_box, Qt.Key.Key_Return)
    assert "Thu" in tab.doc.names()
    click(tab, 1, 1)
    tab.name_box.setText("Thu")
    QTest.keyClick(tab.name_box, Qt.Key.Key_Return)
    assert tab.sel.bounds() == (2, 2, 4, 3)
    click(tab, 12, 1)
    tab.formula.setText("=SUM(Thu)")
    tab._commit_formula()
    assert val(tab, 12, 1) == 6000 + 4200


def test_bad_formula_is_refused(tab, no_dialogs):
    click(tab, 9, 1)
    QTest.keyClick(tab.view, "=")
    ed = tab.active_editor()
    QTest.keyClicks(ed, "1+*2")
    QTest.keyClick(ed, Qt.Key.Key_Return)
    assert no_dialogs and tab.active_editor() is ed
    QTest.keyClick(ed, Qt.Key.Key_Escape)
    assert val(tab, 9, 1) is None


def test_formula_to_other_sheet(tab):
    first = tab.ws
    tab.add_sheet()
    second = tab.ws
    tab.show_sheet(first)
    click(tab, 9, 1)
    QTest.keyClick(tab.view, "=")
    tab.show_sheet(second)
    click(tab, 2, 2)
    tab.commit_formula(1, 0)
    assert tab.ws is first and str(first["A9"].value).upper() == f"={second.title.upper()}!B2"


# ------------------------------------------------------------ rows, columns
def test_column_width_and_row_height_by_mouse(tab):
    hh, vh = tab.view.horizontalHeader(), tab.view.verticalHeader()
    x = hh.sectionViewportPosition(1) + hh.sectionSize(1) - 1
    w = hh.sectionSize(1)
    drag(hh.viewport(), QPoint(x, 8), QPoint(x + 60, 8))
    assert abs(hh.sectionSize(1) - w - 60) <= 4 and tab.ws.column_dimensions["B"].width
    y = vh.sectionViewportPosition(2) + vh.sectionSize(2) - 1
    h = vh.sectionSize(2)
    drag(vh.viewport(), QPoint(8, y), QPoint(8, y + 30))
    assert abs(vh.sectionSize(2) - h - 30) <= 3 and tab.ws.row_dimensions[3].height
    tab.undo.undo()
    tab.undo.undo()
    assert vh.sectionSize(2) == h and hh.sectionSize(1) == w


def test_insert_delete_rows_moves_formulas(tab):
    tab.sel.select((3, 1, 3, 4))
    tab.ctl.cells.insert_rows()
    assert tab.ws["D4"].value == "=B4-C4" and val(tab, 4, 4) == 600
    tab.ctl.cells.delete_rows()
    assert tab.ws["D3"].value == "=B3-C3"
    tab.ctl.cells.insert_cols()
    assert tab.ws["E3"].value == "=C3-D3"
    for _ in range(3):
        tab.commands.action("home.undo").trigger()
    assert tab.ws["D3"].value == "=B3-C3" and tab.undo.index() == 0


def test_hide_rows_and_freeze(tab):
    tab.sel.select((3, 1, 4, 1))
    tab.ctl.cells.hide_rows()
    assert tab.view.isRowHidden(2) and tab.view.isRowHidden(3)
    tab.sel.select((2, 1, 5, 1))
    tab.ctl.cells.unhide_rows()
    assert not tab.view.isRowHidden(2)
    click(tab, 2, 2)
    tab.commands.action("view.freeze").trigger()
    assert set(tab.view.panes) == {"top", "left", "corner"}
    tab.view.verticalScrollBar().setValue(600)
    QApplication.processEvents()
    assert tab.view.panes["corner"].rowAt(5) == 0
    pane = tab.view.panes["top"]
    QTest.mouseClick(pane.viewport(), LEFT, NONE, pane.area_rect((1, 3, 1, 3)).center().toPoint())
    assert tab.sel.current() == (1, 3)
    tab.ctl.view.freeze_panes()
    assert not tab.view.panes


# ------------------------------------------------------------------ sheets
def test_sheet_tabs(tab, monkeypatch):
    tab.commands.action("insert.sheet").trigger()
    assert len(tab.doc.wb.worksheets) == 2 and tab.sheet_tabs.count() == 2 and tab.sheet_tabs.currentIndex() == 1
    monkeypatch.setattr(QInputDialog, "getText", lambda *a, **k: ("Báo cáo", True))
    tab.sheet_tabs.tabBarDoubleClicked.emit(1)
    assert tab.ws.title == "Báo cáo" and tab.sheet_tabs.tabText(1) == "Báo cáo"
    tab.ctl.cells.duplicate_sheet()
    assert len(tab.doc.wb.worksheets) == 3
    tab.ctl.cells.delete_sheet()
    assert len(tab.doc.wb.worksheets) == 2
    tab.commands.action("home.undo").trigger()
    assert len(tab.doc.wb.worksheets) == 3
    QTest.mouseClick(tab.sheet_tabs, LEFT, NONE, tab.sheet_tabs.tabRect(0).center())
    assert tab.ws is tab.doc.wb.worksheets[0]
    tab.ctl.cells.tab_color("FF0000")
    assert tab.ws.sheet_properties.tabColor.rgb.endswith("FF0000")
    tab.ctl.cells.hide_sheet()
    assert tab.doc.wb.worksheets[0].sheet_state == "hidden" and tab.ws is not tab.doc.wb.worksheets[0]
    tab.ctl.cells.unhide_sheet(tab.doc.wb.worksheets[0].title)
    assert tab.doc.wb.worksheets[0].sheet_state == "visible"
    QTest.keyClick(tab.view, Qt.Key.Key_PageDown, CTRL)
    assert tab.ws is tab.doc.wb.worksheets[1]


def test_rename_updates_formulas(tab):
    first = tab.ws.title
    tab.add_sheet()
    tab.commit_text(1, 1, f"={first}!B2*2")
    tab.ctl.cells.rename_sheet(tab.doc.wb.worksheets[0], "Số liệu")
    assert "Số liệu" in tab.ws["A1"].value and val(tab, 1, 1) == 2000


# --------------------------------------------------------- zoom and scrolling
def test_zoom(tab):
    w = tab.view.columnWidth(1)
    tab.status.slider.setValue(tab.status.slider.maximum())
    assert tab.zoom > 1.9 and tab.view.columnWidth(1) > 1.9 * w
    tab.ctl.view.zoom_100()
    assert tab.view.columnWidth(1) == w
    vp = tab.view.viewport()
    e = QWheelEvent(QPointF(100, 100), QPointF(vp.mapToGlobal(QPoint(100, 100))), QPoint(), QPoint(0, 120), Qt.MouseButton.NoButton, CTRL,
                    Qt.ScrollPhase.NoScrollPhase, False)
    QApplication.sendEvent(vp, e)
    assert tab.zoom > 1.0


def test_scrolling(tab):
    vp = tab.view.viewport()

    def wheel(dy, mod):
        QApplication.sendEvent(vp, QWheelEvent(QPointF(100, 100), QPointF(vp.mapToGlobal(QPoint(100, 100))), QPoint(), QPoint(0, dy),
                                               Qt.MouseButton.NoButton, mod, Qt.ScrollPhase.NoScrollPhase, False))

    wheel(-360, NONE)
    assert tab.view.verticalScrollBar().value() > 0
    wheel(-360, SHIFT)
    assert tab.view.horizontalScrollBar().value() > 0
    tab.sel.select((900, 60, 900, 60))
    QApplication.processEvents()
    assert tab.view.model().rowCount() >= 900
    assert tab.view.viewport().rect().intersects(tab.view.area_rect((900, 60, 900, 60)).toRect())


def test_context_menus(tab):
    def names(m: QMenu) -> str:
        return "|".join(a.text() for a in m.actions())

    click(tab, 2, 2)
    cell = names(tab.menus.build())
    tab.sel.select((2, 2, 4, 3))
    block = names(tab.menus.build())
    tab.sel.select((3, 1, 3, tab.model().columnCount()))
    row = names(tab.menus.build())
    tab.sel.select((1, 2, tab.model().rowCount(), 2))
    col = names(tab.menus.build())
    assert len({cell, block, row, col}) == 4
    assert "hàng" in row.lower() and "cột" in col.lower()
    assert "Đổi tên" in names(tab.menus.sheet(0))


def test_status_bar(tab):
    tab.sel.select((2, 2, 7, 2))
    tab._update_stats()
    text = " ".join(w.text() for w in tab.status.findChildren(object) if hasattr(w, "text") and w.isVisible())
    for part in ("6", "3500", "21000", "1000", "6000"):
        assert part in text, (part, text)


def test_shortcuts(tab):
    tab.activateWindow()
    click(tab, 2, 2)
    QTest.keyClick(tab.view, Qt.Key.Key_B, CTRL)
    assert tab.ws["B2"].font.b
    QTest.keyClick(tab.view, Qt.Key.Key_C, CTRL)
    click(tab, 10, 6)
    QTest.keyClick(tab.view, Qt.Key.Key_V, CTRL)
    assert val(tab, 10, 6) == 1000 and tab.ws["F10"].font.b
    QTest.keyClick(tab.view, Qt.Key.Key_Z, CTRL)
    assert val(tab, 10, 6) is None
    tab.sel.select((8, 2, 8, 2))
    tab.commands.action("home.autosum").trigger()
    tab.finish_editing()
    assert val(tab, 8, 2) == 21000


def test_read_only_mode(tab, no_dialogs):
    tab.set_read_only(True)
    click(tab, 2, 2)
    QTest.keyClick(tab.view, "9")
    assert val(tab, 2, 2) == 1000 and not tab.commands.action("home.bold").isEnabled()
    tab.set_read_only(False)
    assert tab.commands.action("home.bold").isEnabled()


# ------------------------------------------------------- commands on data
def test_format_updates_ribbon(tab):
    tab.sel.select((1, 1, 1, 4))
    for cid in ("home.bold", "home.center", "home.wrap"):
        tab.commands.action(cid).trigger()
    tab.ctl.fmt.fill_color("FFFF00")
    tab.ctl.fmt.border("all")
    tab._sync_now()
    assert tab.commands.action("home.bold").isChecked() and tab.commands.action("home.center").isChecked()
    assert tab.ws["D1"].fill.fgColor.rgb.endswith("FFFF00") and tab.ws["B1"].border.left.style
    tab.sel.select((2, 2, 7, 4))
    tab.ctl.fmt.number_format("currency")
    assert tab.model().display(2, 2) != "1000"
    while tab.undo.canUndo():
        tab.undo.undo()
    assert not tab.ws["A1"].font.b and tab.ws["B2"].number_format == "General"


def test_merge(tab):
    tab.sel.select((9, 1, 10, 3))
    tab.ctl.cells.merge_center()
    assert [str(m) for m in tab.ws.merged_cells.ranges] == ["A9:C10"]
    click(tab, 10, 3)
    assert tab.sel.current() == (9, 1)
    tab.ctl.cells.unmerge()
    assert not tab.ws.merged_cells.ranges


def test_sort_filter_dedupe(tab):
    click(tab, 3, 2)
    tab.ctl.data.sort_desc()
    assert val(tab, 2, 2) == 6000 and val(tab, 2, 4) == 1800
    tab.commands.action("data.filter").trigger()
    assert tab.ws.auto_filter.ref == "A1:D7"
    from minioffice.modules.sheet import filters

    tab.ctl.data.set_filter("A1:D7", None, 2, filters.by_values(1, ["1000", "2000"]))
    assert sum(tab.view.isRowHidden(r) for r in range(1, 7)) == 4
    tab.ctl.data.clear_filter()
    assert not any(tab.view.isRowHidden(r) for r in range(1, 7))


def test_insert_objects(tab):
    tab.sel.select((1, 1, 7, 3))
    tab.ctl.ins.make_table((1, 1, 7, 4))
    assert len(tab.ws.tables) == 1
    tab.ctl.ins.chart("column")
    assert len(tab.ws._charts) == 1
    tab.grab()
    tab.ctl.ins.shape("rect")
    assert len(tab.ws._images) == 1
    obj = tab.ws._images[0]
    tab.ctl.obj.select([obj])
    r = tab.view.object_rect(obj)
    drag(tab.view.viewport(), r.center().toPoint(), r.center().toPoint() + QPoint(80, 40))
    assert abs(tab.view.object_rect(obj).x() - r.x() - 80) <= 3
    tab.ctl.obj.delete()
    assert not tab.ws._images
    tab.undo.undo()
    assert len(tab.ws._images) == 1


def test_comments_and_link(tab):
    click(tab, 2, 1)
    tab.ctl.review.set_comment("Xem lại")
    assert tab.ws["A2"].comment.text.endswith("Xem lại")
    tab.left.show_page("comments")
    tab.ctl.ins.set_link("Trang", "https://example.com", "", "")
    assert tab.ws["A2"].hyperlink.target == "https://example.com"


def test_protection(tab, no_dialogs):
    tab.sel.select((2, 2, 2, 2))
    tab.ctl.protect.unlock_cells()
    tab.ctl.protect.lock_sheet("bí mật")
    assert tab.commit_text(2, 2, "5") and val(tab, 2, 2) == 5
    assert not tab.commit_text(3, 2, "5") and no_dialogs
    tab.ctl.protect.unprotect_sheet("sai")
    assert tab.ws.protection.sheet
    tab.ctl.protect.unprotect_sheet("bí mật")
    assert not tab.ws.protection.sheet


def test_views(tab, tmp_path):
    for cid in ("view.page", "view.breaks", "view.normal"):
        tab.commands.action(cid).trigger()
        QApplication.processEvents()
        assert not tab.grab().isNull() and tab.commands.action(cid).isChecked()
    tab.commands.action("view.split").trigger()
    assert tab.workspace.second is not None
    tab.commands.action("view.split").trigger()
    assert tab.workspace.second is None
    out = tmp_path / "a.pdf"
    tab.ctl.file.write_pdf(str(out))
    for _ in range(200):
        QTest.qWait(20)
        if out.exists() and out.stat().st_size > 500:
            break
    assert out.read_bytes()[:4] == b"%PDF"


def test_what_if(tab):
    tab.commit_text(9, 2, "=B2*2")
    tab.ctl.data.seek((9, 2), 500, (2, 2))
    assert abs(val(tab, 2, 2) - 250) < 1e-6
    tab.ctl.data.add_scenario("Cao", [(2, 2)])
    tab.commit_text(2, 2, "1")
    tab.ctl.data.apply_scenario("Cao")
    assert abs(val(tab, 2, 2) - 250) < 1e-6


def test_save_reopen_with_objects(tab, tmp_path):
    from minioffice.office_compatibility.document_importer import import_document

    tab.sel.select((1, 1, 7, 3))
    tab.ctl.ins.chart("line")
    tab.ctl.ins.shape("ellipse")
    tab.ctl.fmt.add_rule("greaterThan", ["100"])
    tab.ctl.view.freeze_at(1, 0)
    tab.path = tmp_path / "x.xlsx"
    for _ in range(2):  # pictures must survive a second save
        tab.payload().wb.save(str(tab.path))
    doc = import_document(Path(tab.path)).payload
    ws = doc.wb.worksheets[0]
    assert len(ws._charts) == 1 and len(ws._images) == 1 and ws.freeze_panes == "A2"
    assert ws["D3"].value == "=B3-C3" and len(ws.conditional_formatting) == 1
