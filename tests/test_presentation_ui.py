"""MiniPresentation user interface: real mouse and keyboard events on the real widgets."""
from __future__ import annotations

import time

import pytest
from PySide6.QtCore import QEvent, QPoint, QPointF, Qt
from PySide6.QtGui import QContextMenuEvent, QImage, QWheelEvent
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QDialog, QMenu, QToolButton

from minioffice.modules.slides import objects, pptx_io
from minioffice.modules.slides.render import shape_id
from minioffice.ui.theme import apply_theme

TABS = ["file", "home", "insert", "draw", "design", "transitions", "animations", "show", "review", "protect", "view", "plugins", "ai"]
LEFT, CTRL, SHIFT, NONE = Qt.MouseButton.LeftButton, Qt.KeyboardModifier.ControlModifier, Qt.KeyboardModifier.ShiftModifier, Qt.KeyboardModifier.NoModifier


def pump(seconds: float = 0.0) -> None:
    end = time.time() + seconds
    QApplication.processEvents()
    while time.time() < end:
        QApplication.processEvents()


@pytest.fixture()
def tab(qapp, no_dialogs, data_dir):
    from minioffice.modules.slides.widget import SlidesTab

    apply_theme(qapp, "light")
    t = SlidesTab()
    t.close_resources()
    t.deleteLater()
    t = SlidesTab(payload=pptx_io.load(data_dir / "multi_slides.pptx"))
    t.resize(1400, 860)
    t.show()
    pump(0.05)
    yield t
    t.close_resources()
    t.close()
    t.deleteLater()
    qapp.sendPostedEvents(None, QEvent.Type.DeferredDelete)


def at(t, x: float, y: float) -> QPoint:
    """Slide pixels -> position in the view."""
    return t.canvas.mapFromScene(QPointF(x, y))


def drag(w, a: QPoint, b: QPoint, mod=NONE) -> None:
    QTest.mousePress(w, LEFT, mod, a)
    for k in (0.3, 0.7, 1.0):
        QTest.mouseMove(w, a + (b - a) * k)
    QTest.mouseRelease(w, LEFT, mod, b)
    pump()


def frame(t, sid=None):
    return t.scene.item_of(sid or t.sel.ids[0]).frame


def box(t, x=100, y=300, w=200, h=100, key="rect") -> str:
    """Draw a shape with the mouse."""
    t.ctl.insert.shape(key)
    drag(t.canvas.viewport(), at(t, x, y), at(t, x + w, y + h))
    return t.sel.ids[0]


def trigger(t, cid: str) -> None:
    t.commands.action(cid).trigger()
    pump()


# ------------------------------------------------------------ ribbon
def test_thirteen_tabs_and_switching(tab):
    bar = tab.ribbon.tabs
    assert [k for k in tab.tab_index][:13] == TABS
    assert [i for i in range(bar.count()) if bar.isTabVisible(i)] == list(range(13))
    for i in range(13):
        QTest.mouseClick(bar, LEFT, NONE, bar.tabRect(i).center())
        assert bar.currentIndex() == i
        page = tab.ribbon.page_at(i)
        buttons = [b for b in page.findChildren(QToolButton) if b.defaultAction() or b.menu()]
        assert buttons and all(b.toolTip() for b in buttons), TABS[i]
        assert all(g.caption.text() for g in page.groups) if hasattr(page, "groups") else True


def test_every_menu_opens_and_closes(tab):
    tab.ribbon.build_all()
    menus = {id(b.menu()): b.menu() for b in tab.ribbon.findChildren(QToolButton) if b.menu() is not None}
    assert len(menus) > 45
    for m in menus.values():
        m.popup(QPoint(10, 10))
        assert m.actions(), m.title()
        m.close()


def test_collapse_and_context_tabs(tab):
    QTest.keyClick(tab.canvas, Qt.Key.Key_F1, CTRL)
    assert tab.ribbon.collapsed
    trigger(tab, "view.collapse")
    assert not tab.ribbon.collapsed
    bar, idx = tab.ribbon.tabs, tab.tab_index
    box(tab)
    pump()
    assert bar.isTabVisible(idx["shape"]) and not bar.isTabVisible(idx["table"])
    tab.ctl.table.insert(2, 2)
    pump()
    assert bar.isTabVisible(idx["table"]) and not bar.isTabVisible(idx["shape"])
    tab.sel.clear()
    pump()
    assert not any(bar.isTabVisible(idx[k]) for k in ("shape", "picture", "table", "chart"))


def test_panels_and_window_sizes(tab):
    for cid, w in (("view.nav", tab.panel), ("view.notes", tab.notes), ("view.right_panel", tab.right)):
        assert w.isVisible()
        trigger(tab, cid)
        assert not w.isVisible() and not tab.commands.action(cid).isChecked()
        trigger(tab, cid)
        assert w.isVisible()
    for size in ((900, 600), (1700, 950), (1200, 700)):
        tab.resize(*size)
        pump()
        paper = tab.canvas.mapFromScene(tab.scene.paper.rect()).boundingRect()
        assert tab.canvas.viewport().rect().contains(paper)       # still fitted to the window


# ------------------------------------------------------------ slides
def test_slide_panel(tab):
    lst, n = tab.thumbs, len(tab.doc)
    ids = [s.slide_id for s in tab.doc.slides]
    QTest.mouseClick(lst.viewport(), LEFT, NONE, lst.visualItemRect(lst.item(1)).center())
    assert tab.current_index() == 1
    trigger(tab, "home.new_slide")
    assert len(tab.doc) == n + 1 and tab.current_index() == 2
    tab.go_to(1)
    trigger(tab, "home.dup_slide")
    assert len(tab.doc) == n + 2 and tab.doc.slide_title(tab.doc.slides[2]) == tab.doc.slide_title(tab.doc.slides[1])
    tab.go_to(1)
    QTest.mouseClick(lst.viewport(), LEFT, SHIFT, lst.visualItemRect(lst.item(2)).center())
    assert tab.selected_slides() == [1, 2]
    trigger(tab, "home.del_slide")
    assert len(tab.doc) == n
    tab.go_to(0)
    tab.ctl.slides.move_to([0], 3)
    assert [s.slide_id for s in tab.doc.slides][2] == ids[0] and tab.current_index() == 2
    for _ in range(4):
        tab.undo.undo()
    assert [s.slide_id for s in tab.doc.slides] == ids and lst.count() == n


def test_slide_copy_paste_hide_rename_sections(tab):
    n = len(tab.doc)
    tab.go_to(1)
    trigger(tab, "home.copy_slide")
    tab.go_to(3)
    trigger(tab, "home.paste_slide")
    assert len(tab.doc) == n + 1 and tab.doc.slide_title(tab.doc.slides[4]) == tab.doc.slide_title(tab.doc.slides[1])
    trigger(tab, "home.hide_slide")
    assert tab.doc.is_hidden(tab.current_slide()) and tab.commands.action("home.hide_slide").isChecked()
    tab.ctl.slides.set_name("Riêng")
    assert tab.doc.slide_title(tab.current_slide()) == "Riêng"
    tab.ctl.slides.set_section(2, "Phần B")
    assert [name for name, _i in tab.doc.sections()][-1] == "Phần B"
    trigger(tab, "home.section_collapse")
    assert tab.thumbs.folded
    trigger(tab, "home.section_expand")
    assert not tab.thumbs.folded


def test_thumbnail_follows_changes_only(tab):
    pump(0.2)
    lst = tab.thumbs
    before = {i: lst.picture(i) for i in range(3)}
    tab.go_to(1)
    box(tab)
    pump(0.2)
    assert lst.picture(1).toImage() != before[1].toImage()
    assert lst.picture(0).cacheKey() == before[0].cacheKey()       # the other slide was not drawn again


# --------------------------------------------------------------- text
def test_textbox_and_typing(tab):
    tab.go_to(1)
    trigger(tab, "insert.textbox")
    drag(tab.canvas.viewport(), at(tab, 80, 480), at(tab, 420, 560))
    assert tab.canvas.editor is not None
    ed = tab.canvas
    QTest.keyClicks(ed, "Xin chao")
    QTest.keyClick(ed, Qt.Key.Key_A, CTRL)
    trigger(tab, "home.bold")
    tab.ctl.txt.size(32)
    trigger(tab, "home.center")
    QTest.keyClick(ed, Qt.Key.Key_Escape)
    assert tab.canvas.editor is None and tab.sel.ids
    sh = next(s for s in tab.current_slide().shapes if str(s.shape_id) == tab.sel.ids[0])
    r = sh.text_frame.paragraphs[0].runs[0]
    assert (r.text, r.font.bold, r.font.size.pt) == ("Xin chao", True, 32)
    pump()
    assert tab.commands.action("home.bold").isChecked() and tab.commands.action("home.center").isChecked() and tab.size_box.currentText() == "32"
    while tab.undo.canUndo():
        tab.undo.undo()
    assert len(tab.current_slide().shapes) == len(tab.scene.shapes)


def test_double_click_edits_existing_text(tab):
    tab.go_to(1)
    f = tab.renderer.frame(tab.doc.title_shape(tab.current_slide())._element, tab.scene.own)
    QTest.mouseDClick(tab.canvas.viewport(), LEFT, NONE, at(tab, f.x + f.w / 2, f.y + f.h / 2))
    assert tab.canvas.editor is not None
    QTest.keyClick(tab.canvas, Qt.Key.Key_A, CTRL)
    QTest.keyClicks(tab.canvas, "Moi")
    QTest.mouseClick(tab.canvas.viewport(), LEFT, NONE, at(tab, 5, 5))
    pump()
    assert tab.doc.slide_title(tab.current_slide()) == "Moi" and tab.title_edit.toPlainText() == "Moi"
    trigger(tab, "home.undo")
    assert tab.doc.slide_title(tab.current_slide()) != "Moi"


# ------------------------------------------------------------ objects
def test_draw_move_resize_rotate_undo(tab):
    tab.go_to(5)
    tab.opts["smart"] = False
    sid = box(tab, 300, 300, 200, 100)
    f = frame(tab)
    assert (round(f.x), round(f.y), round(f.w), round(f.h)) == pytest.approx((300, 300, 200, 100), abs=3)
    v = tab.canvas.viewport()
    drag(v, at(tab, 400, 350), at(tab, 460, 390))
    g = frame(tab, sid)
    assert (g.x - f.x, g.y - f.y) == pytest.approx((60, 40), abs=3)
    p = tab.canvas._handle_points()
    drag(v, p["se"].toPoint(), p["se"].toPoint() + QPoint(40, 20))
    h = frame(tab, sid)
    assert h.w > g.w + 20 and h.h > g.h + 10 and (h.x, h.y) == pytest.approx((g.x, g.y), abs=0.5)
    p = tab.canvas._handle_points()
    c = at(tab, h.x + h.w / 2, h.y + h.h / 2)
    drag(v, p["rotate"].toPoint(), c + QPoint(150, 0))
    assert frame(tab, sid).rot == pytest.approx(90, abs=3)
    for _ in range(4):
        trigger(tab, "home.undo")
    assert tab.scene.item_of(sid) is None
    for _ in range(4):
        trigger(tab, "home.redo")
    assert frame(tab, sid).rot == pytest.approx(90, abs=3)


def test_group_align_distribute_order_delete(tab):
    tab.go_to(5)
    a, b, c = box(tab, 100, 250, 80, 60), box(tab, 300, 330, 80, 60), box(tab, 420, 420, 80, 60)
    v = tab.canvas.viewport()
    QTest.mouseClick(v, LEFT, NONE, at(tab, 140, 280))
    QTest.mouseClick(v, LEFT, SHIFT, at(tab, 340, 360))
    QTest.mouseClick(v, LEFT, SHIFT, at(tab, 460, 450))
    assert set(tab.sel.ids) == {a, b, c}
    trigger(tab, "home.align_top")
    assert len({round(frame(tab, i).y) for i in (a, b, c)}) == 1
    trigger(tab, "home.dist_h")
    xs = [frame(tab, i).x for i in (a, b, c)]
    assert xs[1] - xs[0] == pytest.approx(xs[2] - xs[1], abs=0.5)
    n = len(tab.scene.shapes)
    QTest.keyClick(tab.canvas, Qt.Key.Key_G, CTRL)
    pump()
    assert len(tab.scene.shapes) == n - 2 and objects.kind_of(tab.selected()[0]) == "group"
    QTest.keyClick(tab.canvas, Qt.Key.Key_G, CTRL | SHIFT)
    pump()
    assert len(tab.scene.shapes) == n and len(tab.sel.ids) == 3
    tab.sel.set([a])
    trigger(tab, "home.front")
    assert shape_id(objects.objects(tab.current_slide())[-1]) == a
    trigger(tab, "home.back")
    assert shape_id(objects.objects(tab.current_slide())[0]) == a
    QTest.keyClick(tab.canvas, Qt.Key.Key_D, CTRL)
    assert len(tab.scene.shapes) == n + 1
    QTest.keyClick(tab.canvas, Qt.Key.Key_Delete)
    assert len(tab.scene.shapes) == n


def test_rubber_band_keys_and_copy(tab):
    tab.go_to(5)
    ids = {box(tab, 100, 420, 80, 60), box(tab, 220, 420, 80, 60)}
    v = tab.canvas.viewport()
    drag(v, at(tab, 20, 700), at(tab, 330, 400))
    assert ids <= set(tab.sel.ids)
    x = frame(tab, next(iter(ids))).x
    QTest.keyClick(tab.canvas, Qt.Key.Key_Right)
    assert frame(tab, next(iter(ids))).x > x
    n = len(tab.scene.shapes)
    trigger(tab, "home.copy")
    trigger(tab, "home.paste")
    assert len(tab.scene.shapes) > n
    QTest.keyClick(tab.canvas, Qt.Key.Key_Escape)
    assert not tab.sel.ids


def test_images_crop_and_panel(tab, tmp_path):
    img = QImage(400, 200, QImage.Format.Format_RGB32)
    img.fill(Qt.GlobalColor.blue)
    img.save(str(tmp_path / "a.png"))
    assert tab.ctl.insert.add_file(str(tmp_path / "a.png"))
    pump()
    assert objects.kind_of(tab.selected()[0]) == "picture" and tab.right.current == "picture"
    f = frame(tab)
    assert f.w / f.h == pytest.approx(2, abs=0.02)
    trigger(tab, "insert.image_crop")
    assert tab.canvas.crop is not None
    p = tab.canvas._crop_points()
    drag(tab.canvas.viewport(), p["e"].toPoint(), p["e"].toPoint() - QPoint(60, 0))
    QTest.keyClick(tab.canvas, Qt.Key.Key_Return)
    pump()
    assert tab.canvas.crop is None and frame(tab).w < f.w - 30
    page = tab.right.page("picture")
    page.bright.setValue(30)
    assert tab.ctl.picture.light_info()[0] == 30
    page.recolor.setCurrentIndex(page.recolor.findData("gray"))
    page.recolor.activated.emit(page.recolor.currentIndex())
    assert tab.ctl.picture.recolor_info() == "gray"
    trigger(tab, "pic.reset")
    assert tab.ctl.picture.recolor_info() == "" and tab.ctl.picture.light_info() == (0, 0)


def test_shape_panel_changes_the_shape(tab):
    tab.go_to(5)
    box(tab)
    pump()
    p = tab.right.page("shape")
    assert tab.right.current == "shape"
    p.frame.boxes["w"].setValue(10)
    p.frame.boxes["rot"].setValue(30)
    f = frame(tab)
    assert (f.w, f.rot) == pytest.approx((10 / 2.54 * 96, 30), abs=0.2)
    tab.ctl.fmt.fill("accent2+40")
    tab.ctl.fmt.line("C00000")
    p.look.width.setValue(4)
    p.alpha.setValue(50)
    pump()
    assert tab.ctl.fmt.fill_info() == ("solid", "accent2+40", 50.0) and tab.ctl.fmt.line_info()[:2] == ("C00000", 4.0)
    tab.ctl.fmt.shadow("br")
    pump()
    assert p.look.shadow.currentData() == "br"
    QTest.mouseClick(tab.right.tools["text"], LEFT)
    assert tab.right.current == "text"


def test_table_by_mouse_and_keyboard(tab):
    tab.go_to(5)
    tab.ctl.table.insert(3, 3)
    pump()
    it = tab.scene.item_of(tab.sel.ids[0])
    QTest.mouseDClick(tab.canvas.viewport(), LEFT, NONE, at(tab, it.frame.x + 20, it.frame.y + 12))
    assert tab.canvas.editor is not None
    for text in ("Ten", "So"):
        QTest.keyClicks(tab.canvas, text)
        QTest.keyClick(tab.canvas, Qt.Key.Key_Tab)
    QTest.keyClick(tab.canvas, Qt.Key.Key_Escape)
    from minioffice.modules.slides import tables

    def tbl():
        return tables.tbl_of(objects.core(tab.selected()[0]))
    texts = ["".join(x.text or "" for x in c.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}t")) for c in tables.cells_of(tables.rows_of(tbl())[0])]
    assert texts[:2] == ["Ten", "So"]
    tab.sel.set_cells((1, 0, 1, 0))
    trigger(tab, "table.row_below")
    trigger(tab, "table.col_right")
    assert len(tables.rows_of(tbl())) == 4 and len(tables.cells_of(tables.rows_of(tbl())[0])) == 4
    tab.sel.set_cells((1, 0, 2, 1))
    trigger(tab, "table.merge")
    assert tables.cells_of(tables.rows_of(tbl())[1])[0].get("gridSpan") == "2"
    trigger(tab, "table.split")
    assert tables.cells_of(tables.rows_of(tbl())[1])[0].get("gridSpan", "1") == "1"
    trigger(tab, "table.first_row")
    assert not tables.flag(tbl(), "firstRow")


def test_chart_insert_and_edit(tab):
    from minioffice.modules.slides import charts

    tab.go_to(5)
    tab.ctl.chart.add(charts.default("column"))
    pump()
    assert tab.right.current == "chart"
    p = tab.right.page("chart")
    p.edits["title"].setText("Doanh thu")
    p.edits["title"].editingFinished.emit()
    p.labels.setChecked(True)
    for kind in charts.KINDS:
        tab.ctl.chart.set_kind(kind)
        s = tab.ctl.chart.spec()
        assert (s.kind, s.title, s.labels) == (kind, "Doanh thu", True), kind
        tab.scene.item_of(tab.sel.ids[0])
        assert not tab.renderer.render_image(tab.current_slide(), 300).isNull()


# --------------------------------------------------------------- view
def test_zoom_and_view_modes(tab):
    v = tab.canvas.viewport()
    z = tab.canvas.zoom()
    e = QWheelEvent(QPointF(200, 200), v.mapToGlobal(QPointF(200, 200)), QPoint(), QPoint(0, 120), Qt.MouseButton.NoButton, CTRL, Qt.ScrollPhase.NoScrollPhase, False)
    QApplication.sendEvent(v, e)
    assert tab.canvas.zoom() > z
    tab.status.slider.setValue(150)
    assert tab.canvas.zoom() == pytest.approx(1.5) and tab.status.percent.text() == "150%"
    QTest.keyClick(tab.canvas, Qt.Key.Key_0, CTRL)
    assert tab.canvas.zoom() == pytest.approx(z, abs=0.02)
    for cid, mode in (("view.sorter", "sorter"), ("view.notes_page", "notes"), ("view.reading", "reading"), ("view.normal", "normal")):
        trigger(tab, cid)
        assert tab.view_mode == mode and tab.commands.action(cid).isChecked()
    for cid in ("view.ruler", "view.grid", "view.guides"):
        trigger(tab, cid)
        assert tab.commands.action(cid).isChecked()
    assert tab.rulers[0].isVisible()
    tab.grab()


def test_themes_light_and_dark(tab, qapp):
    from minioffice.modules.slides.resources.icons import icon

    for name in ("dark", "light"):
        apply_theme(qapp, name)
        pump(0.05)
        img = tab.grab().toImage()
        assert (img.pixelColor(img.width() - 60, img.height() - 60).lightness() < 110) == (name == "dark")
        centre = tab.canvas.viewport().mapTo(tab, tab.canvas.mapFromScene(QPointF(8, 8)))
        assert img.pixelColor(centre).lightness() > 240       # the slide itself keeps its own colours
    assert not icon("p_newslide").isNull()


def test_notes_panel(tab):
    tab.go_to(1)
    tab.notes.edit.setFocus()
    tab.notes.edit.setPlainText("Nói chậm")
    pump()
    tab.go_to(2)
    assert tab.notes.edit.toPlainText() != "Nói chậm"
    tab.go_to(1)
    assert tab.notes.edit.toPlainText() == "Nói chậm" and tab.doc.notes_text(tab.current_slide()) == "Nói chậm"


def test_slide_properties(tab):
    tab.go_to(1)
    pump()
    p = tab.right.page("slide")
    assert tab.right.current == "slide"
    p.hidden.setChecked(True)
    assert tab.doc.is_hidden(tab.current_slide())
    tab.ctl.design.back_color("accent1+80")
    pump()
    assert tab.ctl.design.back_info()[:2] == ("solid", "accent1+80")
    p.alpha.setValue(40)
    assert tab.ctl.design.back_info()[2] == pytest.approx(40, abs=1)
    trigger(tab, "design.size43")
    trigger(tab, "design.size169")
    assert tab.doc.size == (12192000, 6858000) and tab.status.size.text() == "16:9"


# ------------------------------------------------------------- motion
def test_animation_pane(tab):
    tab.go_to(5)
    a, b = box(tab, 100, 300, 80, 60), box(tab, 300, 300, 80, 60)
    for sid, key in ((a, "fly"), (b, "zoom")):
        tab.sel.set([sid])
        trigger(tab, "anim." + key)
        assert tab.commands.action("anim." + key).isChecked()
    trigger(tab, "anim.pane")
    p = tab.right.page("animation")
    assert tab.right.current == "animation" and p.list.count() == 2
    p.list.clearSelection()
    p.list.item(0).setSelected(True)
    assert tab.sel.ids == [a]
    p.duration.setValue(2.5)
    p.start.setCurrentIndex(p.start.findData("after"))
    p.start.activated.emit(p.start.currentIndex())
    e = tab.ctl.anim.list()[0]
    assert (e.sid, e.duration, e.start) == (a, 2.5, "after")
    trigger(tab, "anim.later")
    assert [x.sid for x in tab.ctl.anim.list()] == [b, a]
    tab.ctl.anim.preview()
    pump(0.1)
    tab.sel.set([a])
    trigger(tab, "anim.remove")
    assert [x.sid for x in tab.ctl.anim.list()] == [b]


def test_transition_and_preview(tab):
    from minioffice.modules.slides.animation.transitions import TRANSITIONS

    tab.go_to(1)
    for key, (_n, options, _d) in TRANSITIONS.items():
        trigger(tab, "trans." + key)
        assert tab.ctl.trans.current().kind == key and tab.commands.action("trans." + key).isChecked()
        for opt in options:
            tab.ctl.trans.option(opt)
            assert tab.ctl.trans.current().option == opt, (key, opt)
    trigger(tab, "trans.push")
    tab.ctl.trans.duration(0.2)
    trigger(tab, "trans.preview")
    pump(0.5)
    tab.ctl.trans.to_all()
    tab.go_to(3)
    assert tab.ctl.trans.current().kind == "push"


# --------------------------------------------------------------- show
def test_slide_show_with_presenter(tab):
    QTest.keyClick(tab.canvas, Qt.Key.Key_F5)
    pump(0.05)
    s = tab.ctl.show.running
    assert s is not None and s.index == 0
    w = tab.ctl.show.windows[0]
    QTest.keyClick(w, Qt.Key.Key_Space)
    pump(0.05)
    QTest.keyClick(w, Qt.Key.Key_Right)
    assert s.index >= 1
    QTest.keyClick(w, Qt.Key.Key_B)
    assert s.blank
    QTest.keyClick(w, Qt.Key.Key_B)
    QTest.keyClick(w, Qt.Key.Key_Home)
    assert s.index == 0
    QTest.keyClick(w, Qt.Key.Key_Escape)
    pump(0.05)
    assert tab.ctl.show.running is None and not tab.ctl.show.windows
    tab.ctl.show.presenter = True
    tab.go_to(2)
    tab.activateWindow()
    tab.canvas.setFocus()
    pump(0.05)
    QTest.keyClick(tab.canvas, Qt.Key.Key_F5, SHIFT)
    pump(0.05)
    assert tab.ctl.show.running.index == 2 and len(tab.ctl.show.windows) == 2
    trigger(tab, "show.end")
    assert tab.ctl.show.running is None


def test_hidden_slides_are_skipped(tab):
    tab.go_to(1)
    trigger(tab, "home.hide_slide")
    assert 1 not in tab.ctl.show.visible()


# ------------------------------------------------------------ others
def test_context_menus(tab, monkeypatch):
    seen: list[list[str]] = []

    class Menu:
        def __init__(self, m: QMenu) -> None:
            self.m = m

        def exec(self, *_a) -> None:
            seen.append([x.text() for x in self.m.actions() if x.text()])
    for name in ("canvas", "thumbnail"):
        monkeypatch.setattr(tab.menus, name, lambda make=getattr(tab.menus, name): Menu(make()))
    tab.go_to(5)
    box(tab, 300, 300, 200, 100)
    v = tab.canvas.viewport()
    for pos in (at(tab, 400, 350), at(tab, 5, 5)):
        QApplication.sendEvent(v, QContextMenuEvent(QContextMenuEvent.Reason.Mouse, pos, v.mapToGlobal(pos)))
    r = tab.thumbs.visualItemRect(tab.thumbs.item(5)).center()
    QApplication.sendEvent(tab.thumbs.viewport(), QContextMenuEvent(QContextMenuEvent.Reason.Mouse, r, tab.thumbs.viewport().mapToGlobal(r)))
    assert len(seen) == 3
    text = tab.commands.commands
    for cid in ("cut", "copy", "paste", "duplicate", "delete", "forward", "backward", "group", "ungroup"):
        assert text["home." + cid].text in seen[0], cid
    for cid in ("home.new_slide", "home.dup_slide", "home.del_slide", "home.rename_slide", "home.hide_slide", "home.copy_slide", "home.paste_slide"):
        assert text[cid].text in seen[2], cid
    assert seen[0] != seen[1]


def test_read_only_blocks_changes(tab):
    tab.go_to(1)
    tab.header.mode.setCurrentIndex(1)
    tab.header.mode.activated.emit(1)
    assert tab.read_only and not tab.commands.action("home.new_slide").isEnabled()
    n = len(tab.doc)
    tab.ctl.slides.add()
    tab.add_shape("rect")
    tab.canvas.setFocus()
    tab.sel.set([tab.scene.shapes[0].sid])
    QTest.keyClick(tab.canvas, Qt.Key.Key_Delete)
    assert len(tab.doc) == n and not tab.is_modified()
    tab.set_read_only(False)
    assert tab.commands.action("home.new_slide").isEnabled()


def test_every_command_runs(tab, monkeypatch, tmp_path):
    """Trigger everything once with an object selected; dialogs are shown and confirmed."""
    from PySide6.QtWidgets import QFileDialog, QInputDialog

    from minioffice.modules.slides.widget import SlidesTab

    failed: list[str] = []
    monkeypatch.setattr("sys.excepthook", lambda t, v, _tb: failed.append(f"{now}: {t.__name__}: {v}"))

    def run(_self, dlg):
        dlg.show()
        pump()
        dlg.accept()
        ok = dlg.result() == QDialog.DialogCode.Accepted
        dlg.close()
        return ok
    monkeypatch.setattr(SlidesTab, "run", run)
    monkeypatch.setattr(QFileDialog, "getOpenFileName", staticmethod(lambda *a, **k: ("", "")))
    monkeypatch.setattr(QFileDialog, "getSaveFileName", staticmethod(lambda *a, **k: ("", "")))
    monkeypatch.setattr(QFileDialog, "getExistingDirectory", staticmethod(lambda *a, **k: ""))
    monkeypatch.setattr("PySide6.QtPrintSupport.QPrintDialog.exec", lambda _s: 0)
    for name, value in (("getText", "abc"), ("getMultiLineText", "abc"), ("getInt", 2), ("getDouble", 30.0), ("getItem", "")):
        monkeypatch.setattr(QInputDialog, name, staticmethod(lambda *a, value=value, **k: (value, value != "")))
    skip = {"file.close", "view.full", "view.theme", "view.new_window"}
    now = ""
    for cid, cmd in tab.commands.commands.items():
        if cid in skip:
            continue
        now = cid
        if tab.read_only:
            tab.ctl.protect.read_only(False)
        tab.ctl.show.end()
        if not len(tab.doc):
            tab.add_slide(1)
        if tab.view_mode != "normal":
            tab.set_view_mode("normal")
        if not tab.selected() and not cid.startswith("home.del"):
            tab.add_shape("rect")
        cmd.action.trigger()
        pump()
    assert not failed, "\n".join(failed)
