"""MiniWriter 1.6: shape gallery, SmartArt and chart layouts, picture right-click menu."""
from __future__ import annotations

import docx
import pytest
from PySide6.QtCore import QRect, QSize
from PySide6.QtGui import QColor, QImage, QTextCursor
from PySide6.QtWidgets import QApplication, QDialog, QFileDialog, QToolButton

from minioffice.modules.writer import chart_lib, image_tools, shapes_lib, smartart_lib, writer_io
from minioffice.modules.writer import insert_objects as iobj
from minioffice.modules.writer.commands import Status
from minioffice.office_compatibility.document_importer import import_document
from minioffice.office_compatibility.format_detector import DocFormat


@pytest.fixture()
def accept_dialogs(monkeypatch, no_dialogs):
    monkeypatch.setattr(QDialog, "exec", lambda self: 1)
    return no_dialogs


def _tab(imported=None):
    from minioffice.modules.writer.widget import WriterTab

    return WriterTab(imported)


def _photo(w=200, h=100) -> QImage:
    img = QImage(w, h, QImage.Format.Format_RGB32)
    img.fill(QColor("#3366CC"))
    for x in range(w // 2):
        for y in range(h):
            img.setPixelColor(x, y, QColor("#CC3333"))
    return img


def _drawn(img: QImage) -> bool:
    return any(bytes(img.constBits()))


def _select_first_picture(tab):
    cur = QTextCursor(tab.data.qdoc)
    doc_text = tab.data.qdoc.toPlainText()
    pos = doc_text.index("\ufffc")
    cur.setPosition(pos)
    tab.editor.setTextCursor(cur)
    sel = tab.selected_picture()
    assert sel is not None
    tab.editor.setTextCursor(sel[0])
    return sel


# ------------------------------------------------------------------ shapes
def test_shape_catalogue(qapp):
    assert len(shapes_lib.SHAPES) >= 140
    assert set(shapes_lib.CATEGORIES) == {"basic", "arrows", "math", "charts", "stars", "callouts", "buttons", "lines"}
    for cat in shapes_lib.CATEGORIES:
        assert shapes_lib.by_category(cat), cat
    # keys of MiniOffice 1.0-1.5 still exist, so saved documents keep their shapes
    for old in ("rect", "rounded", "ellipse", "triangle", "rtriangle", "diamond", "pentagon", "hexagon",
                "parallelogram", "arrow_right", "arrow_left", "arrow_up", "arrow_down", "chevron", "star", "heart",
                "callout", "plus", "line", "arrow_line"):
        assert old in shapes_lib.SHAPES, old
    for key in shapes_lib.SHAPES:
        spec = iobj.default_spec("shape", key)
        spec["text"] = "Ab"
        img = iobj.render_spec(spec)
        assert _drawn(img), key
        assert iobj.spec_from_descr(iobj.spec_descr(spec)) == spec
        assert not shapes_lib.icon(key).isNull()
    assert iobj.default_spec("shape", "line")["fill"] is None  # lines are only stroked
    # unknown shape (hand-edited file) falls back to a rectangle instead of failing
    assert _drawn(iobj.render_spec({**iobj.default_spec("shape", "rect"), "shape": "nope"}))


def test_shape_gallery_inserts_and_remembers(qapp, accept_dialogs):
    from minioffice.modules.writer.ribbon.gallery import ShapeGalleryMenu

    tab = _tab()
    picked = []
    menu = ShapeGalleryMenu(tab, picked.append)
    buttons = {b.objectName(): b for b in menu.findChildren(QToolButton)}
    assert len([n for n in buttons if n.startswith("shape:")]) == len(shapes_lib.SHAPES)
    buttons["shape:star5" if "shape:star5" in buttons else "shape:star"].click()
    buttons["shape:fc_decision"].click()
    assert picked[-1] == "fc_decision"
    assert shapes_lib.recent()[:2] == ["fc_decision", picked[0]]
    menu.refresh_recent()
    recent = [b.objectName() for b in menu.findChildren(QToolButton) if b.objectName().startswith("recent:")]
    assert recent[:2] == ["recent:fc_decision", "recent:" + picked[0]]
    # the ribbon button uses the gallery and inserts a drawing
    tab.ribbon.build_all()
    gal = [m for m in tab.findChildren(ShapeGalleryMenu) if m is not menu]
    assert len(gal) == 1
    btn = next(b for b in gal[0].findChildren(QToolButton) if b.objectName() == "shape:cube")
    btn.click()
    assert any(s.get("shape") == "cube" for s in tab.data.session.specs.values())


# ------------------------------------------------------------------ SmartArt
def test_smartart_layouts(qapp, tmp_path):
    assert set(smartart_lib.CATEGORIES) == {"list", "process", "cycle", "hierarchy", "relationship", "matrix",
                                             "pyramid", "picture", "other"}
    for cat in smartart_lib.CATEGORIES:
        assert len(smartart_lib.by_category(cat)) >= 3, cat
    for old in ("list", "process", "cycle", "hierarchy", "pyramid"):
        assert old in smartart_lib.LAYOUTS
    for key in smartart_lib.LAYOUTS:
        spec = iobj.default_spec("smartart", key)
        assert _drawn(iobj.render_spec(spec)), key
        one = dict(spec, items=["Chỉ một mục"])
        assert _drawn(iobj.render_spec(one)), key  # degenerate input still draws
        many = dict(spec, items=[f"Mục {i}" for i in range(9)])
        assert _drawn(iobj.render_spec(many)), key
        assert not smartart_lib.thumbnail(key).isNull()
        assert smartart_lib.hint(key)


def test_smartart_pictures_roundtrip(qapp, tmp_path, accept_dialogs):
    spec = iobj.default_spec("smartart", "picture_grid")
    spec["images"] = {"0": smartart_lib.encode_picture(_photo(800, 600))}
    pic = smartart_lib.picture_image(spec, 0)
    assert pic is not None and max(pic.width(), pic.height()) <= smartart_lib.PICTURE_MAX
    assert smartart_lib.picture_image(spec, 1) is None
    assert smartart_lib.picture_image({"images": {"0": "not base64!"}}, 0) is None
    tab = _tab()
    tab.insert_spec(spec)
    out = tmp_path / "sa.docx"
    assert writer_io.save(tab.data, out, DocFormat.DOCX) == []
    s = import_document(out).payload.session
    back = next(iter(s.specs.values()))
    assert back["layout"] == "picture_grid" and back["images"]["0"] == spec["images"]["0"]


def test_smartart_dialog_and_menu(qapp, accept_dialogs, monkeypatch):
    from minioffice.modules.writer.ribbon.gallery import smartart_menu

    dlg = iobj.ObjectDialog(iobj.default_spec("smartart", "picture_list"))
    assert not dlg.pic_row.isHidden()
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: ("x.png", ""))
    monkeypatch.setattr(iobj, "QImage", lambda path=None: _photo())
    dlg._pick_picture()
    monkeypatch.undo()
    assert "0" in dlg.spec()["images"]
    dlg.layout_box.setCurrentIndex(dlg.layout_box.findData("venn"))
    assert dlg.pic_row.isHidden() and "images" not in dlg.spec()
    tab = _tab()
    picked = []
    menu = smartart_menu(tab, picked.append)
    assert set(menu.submenus) == set(smartart_lib.CATEGORIES)
    menu.build_all()
    btn = next(b for b in menu.submenus["matrix"].findChildren(QToolButton) if b.objectName() == "smartart:matrix_cycle")
    btn.click()
    assert picked == ["matrix_cycle"]


# ------------------------------------------------------------------ charts
def test_chart_types_and_options(qapp):
    assert len(chart_lib.TYPES) >= 15
    for key in chart_lib.TYPES:
        for labels in (False, True):
            spec = iobj.default_spec("chart", key)
            spec.update(labels=labels, legend="none" if labels else "right", grid=not labels, x_title="X",
                        y_title="Y", palette="warm")
            assert _drawn(iobj.render_spec(spec)), key
        assert not chart_lib.thumbnail(key).isNull()
    # charts saved by 1.0-1.5 (type "bar", no options) still draw as vertical columns
    old = {"kind": "chart", "type": "bar", "title": "T", "categories": ["a", "b"], "series": [["s", [1, 2]]],
           "w": 300, "h": 200}
    assert chart_lib.chart_type(old) == "column" and _drawn(iobj.render_spec(old))
    # odd data: negative, ragged, non-numeric, empty
    odd = dict(old, type="column_stacked", series=[["a", [5, -3]], ["b", ["x", 2, 9]]])
    assert _drawn(iobj.render_spec(odd))
    assert _drawn(iobj.render_spec(dict(old, type="pie", series=[["a", [0, 0]]])))
    assert _drawn(iobj.render_spec(dict(old, type="line", series=[])))


def test_chart_rows_and_dialog_import(qapp, tmp_path, accept_dialogs, monkeypatch):
    cats, series = chart_lib.rows_to_data([["", "Doanh thu", "Ghi chú", "Chi phí"],
                                            ["T1", "1 200", "tốt", "800,5"], ["T2", "1500", "", "900"]])
    assert cats == ["T1", "T2"] and series == [["Doanh thu", [1200.0, 1500.0]], ["Chi phí", [800.5, 900.0]]]
    with pytest.raises(ValueError):
        chart_lib.rows_to_data([["a"]])
    csv = tmp_path / "data.csv"
    csv.write_text("Tháng,Bán,Mua\nT1,10,4\nT2,12,6\nT3,9,7\n", encoding="utf-8")
    dlg = iobj.ObjectDialog(iobj.default_spec("chart", "column"))
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: (str(csv), ""))
    dlg._import_sheet()
    spec = dlg.spec()
    assert spec["categories"] == ["T1", "T2", "T3"] and [s[0] for s in spec["series"]] == ["Bán", "Mua"]
    dlg.type_box.setCurrentIndex(dlg.type_box.findData("area_stacked"))
    assert not dlg.labels_box.isEnabled()
    dlg.legend_box.setCurrentIndex(dlg.legend_box.findData("top"))
    dlg.labels_box.setChecked(True)
    spec = dlg.spec()
    assert spec["type"] == "area_stacked" and spec["legend"] == "top"


# ------------------------------------------------------------------ picture menu
def _tab_with_photo():
    tab = _tab()
    tab.editor.textCursor().insertText("Ảnh: ")
    tab.insert_qimage(_photo(), "photo.png")
    tab.editor.textCursor().insertText(" hết.")
    return tab


def test_picture_context_menu_structure(qapp, no_dialogs):
    tab = _tab_with_photo()
    _cur, name = _select_first_picture(tab)
    menu = tab.image_context_menu(tab.editor, name)
    titles = [a.text() for a in menu.actions() if a.text()]
    for t in ("Cắt", "Sao chép", "Dán", "In vùng chọn", "Sắp xếp", "Căn chỉnh", "Gộp hình", "Kiểu ngắt dòng", "Xoay",
              "Chèn chú thích", "Lưu thành ảnh...", "Liên kết...", "Kích thước thực", "Thay ảnh",
              "Cài đặt nâng cao của hình ảnh..."):
        assert any(x.replace("&", "") == t for x in titles), t
    cmds = tab.commands.commands
    for cid in ("image.arrange_front", "image.merge_union", "image.wrap_square", "image.wrap_tight"):
        assert cmds[cid].status == Status.NOT_IMPLEMENTED
        cmds[cid].action.trigger()  # explains instead of doing nothing
    assert len(no_dialogs) == 4
    assert cmds["image.wrap_behind"].status == Status.AVAILABLE   # takes the picture out of the line
    assert cmds["image.wrap_inline"].action.isChecked()
    # a MiniOffice drawing gets "Edit" first and no photo-only tools
    tab.insert_spec(iobj.default_spec("shape", "heart"))
    spec_name = next(iter(tab.data.session.specs))
    menu = tab.image_context_menu(tab.editor, spec_name)
    assert menu.actions()[0].text() == "Sửa hình vẽ..."


def test_picture_commands(qapp, tmp_path, accept_dialogs, monkeypatch):
    tab = _tab_with_photo()
    cmds = tab.commands.commands
    _select_first_picture(tab)
    cmds["image.rotate_cw"].action.trigger()
    cur, name = _select_first_picture(tab)
    assert tab._picture_image(name).size() == QSize(100, 200)
    assert cur.charFormat().toImageFormat().width() == 100
    cmds["image.crop_1:1"].action.trigger()
    cur, name = _select_first_picture(tab)
    assert tab._picture_image(name).size() == QSize(100, 100)
    monkeypatch.setattr(image_tools.CropDialog, "rect", lambda self: QRect(10, 20, 50, 40))
    cmds["image.crop"].action.trigger()
    cur, name = _select_first_picture(tab)
    assert tab._picture_image(name).size() == QSize(50, 40)
    fmt = cur.charFormat().toImageFormat()
    fmt.setWidth(10)
    fmt.setHeight(8)
    cur.setCharFormat(fmt)
    cmds["image.actual_size"].action.trigger()
    cur, name = _select_first_picture(tab)
    assert cur.charFormat().toImageFormat().width() == 50
    cmds["image.crop_oval"].action.trigger()
    cur, name = _select_first_picture(tab)
    assert tab._picture_image(name).pixelColor(0, 0).alpha() == 0
    # replace from clipboard keeps the shown width
    QApplication.clipboard().setImage(_photo(300, 150))
    cmds["image.replace_clipboard"].action.trigger()
    cur, name = _select_first_picture(tab)
    assert tab._picture_image(name).size() == QSize(300, 150)
    assert cur.charFormat().toImageFormat().width() == 50 and cur.charFormat().toImageFormat().height() == 25
    # save as picture
    target = tmp_path / "saved.jpg"
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: (str(target), ""))
    cmds["image.save_as"].action.trigger()
    assert QImage(str(target)).size() == QSize(300, 150)
    # align + caption
    cmds["image.align_center"].action.trigger()
    assert tab.editor.textCursor().blockFormat().alignment() & 0x4
    monkeypatch.setattr("PySide6.QtWidgets.QInputDialog.getText", lambda *a, **k: ("Biểu đồ mẫu", True))
    _select_first_picture(tab)
    cmds["image.caption"].action.trigger()
    assert "Hình 1: Biểu đồ mẫu" in tab.data.qdoc.toPlainText()


def test_picture_settings_and_link_roundtrip(qapp, tmp_path, accept_dialogs, monkeypatch):
    tab = _tab_with_photo()
    _select_first_picture(tab)
    monkeypatch.setattr(image_tools.ImageSettingsDialog, "values",
                        lambda self: (150, 75, "Logo công ty", "Hình chữ nhật đỏ và xanh"))
    tab.commands.commands["image.settings"].action.trigger()
    monkeypatch.setattr("PySide6.QtWidgets.QInputDialog.getText", lambda *a, **k: ("https://example.com/", True))
    _select_first_picture(tab)
    tab.commands.commands["image.link"].action.trigger()
    cur, name = _select_first_picture(tab)
    assert cur.charFormat().anchorHref() == "https://example.com/"
    out = tmp_path / "pic.docx"
    assert writer_io.save(tab.data, out, DocFormat.DOCX) == []
    d = docx.Document(str(out))
    xml = d.element.xml
    assert 'title="Logo công ty"' in xml and 'descr="Hình chữ nhật đỏ và xanh"' in xml
    assert "w:hyperlink" in xml and "https://example.com/" in [r.target_ref for r in d.part.rels.values()
                                                               if r.is_external]
    tab2 = _tab(import_document(out))
    cur, name = _select_first_picture(tab2)
    entry = tab2.data.session.images[name]
    assert (entry.title, entry.descr) == ("Logo công ty", "Hình chữ nhật đỏ và xanh")
    assert cur.charFormat().toImageFormat().width() == pytest.approx(150, abs=1)
    assert cur.charFormat().anchorHref() == "https://example.com/"
    # saving again keeps the text (existing drawing path)
    out2 = tmp_path / "pic2.docx"
    assert writer_io.save(tab2.data, out2, DocFormat.DOCX) == []
    assert 'descr="Hình chữ nhật đỏ và xanh"' in docx.Document(str(out2)).element.xml


def test_picture_commands_need_a_picture(qapp, no_dialogs):
    tab = _tab()
    tab.editor.textCursor().insertText("không có ảnh")
    tab.commands.commands["image.crop"].action.trigger()
    assert no_dialogs and "chọn một hình ảnh" in no_dialogs[-1][1]
    tab.insert_spec(iobj.default_spec("chart", "pie"))
    _select_first_picture(tab)
    tab.commands.commands["image.crop"].action.trigger()  # drawings are edited, not cropped
    assert "Sửa hình vẽ" in no_dialogs[-1][1]
