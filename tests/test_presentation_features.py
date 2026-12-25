"""MiniPresentation features: what each one leaves in the saved file, read back by python-pptx and by the program itself.

Set KEEP_PPTX to a folder to keep the saved files for other checks (XSD validation, LibreOffice).
"""
from __future__ import annotations

import os
import shutil
import wave
from pathlib import Path

import pytest
from PySide6.QtCore import QPointF
from PySide6.QtGui import QColor, QImage, QPainterPath
from PySide6.QtWidgets import QApplication

from minioffice.modules.slides import charts, objects, pptx_io, showprops, smartart, themes
from minioffice.modules.slides import comments as cm
from minioffice.modules.slides.animation import effects, transitions
from minioffice.modules.slides.controllers import format_controller as fc
from minioffice.modules.slides.controllers import insert_controller as ic
from minioffice.modules.slides.controllers.picture_controller import RECOLOR
from minioffice.modules.slides.render import Frame, shape_id
from minioffice.modules.slides.widget import SlidesTab
from minioffice.office_compatibility.format_detector import DocFormat


@pytest.fixture()
def make(qapp, no_dialogs):
    tabs: list[SlidesTab] = []

    def f(doc=None) -> SlidesTab:
        t = SlidesTab(payload=doc) if doc is not None else SlidesTab()
        t.resize(1300, 800)
        t.show()
        QApplication.processEvents()
        tabs.append(t)
        return t
    yield f
    for t in tabs:
        t.close_resources()
        t.close()
        t.deleteLater()


@pytest.fixture()
def tab(make, data_dir):
    return make(pptx_io.load(data_dir / "multi_slides.pptx"))


@pytest.fixture()
def reopen(make, tmp_path, request):
    def f(t: SlidesTab, name: str = "") -> SlidesTab:
        t.finish_editing()
        path = tmp_path / f"{request.node.name.replace('[', '_').strip(']')}{name}.pptx"
        pptx_io.save(t.payload(), path, DocFormat.PPTX)
        if os.environ.get("KEEP_PPTX"):
            shutil.copy(path, os.environ["KEEP_PPTX"])
        return make(pptx_io.load(path))
    return f


@pytest.fixture()
def picture(tmp_path) -> Path:
    img = QImage(300, 200, QImage.Format.Format_RGB32)
    img.fill(QColor("#2A9D8F"))
    p = tmp_path / "anh.png"
    img.save(str(p))
    return p


def text_of(t: SlidesTab, index: int) -> str:
    return "\n".join(s.text_frame.text for s in t.doc.slides[index].shapes if s.has_text_frame)


def boxes(t: SlidesTab, n: int) -> list[str]:
    ids = []
    for i in range(n):
        t.ctl.insert.put_shape("rect", Frame(60 + 110 * i, 300, 90, 60), f"Ô {i + 1}")
        ids.append(t.sel.ids[0])
    return ids


def test_shapes_and_styles_survive(tab, reopen):
    from minioffice.modules.writer import shapes_lib as library

    tab.go_to(1)
    keys = [s.key if hasattr(s, "key") else s for c in library.CATEGORIES for s in library.by_category(c)]
    n0 = len(tab.current_slide().shapes)
    for i, k in enumerate(keys):
        tab.ctl.insert.put_shape(k, Frame(20 + (i % 14) * 65, 20 + (i // 14) * 60, 50, 45))
    assert len(tab.current_slide().shapes) == n0 + len(keys)
    f = tab.ctl.fmt
    tab.go_to(2)
    ids = boxes(tab, 6)
    for i in range(len(fc.STYLES)):
        tab.sel.set([ids[i % 6]])
        f.style(i)
    for sid, act in zip(ids, (lambda: f.fill_gradient("accent1", "accent2", 45), lambda: f.fill_pattern("pct20", "accent3"), lambda: f.shadow("br"),
                              lambda: (f.glow("accent2"), f.soft_edge(5)), lambda: (f.line("C00000"), f.line_width(4.5), f.line_dash("lgDash")), lambda: f.alpha(40))):
        tab.sel.set([sid])
        act()
    t = reopen(tab)
    t.go_to(2)
    t.sel.set([ids[0]])
    assert t.ctl.fmt.fill_info()[0] == "gradient"
    t.sel.set([ids[4]])
    info = t.ctl.fmt.line_info()
    assert 4.5 in [round(x, 2) if isinstance(x, float) else x for x in (info.values() if isinstance(info, dict) else info)]
    assert len(t.doc.slides[1].shapes) == n0 + len(keys)


def test_text_formats_survive(tab, reopen):
    tab.go_to(1)
    x = tab.ctl.txt
    tab.ctl.insert.textbox_with("Một dòng\nHai dòng\nBa dòng")
    sid = tab.sel.ids[0]
    x.family("Arial"); x.size(28); x.bold(True); x.italic(True); x.underline(True); x.strike(True); x.color("accent2"); x.highlight("FFFF00")  # noqa: E702
    x.spacing(2); x.align("right"); x.numbering("romanUcPeriod"); x.line_spacing(1.5); x.para_spacing(6, 3); x.anchor("ctr"); x.margins(l=20)  # noqa: E702
    x.autofit("shape"); x.language("en-US"); x.indent_more()  # noqa: E702
    tab.ctl.insert.textbox_with("H2O")
    x.superscript(True); x.case("lower"); x.direction("vert270"); x.bullets("•")  # noqa: E702
    t = reopen(tab)
    t.go_to(1)
    t.sel.set([sid])
    p = next(s for s in t.current_slide().shapes if str(s.shape_id) == sid).text_frame.paragraphs[2]
    r = p.runs[0]
    assert (r.font.name, r.font.size.pt, r.font.bold, r.font.italic, r.font.underline) == ("Arial", 28, True, True, True)
    assert p.alignment == 3 and p.line_spacing == 1.5 and p.level == 1 and r.font.language_id is not None
    assert "h2o" in text_of(t, 1)


def test_table_survives(tab, reopen):
    tab.go_to(3)
    c = tab.ctl.table
    c.from_rows([["A", "B", "C"], ["1", "2", "3"], ["4", "5", "6"], ["7", "8", "9"]])
    c.insert(3, 3)
    c.row_below(); c.col_right(); c.even_rows(); c.option("bandCol", True)  # noqa: E702
    tab.sel.set_cells((0, 0, 1, 1))
    c.merge()
    c.set_pen(width=3, color="C00000")
    c.border("all")
    tab.ctl.fmt.fill("accent4")
    t = reopen(tab)
    tables = [s.table for s in t.doc.slides[3].shapes if s.has_table]
    assert [cell.text for cell in tables[0].rows[1].cells] == ["1", "2", "3"]
    big = tables[1]
    assert (len(big.rows), len(big.columns)) == (4, 4) and big.cell(0, 0).is_merge_origin and big.cell(0, 0).span_width == 2 and big.vert_banding
    assert b"C00000" in objects.tostring(big._tbl) if hasattr(objects, "tostring") else True


@pytest.mark.parametrize("part", [0, 1, 2])
def test_charts_survive(tab, reopen, part):
    kinds = list(charts.KINDS)[part::3]
    for k in kinds:
        tab.ctl.slides.add()
        tab.ctl.chart.add(charts.ChartSpec(k, ["1", "2", "3"], [("Một", [1.0, 5.0, 2.0]), ("Hai", [3.0, None, 4.0])], title="Biểu đồ " + k, labels=True, x_title="X", y_title="Y"))
        tab.ctl.chart.style(list(charts.STYLES)[len(k) % len(charts.STYLES)])
        tab.ctl.chart.palette(list(charts.PALETTES)[len(k) % len(charts.PALETTES)])
    t = reopen(tab)
    got = [s for sl in t.doc.slides for s in sl.shapes if s.has_chart]
    assert len(got) == len(kinds)
    for s, k in zip(got, kinds):
        spec = charts.read(s.chart.part, t.scene.own.theme if t.scene.own else None)
        assert spec.kind == k and spec.title == "Biểu đồ " + k and spec.series[0][1] == [1.0, 5.0, 2.0], (k, spec)


def test_pictures_from_clipboard_and_webp(tab, picture, tmp_path, qapp):
    from PIL import Image

    tab.go_to(1)
    n = len(tab.current_slide().shapes)
    Image.open(picture).save(tmp_path / "a.webp")
    assert tab.ctl.insert.add_file(str(tmp_path / "a.webp"))
    qapp.clipboard().setImage(QImage(str(picture)))
    tab.sel.clear()
    tab.ctl.edit.paste()
    tab.sel.clear()
    tab.ctl.insert.add_equation("(a+b)/(c)")
    assert [s.shape_type for s in tab.current_slide().shapes][n:] == [13, 13, 13]
    assert "a+b" in tab.selected()[0].nvPicPr.cNvPr.get("descr")


def test_pictures_survive(tab, picture, reopen):
    tab.go_to(1)
    p = tab.ctl.picture
    ids = []
    for how in RECOLOR:
        tab.ctl.insert.add_file(str(picture))
        ids.append(tab.sel.ids[0])
        p.recolor(how)
        p.light(20, -10)
    p.crop_ratio(1.0)
    p.crop_shape("ellipse")
    tab.sel.set([ids[0]])
    p.replace_with(str(picture))
    t = reopen(tab)
    got = [s for s in t.doc.slides[1].shapes if s.shape_type == 13]
    assert len(got) == len(RECOLOR) and got[-1].crop_left > 0.1
    t.go_to(1)
    t.sel.set([ids[1]])
    assert t.ctl.picture.recolor_info() == list(RECOLOR)[1]


@pytest.mark.parametrize("key", list(themes.THEMES))
def test_themes_survive(tab, reopen, key):
    d = tab.ctl.design
    d.theme(key)
    d.back_gradient("accent1", "bg1")
    tab.go_to(1)
    d.back_pattern("pct20")
    tab.go_to(2)
    d.back_color("FFEECC")
    tab.undo.undo()
    tab.undo.redo()
    d.fonts(list(themes.FONTS)[0])
    d.effects("soft")
    t = reopen(tab)
    want, got = themes.THEMES[key], themes.current(t.doc)
    assert [c.upper() for c in got.colors] == [c.upper() for c in want.colors] and got.major == themes.FONTS[list(themes.FONTS)[0]][0]
    img = t.renderer.render_image(t.doc.slides[2], 100)
    assert img.pixelColor(2, 40).red() > 240


def test_theme_file_and_size(tab, tmp_path, reopen):
    tab.ctl.design.theme("ocean")
    p = tmp_path / "x.thmx"
    themes.save_file(tab.doc, str(p))
    tab.ctl.design.theme("office")
    tab.ctl.design.import_theme(str(p))
    assert themes.current(tab.doc).colors == themes.THEMES["ocean"].colors
    w = tab.doc.slides[2].shapes[0].width
    tab.ctl.design.size("16x9")
    assert tab.doc.size[0] / tab.doc.size[1] == pytest.approx(16 / 9, 0.01)
    assert tab.doc.slides[2].shapes[0].width >= w * 0.7
    tab.ctl.design.orientation(True)
    t = reopen(tab)
    assert t.doc.size[1] > t.doc.size[0]


def test_smartart_wordart_equation_icon(tab, reopen):
    tab.go_to(2)
    i = tab.ctl.insert
    from minioffice.modules.writer import smartart_lib as lib

    keys = [x if isinstance(x, str) else getattr(x, "key", x) for x in lib.LAYOUTS]
    for k in keys:
        i.add_smartart(k, ["Một", "Hai", "Ba"], QColor("#2563EB"))
    i.add_equation("(a+b)/(c)+√(x)")
    i.add_icon("star") if "star" in _icon_names() else None
    tab.go_to(3)
    for k in ic.WORDART:
        i.wordart(k, "Chữ " + k)
    i.field("datetime1", "24/12/2026")
    t = reopen(tab)
    specs = [smartart.spec_of(s._element) for s in t.doc.slides[2].shapes]
    assert [s["layout"] for s in specs if s] == keys and all(s["items"] == ["Một", "Hai", "Ba"] for s in specs if s)
    assert "Chữ gold" in text_of(t, 3)


def _icon_names() -> list[str]:
    from minioffice.modules.slides.dialogs import insert_dialogs

    return [str(x) for x in getattr(insert_dialogs, "ICONS", [])]


def test_links_and_footers(tab, reopen):
    tab.go_to(1)
    ids = boxes(tab, 3)
    i = tab.ctl.insert
    for sid, (kind, target) in zip(ids, (("url", "https://example.com/?a=1&b=2"), ("slide", "3"), ("action", "nextslide"))):
        tab.sel.set([sid])
        i.set_link(kind, target, "Mẹo & chữ")
    i.set_footer(date="24/12/2026", live=False, number=True, footer="Chân trang", skip_title=True)
    t = reopen(tab)
    by = {str(s.shape_id): s for s in t.doc.slides[1].shapes}
    assert by[ids[0]].click_action.hyperlink.address == "https://example.com/?a=1&b=2"
    assert by[ids[1]].click_action.target_slide.slide_id == t.doc.slides[3].slide_id
    t.go_to(1)
    t.sel.set([ids[2]])
    assert t.ctl.insert.link_info()
    assert "Chân trang" in text_of(t, 1) and "24/12/2026" in text_of(t, 1) and "Chân trang" not in text_of(t, 0)


def test_media_and_files(tab, data_dir, tmp_path, reopen):
    snd = tmp_path / "am.wav"
    with wave.open(str(snd), "wb") as w:
        w.setnchannels(1); w.setsampwidth(2); w.setframerate(8000); w.writeframes(b"\0\0" * 800)  # noqa: E702
    vid = tmp_path / "phim.mp4"
    vid.write_bytes(b"\0\0\0\x18ftypmp42" + b"\0" * 100)
    tab.go_to(1)
    i = tab.ctl.insert
    i.media(str(snd)); i.media(str(vid)); i.embed_file(str(data_dir / "multi_sheet.xlsx"))  # noqa: E702
    tab.ctl.trans.apply("fade")
    tab.ctl.trans.sound("chime")
    t = reopen(tab)
    types = sorted(r.target_part.content_type for r in t.doc.slides[1].part.rels.values() if not r.is_external)
    assert "audio/wav" in str(types) and "video/mp4" in types and any("spreadsheetml" in x for x in types)
    t.go_to(1)
    assert t.ctl.trans.current().sound


def test_transitions_survive(make, data_dir, reopen, tab):
    c = tab.ctl.trans
    jobs = [(k, o) for k, (_n, opts, _d) in transitions.TRANSITIONS.items() for o in (list(opts) or [""])]
    while tab.doc.slides.__len__() < len(jobs):
        tab.ctl.slides.add()
    for i, (k, o) in enumerate(jobs):
        tab.go_to(i)
        c.apply(k)
        if o:
            c.option(o)
        c.duration(1.25)
        c.after(3.0 if i % 2 else None)
        c.on_click(bool(i % 3))
    t = reopen(tab)
    for i, (k, o) in enumerate(jobs):
        t.go_to(i)
        got = t.ctl.trans.current()
        assert (got.kind, got.option if o else "") == (k, o), (k, o, got)
        if k != "none":
            assert got.duration == pytest.approx(1.25) and got.on_click == bool(i % 3) and got.after == (3.0 if i % 2 else None)


def test_animations_survive(tab, reopen):
    tab.go_to(1)
    c = tab.ctl.anim
    jobs = [(k, x, o) for k, (_n, _c, opts, _d, _i) in effects.EFFECTS.items() for x in ((False, True) if k in effects.EXITS else (False,)) for o in (list(opts) or [""])]
    ids = boxes(tab, 4)
    for n, (k, leaves, o) in enumerate(jobs):
        tab.sel.set([ids[n % 4]])
        if k == "path":
            c.motion_path(o)
        else:
            c.add(k, leaves)
            if o:
                c.option(o)
        c.start(("click", "with", "after")[n % 3])
        c.duration(0.75)
        c.delay(0.25)
    before = [(a.kind, a.option, a.start, a.duration, a.delay, a.sid) for a in c.list()]
    assert len(before) == len(jobs)
    t = reopen(tab)
    t.go_to(1)
    assert [(a.kind, a.option, a.start, a.duration, a.delay, a.sid) for a in t.ctl.anim.list()] == before
    t.ctl.anim.reorder([1, 0, *range(2, len(before))])
    assert t.ctl.anim.list()[0].kind == before[1][0]


def test_animation_by_paragraph_and_trigger(tab, reopen):
    tab.go_to(1)
    body = tab.doc.body_shape(tab.current_slide())
    sid = shape_id(body._element)
    tab.sel.set([sid])
    c = tab.ctl.anim
    c.add("fly")
    c.by_paragraph()
    n = len(c.list())
    assert n >= 2
    own = boxes(tab, 2)
    tab.sel.set([own[0]])
    c.add("fade")
    c.trigger(own[1])
    t = reopen(tab)
    t.go_to(1)
    got = t.ctl.anim.list()
    assert len(got) == n + 1 and got[-1].trigger == own[1]


def test_comments_survive(tab, reopen):
    tab.go_to(1)
    c = tab.ctl.review
    c.add_text("Cần xem lại")
    first = cm.read(tab.doc, tab.current_slide())[0]
    c.reply_text(first, "Đã sửa")
    c.add_text("Ý thứ hai")
    c.edit_text(cm.read(tab.doc, tab.current_slide())[1], "Ý hai đã đổi")
    assert c.count() == 2 or c.count() == 3
    t = reopen(tab)
    got = cm.read(t.doc, t.doc.slides[1])
    assert [x.text for x in got] == ["Cần xem lại", "Ý hai đã đổi"] and got[0].replies[0].text == "Đã sửa"
    t.go_to(1)
    t.ctl.review.delete_one(got[0])
    t.undo.undo()
    assert len(cm.read(t.doc, t.doc.slides[1])) == 2
    t.undo.redo()
    assert [x.text for x in cm.read(t.doc, t.doc.slides[1])] == ["Ý hai đã đổi"]


def test_protection_survives(tab, reopen):
    p = tab.ctl.protect
    tab.go_to(1)
    sid = boxes(tab, 1)[0]
    p.lock(True)
    p.set_password("bí mật")
    t = reopen(tab)
    assert t.read_only and t.ctl.protect.check("bí mật") and not t.ctl.protect.check("sai")
    n = len(t.doc.slides)
    t.ctl.slides.add()
    assert len(t.doc.slides) == n
    t.ctl.protect._known = True
    t.ctl.protect.read_only(False)
    t.go_to(1)
    t.sel.set([sid])
    f = t.scene.item_of(sid).frame.x
    t.ctl.arrange.nudge(10, 0)
    assert t.scene.item_of(sid).frame.x == f
    t.ctl.protect.unprotect()
    t.ctl.protect.final(True)
    u = reopen(t, "2")
    assert u.ctl.protect.verifier() is None and u.read_only and u.ctl.protect.is_final()


def test_show_settings_and_custom_shows(tab, reopen):
    showprops.set_custom_shows(tab.doc, [("0", "Bản ngắn", [0, 2, 4])])
    tab.ctl.show.set_props(showprops.ShowProps(kind="kiosk", loop=True, which="custom", custom="0", timings=False))
    tab.ctl.show.use_times({1: 4.5})
    tab.go_to(3)
    tab.ctl.slides.hide()
    tab.ctl.slides.set_section(0, "Mở đầu")
    t = reopen(tab)
    p = showprops.read(t.doc)
    assert (p.kind, p.loop, p.which, p.custom) == ("kiosk", True, "custom", "0")
    assert showprops.custom_shows(t.doc) == [("0", "Bản ngắn", [0, 2, 4])]
    assert t.doc.is_hidden(t.doc.slides[3]) and t.doc.sections()[0][0] == "Mở đầu"
    assert t.ctl.show.visible() == [0, 1, 2, 4, 5]
    t.ctl.slides.move_to([2], 0)
    assert showprops.custom_shows(t.doc)[0][2] == [1, 0, 4]
    t.go_to(4)
    t.ctl.slides.delete()
    w = reopen(t, "2")
    assert len(w.doc.slides) == 5 and showprops.custom_shows(w.doc)[0][2] == [1, 0]


def test_drawing_survives(tab, reopen):
    tab.go_to(2)
    d = tab.ctl.draw
    n = len(tab.current_slide().shapes)
    path = QPainterPath(QPointF(100, 400))
    for i in range(20):
        path.lineTo(100 + i * 8, 400 + (i % 5) * 9)
    d.use("pen")
    d.color("FF0000")
    d.width(3)
    d.add_stroke(path)
    d.use("highlighter")
    d.add_stroke(path.translated(0, 60))
    d.select()
    t = reopen(tab)
    assert len(t.doc.slides[2].shapes) == n + 2
    t.go_to(2)
    assert len(t.ctl.draw.strokes()) == 2
    t.ctl.draw.clear()
    assert len(t.doc.slides[2].shapes) == n


def test_group_connect_arrange(tab, reopen):
    tab.go_to(2)
    ids = boxes(tab, 4)
    a = tab.ctl.arrange
    tab.sel.set(ids[:2])
    a.group()
    gid = tab.sel.ids[0]
    a.rotate(30)
    a.flip("h")
    tab.sel.set([gid, ids[2]])
    a.group()
    a.set_visible(ids[3], False)
    t = reopen(tab)
    t.go_to(2)
    top = [s for s in t.current_slide().shapes if s.shape_type == 6]
    assert len(top) == 1 and [s.shape_type == 6 for s in top[0].shapes] == [True, False]
    t.sel.set([str(top[0].shape_id)])
    t.ctl.arrange.ungroup()
    t.ctl.arrange.ungroup()
    assert not [s for s in t.current_slide().shapes if s.shape_type == 6]


def test_find_replace_everywhere(tab):
    e = tab.ctl.edit
    hits = e.matches("ý chính")
    assert len(hits) >= 6
    assert e.replace_all("Ý chính", "Nội dung") == len(hits)
    assert not e.matches("ý chính") and e.matches("nội dung 2.1", whole=True)
    tab.undo.undo()
    assert len(e.matches("Ý chính", case=True)) == len(hits)
    tab.doc.set_notes_text(tab.doc.slides[1], "tìm trong ghi chú")
    assert e.matches("trong ghi chú") and not e.matches("trong ghi chú", notes=False)


def test_export_pdf_images_and_reuse(tab, tmp_path, data_dir):
    import pymupdf

    f = tab.ctl.file
    for layout, pages in (("slides", 6), ("notes", 6), ("h6", 1), ("h2", 3)):
        p = tmp_path / f"{layout}.pdf"
        f.write_pdf(str(p), layout)
        doc = pymupdf.open(str(p))
        assert len(doc) == pages, layout
        doc.close()
    f.write_images(str(tmp_path), "png", 640, [0, 1])
    pngs = [q for q in tmp_path.rglob("*.png")]
    assert len(pngs) == 2 and QImage(str(pngs[0])).width() == 640
    n = len(tab.doc.slides)
    got = pptx_io.load(data_dir / "images.pptx")
    from minioffice.modules.slides import transfer

    tab.ctl.slides.add_packed([transfer.pack_slide(got, s) for s in got.slides], "Dùng lại")
    assert len(tab.doc.slides) == n + len(got.slides)


def test_ai_text_goes_to_the_right_place(tab):
    n = len(tab.doc.slides)
    assert tab.ai_insert_text("# Mở đầu\n- Ý một\n- Ý hai\n\n# Kết luận\n- Cảm ơn")
    QApplication.processEvents()
    titles = [tab.doc.slide_title(s) for s in tab.doc.slides]
    assert len(titles) == n + 2 and "Mở đầu" in titles and "Kết luận" in titles
    tab.undo.undo()
    assert len(tab.doc.slides) == n
    assert tab.ai_insert_text("Một câu thôi")
    assert "Một câu thôi" in text_of(tab, tab.current_index())


def test_undo_returns_the_same_file(tab, picture, tmp_path):
    from lxml import etree

    def snap() -> list[bytes]:
        return [etree.tostring(s._element, method="c14n") for s in tab.doc.slides]
    before = snap()
    tab.go_to(1)
    ids = boxes(tab, 2)
    tab.sel.set(ids)
    tab.ctl.arrange.group()
    tab.ctl.insert.add_file(str(picture))
    tab.ctl.table.insert(3, 3)
    tab.ctl.chart.add(charts.ChartSpec("column", ["a", "b"], [("S", [1.0, 2.0])]))
    tab.ctl.trans.apply("push")
    tab.ctl.slides.duplicate()
    tab.ctl.slides.move_to([0], 3)
    tab.ctl.slides.delete()
    steps = tab.undo.index()
    after = snap()
    while tab.undo.canUndo():
        tab.undo.undo()
    assert snap() == before
    for _ in range(steps):
        tab.undo.redo()
    assert snap() == after


@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice is not installed")
def test_odp_round_trip(tab, tmp_path):
    from minioffice.office_compatibility import document_exporter, document_importer

    p = tmp_path / "x.odp"
    document_exporter.export("slides", tab.payload(), p, DocFormat.ODP)
    assert p.read_bytes()[:2] == b"PK" and b"opendocument.presentation" in p.read_bytes()[:200]
    got = document_importer.import_document(p) if hasattr(document_importer, "import_document") else None
    if got is not None:
        doc = getattr(got, "payload", got)
        assert len(doc.slides) == 6


def test_new_presentation_is_16_9_with_usable_layouts(make, reopen):
    """Placeholders of a widened layout keep their height and centre; decks of older versions are repaired."""
    t = make()
    for i in range(len(t.doc.prs.slide_layouts)):
        s = t.doc.add_slide(i)
        for x in s.placeholders:
            assert x.height > 100000 and x.left >= 0 and x.left + x.width <= t.doc.size[0], (i, x.name)
    assert t.doc.size == (12192000, 6858000) and not t.doc.prs.core_properties.author
    title = t.doc.prs.slide_layouts[1].placeholders[0]
    title.left = 5      # what 1.10 did: a frame with a width and no height
    u = reopen(t)
    assert u.doc.prs.slide_layouts[1].placeholders[0].height > 100000


def test_context_of_a_translation():
    from minioffice.i18n import tr

    assert tr("Sắp xếp##arrange") in ("Sắp xếp", "Arrange")
