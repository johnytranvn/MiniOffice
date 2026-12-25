"""MiniPDF through its window: every tool with the mouse and the keyboard, pages, forms, protection, conversion, undo, saving."""
from __future__ import annotations

import io
from pathlib import Path

import pymupdf
import pytest
from PySide6.QtCore import QPoint, QPointF, Qt
from PySide6.QtGui import QGuiApplication, QImage
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QFileDialog

from minioffice.modules.pdf import annots, content, engines, forms, ocr, outline, pdf_io, security, signatures
from minioffice.modules.pdf.widget import PdfTab
from minioffice.office_compatibility.document_importer import import_document

Rect, Point = pymupdf.Rect, pymupdf.Point
LEFT = Qt.MouseButton.LeftButton
NONE = Qt.KeyboardModifier.NoModifier


def picture(color=(200, 40, 40), w=120, h=80) -> bytes:
    from PIL import Image

    b = io.BytesIO()
    Image.new("RGB", (w, h), color).save(b, "PNG")
    return b.getvalue()


def make(path: Path, pages: int = 4) -> Path:
    d = pymupdf.open()
    for i in range(pages):
        p = d.new_page()
        p.insert_text((72, 100), f"Page {i + 1} Hello world first line", fontsize=14)
        p.insert_text((72, 130), "Second line, mail an@example.com", fontsize=12)
        p.insert_image((300, 300, 420, 380), stream=picture())
    d.set_toc([[1, "One", 1], [2, "Two", 2]])
    d.save(path)
    return path


@pytest.fixture()
def tab(qapp, tmp_path, no_dialogs):
    t = PdfTab(import_document(make(tmp_path / "a.pdf")))
    t.calls = no_dialogs
    t.resize(1300, 900)
    t.show()
    qapp.processEvents()
    t.view.set_zoom(1.0)
    t.view.go_to(0)
    qapp.processEvents()
    yield t
    t.set_unmodified() if t._ready else None
    t.close_resources()
    t.deleteLater()
    qapp.processEvents()


def at(t, i, x, y) -> QPoint:
    q = t.view.to_window(i).map(QPointF(x, y))
    return q.toPoint()


def click(t, i, x, y, mod=NONE):
    QTest.mouseClick(t.view.viewport(), LEFT, mod, at(t, i, x, y))
    QApplication.processEvents()


def drag(t, i, a, b, mod=NONE):
    from PySide6.QtGui import QMouseEvent
    from PySide6.QtCore import QEvent

    vp = t.view.viewport()
    p, q = at(t, i, *a), at(t, i, *b)
    QTest.mousePress(vp, LEFT, mod, p)
    for k in (0.3, 0.7, 1.0):
        pos = QPointF(p) + (QPointF(q) - QPointF(p)) * k
        QApplication.sendEvent(vp, QMouseEvent(QEvent.Type.MouseMove, pos, vp.mapToGlobal(pos), Qt.MouseButton.NoButton, LEFT, mod))
    QTest.mouseRelease(vp, LEFT, mod, q)
    QApplication.processEvents()


def run(t, cid):
    t.commands.action(cid).trigger()
    QApplication.processEvents()


def type_in(t, text):
    ed = t.view.tools.editor
    assert ed is not None
    ed.setPlainText(text)
    t.view.tools.finish_editor()
    QApplication.processEvents()


def dialogs(monkeypatch, t, *steps):
    """Each dialog that opens is handed to the next function, then accepted."""
    todo = list(steps)

    def run_(dlg):
        fn = todo.pop(0)
        if fn is not None:
            fn(dlg)
        dlg.accept()
        ok = dlg.result() == 1
        dlg.deleteLater()
        return ok
    monkeypatch.setattr(t, "run", run_)
    return todo


def words(t, i=0):
    return t.pdf.doc[i].get_text()


# ------------------------------------------------------------------ view
def test_every_command_has_a_target_and_every_tab_builds(tab):
    tab.ribbon.build_all()
    assert tab.ribbon.tabs.count() == 13
    for cid, target in tab.commands.paths.items():
        assert callable(tab.commands.resolve(target)), cid
    menus = {c for c, x in tab.commands.commands.items() if x.handler is None}
    assert menus == {"file.export", "file.recent", "pages.insert", "pages.rotate", "review.shapes", "review.stamp", "plugins.toggle"}


def test_zoom_modes_and_navigation(tab):
    v = tab.view
    run(tab, "home.zoom_in")
    assert v.zoom == 1.25
    run(tab, "home.zoom_out")
    run(tab, "home.fit_page")
    assert v.page_rect(0).height() <= v.viewport().height()
    for cid in ("view.single", "view.two", "view.two_cont", "view.continuous"):
        run(tab, cid)
        assert tab.commands.action(cid).isChecked() and v.visible_pages()
        tab.ctl.view.last()
        assert v.current_page() in (2, 3)
        tab.ctl.view.first()
        assert v.current_page() == 0
        v.render_now()
    tab.status.page.setText("3")
    tab.status._go()
    assert v.current_page() == 2 and tab.nav.thumbs.currentRow() == 2
    run(tab, "home.rotate_view")
    assert v.turn == 90 and not tab.is_modified()
    q = v.from_window(2, v.to_window(2).map(QPointF(100, 200)))
    assert abs(q.x - 100) < 0.01 and abs(q.y - 200) < 0.01
    v.set_zoom(12)
    v.render_now()                      # drawn in tiles
    assert any(k[3] >= 0 for k in v._cache)


def test_select_copy_and_search(tab):
    drag(tab, 0, (73, 96), (190, 96))
    assert tab.view.tools.selected_text().startswith("Page 1 Hello")
    run(tab, "home.copy")
    assert "Hello" in QGuiApplication.clipboard().text()
    tab.show_find()
    tab.search_box.setText("hello")
    tab.search_next()
    assert len(tab.view.hits) == 4 and tab.view.current_page() == 0
    tab.search_next()
    assert tab.view.current_page() == 1 and "2 / 4" in tab.find_bar.count.text()
    tab.search_prev()
    assert tab.view.current_page() == 0
    tab.ctl.view.set_option("case", True)
    tab.search_next()
    assert not tab.view.hits
    tab.find_bar.close_bar()
    run(tab, "home.select_all")
    run(tab, "home.copy")
    assert QGuiApplication.clipboard().text().count("Second line") == 4


def test_full_screen_rulers_panels(tab):
    run(tab, "view.rulers")
    assert tab.rulers[0].isVisible()
    run(tab, "view.full")
    assert tab.is_full and not tab.ribbon.isVisible()
    QTest.keyClick(tab.view, Qt.Key.Key_Escape)
    assert not tab.is_full and tab.ribbon.isVisible()
    for key in ("thumbs", "bookmarks", "files", "comments"):
        tab.ctl.view.show_nav(key)
    for key in ("doc", "page", "text", "object", "annot", "field", "security"):
        tab.right.show_page(key)
        assert tab.right.current == key
    run(tab, "view.right_panel")
    assert not tab.right.is_open()


# --------------------------------------------------------------- editing
def test_edit_original_text(tab):
    run(tab, "edit.text")
    click(tab, 0, 90, 96)
    type_in(tab, "Trang một: chữ tiếng Việt")
    assert "tiếng Việt" in words(tab) and "Hello" not in words(tab) and "Second" in words(tab)
    click(tab, 0, 90, 96)
    tab.view.tools.finish_editor()
    tab.right.page("text")._change(size=20.0)
    assert any(s["size"] > 19 for b in tab.pdf.doc[0].get_text("dict")["blocks"] for ln in b.get("lines", []) for s in ln["spans"])
    run(tab, "home.undo")
    run(tab, "home.undo")
    assert "Hello" in words(tab) and not tab.is_modified()
    run(tab, "home.redo")
    assert "tiếng Việt" in words(tab) and tab.is_modified()


def test_add_text_change_move_delete(tab):
    run(tab, "edit.add_text")
    click(tab, 0, 100, 500)
    type_in(tab, "Hộp chữ mới")
    o = content.objects(tab.pdf.doc, 0)[-1]
    assert o.tag == "text" and "Hộp chữ mới" in words(tab)
    tab.view.tools.use("select")
    c = (o.rect.x0 + 10, o.rect.y0 + 6)
    click(tab, 0, *c)
    assert tab.view.tools.sel.kind == "object" and tab.right.current == "text"
    drag(tab, 0, c, (c[0] + 60, c[1] + 40))
    n = content.objects(tab.pdf.doc, 0)[-1]
    assert abs(n.rect.x0 - o.rect.x0 - 60) < 2 and abs(n.rect.y0 - o.rect.y0 - 40) < 2
    tab.ctl.edit.restyle_own(color="FF0000", bold=True)
    assert tab.ctl.edit.own_text()[2].bold
    QTest.keyClick(tab.view, Qt.Key.Key_Delete)
    assert "Hộp chữ" not in words(tab)


def test_pictures(tab, tmp_path, monkeypatch):
    f = tmp_path / "b.png"
    f.write_bytes(picture((0, 160, 0), 60, 60))
    run(tab, "edit.images")
    click(tab, 0, 350, 340)
    assert tab.view.tools.sel.kind == "object"
    old = tab.view.tools.items()[0].rect
    drag(tab, 0, (350, 340), (300, 400))
    now = tab.view.tools.items()[0].rect
    assert abs(now.x0 - old.x0 + 50) < 2
    drag(tab, 0, (now.x1, now.y1), (now.x1 + 60, now.y1 + 40))
    assert tab.view.tools.items()[0].rect.width > now.width + 40
    run(tab, "edit.rotate_right")
    run(tab, "edit.flip_h")
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: (str(f), ""))
    run(tab, "edit.replace_image")
    pix = tab.pdf.doc[0].get_pixmap()
    r = tab.view.tools.items()[0].rect
    assert pix.pixel(int((r.x0 + r.x1) / 2), int((r.y0 + r.y1) / 2))[1] > 140
    run(tab, "edit.add_image")
    click(tab, 0, 150, 650)
    assert len(content.objects(tab.pdf.doc, 0)) == 2
    run(tab, "home.copy")
    assert not QGuiApplication.clipboard().image().isNull()
    run(tab, "home.paste")
    assert len(content.objects(tab.pdf.doc, 0)) == 3
    run(tab, "edit.delete")
    assert len(content.objects(tab.pdf.doc, 0)) == 2


def test_links(tab, monkeypatch):
    dialogs(monkeypatch, tab, lambda d: d.url.setText("example.com"), lambda d: d.page.setValue(3))
    run(tab, "edit.link")
    drag(tab, 0, (72, 200), (200, 230))
    assert tab.pdf.doc[0].get_links()[0]["uri"] == "https://example.com"
    run(tab, "edit.link")
    drag(tab, 0, (72, 250), (200, 280))
    tab.view.tools.use("hand")
    tab.view.tools.use("select")
    click(tab, 0, 100, 265)
    assert tab.view.current_page() == 2
    assert outline.clean_url("file:///c:/x.exe") == "" and outline.clean_url("javascript:alert(1)") == ""


# -------------------------------------------------------------- comments
def test_comments(tab, monkeypatch):
    drag(tab, 0, (73, 96), (190, 96))
    run(tab, "review.highlight")
    for name, a, b in (("rect", (80, 200), (160, 240)), ("arrow", (200, 200), (260, 240)), ("ink", (80, 260), (160, 280))):
        run(tab, "review." + name)
        drag(tab, 0, a, b)
    dialogs(monkeypatch, tab, lambda d: d.edit.setPlainText("ghi chú"), lambda d: d.edit.setPlainText("trả lời"))
    run(tab, "review.note")
    click(tab, 0, 450, 200)
    run(tab, "review.text")
    click(tab, 0, 300, 250)
    type_in(tab, "chú thích chữ")
    tab.ctl.annot.use_stamp("approved")
    click(tab, 0, 400, 600)
    got = annots.on_page(tab.pdf.doc, 0)
    assert len(got) == 7
    note = next(a for a in got if a.text == "ghi chú")
    tab.ctl.annot.show(note)
    assert tab.right.current == "annot"
    run(tab, "review.reply")
    tab.ctl.view.show_nav("comments")
    assert tab.nav.pages["comments"].list.count() == 8
    box = next(a for a in annots.on_page(tab.pdf.doc, 0) if a.type == pymupdf.PDF_ANNOT_SQUARE)
    tab.ctl.annot.show(box)
    tab.ctl.annot.set_props(color="0000FF", width=4.0, opacity=0.5)
    box = annots.get(tab.pdf.doc, 0, box.xref)
    assert box.color == "0000FF" and box.width == 4 and abs(box.opacity - 0.5) < 0.01
    run(tab, "review.delete")
    assert len(annots.on_page(tab.pdf.doc, 0)) == 7
    assert tab.save()
    with pymupdf.open(tab.path) as d:
        assert len(list(d[0].annots())) >= 7
    run(tab, "review.flatten")
    assert not annots.every(tab.pdf.doc) and "chú thích chữ" in words(tab)


# ----------------------------------------------------------------- pages
def order(t):
    return [t.pdf.doc[i].get_text()[:6].strip() or "-" for i in range(t.pdf.page_count)]


def test_pages(tab, monkeypatch, tmp_path):
    c = tab.ctl.page
    c.move([0], 3)
    assert order(tab) == ["Page 2", "Page 3", "Page 1", "Page 4"]
    assert tab.nav.thumbs.count() == 4 and tab.view.current_page() == 2
    run(tab, "home.undo")
    tab.nav.select_pages([1, 2])
    tab.view.go_to(1)
    assert tab.chosen_pages() == [1, 2]
    run(tab, "pages.rotate_right")
    assert [p.rotation for p in tab.pdf.doc] == [0, 90, 90, 0]
    run(tab, "pages.delete")
    assert order(tab) == ["Page 1", "Page 4"]
    dialogs(monkeypatch, tab, lambda d: d.n.setValue(2), lambda d: d.all.setChecked(True), None)
    tab.view.go_to(0)
    run(tab, "pages.insert_blank")
    assert order(tab) == ["Page 1", "-", "-", "Page 4"]
    other = make(tmp_path / "b.pdf", 2)
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: (str(other), ""))
    tab.view.go_to(3)
    run(tab, "pages.insert_file")
    assert order(tab)[-2:] == ["Page 1", "Page 2"]
    tab.nav.select_pages([1])
    tab.view.go_to(1)
    run(tab, "pages.replace")
    assert order(tab) == ["Page 1", "Page 1", "Page 2", "-", "Page 4", "Page 1", "Page 2"]
    run(tab, "pages.duplicate")
    assert tab.pdf.page_count == 8
    out = tmp_path / "x.pdf"
    assert c.write_pages([0, 2], out)
    with pymupdf.open(out) as d:
        assert d.page_count == 2
    made = c.write_split([[0, 1], [2]], tmp_path)
    assert [p.name for p in made] == ["a_1-2.pdf", "a_3.pdf"] and c.write_split([[0, 1]], tmp_path)[0].name == "a_1-2 (2).pdf"
    c.delete_pages(list(range(8)))                     # not all of them
    assert tab.pdf.page_count == 8 and tab.calls[-1][0] == "warning"


def test_layers_crop_and_size(tab, monkeypatch):
    dialogs(monkeypatch, tab, None, lambda d: d.edits["tr"].setText("Mật {date}"), None, None, lambda d: d.m[0].setValue(20), None, None)
    before = tab.pdf.doc[1].get_pixmap().samples
    run(tab, "pages.numbers")
    assert words(tab, 1).strip().endswith("2")
    run(tab, "pages.header")
    run(tab, "pages.watermark")
    run(tab, "pages.background")
    assert {o.tag for o in content.objects(tab.pdf.doc, 1)} >= {"number", "header", "watermark", "background"}
    w = tab.pdf.doc[0].rect.width
    run(tab, "pages.crop")
    assert abs(tab.pdf.doc[0].rect.width - w + 20 * 72 / 25.4) < 0.1
    run(tab, "pages.resize")
    assert abs(tab.pdf.doc[0].rect.width - 595.28) < 0.1
    run(tab, "pages.remove_layers")
    assert tab.pdf.doc[1].get_pixmap().samples == before
    run(tab, "edit.crop")
    drag(tab, 1, (60, 60), (400, 400)) if 1 in tab.view.visible_pages() else (tab.view.go_to(1), drag(tab, 1, (60, 60), (400, 400)))
    QTest.keyClick(tab.view, Qt.Key.Key_Return)
    assert abs(tab.pdf.doc[1].rect.width - 340) < 3


def test_bookmarks_and_attachments(tab, tmp_path, monkeypatch):
    from PySide6.QtWidgets import QInputDialog

    tab.view.go_to(2)
    monkeypatch.setattr(QInputDialog, "getText", lambda *a, **k: ("Chương 3", True))
    run(tab, "view.add_bookmark")
    p = tab.nav.pages["bookmarks"]
    assert [m.title for m in p.marks] == ["One", "Two", "Chương 3"] and p.marks[2].page == 3
    p.tree.setCurrentItem(p.items[2])
    p.shift(1)
    assert outline.marks(tab.pdf.doc)[2].level == 2
    p._rename(0, "Một")
    p.tree.setCurrentItem(p.items[0])
    p.delete()
    assert not outline.marks(tab.pdf.doc)
    f = tmp_path / "phụ lục.txt"
    f.write_text("nội dung", encoding="utf-8")
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: (str(f), ""))
    tab.ctl.file.attach()
    tab.ctl.view.show_nav("files")
    lst = tab.nav.pages["files"]
    assert lst.list.count() == 1 and "phụ lục.txt" in lst.list.item(0).text()
    out = tmp_path / "ra.txt"
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: (str(out), ""))
    key = lst.list.item(0).data(Qt.ItemDataRole.UserRole)
    tab.ctl.file.save_attachment(key)
    assert out.read_text(encoding="utf-8") == "nội dung"
    tab.ctl.file.detach(key)
    assert not outline.files(tab.pdf.doc)


# ----------------------------------------------------------------- forms
def test_forms(tab, tmp_path):
    y = 420
    for k in ("text", "check", "radio", "radio", "combo", "list", "button", "signature"):
        run(tab, "forms." + k)
        assert tab.commands.action("forms." + k).isChecked()
        click(tab, 0, 100, y)
        y += 40
    got = {f.kind: f for f in forms.every(tab.pdf.doc)}
    assert set(got) == set(forms.KINDS) and len(forms.every(tab.pdf.doc)) == 8
    f = got["text"]
    tab.view.tools.select("field", 0, [f.xref])
    assert tab.right.current == "field"
    assert tab.ctl.form.change(name="ho_ten", maxlen=30, border="FF0000")
    f = next(x for x in forms.every(tab.pdf.doc) if x.name == "ho_ten")
    assert f.maxlen == 30
    tab.view.tools.use("select")
    c = f.rect.tl + (10, 8)
    click(tab, 0, c.x, c.y)
    type_in(tab, "Nguyễn Văn Ấn")
    k = next(x for x in forms.every(tab.pdf.doc) if x.kind == "check").rect
    click(tab, 0, k.x0 + 5, k.y0 + 5)
    v = forms.values(tab.pdf.doc)
    assert v["ho_ten"] == "Nguyễn Văn Ấn" and next(x for x in forms.every(tab.pdf.doc) if x.kind == "check").checked
    assert tab.ctl.form.set_value(0, f, "") and forms.values(tab.pdf.doc)["ho_ten"] == ""
    run(tab, "home.undo")
    out = tmp_path / "d.csv"
    assert tab.ctl.form.write_data(str(out), "csv")
    tab.ctl.form.reset()
    assert not forms.values(tab.pdf.doc)["ho_ten"]
    n, bad = tab.ctl.form.fill_from(out.read_bytes(), "csv")
    assert n and not bad and forms.values(tab.pdf.doc) == v
    tab.ctl.form.flatten()
    assert not forms.every(tab.pdf.doc) and "Nguyễn Văn Ấn" in words(tab)


# ------------------------------------------------------------ protection
def test_password_permissions_and_save(tab, monkeypatch, qapp):
    todo = dialogs(monkeypatch, tab, lambda d: (d.user.setText("mo"), d.owner.setText("chu"), d.boxes["print"].setChecked(False), d.boxes["modify"].setChecked(False), d.boxes["copy"].setChecked(False)))
    run(tab, "protect.encrypt")
    assert not todo and tab.is_modified()
    assert tab.save()
    with pymupdf.open(tab.path) as d:
        assert d.needs_pass and "AES" in d.metadata["encryption"] if d.authenticate("mo") else False
        assert not d.permissions & pymupdf.PDF_PERM_PRINT
    pdf = pdf_io.load(tab.path)
    assert pdf.authenticate("mo")
    t = PdfTab(payload=pdf)
    t.path = tab.path
    monkeypatch.setattr(t, "run", lambda d: False)
    assert not t.may_change("modify") and not t.allowed("print") and t.ai_context_text() == ""
    assert t.allowed("form")
    monkeypatch.setattr(t, "run", lambda d: (d.a.setText("chu"), True)[1])
    assert t.may_change("modify")
    t.close_resources()
    run(tab, "protect.remove")
    assert tab.save()
    with pymupdf.open(tab.path) as d:
        assert not d.needs_pass


def test_restricted_copy_does_not_give_more_rights(tmp_path):
    p = pdf_io.load(make(tmp_path / "a.pdf"))
    p.security = pdf_io.Security(True, "", "chu", security.permission_bits(["form"]))
    (tmp_path / "b.pdf").write_bytes(p.final_bytes())
    q = pdf_io.load(tmp_path / "b.pdf")
    assert not q.security.owner
    with pymupdf.open(stream=q.final_bytes()) as d:
        assert not d.permissions & pymupdf.PDF_PERM_MODIFY and not d.permissions & pymupdf.PDF_PERM_COPY
        assert d.authenticate("") in (0, 1, 2)


def test_sign_and_verify(tab, tmp_path):
    p12 = tmp_path / "c.p12"
    p12.write_bytes(signatures.make_certificate("Nguyễn Văn Ấn", "", "", "pass"))
    out = tmp_path / "ky.pdf"
    assert tab.ctl.protect.sign_file(out, 0, Rect(72, 500, 260, 560), "", True, str(p12), "pass", "Đồng ý", "Hà Nội", picture())
    s = PdfTab(import_document(out))
    s.calls = tab.calls
    v = s.ctl.protect.verdicts()
    assert len(v) == 1 and v[0].state == "unknown" and v[0].signer == "Nguyễn Văn Ấn"
    n = len(tab.calls)
    assert s.may_change() and "chữ ký số" in tab.calls[n][1]
    assert s.save_as.__self__ is s
    # an unchanged copy keeps the signature
    copy = tmp_path / "copy.pdf"
    assert s.write_file(copy) and copy.read_bytes() == out.read_bytes()
    s.close_resources()
    bad = tab.ctl.protect.sign_file(tmp_path / "n.pdf", 0, Rect(72, 500, 260, 560), "", True, str(p12), "wrong")
    assert not bad and not (tmp_path / "n.pdf").exists() and tab.calls[-1][0] == "warning"


def test_redaction_really_removes(tab, monkeypatch):
    todo = dialogs(monkeypatch, tab, lambda d: d.boxes["email"].setChecked(True))
    run(tab, "protect.mark_find")
    assert not todo and sum(len(r) for r in security.marks(tab.pdf.doc).values()) == 4
    assert "example" in words(tab)
    run(tab, "protect.mark")
    drag(tab, 0, (310, 310), (350, 340))
    tab.ctl.protect.redact()
    assert all("example" not in words(tab, i) for i in range(4))
    assert tab.save()
    with pymupdf.open(tab.path) as d:
        assert b"example" not in b"".join(d.xref_stream(x) or b"" for x in range(1, d.xref_length()) if d.xref_is_stream(x))
        px = d[0].get_pixmap()
        assert px.pixel(330, 325) == (0, 0, 0)


# ------------------------------------------------------------ converting
@pytest.fixture()
def opened(tab, monkeypatch):
    got = []
    monkeypatch.setattr(tab, "open_new", lambda pdf, name="": (got.append((pdf, name)), True)[1])
    return got


def test_convert_from_pdf(tab, tmp_path):
    for ext in ("docx", "xlsx", "pptx", "txt", "html"):
        p = tmp_path / f"o.{ext}"
        assert tab.ctl.convert.write(ext, [0, 1], p) is not None and p.stat().st_size > 100
    import docx

    assert "Hello" in "\n".join(x.text for x in docx.Document(tmp_path / "o.docx").paragraphs)
    got = tab.ctl.convert.write_images([0, 2], tmp_path, "jpg", 96)
    assert len(got) == 2 and all(p.exists() for p in got)


def test_create_and_combine(tab, tmp_path, opened, data_dir, qapp):
    c = tab.ctl.convert
    img = tmp_path / "i.png"
    img.write_bytes(picture())
    assert c.make_images([img, img], (595, 842), 20) and opened[-1][0].page_count == 2
    for name in ("simple.docx", "formulas.xlsx", "multi_slides.pptx"):
        src = data_dir / name
        if src.exists():
            assert c.make([src]) == 1, name
            assert opened[-1][0].doc[0].get_text().strip(), name
    assert c.combine_files([tab.path, img, data_dir / "simple.docx"])
    pdf = opened[-1][0]
    assert pdf.page_count >= 6 and [m[1] for m in pdf.doc.get_toc() if m[0] == 1] == ["a", "i", "simple"]
    QGuiApplication.clipboard().setText("Dán chữ\n" * 200)
    assert c.from_clipboard() and opened[-1][0].page_count > 1 and "Dán chữ" in opened[-1][0].doc[0].get_text()
    im = QImage(50, 40, QImage.Format.Format_RGB32)
    im.fill(0xFF0000)
    QGuiApplication.clipboard().setImage(im)
    assert c.from_clipboard() and opened[-1][0].page_count == 1
    n = len(opened)
    bad = tmp_path / "bad.pdf"
    bad.write_bytes(b"%PDF-1.7 broken")
    assert not c.combine_files([tab.path, bad]) and len(opened) == n


@pytest.mark.skipif(ocr.program() is None, reason="Tesseract is not installed")
def test_ocr(tab, tmp_path):
    with pymupdf.open(tab.path) as d:
        pix = d[0].get_pixmap(dpi=200)
    s = pymupdf.open()
    s.new_page().insert_image((0, 0, 595, 842), pixmap=pix)
    s.save(tmp_path / "scan.pdf")
    t = PdfTab(import_document(tmp_path / "scan.pdf"))
    assert ocr.is_scan(t.pdf.doc[0])
    assert t.ctl.convert.run_ocr([0], "eng") > 20
    t.search_box.setText("hello world")
    t.search_next()
    assert len(t.view.hits) == 1
    r = t.view.hits[0][1][0]
    assert abs(r.y0 - 88) < 12
    t.set_unmodified()
    t.close_resources()


def test_compress(tab, tmp_path):
    import os as _os

    from PIL import Image

    b = io.BytesIO()
    Image.frombytes("RGB", (900, 900), _os.urandom(900 * 900 * 3)).save(b, "PNG")
    tab.pdf.doc[0].insert_image((50, 400, 200, 550), stream=b.getvalue())
    tab.mark_dirty()
    a, c = tab.ctl.file.write_compressed(tmp_path / "n.pdf", "medium")
    assert c < a / 2 and (tmp_path / "n.pdf").exists()
    d = PdfTab(import_document(tmp_path / "n.pdf"))
    a, c = d.ctl.file.write_compressed(tmp_path / "n2.pdf", "light")
    assert c >= a * 0.99 and not (tmp_path / "n2.pdf").exists()
    d.close_resources()


def test_print_to_pdf_printer(tab, tmp_path):
    from PySide6.QtPrintSupport import QPrinter

    p = QPrinter(QPrinter.PrinterMode.HighResolution)
    p.setOutputFormat(QPrinter.OutputFormat.PdfFormat)
    p.setOutputFileName(str(tmp_path / "in.pdf"))
    assert tab.ctl.file.print_to(p, 2, 3) == 2
    with pymupdf.open(tmp_path / "in.pdf") as d:
        assert d.page_count == 2


# ---------------------------------------------------------------- saving
def test_save_close_open_again(tab, tmp_path, monkeypatch, qapp):
    tab.ctl.annot.add_note(1, Point(100, 300), "còn đây")
    assert tab.display_name().startswith("●")
    out = tmp_path / "mới.pdf"
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: (str(out), ""))
    assert tab.save_as() and tab.path == out and not tab.is_modified()
    t = PdfTab(import_document(out))
    assert annots.on_page(t.pdf.doc, 1)[0].text == "còn đây"
    t.close_resources()
    with pymupdf.open(tmp_path / "a.pdf") as d:
        assert not list(d[1].annots())
    run(tab, "home.undo")
    assert tab.is_modified()
    run(tab, "home.redo")
    assert not tab.is_modified()


def test_new_blank_document(qapp, tmp_path, monkeypatch, no_dialogs):
    t = PdfTab(None)
    assert t.pdf.page_count == 1 and not t.is_modified()
    out = tmp_path / "n"
    monkeypatch.setattr(QFileDialog, "getSaveFileName", lambda *a, **k: (str(out), ""))
    t.ctl.edit.new_text(0, Point(100, 100))
    type_in(t, "Xin chào")
    assert t.save() and t.path == tmp_path / "n.pdf"
    with pymupdf.open(t.path) as d:
        assert "Xin chào" in d[0].get_text()
    t.close_resources()


def test_wrong_and_right_password(qapp, tmp_path, monkeypatch, no_dialogs):
    p = pdf_io.load(make(tmp_path / "a.pdf"))
    p.security = pdf_io.Security(True, "mo", "chu")
    f = tmp_path / "k.pdf"
    f.write_bytes(p.final_bytes())
    typed = ["sai", "mo"]
    monkeypatch.setattr(PdfTab, "run", lambda self, d: (d.a.setText(typed.pop(0)), True)[1])
    t = PdfTab(import_document(f))
    assert t._ready and not typed
    t.close_resources()
    monkeypatch.setattr(PdfTab, "run", lambda self, d: False)
    t = PdfTab(import_document(f))
    assert not t._ready and not t.is_modified() and not t.save() and t.maybe_close()
    t.close_resources()


def test_read_only_mode(tab):
    tab.set_read_only(True)
    run(tab, "edit.text")
    assert tab.view.tools.name == "select"
    assert not tab.ctl.page.delete_pages([0]) and not tab.is_modified()
    assert not tab.commands.action("edit.delete").isEnabled() and tab.commands.action("home.copy").isEnabled()
    tab.set_read_only(False)
    assert tab.commands.action("edit.delete").isEnabled()


def test_failed_change_is_taken_back(tab):
    def bad():
        tab.pdf.doc.delete_page(0)
        raise ValueError("x")
    assert not tab.ctl.page.do("thử", bad)
    assert tab.pdf.page_count == 4 and not tab.is_modified() and tab.undo.count() == 0


def test_ai_is_off_by_default(tab):
    assert "Hello" in tab.ai_context_text()
    drag(tab, 0, (73, 96), (110, 96))
    assert tab.ai_context_text().startswith("Page")
    engines.enable("ai", False)
    try:
        assert tab.ai_context_text() == ""
    finally:
        engines.enable("ai", True)


def test_settings_dialogs(tab, monkeypatch):
    dialogs(monkeypatch, tab, lambda d: d.author.setText("Bình"), None)
    tab.ctl.file.settings()
    assert tab.ctl.annot.author() == "Bình"
    engines.put_setting("author", "")
    tab.ctl.file.plugins()
    tab.ctl.file.set_metadata({"title": "Tiêu đề"})
    assert tab.pdf.doc.metadata["title"] == "Tiêu đề"


def test_large_document_uses_little_memory(qapp, tmp_path, no_dialogs):
    d = pymupdf.open()
    for i in range(1200):
        d.new_page().insert_text((72, 72), f"Page {i + 1}")
    d.save(tmp_path / "l.pdf")
    t = PdfTab(import_document(tmp_path / "l.pdf"))
    t.resize(1200, 800)
    t.show()
    for i in range(0, 1200, 60):
        t.view.go_to(i)
        t.view.render_now()
    assert t.view._bytes <= 160 * 1024 * 1024 and len(t.view._old) <= 30
    t.search_box.setText("Page 1200")
    t.search_next()
    assert t.view.current_page() == 1199
    t.close_resources()


@pytest.mark.parametrize("turn", [0, 90, 180, 270])
def test_signature_reads_upright_on_turned_pages(turn, qapp):
    from minioffice.modules.pdf.controllers.protect_controller import ProtectController

    d = pymupdf.open()
    page = d.new_page(width=400, height=300)
    page.set_rotation(turn)
    shown = Rect(40, 100, 240, 170)
    q = ((shown * page.derotation_matrix).normalize() * ~page.transformation_matrix).normalize()
    look = ProtectController._look("An", shown.width, shown.height, "", "", None, turn)
    out = signatures.sign(d.tobytes(), signatures.make_certificate("An", "", "", "pass"), "pass", "S", 0, tuple(q), look)
    page = pymupdf.open("pdf", out)[0]
    page.parent.bake()
    line = page.get_text("dict")["blocks"][0]["lines"][0]
    way = pymupdf.Point(line["dir"]) * pymupdf.Matrix(page.rotation_matrix.a, page.rotation_matrix.b, page.rotation_matrix.c, page.rotation_matrix.d, 0, 0)
    assert abs(way.x - 1) < 0.01 and abs(way.y) < 0.01
    assert shown.contains(Rect(line["bbox"]) * page.rotation_matrix)


def test_opening_the_comment_panel_changes_nothing(tab):
    """The panel is built the first time a comment is selected."""
    a = tab.ctl.annot
    a.add_shape(0, "rect", [pymupdf.Point(100, 100), pymupdf.Point(200, 200)])
    x = annots.on_page(tab.pdf.doc, 0)[-1]
    annots.set_props(tab.pdf.doc, 0, x.xref, opacity=0.5)
    steps = tab.undo.count()
    a.show(annots.on_page(tab.pdf.doc, 0)[-1])
    tab.right.sync()
    assert tab.undo.count() == steps
    assert abs(annots.on_page(tab.pdf.doc, 0)[-1].opacity - 0.5) < 0.01
