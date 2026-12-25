"""MiniWriter 1.3 "Insert" tab: equations, drawings, comments, fields, content controls, page numbers..."""
from __future__ import annotations

from pathlib import Path

import docx
import pytest
from PySide6.QtGui import QColor, QImage, QTextCursor, QTextDocument
from PySide6.QtWidgets import QDialog

from minioffice.modules.writer import equation
from minioffice.modules.writer import insert_objects as iobj
from minioffice.modules.writer import text_tools, writer_io
from minioffice.office_compatibility.document_importer import import_document
from minioffice.office_compatibility.format_detector import DocFormat


@pytest.fixture()
def accept_dialogs(monkeypatch, no_dialogs):
    monkeypatch.setattr(QDialog, "exec", lambda self: 1)
    return no_dialogs


def _tab(imported=None):
    from minioffice.modules.writer.widget import WriterTab

    return WriterTab(imported)


def _save_reopen(tab, path: Path):
    assert writer_io.save(tab.data, path, DocFormat.DOCX) == []
    return import_document(path)


# ------------------------------------------------------------------ equations
@pytest.mark.parametrize("src", ["x^2+y_i", "(a+b)/(c-d)", "sqrt(x+1)", "\\sum_(i=1)^n i", "\\alpha + sin x",
                                 "x = (-b \\pm sqrt(b^2 - 4a c))/(2a)", "lim_(x \\to 0) (sin x)/x = 1",
                                 "\\int_0^1 x^2 dx", "[a, b]", "E = m c^2"])
def test_equation_roundtrip(qapp, src):
    node = equation.parse(src)
    text = equation.to_source(node)
    assert equation.to_source(equation.parse(text)) == text  # source is stable
    back = equation.from_omml(equation.to_omml(node))  # OMML (Word's format) and back
    assert back is not None and equation.to_source(back) == text
    img = equation.render(node, 12)
    assert not img.isNull() and img.width() > 10


@pytest.mark.parametrize("bad", ["", "x^", "(a+b", "\\nosuchsymbol", "a)"])
def test_equation_syntax_errors(bad):
    with pytest.raises(equation.ParseError):
        equation.parse(bad)


# ------------------------------------------------------------ drawn objects
def test_every_drawing_renders(qapp):
    specs = [iobj.default_spec("shape", k) for k in iobj.SHAPES]
    specs += [iobj.default_spec("smartart", k) for k in iobj.SMARTART]
    specs += [iobj.default_spec("chart", k) for k in iobj.CHARTS]
    specs += [iobj.default_spec("textart", i) for i in range(len(iobj.TEXT_ART))]
    for spec in specs:
        img = iobj.render_spec(spec)
        assert not img.isNull(), spec
        w, h = iobj.display_size(img)
        assert w > 10 and h > 10
        # something was actually drawn
        assert any(bytes(img.constBits())), spec
        assert iobj.spec_from_descr(iobj.spec_descr(spec)) == spec
    assert iobj.spec_from_descr("A photo of a cat") is None
    assert iobj.spec_from_descr("x\nMiniOffice:{broken") is None
    assert iobj.spec_from_descr('x\nMiniOffice:{"kind":"virus"}') is None


def test_object_dialog_builds_spec(qapp):
    for kind, sub in (("shape", "heart"), ("smartart", "cycle"), ("chart", "line"), ("textart", 3)):
        dlg = iobj.ObjectDialog(iobj.default_spec(kind, sub))
        spec = dlg.spec()
        assert spec["kind"] == kind
        assert dlg.preview.pixmap() is not None and not dlg.preview.pixmap().isNull()
    dlg = iobj.ObjectDialog(iobj.default_spec("chart", "bar"))
    dlg._add_row()
    dlg._add_col()
    spec = dlg.spec()
    assert len(spec["categories"]) == 5 and len(spec["series"]) == 3


# --------------------------------------------------------- full DOCX roundtrip
def test_insert_objects_roundtrip(qapp, tmp_path, accept_dialogs, monkeypatch):
    from minioffice.modules.writer import dialogs as wd

    tab = _tab()
    ed = tab.editor
    ed.textCursor().insertText("Hello world, this is a test. ")
    tab.insert_spec(iobj.default_spec("shape", "star"))
    tab.insert_spec(iobj.default_spec("chart", "pie"))
    monkeypatch.setattr(iobj.EquationDialog, "node", lambda self: equation.parse("x^2 + \\alpha/2"))
    tab.insert_equation()
    tab.insert_field("DATE")
    tab.insert_field("NUMPAGES")
    for kind in ("checkbox", "date", "text"):
        tab.insert_control(kind)
    monkeypatch.setattr(iobj.ItemsDialog, "values", lambda self: ("Màu", ["Đỏ", "Xanh"]))
    tab.insert_control("dropdown")
    monkeypatch.setattr(wd.CommentDialog, "value", lambda self: "Cần kiểm tra lại")
    c = ed.textCursor()
    c.setPosition(0)
    c.setPosition(5, QTextCursor.MoveMode.KeepAnchor)
    ed.setTextCursor(c)
    tab.add_comment()
    left = tab.left_panel
    assert left.current == "comments" and left.pages["comments"].panel.list.count() == 1
    assert ed.extraSelections()  # commented text is highlighted
    checkbox = next(n for n, o in tab.data.session.objects.items()
                    if (iobj.control_info(o.element) or {}).get("type") == "checkbox")
    assert tab.activate_control(checkbox)  # click toggles it

    out = tmp_path / "insert.docx"
    imp = _save_reopen(tab, out)
    d = docx.Document(str(out))
    assert [(c.text) for c in d.comments] == ["Cần kiểm tra lại"]
    xml = d.element.xml
    for key in ("m:oMath", "w:fldSimple", " DATE ", " NUMPAGES ", "w14:checkbox", "w:dropDownList", "w:date",
                "commentRangeStart", "commentReference", "MiniOffice:"):
        assert key in xml, key

    s = imp.payload.session
    assert len(s.specs) == 2  # shape + chart are editable again
    assert [c.text for c in s.comments.values()] == ["Cần kiểm tra lại"]
    infos = [iobj.control_info(o.element) for o in s.objects.values()]
    types = sorted(i["type"] for i in infos if i)
    assert types == ["checkbox", "date", "dropdown", "text"]
    assert next(i for i in infos if i and i["type"] == "checkbox")["checked"] is True
    eq = [o for o in s.objects.values() if o.element.tag.endswith("}oMath")]
    assert len(eq) == 1 and equation.to_source(equation.from_omml(eq[0].element)) == "x^2+\\alpha/2"

    tab2 = _tab(imp)
    assert text_tools.comment_spans(tab2.data.qdoc) and tab2.editor.extraSelections()
    # saving the reopened file keeps exactly one comment (old ones are replaced, not duplicated)
    out2 = tmp_path / "insert2.docx"
    assert writer_io.save(tab2.data, out2, DocFormat.DOCX) == []
    assert len(list(docx.Document(str(out2)).comments)) == 1
    # edit the chart again after reopening
    name = next(n for n, sp in s.specs.items() if sp["kind"] == "chart")
    edited = dict(s.specs[name], title="Đã sửa")
    monkeypatch.setattr(iobj.ObjectDialog, "spec", lambda self: edited)
    assert tab2.edit_object(name)
    assert any(sp.get("title") == "Đã sửa" for sp in tab2.data.session.specs.values())
    # edit the equation again
    eq_name = next(n for n, o in tab2.data.session.objects.items() if o.element.tag.endswith("}oMath"))
    monkeypatch.setattr(iobj.EquationDialog, "node", lambda self: equation.parse("a/b"))
    assert tab2.edit_object(eq_name)
    out3 = tmp_path / "insert3.docx"
    writer_io.save(tab2.data, out3, DocFormat.DOCX)
    x3 = docx.Document(str(out3)).element.xml
    assert "Đã sửa" in x3 and "<m:f" in x3


def test_comments_from_word_file(qapp, tmp_path, accept_dialogs, monkeypatch):
    src = tmp_path / "word.docx"
    d = docx.Document()
    p = d.add_paragraph()
    r1 = p.add_run("Phần một ")
    r2 = p.add_run("được nhận xét")
    p.add_run(" và phần còn lại.")
    d.add_comment([r1, r2], text="Nhận xét từ Word\nDòng hai", author="Nguyễn A", initials="NA")
    d.save(str(src))
    tab = _tab(import_document(src))
    s = tab.data.session
    assert [(c.author, c.text) for c in s.comments.values()] == [("Nguyễn A", "Nhận xét từ Word\nDòng hai")]
    spans = text_tools.comment_spans(tab.data.qdoc)
    (cid, ranges), = spans.items()
    cur = QTextCursor(tab.data.qdoc)
    cur.setPosition(ranges[0][0])
    cur.setPosition(ranges[-1][1], QTextCursor.MoveMode.KeepAnchor)
    assert cur.selectedText() == "Phần một được nhận xét"
    assert "[nhận xét]" not in tab.data.qdoc.toPlainText()
    # edit, then delete
    from minioffice.modules.writer import dialogs as wd

    monkeypatch.setattr(wd.CommentDialog, "value", lambda self: "Đã sửa")
    tab.edit_comment(cid)
    out = tmp_path / "edited.docx"
    writer_io.save(tab.data, out, DocFormat.DOCX)
    assert [c.text for c in docx.Document(str(out)).comments] == ["Đã sửa"]
    assert [c.author for c in docx.Document(str(out)).comments] == ["Nguyễn A"]
    tab.delete_comment(cid)
    assert not text_tools.comment_spans(tab.data.qdoc)
    out2 = tmp_path / "deleted.docx"
    writer_io.save(tab.data, out2, DocFormat.DOCX)
    d2 = docx.Document(str(out2))
    assert list(d2.comments) == [] and "commentRangeStart" not in d2.element.xml
    assert d2.paragraphs[0].text == "Phần một được nhận xét và phần còn lại."


@pytest.mark.parametrize("place,fmt", [("header-right", "of"), ("footer-left", "plain"), ("header-center", "plain")])
def test_page_number_positions(qapp, tmp_path, place, fmt):
    tab = _tab()
    tab.editor.textCursor().insertText("Nội dung")
    page = tab.data.session.page
    page.page_numbers, page.page_number_format, page.hf_changed = place, fmt, True
    page.header_text = "Tiêu đề"
    out = tmp_path / "num.docx"
    imp = _save_reopen(tab, out)
    d = docx.Document(str(out))
    where = d.sections[0].header if place.startswith("header") else d.sections[0].footer
    assert "PAGE" in where._element.xml
    assert ("NUMPAGES" in where._element.xml) == (fmt == "of")
    p2 = imp.payload.session.page
    assert p2.page_number_place() == tuple(place.split("-")) and p2.page_number_format == fmt
    assert p2.header_text == "Tiêu đề"
    assert writer_io.export_pdf(tab.data.qdoc, tmp_path / "num.pdf", page) == 1


def test_legacy_page_number_values():
    from minioffice.modules.writer.docx_session import PageSetup

    assert PageSetup(page_numbers="center").page_number_place() == ("footer", "center")
    assert PageSetup(page_numbers="right").page_number_place() == ("footer", "right")
    assert PageSetup().page_number_place() is None
    assert PageSetup(page_number_format="of").page_number_text(2, 5).endswith("2 / 5")


def test_remove_header_footer(qapp, no_dialogs):
    tab = _tab()
    page = tab.data.session.page
    page.header_text, page.footer_text, page.page_numbers = "H", "F", "footer-center"
    tab.remove_header_footer("footer")
    assert page.footer_text == "" and page.page_numbers == "none" and page.header_text == "H"
    tab.remove_header_footer("header")
    assert page.header_text == ""


def test_text_from_file(qapp, tmp_path, accept_dialogs, monkeypatch):
    from PySide6.QtWidgets import QFileDialog

    src = tmp_path / "part.docx"
    d = docx.Document()
    d.add_paragraph("Đoạn từ file khác")
    p = d.add_paragraph()
    r = p.add_run("có nhận xét")
    d.add_comment(r, text="ghi chú", author="B")
    img = QImage(40, 30, QImage.Format.Format_RGB32)
    img.fill(QColor("#C00000"))
    img.save(str(tmp_path / "red.png"))
    d.add_picture(str(tmp_path / "red.png"))
    d.save(str(src))
    tab = _tab()
    tab.editor.textCursor().insertText("Mở đầu. ")
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: (str(src), ""))
    tab.insert_text_from_file()
    text = tab.data.qdoc.toPlainText()
    assert "Mở đầu." in text and "Đoạn từ file khác" in text and "có nhận xét" in text
    out = tmp_path / "merged.docx"
    assert writer_io.save(tab.data, out, DocFormat.DOCX) == []
    d2 = docx.Document(str(out))
    assert [c.text for c in d2.comments] == ["ghi chú"]
    assert len(d2.inline_shapes) == 1
    # a non-text file is refused politely
    monkeypatch.setattr(QFileDialog, "getOpenFileName", lambda *a, **k: (str(tmp_path / "red.png"), ""))
    tab.insert_text_from_file()
    assert accept_dialogs and accept_dialogs[-1][0] == "warning"


def test_small_inserts(qapp, no_dialogs):
    from PySide6.QtWidgets import QApplication

    tab = _tab()
    tab.insert_text_at_cursor("a")
    tab.insert_line_break()
    tab.insert_text_at_cursor("b")
    assert "a\u2028b" in tab.data.qdoc.firstBlock().text()
    tab.insert_text_box("shade")
    assert tab.editor.textCursor().currentTable() is not None
    img = QImage(20, 20, QImage.Format.Format_RGB32)
    img.fill(QColor("#00AA00"))
    QApplication.clipboard().setImage(img)
    before = len(tab.data.session.images)
    tab.insert_image_clipboard()
    assert len(tab.data.session.images) == before + 1


def test_click_toggles_checkbox(qapp, no_dialogs):
    tab = _tab()
    tab.resize(1100, 800)
    tab.show()
    qapp.processEvents()
    tab.editor.textCursor().insertText("Đồng ý ")
    tab.insert_control("checkbox")
    qapp.processEvents()
    name = next(iter(tab.data.session.objects))
    cur = tab._object_cursor(name)
    left = tab.editor.cursorRect(tab.editor._caret(cur.selectionStart()))
    right = tab.editor.cursorRect(tab.editor._caret(cur.selectionEnd()))
    from PySide6.QtCore import QPoint

    pt = QPoint((left.left() + right.left()) // 2, left.center().y())
    assert tab.editor.object_at(pt) == name
    assert tab.is_control(name)
    tab.activate_control(name)
    new = next(o for o in tab.data.session.objects.values() if (iobj.control_info(o.element) or {}).get("checked"))
    assert new is not None
    tab.hide()


def test_insert_tab_has_all_commands(qapp):
    tab = _tab()
    page = tab.ribbon.page_at(tab.ribbon_index["insert"])
    from PySide6.QtWidgets import QToolButton

    texts = {b.defaultAction().text().replace("&&", "&") for b in page.findChildren(QToolButton) if b.defaultAction()}
    from minioffice.i18n import tr

    for label in ("Trang trống", "Ngắt", "Bảng", "Hình ảnh", "Hình vẽ", "SmartArt", "Biểu đồ", "Nhận xét", "Liên kết",
                  "Đầu & chân trang", "Số trang", "Hộp chữ", "Chữ nghệ thuật", "Ngày giờ", "Văn bản từ file",
                  "Trường", "Phương trình", "Ký hiệu", "Điều khiển nội dung"):
        assert tr(label) in texts, label


def test_field_values(qapp):
    tab = _tab()
    assert tab._field_value("PAGE") == "1" and tab._field_value("NUMPAGES") == "1"
    assert len(tab._field_value("DATE")) == 10 and ":" in tab._field_value("TIME")
    assert tab._field_value("AUTHOR")


def test_reader_keeps_unknown_resources_safe(qapp, tmp_path):
    """A picture whose description has a forged MiniOffice spec is shown as the picture, not executed."""
    src = tmp_path / "forged.docx"
    d = docx.Document()
    img = QImage(10, 10, QImage.Format.Format_RGB32)
    img.fill(QColor("#0000FF"))
    img.save(str(tmp_path / "b.png"))
    d.add_picture(str(tmp_path / "b.png"))
    for pr in d.element.body.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"):
        pr.set("descr", 'x\nMiniOffice:{"kind":"shape","shape":"rect","w":"__import__"}')
    d.save(str(src))
    tab = _tab(import_document(src))
    assert tab.data.session.specs == {}
    assert len(tab.data.session.images) == 1
    res = tab.data.qdoc.resource(QTextDocument.ResourceType.ImageResource,
                                 __import__("PySide6.QtCore", fromlist=["QUrl"]).QUrl(next(iter(tab.data.session.images))))
    assert res is not None
