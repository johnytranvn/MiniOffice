"""MiniPDF without its window: text boxes, comments, pages, forms, protection, signatures, conversion, in all page rotations."""
from __future__ import annotations

import html
import io

import pymupdf
import pytest

from minioffice.modules.pdf import annots, content, convert_in, convert_out, fonts, forms, outline, pages, pdf_io, security, signatures, textedit, textsel
from minioffice.modules.pdf.pdf_io import PdfError
from minioffice.modules.pdf.textbox import TextStyle, dump, image_page, parse, text_page

Rect, Point = pymupdf.Rect, pymupdf.Point
VN = "Cộng hòa xã hội chủ nghĩa Việt Nam: ếơư ĐỘC LẬP"
TURNS = (0, 90, 180, 270)


def picture(color=(200, 40, 40), w=120, h=80) -> bytes:
    from PIL import Image

    b = io.BytesIO()
    Image.new("RGB", (w, h), color).save(b, "PNG")
    return b.getvalue()


def base(rot: int = 0, n: int = 4) -> pdf_io.PdfDocument:
    p = pdf_io.new_pdf(n)
    for i in range(n):
        pg = p.doc[i]
        pg.insert_text((72, 100), f"Page {i + 1} Hello world first line", fontsize=14)
        pg.insert_text((72, 130), "Second line of the text", fontsize=12)
        pg.set_rotation(rot)
    return p


@pytest.fixture(autouse=True)
def _app(qapp):
    return qapp


@pytest.mark.parametrize("rot", TURNS)
def test_objects(rot):
    d = base(rot).doc
    st = TextStyle(size=16, color="C00000", fill="FFFFCC")
    w, h = content.shown_size(d[0], 220, 50)
    content.place(d, 0, text_page(VN, st, 220, 50), Rect(100, 200, 100 + w, 200 + h), "text", dump(VN, st))
    w, h = content.shown_size(d[0], 120, 80)
    content.place(d, 0, image_page(picture()), Rect(300, 400, 300 + w, 400 + h), "image")
    a, b = content.objects(d, 0)
    assert (a.tag, b.tag) == ("text", "image") and abs(a.rect.x0 - 100) < 0.5 and parse(a.data)[0] == VN
    content.transform(d, b, pymupdf.Matrix(1, 0, 0, 1, -50, 20))
    assert abs(content.objects(d, 0)[1].rect.x0 - 250) < 0.5
    content.set_rect(d, content.objects(d, 0)[1], Rect(50, 500, 170, 580))
    assert abs(content.objects(d, 0)[1].rect.x1 - 170) < 0.5
    content.restack(d, content.objects(d, 0)[0], True)
    assert content.objects(d, 0)[1].tag == "text"
    content.delete(d, content.objects(d, 0))
    assert not content.objects(d, 0) and "Hello" in d[0].get_text()


@pytest.mark.parametrize("rot", TURNS)
def test_comments(rot):
    d = base(rot).doc
    annots.stamp(d, 0, Point(300, 650), "An", "ĐÃ DUYỆT", "1E8E3E", sub="An")
    annots.free_text(d, 0, Rect(320, 300, 470, 450), VN, TextStyle(size=11), "An")
    annots.markup(d, 0, "highlight", [r.quad for r in d[0].search_for("Hello")], "FFFF00", "An")
    annots.ink(d, 0, [[(80, 300), (100, 340), (130, 300)]], "008000", "An")
    annots.shape(d, 0, "arrow", [Point(80, 360), Point(180, 390)], "FF0000", "An")
    n = annots.note(d, 0, Point(500, 100), "ghi chú ế", "FFCC00", "An")
    annots.reply(d, 0, n, "trả lời ơ", "Bình")
    got = annots.on_page(d, 0)
    assert len(got) == 7
    for a in got:
        if a.type in annots.MOVABLE and not a.reply_to:
            annots.set_rect(d, 0, a.xref, a.rect + (5, 5, 5, 5))
            assert abs(annots.get(d, 0, a.xref).rect.x0 - a.rect.x0 - 5) < 2.5, a.name
    assert annots.delete(d, 0, [n]) == 2            # with its reply
    again = pymupdf.open(stream=d.tobytes(garbage=3))
    assert len(annots.on_page(again, 0)) == 5 and "ĐÃ DUYỆT" in annots.export_text(annots.every(again))


@pytest.mark.parametrize("rot", TURNS)
def test_edit_text(rot):
    d = base(rot).doc
    line = textedit.find(d, 0, Point(80, 97))
    textedit.replace(d, line, "Xin chào thế giới ơi")
    t = d[0].get_text()
    assert "thế giới" in t and "Hello" not in t and "Second" in t and d[0].rotation == rot
    r = d[0].search_for("Xin")[0]
    assert abs(r.x0 - 72) < 2


def test_pages_keep_their_bookmarks():
    d = base().doc
    d.set_toc([[1, "a", 1], [1, "b", 2], [2, "c", 3], [1, "d", 4]])
    pages.reorder(d, [3, 0, 1, 2])
    assert [(t, p) for _l, t, p in d.get_toc()] == [("a", 2), ("b", 3), ("c", 4), ("d", 1)]
    with pytest.raises(PdfError):
        pages.reorder(d, [0, 0, 1, 2])
    with pytest.raises(PdfError):
        pages.delete(d, range(4))


@pytest.mark.parametrize("rot", TURNS)
def test_layers_crop_resize(rot):
    d = base(rot).doc
    before = d[1].get_pixmap().samples
    pages.background(d, range(4), "FFF4E0")
    pages.watermark(d, range(4), "MẬT ếơ", opacity=0.3)
    pages.add_texts(d, range(4), {"bc": "Trang {n}/{total}"}, TextStyle(size=10), tag="number")
    assert "Trang 2/4" in d[1].get_text() and len(content.objects(d, 1)) == 3
    assert pages.remove_layers(d, range(4), pages.OWN_LAYERS) == 12
    assert d[1].get_pixmap().samples == before
    w, h = d[0].rect.width, d[0].rect.height
    pages.crop(d, [0], margins=(20, 30, 40, 50))
    assert abs(d[0].rect.width - w + 60) < 0.1 and abs(d[0].rect.height - h + 80) < 0.1
    pages.uncrop(d, [0])
    assert abs(d[0].rect.width - w) < 0.1
    pages.resize(d, [0], pages.PAPERS["A5"])
    assert sorted(round(x) for x in (d[0].rect.width, d[0].rect.height)) == [420, 595] and d[0].search_for("Hello")


def test_links_outline_attachments():
    d = base().doc
    outline.add_link(d, 0, Rect(50, 50, 100, 70), outline.clean_url("a@b.vn"))
    outline.add_link(d, 0, Rect(50, 80, 100, 100), to=2)
    x = outline.link_at(d[0], Point(60, 90))
    assert x["page"] == 2
    outline.change_link(d, 0, x["xref"], "https://example.com")
    assert outline.link_at(d[0], Point(60, 90))["uri"] == "https://example.com"
    outline.delete_link(d, 0, outline.link_at(d[0], Point(60, 60))["xref"])
    assert len(outline.links(d[0])) == 1
    outline.attach(d, "phụ lục.txt", b"1")
    outline.attach(d, "phụ lục.txt", b"2")
    got = outline.files(d)
    assert [f["name"] for f in got] == ["phụ lục.txt"] * 2 and outline.file_bytes(d, got[1]["key"]) == b"2"


def test_forms_every_kind_and_data():
    d = base().doc
    y, xs = 200, {}
    for k, (w, h) in forms.SIZES.items():
        f = forms.Field(0, 0, k, "f_" + k, Rect(100, y, 100 + w, y + h), choices=["Một", "Hai ế", "Ba"] if k in ("combo", "list") else [], caption="Gửi", option="A" if k == "radio" else "")
        xs[k] = forms.add(d, 0, f)
        y += h + 10
    forms.add(d, 0, forms.Field(0, 0, "radio", "f_radio", Rect(200, 200, 214, 214), option="B", checked=True))
    for k, v in (("text", "Nguyễn Văn Ấ"), ("check", True), ("combo", "Hai ế"), ("list", "Ba")):
        forms.set_value(d, 0, xs[k], v)
    v = forms.values(d)
    assert v["f_text"] == "Nguyễn Văn Ấ" and v["f_radio"] == "B" and v["f_list"] == "Ba"
    for ext in ("json", "csv", "xfdf"):
        assert forms.read_data(forms.export_data(d, ext, "x.pdf"), ext) == v, ext
    forms.reset(d)
    assert not forms.values(d)["f_text"]
    n, missing = forms.fill(d, v | {"zz": "1"})
    assert missing == ["zz"] and forms.values(d) == v
    import pypdf

    assert len(pypdf.PdfReader(io.BytesIO(d.tobytes())).get_fields()) == 7       # other software sees the same fields
    for f in forms.on_page(d, 0):
        forms.delete(d, 0, [f.xref])
    assert not forms.every(d)


def test_find_text_without_accents():
    d = base().doc
    d[0].insert_htmlbox(Rect(72, 200, 400, 260), "Tiếng Việt có dấu")
    t = textsel.read(d[0])
    assert textsel.find(t, "tieng viet", accents=False) and not textsel.find(t, "tieng viet", accents=True)
    assert textsel.find(t, r"li\w+", regex=True)


@pytest.mark.parametrize("rot", TURNS)
def test_redaction(rot):
    p = base(rot)
    d = p.doc
    d[0].insert_text((72, 300), "mail an@example.com phone 0912 345 678 id 012345678901 end")
    for _name, rx in security.PATTERNS.values():
        security.mark_found(d, 0, rx, regex=True)
    security.redact(d)
    t = d[0].get_text()
    assert "example" not in t and "345" not in t and "end" in t and "Hello" in t
    out = pymupdf.open(stream=p.final_bytes())
    assert b"example" not in b"".join(out.xref_stream(x) or b"" for x in range(1, out.xref_length()) if out.xref_is_stream(x))


def test_hidden_information():
    d = base().doc
    d.set_metadata({"author": "Tôi"})
    d.embfile_add("a", b"x")
    d[0].insert_text((72, 400), "unseen", render_mode=3)
    info = security.hidden_info(d)
    assert info["metadata"] and info["files"] == 1 and info["hidden_text"] == 6
    security.clean(d, metadata=True, files=True, hidden_text=True)
    info = security.hidden_info(d)
    assert not info["metadata"] and not info["files"] and "unseen" not in d[0].get_text() and "Hello" in d[0].get_text()


def test_encryption(tmp_path):
    p = base()
    p.security = pdf_io.Security(True, "user1", "own1", security.permission_bits(["copy"]))
    f = tmp_path / "e.pdf"
    f.write_bytes(p.final_bytes())
    q = pdf_io.load(f)
    assert q.needs_password and not q.authenticate("x") and q.authenticate("user1")
    assert not q.security.owner and q.security.allows("copy") and not q.security.allows("print")
    assert not q.unlock("user1") and q.unlock("own1") and q.security.allows("print")


def test_signatures():
    c = signatures.make_certificate("Nguyễn Văn Ấn", "a@b.vn", "", "pass")
    with pytest.raises(PdfError):
        signatures.read_certificate(c, "bad")
    p = base()
    data = p.final_bytes()
    look = text_page("Ký", TextStyle(), 180, 56).tobytes()
    s = signatures.sign(data, c, "pass", "Sig1", 0, (72, 400, 252, 456), look, "Đồng ý", "HN")
    assert s.startswith(data)
    v = signatures.verify(s)[0]
    assert v.intact and v.valid and not v.trusted and v.state == "unknown" and v.reason == "Đồng ý"
    two = signatures.verify(signatures.sign(s, c, "pass", "Sig2", 0, None))
    assert [x.state for x in two] == ["unknown", "unknown"]
    bad = bytearray(s)
    bad[bad.find(b"/MediaBox") + 12] ^= 1
    assert signatures.verify(bytes(bad))[0].state == "bad"
    p.security = pdf_io.Security(True, "u", "o")
    e = signatures.sign(p.final_bytes(), c, "pass", "Sig1", 0, None, open_password="o")
    assert signatures.verify(e, "u")[0].valid


def test_conversions(tmp_path):
    import docx
    import openpyxl
    from pptx import Presentation

    d = pymupdf.open()
    pg = d.new_page()
    pg.insert_htmlbox(Rect(60, 60, 540, 90), "<b>Báo cáo quý</b>")
    for r in range(4):
        for c, t in enumerate(("Tên", "Số") if not r else (f"Hàng {r}", str(r * 1000))):
            box = Rect(60 + c * 120, 120 + r * 24, 180 + c * 120, 144 + r * 24)
            pg.draw_rect(box)
            pg.insert_htmlbox(box + (3, 3, -3, -3), t)
    pg.insert_image((60, 300, 180, 380), stream=picture())
    data = d.tobytes()
    for ext in ("docx", "xlsx", "pptx", "txt", "html"):
        convert_out.run(data, ext, [0], tmp_path / f"o.{ext}")
    w = docx.Document(tmp_path / "o.docx")
    assert w.tables[0].cell(1, 0).text == "Hàng 1" and len(w.inline_shapes) == 1
    values = [c.value for r in openpyxl.load_workbook(tmp_path / "o.xlsx").worksheets[0] for c in r]
    assert "Hàng 2" in values and 2000 in values
    assert len(Presentation(tmp_path / "o.pptx").slides) == 1
    assert "Báo cáo quý" in (tmp_path / "o.txt").read_text("utf-8-sig") 
    page = html.unescape((tmp_path / "o.html").read_text("utf-8"))
    assert "Báo cáo quý" in page and "<title>o</title>" in page


def test_images_to_pdf_and_bad_pictures():
    with pymupdf.open(stream=convert_in.images_to_pdf([picture(), picture(w=80, h=200)], (595, 842), 20)) as d:
        assert d.page_count == 2 and d[0].rect.width > d[0].rect.height       # a wide picture turns the paper
    with pytest.raises(PdfError):
        convert_in.images_to_pdf([b"no picture"])


def test_libreoffice_engine(data_dir, has_lo):
    if not has_lo:
        pytest.skip("LibreOffice is not installed")
    with pymupdf.open(stream=convert_in.with_libreoffice(data_dir / "simple.docx")) as d:
        assert d[0].get_text().strip()


def test_damaged_files(tmp_path):
    f = tmp_path / "x.pdf"
    f.write_bytes(b"%PDF-1.7 nonsense")
    with pytest.raises(PdfError):
        pdf_io.load(f)
    good = base().doc.tobytes()
    f.write_bytes(good[: len(good) * 2 // 3])           # cut off: opened as far as it can be read, or refused
    try:
        for p in pdf_io.load(f).doc:
            p.get_pixmap(dpi=20)
    except PdfError:
        pass


def test_fonts_cover_vietnamese():
    assert fonts.families()
    p = text_page(VN, TextStyle(family="No such font"))
    assert VN in p[0].get_text().replace("\n", " ")
