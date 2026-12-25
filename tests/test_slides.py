"""MiniSlides: PPTX read -> edit -> save -> reopen, rendering, PDF export, PPT via LibreOffice."""
from __future__ import annotations

import zipfile

import pytest
from pptx import Presentation

from minioffice.modules.slides import pptx_io
from minioffice.office_compatibility.format_detector import DocFormat


def texts(path):
    prs = Presentation(str(path))
    return [[sh.text_frame.text for sh in s.shapes if sh.has_text_frame] for s in prs.slides]


def test_read_multi_slides(data_dir):
    doc = pptx_io.load(data_dir / "multi_slides.pptx")
    assert len(doc) == 6
    assert doc.shape_text(doc.title_shape(doc.slides[0])) == "MiniSlides - Kiểm thử"
    body = doc.shape_text(doc.body_shape(doc.slides[1]))
    assert body == "Ý chính 2.1\n\tÝ phụ 2.1.a\nÝ chính 2.2"
    assert doc.notes_text(doc.slides[3]) == "Ghi chú cho slide 4"


def test_images_pptx(data_dir):
    doc = pptx_io.load(data_dir / "images.pptx")
    pics = [sh for s in doc.slides for sh in s.shapes if sh.shape_type == 13]
    assert len(pics) == 2


def test_edit_structure_save_reopen(data_dir, tmp_path):
    doc = pptx_io.load(data_dir / "multi_slides.pptx")
    doc.set_shape_text(doc.title_shape(doc.slides[1]), "Tiêu đề đã sửa")
    s = doc.add_slide(1)
    doc.set_shape_text(doc.title_shape(s), "Slide mới")
    doc.set_shape_text(doc.body_shape(s), "Một\n\tHai")
    doc.move_slide(len(doc) - 1, 0)
    doc.delete_slide(3)
    dup = doc.duplicate_slide(1)
    assert dup is not None
    doc.add_shape(doc.slides[0], "oval", "Elip")
    doc.add_textbox(doc.slides[0], "Hộp chữ")
    out = tmp_path / "o.pptx"
    pptx_io.save(doc, out, DocFormat.PPTX)
    t = texts(out)
    assert len(t) == 7
    assert t[0][0] == "Slide mới" and "Elip" in t[0] and "Hộp chữ" in t[0]
    assert t[1][0] == "MiniSlides - Kiểm thử" and t[2][0] == "MiniSlides - Kiểm thử"  # duplicated
    assert t[3][0] == "Tiêu đề đã sửa" and t[4][0] == "Slide số 4"  # 'Slide số 3' deleted
    with zipfile.ZipFile(out) as z:
        names = [n for n in z.namelist() if n.startswith("ppt/slides/slide")]
        assert len(names) == len(set(names)) == 7
    prs = Presentation(str(out))
    body = [sh for sh in prs.slides[0].placeholders if sh.placeholder_format.idx == 1][0]
    assert [p.level for p in body.text_frame.paragraphs] == [0, 1]


def test_set_text_keeps_run_formatting(data_dir, tmp_path):
    doc = pptx_io.load(data_dir / "multi_slides.pptx")
    body = doc.body_shape(doc.slides[1])
    doc.set_shape_text(body, "Ý chính 2.1\n\tÝ phụ 2.1.a\nÝ chính đã đổi")
    out = tmp_path / "f.pptx"
    pptx_io.save(doc, out, DocFormat.PPTX)
    p = Presentation(str(out)).slides[1].placeholders[1].text_frame.paragraphs[2]
    assert p.runs[0].text == "Ý chính đã đổi"
    assert p.runs[0].font.bold and p.runs[0].font.size.pt == 28 and str(p.runs[0].font.color.rgb) == "C00000"


def test_unsupported_parts_preserved(data_dir, tmp_path):
    doc = pptx_io.load(data_dir / "multi_slides.pptx")
    doc.set_shape_text(doc.title_shape(doc.slides[2]), "Đổi tiêu đề slide có transition")
    out = tmp_path / "p.pptx"
    pptx_io.save(doc, out, DocFormat.PPTX)
    with zipfile.ZipFile(out) as z:
        slide3 = z.read("ppt/slides/slide3.xml").decode()
        assert "<p:transition" in slide3 and "<p:fade/>" in slide3
        assert len([n for n in z.namelist() if n.startswith("ppt/notesSlides/notesSlide")]) >= 5 * 2 // 2


def test_render_and_builtin_pdf(qapp, data_dir, tmp_path):
    import pymupdf

    from minioffice.modules.slides.render import RenderOptions, SlideRenderer
    from minioffice.modules.slides.widget import export_pdf_builtin

    doc = pptx_io.load(data_dir / "images.pptx")
    r = SlideRenderer(doc.prs)
    img = r.render_image(doc.slides[0], 640, RenderOptions(edit_mode=False))
    assert img.width() == 640 and img.height() == 480
    colors = {img.pixelColor(x, y).name() for x in range(0, 640, 16) for y in range(0, 480, 16)}
    assert "#ffa500" in colors  # the orange picture is drawn
    out = tmp_path / "s.pdf"
    export_pdf_builtin(doc, r, out)
    pdf = pymupdf.open(out)
    assert pdf.page_count == 2
    assert "Slide có hình ảnh" in pdf[0].get_text()


def test_new_presentation_is_16_9(tmp_path):
    doc = pptx_io.new_presentation()
    w, h = doc.size
    assert round(w / h, 2) == 1.78 and len(doc) == 1
    out = tmp_path / "n.pptx"
    pptx_io.save(doc, out, DocFormat.PPTX)
    assert len(Presentation(str(out)).slides) == 1


def test_ai_outline_to_slides():
    from minioffice.modules.ai.prompts import parse_slide_outline

    outline = parse_slide_outline("# Mở đầu\n- Ý 1\n- Ý 2\n\n# Kết luận\n* Tóm tắt")
    assert outline == [("Mở đầu", ["Ý 1", "Ý 2"]), ("Kết luận", ["Tóm tắt"])]
    doc = pptx_io.new_presentation()
    assert doc.add_outline(outline) == 2 and len(doc) == 3


def test_ppt_via_libreoffice(qapp, has_lo, data_dir, tmp_path):
    if not has_lo:
        pytest.skip("LibreOffice not installed")
    from minioffice.office_compatibility import document_exporter as dx
    from minioffice.office_compatibility.document_importer import import_document

    imp = import_document(data_dir / "multi_slides.ppt")
    assert len(imp.payload) == 6
    out = tmp_path / "re.ppt"
    dx.export("slides", imp.payload, out, DocFormat.PPT)
    assert len(import_document(out).payload) == 6
