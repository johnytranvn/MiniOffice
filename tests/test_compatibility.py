"""Office Compatibility Engine: detection, validation, capability, reports, loss warnings, conversion."""
from __future__ import annotations

import zipfile
from pathlib import Path

import pytest

from minioffice.office_compatibility import conversion_manager as cm
from minioffice.office_compatibility.compatibility_checker import Handling, capability_matrix, inspect
from minioffice.office_compatibility.document_importer import ImportError_, import_document
from minioffice.office_compatibility.format_detector import DocFormat, detect_format
from minioffice.office_compatibility.loss_warning import build_warning


@pytest.mark.parametrize("name,fmt", [
    ("simple.docx", DocFormat.DOCX), ("formulas.xlsx", DocFormat.XLSX), ("vba_macro.xlsm", DocFormat.XLSM),
    ("multi_slides.pptx", DocFormat.PPTX), ("multipage.pdf", DocFormat.PDF), ("sample.csv", DocFormat.CSV),
    ("notes.txt", DocFormat.TXT),
])
def test_detect_modern_formats(data_dir, name, fmt):
    det = detect_format(data_dir / name)
    assert det.valid, det.reason
    assert det.format == fmt
    assert not det.extension_mismatch


@pytest.mark.parametrize("name,fmt", [("simple.doc", DocFormat.DOC), ("formulas.xls", DocFormat.XLS),
                                      ("multi_slides.ppt", DocFormat.PPT), ("simple.rtf", DocFormat.RTF)])
def test_detect_legacy_formats(data_dir, name, fmt):
    if not (data_dir / name).exists():
        pytest.skip("legacy sample needs LibreOffice to generate")
    det = detect_format(data_dir / name)
    assert det.valid and det.format == fmt


@pytest.mark.parametrize("name", ["corrupt.docx", "truncated.xlsx", "empty.pptx", "fake.docx"])
def test_detect_invalid(data_dir, name):
    det = detect_format(data_dir / name)
    assert not det.valid
    assert det.reason


def test_content_wins_over_extension(work):
    renamed = work / "really_xlsx.docx"
    renamed.write_bytes((work / "formulas.xlsx").read_bytes())
    det = detect_format(renamed)
    assert det.format == DocFormat.XLSX and det.extension_mismatch
    imp = import_document(renamed)
    assert imp.module == "sheet"
    assert any("nội dung thực" in n for n in imp.notes)


def test_zip_bomb_rejected(tmp_path):
    bomb = tmp_path / "bomb.docx"
    with zipfile.ZipFile(bomb, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", b"\0" * (40 * 1024 * 1024))
    det = detect_format(bomb)
    assert not det.valid and "zip" in det.reason.lower()


def test_encrypted_ole_rejected(tmp_path):
    f = tmp_path / "locked.docx"
    f.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 512 + "EncryptedPackage".encode("utf-16-le") + b"\0" * 512)
    det = detect_format(f)
    assert not det.valid and det.encrypted


@pytest.mark.parametrize("name", ["corrupt.docx", "truncated.xlsx", "empty.pptx", "corrupt.pdf", "fake.docx"])
def test_import_corrupt_files_fail_cleanly(qapp, data_dir, name):
    with pytest.raises(ImportError_) as ei:
        import_document(data_dir / name)
    assert str(ei.value)


def test_capability_matrix_distinguishes_levels():
    m = capability_matrix()
    assert m[DocFormat.DOCX].read and m[DocFormat.DOCX].edit and m[DocFormat.DOCX].save
    assert m[DocFormat.DOCX].preserve == "partial"  # never claims full Office fidelity
    assert m[DocFormat.PDF].read and m[DocFormat.PDF].edit and m[DocFormat.PDF].preserve == "partial"  # editing since 1.12.0
    assert m[DocFormat.DOC].needs_libreoffice


def test_docx_report_features(data_dir):
    rep = inspect(data_dir / "complex.docx", DocFormat.DOCX)
    keys = {f.key: f for f in rep.features}
    assert keys["header_footer"].handling == Handling.PRESERVED
    assert keys["hyperlinks"].count == 1
    assert "equations" in keys and "fields" in keys and keys["sections"].count == 2
    rep = inspect(data_dir / "table.docx", DocFormat.DOCX)
    assert rep.get("tables").count == 1
    assert any("ô gộp" in n for n in rep.notes)


def test_xlsx_report_features(data_dir):
    rep = inspect(data_dir / "formulas.xlsx", DocFormat.XLSX)
    assert rep.get("formulas").count >= 10
    assert rep.get("charts").count == 1
    assert rep.get("images").count == 1
    assert rep.get("merged").count == 1
    rep = inspect(data_dir / "vba_macro.xlsm", DocFormat.XLSM)
    assert rep.get("macros").handling == Handling.PRESERVED


def test_pptx_report_features(data_dir):
    rep = inspect(data_dir / "multi_slides.pptx", DocFormat.PPTX)
    assert rep.get("slides").count == 6
    assert rep.get("transitions").count == 1
    assert rep.get("notes").count == 5


def test_loss_warning_rules(data_dir):
    rep = inspect(data_dir / "complex.docx", DocFormat.DOCX)
    # same format: preserved features are not a risk
    w = build_warning(rep, DocFormat.DOCX, DocFormat.DOCX)
    assert not any("Header" in item for item, _ in w.items)
    # plain text target: everything is listed
    w = build_warning(rep, DocFormat.DOCX, DocFormat.TXT)
    assert w.needed and any("Header" in item for item, _ in w.items)
    rep_x = inspect(data_dir / "vba_macro.xlsm", DocFormat.XLSM)
    w = build_warning(rep_x, DocFormat.XLSM, DocFormat.XLSX)
    assert w.needed and any("macro" in c.lower() for _i, c in w.items)
    w = build_warning(rep_x, DocFormat.XLSM, DocFormat.XLSM)
    assert not w.needed


def test_libreoffice_conversion_roundtrip(has_lo, work):
    if not has_lo:
        pytest.skip("LibreOffice not installed")
    out = cm.convert(work / "simple.docx", "doc")
    assert out.exists() and detect_format(out).format == DocFormat.DOC
    back = cm.convert(out, "docx", out_dir=work / "back")
    import docx

    text = "\n".join(p.text for p in docx.Document(str(back)).paragraphs)
    assert "Báo cáo công việc" in text and "Khởi động nhanh" in text


def test_missing_libreoffice_gives_guidance(monkeypatch, work):
    monkeypatch.setattr(cm, "find_libreoffice", lambda refresh=False: None)
    with pytest.raises(cm.ConversionError) as ei:
        cm.convert(work / "simple.docx", "doc")
    assert "LibreOffice" in str(ei.value)
    if (work / "simple.doc").exists():
        with pytest.raises(ImportError_):
            import_document(work / "simple.doc")


def test_import_legacy_via_libreoffice(qapp, has_lo, data_dir):
    if not has_lo:
        pytest.skip("LibreOffice not installed")
    for name, module in (("simple.doc", "writer"), ("simple.rtf", "writer"), ("formulas.xls", "sheet"),
                         ("multi_slides.ppt", "slides")):
        imp = import_document(data_dir / name)
        assert imp.module == module and imp.converted
        assert Path(imp.original_path).name == name
