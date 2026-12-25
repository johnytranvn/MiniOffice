"""MiniSpreadsheet: formula engine, XLSX/XLSM/XLS/CSV round trips, structural edits."""
from __future__ import annotations

import datetime as dt
import time
import zipfile

import openpyxl
import pytest

from minioffice.modules.sheet import formula as fx
from minioffice.modules.sheet import workbook_io as wio
from minioffice.office_compatibility.format_detector import DocFormat


# --------------------------------------------------------------- engine
def make_eval(cells):
    return fx.Evaluator(lambda s, r, c: cells.get((s, r, c)), lambda s: (10, 5), lambda s: s in ("S", "Other"))


@pytest.mark.parametrize("formula,expected", [
    ("=1+2*3", 7), ("=(1+2)*3", 9), ("=-2^2", 4), ("=10%", 0.1), ("=SUM(A1:A3)", 6), ("=AVERAGE(A1:A3)", 2),
    ("=COUNT(A1:B3)", 3), ("=COUNTA(A1:B3)", 5), ("=MIN(A1:A3)", 1), ("=MAX(A1:A3)", 3),
    ('=IF(A1>0,"dương","âm")', "dương"), ('=IF(A1>5,"x")', False), ('="a"&B1&A1', "aa1"),
    ("=Other!A1*2", 20), ("=ROUND(2.345,2)", 2.35), ("=ROUNDDOWN(2.349,2)", 2.34), ("=ABS(-4)", 4),
    ('=SUMIF(A1:A3,">1")', 5), ('=COUNTIF(B1:B3,"a*")', 1), ("=AND(A1=1,A2=2)", True), ("=OR(A1=5,A2=5)", False),
    ("=A1/0", fx.DIV0), ('=IFERROR(A1/0,"lỗi")', "lỗi"), ("=X!A1", fx.REF), ("=MOD(7,3)", 1), ("=LEN(B2)", 1),
    ('=UPPER("abc")', "ABC"), ("=A1+B1", fx.VALUE), ("=SQRT(16)", 4), ("=1=1", True),
])
def test_formula_engine(formula, expected):
    cells = {("S", 1, 1): 1, ("S", 2, 1): 2, ("S", 3, 1): 3, ("S", 1, 2): "a", ("S", 2, 2): "b", ("Other", 1, 1): 10}
    assert make_eval(cells).evaluate(formula, "S") == expected


def test_unsupported_function_raises():
    with pytest.raises(fx.Unsupported):
        make_eval({}).evaluate("=AGGREGATE(1,A1:B2,2,FALSE)", "S")


def test_adjust_formula_refs():
    assert fx.adjust_formula("=SUM(A1:A10)+B5", "S", "S", "row", 3, 2) == "=SUM(A1:A12)+B7"
    assert fx.adjust_formula("=SUM(A1:A10)+B5", "S", "S", "row", 3, -3) == "=SUM(A1:A7)+#REF!"
    assert fx.adjust_formula("=$B$2+C3", "S", "S", "col", 2, 1) == "=$C$2+D3"
    assert fx.adjust_formula("=Other!A5+A5", "S", "Other", "row", 1, 1) == "=Other!A6+A5"
    assert fx.rename_sheet_in_formula("=Old!A1", "Old", "Mới 1") == "='Mới 1'!A1"


@pytest.mark.parametrize("text,value", [("12", 12), ("1.5", 1.5), ("1,5", 1.5), ("50%", 0.5), ("TRUE", True),
                                        ("007", "007"), ("'123", "123"), ("=A1", "=A1"), ("abc", "abc"),
                                        ("2024-01-31", dt.datetime(2024, 1, 31))])
def test_parse_input(text, value):
    assert wio.parse_input(text) == value


# ------------------------------------------------------------ documents
def test_load_multi_sheet(data_dir):
    doc = wio.load(data_dir / "multi_sheet.xlsx", DocFormat.XLSX)
    assert doc.wb.sheetnames == ["Sheet A", "Sheet B", "Sheet C", "Sheet D"]
    ws = doc.wb["Sheet C"]
    assert ws.max_row == 20 and doc.value(ws, 20, 2) == 60


def test_formulas_compute_and_stay_formulas(data_dir, tmp_path):
    doc = wio.load(data_dir / "formulas.xlsx", DocFormat.XLSX)
    ws = doc.wb["Doanh thu"]
    assert doc.value(ws, 9, 2) == 860 and doc.value(ws, 9, 4) == 305
    assert doc.value(ws, 10, 2) == pytest.approx(860 / 6)
    assert doc.value(ws, 13, 2) == 6 and doc.value(ws, 14, 2) == "Tốt"
    assert doc.value(doc.wb["Tham chiếu"], 1, 2) == 610
    assert doc.value(doc.wb["Tham chiếu"], 2, 2) == "Tổng: 860"
    # edit an input and recompute
    doc.set_value(ws, 2, 2, 1120)
    assert doc.value(ws, 9, 2) == 1860
    out = tmp_path / "f.xlsx"
    wio.save(doc, out, DocFormat.XLSX)
    wb = openpyxl.load_workbook(out)
    assert wb["Doanh thu"]["B9"].value == "=SUM(B2:B7)"  # formula, not value
    assert wb["Tham chiếu"]["B1"].value == "='Doanh thu'!D9*2"
    assert wb["Tham chiếu"]["B3"].value == "00123"
    assert wb["Doanh thu"]["A1"].font.b and wb["Doanh thu"]["B1"].fill.fgColor.rgb.endswith("FFFF00")
    assert "F1:H1" in {str(r) for r in wb["Doanh thu"].merged_cells.ranges}
    assert len(wb["Doanh thu"]._charts) == 1  # chart kept
    assert len(wb["Ghi chú"]._images) == 1  # image kept


def test_cached_values_for_unsupported_functions(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = 5
    ws["B1"] = "=AGGREGATE(5,A1:A1,1,FALSE)"
    p = tmp_path / "c.xlsx"
    wb.save(p)
    # inject a cached value like Excel would
    import re
    import shutil

    src = tmp_path / "c2.xlsx"
    with zipfile.ZipFile(p) as zin, zipfile.ZipFile(src, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                data = re.sub(rb"(<f>AGGREGATE[^<]*</f>)<v>\s*</v>|(<f>AGGREGATE[^<]*</f>)(<v/>)?",
                              lambda m: (m.group(1) or m.group(2)) + b"<v>5</v>", data)
            zout.writestr(item, data)
    shutil.move(src, p)
    doc = wio.load(p, DocFormat.XLSX)
    assert doc.value(doc.wb.active, 1, 2) == 5
    assert ("Sheet", 1, 2) in doc.unsupported_cells


def test_insert_delete_rows_cols_adjust_formulas(data_dir):
    doc = wio.load(data_dir / "formulas.xlsx", DocFormat.XLSX)
    ws = doc.wb["Doanh thu"]
    doc.insert_rows(ws, 3, 2)
    assert ws["B11"].value == "=SUM(B2:B9)"
    assert doc.wb["Tham chiếu"]["B1"].value == "='Doanh thu'!D11*2"
    assert doc.value(ws, 11, 2) == 860
    doc.delete_rows(ws, 3, 2)
    assert ws["B9"].value == "=SUM(B2:B7)" and doc.value(ws, 9, 2) == 860
    doc.insert_cols(ws, 1, 1)
    assert ws["C9"].value == "=SUM(C2:C7)" and doc.value(ws, 9, 3) == 860
    assert "G1:I1" in {str(r) for r in ws.merged_cells.ranges}


def test_sort_moves_rows_and_formulas(data_dir):
    doc = wio.load(data_dir / "formulas.xlsx", DocFormat.XLSX)
    ws = doc.wb["Doanh thu"]
    doc.sort_rows(ws, 2, 7, 1, 4, 2, descending=True)
    assert [doc.value(ws, r, 2) for r in range(2, 8)] == [200, 170, 150, 130, 120, 90]
    assert [doc.value(ws, r, 4) for r in range(2, 8)] == [80, 70, 60, 35, 40, 20]
    assert ws["D2"].value == "=B2-C2"
    assert doc.value(ws, 9, 2) == 860


def test_merge_rename_add_remove_sheet(data_dir):
    doc = wio.load(data_dir / "formulas.xlsx", DocFormat.XLSX)
    ws = doc.wb["Doanh thu"]
    doc.merge(ws, 20, 1, 21, 3)
    assert "A20:C21" in {str(r) for r in ws.merged_cells.ranges}
    assert doc.unmerge_at(ws, 21, 2)
    doc.rename_sheet(ws, "Thu chi")
    assert doc.wb["Tham chiếu"]["B1"].value == "='Thu chi'!D9*2"
    assert doc.value(doc.wb["Tham chiếu"], 1, 2) == 610
    assert wio.SheetDocument.validate_sheet_name("a/b", []) is not None
    assert wio.SheetDocument.validate_sheet_name("Thu chi", ["Thu chi"]) is not None
    new = doc.add_sheet()
    assert new.title in doc.wb.sheetnames
    doc.remove_sheet(new)
    assert new.title not in doc.wb.sheetnames


def test_xlsm_keeps_vba_byte_for_byte(data_dir, tmp_path):
    original_vba = zipfile.ZipFile(data_dir / "vba_macro.xlsm").read("xl/vbaProject.bin")
    doc = wio.load(data_dir / "vba_macro.xlsm", DocFormat.XLSM)
    assert doc.has_vba
    ws = doc.wb["Macro"]
    assert doc.value(ws, 3, 1) == 50
    doc.set_value(ws, 2, 1, 7)
    out = tmp_path / "m.xlsm"
    wio.save(doc, out, DocFormat.XLSM)
    with zipfile.ZipFile(out) as z:
        assert z.read("xl/vbaProject.bin") == original_vba
        ct = z.read("[Content_Types].xml").decode()
        assert "macroEnabled" in ct
    assert openpyxl.load_workbook(out)["Macro"]["A3"].value == "=A2*10"
    # Saving as XLSX drops the macro (and says so)
    out2 = tmp_path / "m.xlsx"
    warnings = wio.save(doc, out2, DocFormat.XLSX)
    assert any("VBA" in w for w in warnings)
    assert "xl/vbaProject.bin" not in zipfile.ZipFile(out2).namelist()
    assert doc.has_vba  # the open document still has it


def test_csv_roundtrip(data_dir, tmp_path):
    doc = wio.load(data_dir / "sample.csv", DocFormat.CSV)
    ws = doc.wb.active
    assert doc.csv_delimiter == ";"
    assert ws["A2"].value == "007" and ws["C2"].value == 10 and ws["D2"].value == 5.5
    ws["E1"] = "Thành tiền"
    ws["E2"] = "=C2*D2"
    out = tmp_path / "o.csv"
    wio.save(doc, out, DocFormat.CSV)
    text = out.read_text(encoding="utf-8-sig")
    assert text.splitlines()[1] == "007;Bút bi;10;5.5;55"


def test_xls_without_libreoffice_reads_values(data_dir, monkeypatch):
    if not (data_dir / "formulas.xls").exists():
        pytest.skip("XLS sample needs LibreOffice")
    doc = wio.load(data_dir / "formulas.xls", DocFormat.XLS)
    assert doc.values_only_source
    ws = doc.wb["Doanh thu"]
    assert ws["B2"].value == 120 and ws["B9"].value == 860  # cached results


def test_xls_with_libreoffice_keeps_formulas(qapp, has_lo, data_dir, tmp_path):
    if not has_lo:
        pytest.skip("LibreOffice not installed")
    from minioffice.office_compatibility import document_exporter as dx
    from minioffice.office_compatibility.document_importer import import_document

    imp = import_document(data_dir / "formulas.xls")
    ws = imp.payload.wb["Doanh thu"]
    assert ws["B9"].value == "=SUM(B2:B7)"
    out = tmp_path / "back.xls"
    dx.export("sheet", imp.payload, out, DocFormat.XLS)
    back = import_document(out)
    assert back.payload.value(back.payload.wb["Doanh thu"], 9, 2) == 860


def test_chart_creation_saved(data_dir, tmp_path):
    from minioffice.modules.sheet.chart import add_openpyxl_chart, spec_from_openpyxl, spec_from_range

    doc = wio.load(data_dir / "multi_sheet.xlsx", DocFormat.XLSX)
    ws = doc.wb["Sheet A"]
    add_openpyxl_chart(ws, 1, 1, 10, 3, "line", "Thử", header_row=False, category_col=True)
    out = tmp_path / "ch.xlsx"
    wio.save(doc, out, DocFormat.XLSX)
    assert any(n.startswith("xl/charts/chart") for n in zipfile.ZipFile(out).namelist())
    spec = spec_from_range(doc, ws, 1, 1, 10, 3, "bar", "x", False, True)
    assert len(spec.series) == 2 and spec.series[0][1][:3] == [1, 2, 3]
    doc2 = wio.load(data_dir / "formulas.xlsx", DocFormat.XLSX)
    ws2 = doc2.wb["Doanh thu"]
    spec2 = spec_from_openpyxl(doc2, ws2, ws2._charts[0])
    assert spec2.series[0][1] == [120, 150, 90, 200, 170, 130]


def test_sheet_model_roles(qapp, data_dir):
    from PySide6.QtCore import Qt
    from PySide6.QtGui import QUndoStack

    from minioffice.modules.sheet.model import SheetModel, format_value

    doc = wio.load(data_dir / "formulas.xlsx", DocFormat.XLSX)
    ws = doc.wb["Doanh thu"]
    undo = QUndoStack()
    m = SheetModel(doc, ws, undo)
    assert m.data(m.index(8, 1)) == "860"
    assert m.data(m.index(8, 1), Qt.ItemDataRole.EditRole) == "=SUM(B2:B7)"
    assert m.data(m.index(0, 0), Qt.ItemDataRole.FontRole).bold()
    assert m.setData(m.index(1, 1), "1120")
    assert m.data(m.index(8, 1)) == "1860"
    undo.undo()
    assert m.data(m.index(8, 1)) == "860"
    undo.redo()
    assert m.data(m.index(8, 1)) == "1860"
    assert format_value(1234.5, "#,##0.00") == "1,234.50"
    assert format_value(0.256, "0.0%") == "25.6%"
    assert format_value(dt.datetime(2024, 3, 5), "dd/mm/yyyy") == "05/03/2024"


@pytest.mark.slow
def test_large_xlsx_performance(large_files, tmp_path):
    t0 = time.perf_counter()
    doc = wio.load(large_files / "large.xlsx", DocFormat.XLSX)
    load_s = time.perf_counter() - t0
    ws = doc.wb["Data"]
    assert ws.max_row == 50_001
    t0 = time.perf_counter()
    assert doc.value(ws, 50_001, 10) == 50_001 + 50_001 * 1.5
    calc_ms = (time.perf_counter() - t0) * 1000
    t0 = time.perf_counter()
    wio.save(doc, tmp_path / "big.xlsx", DocFormat.XLSX)
    save_s = time.perf_counter() - t0
    print(f"\nlarge.xlsx (50k rows x 10 cols, 50k formulas): load {load_s:.1f}s, save {save_s:.1f}s, eval {calc_ms:.1f}ms")
    assert load_s < 60 and save_s < 60
