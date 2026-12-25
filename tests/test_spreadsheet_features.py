"""MiniSpreadsheet functions and data tools, driven through the same controllers as the ribbon."""
from __future__ import annotations

import datetime as dt
import json
import math
from pathlib import Path

import pytest
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from PySide6.QtCore import QEvent

from minioffice.modules.sheet import filters, flash_fill, numfmt
from minioffice.modules.sheet import formula as fx
from minioffice.modules.sheet.workbook_io import new_workbook

CASES = json.loads((Path(__file__).parent / "data" / "formula_cases.json").read_text(encoding="utf-8"))
ROWS = [["Số", "Hai", "Tên", "Ngày", "Tên", "Mốc", "Điểm", "Tiền"], [5, 3, "táo", dt.datetime(2026, 1, 15), "cam", 1, "D", -1000],
        [3, 7, "cam", dt.datetime(2026, 8, 20), None, 2, "C", 300], [8, 1, "cam", None, None, 3, "B", 400],
        [2, 9, "chuối", None, None, 4, "A", 400], [5, 4, "táo", None, None, None, None, 200], [9, 6, "cam"], [1, 2, "tre"], [7, 8, "lam"]]


def fill(ws, rows, r0=1, c0=1) -> None:
    for r, row in enumerate(rows, r0):
        for c, v in enumerate(row, c0):
            if v is not None:
                ws.cell(r, c).value = v


@pytest.fixture()
def tab(qapp, no_dialogs):
    from minioffice.modules.sheet.widget import SheetTab

    t = SheetTab()
    t.doc.has_formulas = True
    yield t
    t.close_resources()
    t.close()
    t.deleteLater()
    qapp.sendPostedEvents(None, QEvent.Type.DeferredDelete)


def put(tab, rows, r0=1, c0=1) -> None:
    fill(tab.ws, rows, r0, c0)
    tab._refresh_after(True)


def grid(ws, a):
    return [[ws.cell(r, c).value for c in range(a[1], a[3] + 1)] for r in range(a[0], a[2] + 1)]


def test_functions_match_libreoffice():
    """222 formulas whose results were computed independently by LibreOffice 24."""
    doc = new_workbook()
    ws = doc.wb.active
    ws.title = "Sheet"
    fill(ws, ROWS)
    doc.wb.defined_names["Vung"] = DefinedName("Vung", attr_text="Sheet!$A$2:$A$9")
    doc.refresh_names()
    wrong = []
    for i, (f, want) in enumerate(CASES.items(), 1):
        ws.cell(i, 20).value = f
        got = doc.value(ws, i, 20)
        if isinstance(got, (dt.date, dt.time)):
            got = fx.to_serial(got)
        same = math.isclose(got, want, rel_tol=1e-6, abs_tol=1e-6) if isinstance(want, float) and not isinstance(got, (str, bool)) \
            else ("" if got is None else got) == want
        if not same:
            wrong.append((f, got, want))
    assert not wrong


def test_new_functions_are_stored_for_excel(tab):
    put(tab, [["a"], ["b"]])
    tab.commit_text(3, 1, '=TEXTJOIN("; CONCAT(",TRUE,A1:A2)&CONCAT(A1:A2)')
    assert tab.ws["A3"].value == '=_xlfn.TEXTJOIN("; CONCAT(",TRUE,A1:A2)&_xlfn.CONCAT(A1:A2)'
    assert tab.model().source_text(3, 1) == '=TEXTJOIN("; CONCAT(",TRUE,A1:A2)&CONCAT(A1:A2)'
    assert tab.doc.value(tab.ws, 3, 1) == "a; CONCAT(bab"


@pytest.mark.parametrize("value, code, text", [
    (1234.5, "#,##0.00", "1,234.50"), (-3, "0;(0)", "(3)"), (0.125, "0.0%", "12.5%"), (1234567, '#,##0,"K"', "1,235K"), (5, "000", "005"),
    (0.5, "# ?/?", "1/2"), (12345, "0.00E+00", "1.23E+04"), (0, '0;-0;"không"', "không"), (3, '0 "cái"', "3 cái")])
def test_number_formats(value, code, text):
    assert numfmt.format_number(value, code).strip() == text


def test_flash_fill_patterns():
    rule = flash_fill.infer([(["Nguyễn Văn An"], "An")])
    assert rule(["Trần Thị Bình"]) == "Bình"
    rule = flash_fill.infer([(["an", "ha noi"], "AN - ha noi")])
    assert rule(["binh", "hue"]) == "BINH - hue"
    assert flash_fill.infer([(["abc"], "zzz")]) is None


def test_filters():
    assert filters.passes(filters.by_condition(0, "contains", "ta"), "Tam", "Tam")
    assert not filters.passes(filters.by_condition(0, "greaterThan", "5"), 3, "3")
    assert filters.passes(filters.by_condition(0, "greaterThan", "5"), 30, "30")


def test_validation(tab, no_dialogs):
    tab.sel.select((1, 1, 5, 1))
    tab.ctl.data.set_validation(DataValidation(type="whole", operator="between", formula1="1", formula2="10", showErrorMessage=True))
    assert tab.commit_text(1, 1, "7") and tab.ws["A1"].value == 7
    assert not tab.commit_text(2, 1, "70") and tab.ws["A2"].value is None and no_dialogs


def test_copy_paste_modes(tab):
    put(tab, [[1, "=A1*2"], [2, "=A2*2"]])
    tab.sel.select((1, 1, 2, 2))
    tab.ctl.fmt.bold()
    tab.ctl.clip.copy()
    tab.sel.select((5, 3, 5, 3))
    tab.ctl.clip.paste()
    assert tab.ws["D5"].value == "=C5*2" and tab.ws["D5"].font.b
    tab.sel.select((10, 1, 10, 1))
    tab.ctl.clip.paste_values()
    assert tab.ws["B11"].value == 4 and not tab.ws["B11"].font.b
    tab.sel.select((15, 1, 15, 1))
    tab.ctl.clip.paste("values", transpose=True)
    assert grid(tab.ws, (15, 1, 16, 2)) == [[1, 2], [2, 4]]
    tab.sel.select((1, 1, 2, 1))
    tab.ctl.clip.cut()
    tab.sel.select((1, 6, 1, 6))
    tab.ctl.clip.paste()
    assert tab.ws["F1"].value == 1 and tab.ws["A1"].value is None and tab.ws["B1"].value == "=F1*2"
    n = tab.undo.index()
    for _ in range(n):
        tab.undo.undo()
    assert grid(tab.ws, (1, 1, 2, 2)) == [[1, "=A1*2"], [2, "=A2*2"]] and tab.ws["F1"].value is None


def test_fill(tab):
    put(tab, [[1, "Thứ 2", "=A1+1"], [3, None, None]])
    tab.ctl.clip.fill_to((1, 1, 2, 1), (1, 1, 6, 1))
    assert [tab.ws.cell(r, 1).value for r in range(1, 7)] == [1, 3, 5, 7, 9, 11]
    tab.ctl.clip.fill_to((1, 3, 1, 3), (1, 3, 4, 3))
    assert tab.ws["C4"].value == "=A4+1"
    tab.sel.select((1, 2, 3, 2))
    tab.ctl.clip.fill_down()
    assert tab.ws["B3"].value == "Thứ 2"


def test_text_to_columns_dedupe_advanced(tab):
    put(tab, [["a,1"], ["b,2"], ["a,1"]])
    assert tab.ctl.data.split_column(1, 1, 3, ",")
    assert grid(tab.ws, (1, 1, 3, 2)) == [["a", 1], ["b", 2], ["a", 1]]
    assert tab.ctl.data.dedupe((1, 1, 3, 2), [1, 2], False) == 1
    assert tab.ws["A3"].value is None
    tab.add_sheet()
    put(tab, ROWS)
    put(tab, [["Số", "Tên"], [">4", "cam"]], 1, 11)
    assert tab.ctl.data.run_advanced((1, 1, 9, 3), (1, 11, 2, 12), (12, 1)) == 2
    assert [r[0] for r in grid(tab.ws, (13, 1, 14, 3))] == [8, 9]


def test_subtotal_consolidate_pivot_outline(tab):
    put(tab, [["Vùng", "Tiền"], ["A", 1], ["A", 2], ["B", 5]])
    first = tab.ws
    sheet = tab.ctl.ins.make_pivot((1, 1, 4, 2), [0], None, 1, "sum")
    cells = [c.value for r in sheet.iter_rows() for c in r]
    assert 3 in cells and 5 in cells and 8 in cells
    tab.show_sheet(first)
    tab.ctl.data.run_subtotal((1, 1, 4, 2), 1, "sum", [2])
    values = [tab.doc.value(tab.ws, r, 2) for r in range(2, 8)]
    assert 3 in values and 8 in values and tab.ws.row_dimensions[2].outlineLevel
    tab.sel.select((2, 1, 3, 1))
    tab.ctl.data.hide_detail()
    assert tab.view.isRowHidden(1)
    tab.sel.select((1, 1, 5, 1))
    tab.ctl.data.show_detail()
    assert not tab.view.isRowHidden(1)


def test_names_and_dependents(tab):
    put(tab, [["Giá", "SL"], [10, 2], [20, 3]])
    assert tab.ctl.fml.create_names((1, 1, 3, 2), "top") == 2
    tab.commit_text(5, 1, "=SUMPRODUCT(Giá,SL)")
    assert tab.doc.value(tab.ws, 5, 1) == 80
    tab.sel.select((5, 1, 5, 1))
    tab.ctl.fml.trace_precedents()
    assert tab.arrows
    tab.grab()
    tab.commit_text(2, 1, "100")
    assert tab.doc.value(tab.ws, 5, 1) == 260
    tab.ctl.fml.set_manual()
    tab.commit_text(2, 1, "0")
    assert tab.doc.value(tab.ws, 5, 1) == 260
    tab.ctl.fml.calculate_now()
    assert tab.doc.value(tab.ws, 5, 1) == 60


def test_import_text(tab, tmp_path):
    p = tmp_path / "d.txt"
    p.write_text("Tên;Tuổi\nĐức;30\nHà;25\n", encoding="utf-8")
    ws = tab.ctl.data.load_text(p)
    assert grid(ws, (1, 1, 3, 2)) == [["Tên", "Tuổi"], ["Đức", 30], ["Hà", 25]]


def test_track_and_compare(tab):
    put(tab, [["x", 1]])
    tab.ctl.review.track(True)
    tab.commit_text(1, 2, "9")
    assert tab.ctl.review.changed_cells()
    tab.sel.select((1, 2, 1, 2))
    tab.ctl.review.reject()
    assert tab.ws["B1"].value == 1
    other = new_workbook()
    fill(other.wb.active, [["x", 2]])
    other.wb.active.title = tab.ws.title
    assert [d[1] for d in tab.ctl.review.differences(other)] == ["B1"]


def test_page_setup_and_layout(tab):
    put(tab, [[r * c for c in range(1, 25)] for r in range(1, 150)])
    n = len(tab.pages().pages)
    assert n > 4
    tab.ctl.page.orientation("landscape")
    tab.ctl.page.fit(1, None)
    assert tab.ws.page_setup.orientation == "landscape" and 1 <= len(tab.pages().pages) < n
    tab.sel.select((1, 1, 10, 3))
    tab.ctl.page.set_area()
    assert len(tab.pages().pages) == 1
    tab.ctl.page.set_titles("1:1", None)
    assert tab.ws.print_title_rows.replace("$", "") == "1:1"


def test_ods_round_trip(tab, tmp_path, has_lo):
    if not has_lo:
        pytest.skip("LibreOffice not installed")
    from minioffice.office_compatibility import document_exporter as dx
    from minioffice.office_compatibility.document_importer import import_document
    from minioffice.office_compatibility.format_detector import DocFormat

    put(tab, [["Đơn giá", 5], ["Gấp đôi", "=B1*2"]])
    out = tmp_path / "bảng.ods"
    dx.export("sheet", tab.payload(), out, DocFormat.ODS)
    back = import_document(out)
    assert back.source_format == DocFormat.ODS and back.module == "sheet"
    assert back.payload.wb.active["B2"].value == "=B1*2"


def test_large_sheet_stays_quick(tab):
    import time

    rows = [[r, r * 2, f"=A{r}+B{r}"] for r in range(1, 20_001)]
    put(tab, rows)
    tab.resize(1200, 700)
    tab.show()
    t0 = time.perf_counter()
    tab.commit_text(10, 1, "1000")
    tab.view.viewport().grab()
    assert tab.doc.value(tab.ws, 10, 3) == 1020
    assert time.perf_counter() - t0 < 3
    assert len(tab.view.children()) < 60  # cells are painted, not widgets


def test_ai_text_goes_to_cells(tab):
    put(tab, [["a", 1], ["b", 2]])
    tab.sel.select((1, 1, 2, 2))
    assert "a,1" in tab.ai_context_text()
    tab.sel.select((5, 1, 5, 1))
    assert tab.ai_insert_text("x\t1\ny\t2") and tab.ws["B6"].value == 2
    tab.sel.select((8, 1, 8, 1))
    assert tab.ai_insert_text("=SUM(B1:B2)") and tab.formula.text() == "=SUM(B1:B2)"
    tab.commit_formula(0, 0)
    assert tab.doc.value(tab.ws, 8, 1) == 3


def test_subtotal_ignores_filtered_rows(tab):
    put(tab, [["Tên", "Số"], ["a", 1], ["b", 2], ["a", 4]])
    tab.commit_text(6, 2, "=SUBTOTAL(9,B2:B4)")
    tab.sel.select((1, 1, 1, 1))
    tab.commands.action("data.filter").trigger()
    ref = tab.ws.auto_filter.ref
    tab.ctl.data.set_filter(ref, None, 1, filters.by_values(0, {"a"}))
    assert tab.doc.value(tab.ws, 6, 2) == 5
    tab.ctl.data.clear_filter()
    assert tab.doc.value(tab.ws, 6, 2) == 7


def test_cut_to_other_sheet_keeps_references(tab):
    put(tab, [[1, 2, "=A1+B1"], ["=C1*2"]])
    first = tab.ws
    tab.sel.select((1, 2, 1, 3))
    tab.ctl.clip.cut()
    tab.add_sheet()
    tab.sel.select((3, 1, 3, 1))
    tab.ctl.clip.paste()
    assert tab.ws["B3"].value.replace("'", "") == f"={first.title}!A1+A3"
    assert first["A2"].value.replace("'", "") == f"={tab.ws.title}!B3*2" and tab.doc.value(first, 2, 1) == 6


def test_columns_widen_for_numbers(tab):
    """Numbers never end up as #### in a column of default width; undo gives the old width back."""
    def width(c):
        return tab.metrics().col_width(c)

    base = width(2)
    tab.commit_text(1, 2, "1234567890")
    assert width(2) > base
    tab.undo.undo()
    assert width(2) == base and tab.ws.cell(1, 2).value is None
    tab.undo.redo()
    assert width(2) > base

    tab.commit_text(1, 3, "123456")
    assert width(3) == base
    tab.sel.select((1, 3, 1, 3))
    tab.ctl.fmt.number_format("#,##0.00 [$VND]")
    assert width(3) > base

    tab.sel.select((1, 4, 1, 4))
    tab.ctl.cells.set_col_width(5)          # a size set by hand is kept
    hand = width(4)
    tab.commit_text(1, 4, "1234567890")
    assert width(4) == hand
    tab.commit_text(1, 5, "Một dòng chữ rất dài không làm cột rộng ra")
    assert width(5) == base


def test_column_settings_keep_the_width(tab):
    base = tab.metrics().col_width(6)
    tab.sel.select((1, 6, 1_048_576, 6))
    tab.ctl.fmt.bold()
    assert tab.metrics().col_width(6) == base
    tab.sel.select((1, 7, 1, 7))
    tab.ctl.cells.hide_cols()
    assert tab.metrics().col_width(7) == 0
    tab.ctl.cells.unhide_cols()
    assert tab.metrics().col_width(7) == base


def test_table_titles_fit_beside_filter_buttons(tab):
    put(tab, [["Doanh thu năm", "B"], [1, 2]])
    base = tab.metrics().col_width(1)
    tab.ctl.ins.make_table((1, 1, 2, 2))
    assert tab.metrics().col_width(1) > base and tab.metrics().col_width(2) == base
    tab.undo.undo()
    assert tab.metrics().col_width(1) == base
