"""Tables, summaries, pictures, shapes, charts, links and symbols."""
from __future__ import annotations

import re
from collections import OrderedDict
from pathlib import Path
from typing import Any

from openpyxl.utils.cell import get_column_letter, range_boundaries
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.table import Table, TableStyleInfo
from PySide6.QtCore import QBuffer, QIODevice, QUrl
from PySide6.QtGui import QDesktopServices, QImage
from PySide6.QtWidgets import QApplication, QFileDialog

from minioffice.i18n import tr
from minioffice.modules.sheet import objects as ob
from minioffice.modules.sheet.controllers.base import Controller
from minioffice.modules.sheet.model import format_value, with_font
from minioffice.modules.sheet.workspace.fit import col_need
from minioffice.modules.sheet.workspace.selection import Area, area_text

AGGREGATES = {"sum": tr("Tổng"), "count": tr("Đếm"), "average": tr("Trung bình"), "max": tr("Lớn nhất"), "min": tr("Nhỏ nhất")}
SAFE_SCHEMES = ("http", "https", "mailto", "file")


def aggregate(values: list[Any], how: str) -> Any:
    if how == "count":
        return sum(1 for v in values if v not in (None, ""))
    nums = [v for v in values if isinstance(v, (int, float)) and not isinstance(v, bool)]
    if not nums:
        return None
    return {"sum": sum, "average": lambda x: sum(x) / len(x), "max": max, "min": min}[how](nums)


class InsertController(Controller):
    # ---------------------------------------------------------- tables
    def table(self) -> None:
        if not self.tab.may_change():
            return
        cur = self.model.table_at(*self.sel.current())
        if cur is not None:
            self.say(tr("Ô đang chọn đã nằm trong bảng {v}", v=cur.name))
            self.tab.show_properties("table")
            return
        from minioffice.modules.sheet.dialogs.insert_dialogs import TableDialog

        a = self.sel.data_area()
        dlg = TableDialog(area_text(a), self._looks_like_header(a), self.tab)
        if self.tab.run(dlg):
            from minioffice.modules.sheet import formula as fx

            area = fx.parse_area(dlg.range_text().replace("$", ""), self.ws.max_row, self.ws.max_column)
            if area:
                self.make_table(area, dlg.header(), dlg.style_name())

    def _looks_like_header(self, a: Area) -> bool:
        first = [self.doc.value(self.ws, a[0], c) for c in range(a[1], a[3] + 1)]
        return a[2] > a[0] and all(isinstance(v, str) and v.strip() for v in first)

    def _fit_headers(self, r: int, c1: int, c2: int) -> None:
        """Columns of default width grow so that the filter buttons do not cover the titles."""
        m, base = ob.Metrics(self.ws), ob.default_col_px(self.ws)
        for c in range(c1, min(c2, c1 + 200) + 1):
            letter = get_column_letter(c)
            now = m.col_width(c)
            need = min(col_need(self.tab.model(), c, range(r, r + 1)) + 22, 260)
            if need > now and now and (now == base or letter in self.tab.model().auto_cols):
                self.ws.column_dimensions[letter].width = ob.px_to_width(need)
                self.tab.model().auto_cols.add(letter)

    def make_table(self, a: Area, header: bool = True, style: str = "TableStyleMedium2") -> Any | None:
        for t in self.ws.tables.values():
            c1, r1, c2, r2 = range_boundaries(t.ref)
            if r1 <= a[2] and r2 >= a[0] and c1 <= a[3] and c2 >= a[1]:
                self.tab.info(tr("Vùng này chồng lên bảng {v}.", v=t.name))
                return None
        if any(m.min_row <= a[2] and m.max_row >= a[0] and m.min_col <= a[3] and m.max_col >= a[1] for m in self.ws.merged_cells.ranges):
            self.tab.info(tr("Bảng không được chứa ô gộp. Hãy bỏ gộp trước."))
            return None
        used = {t.name.lower() for w in self.doc.wb.worksheets for t in w.tables.values()} | {n.lower() for n in self.doc.wb.defined_names}
        i = 1
        while f"table{i}" in used:
            i += 1
        with self.tab.change(tr("Tạo bảng"), whole=not header):
            r1, c1, r2, c2 = a
            if not header:  # a header row is added above the data
                self.doc.insert_rows(self.ws, r1, 1)
                r2 += 1
            elif r1 == r2:
                r2 += 1
            names: set[str] = set()
            for c in range(c1, c2 + 1):
                cell = self.ws.cell(r1, c)
                v = format_value(self.doc.value(self.ws, r1, c), cell.number_format).strip()
                base = v or tr("Cột {n}", n=c - c1 + 1)
                name, k = base, 2
                while name.lower() in names:
                    name, k = f"{base}{k}", k + 1
                names.add(name.lower())
                if cell.value != name:
                    cell.value = name
            t = Table(displayName=f"Table{i}", name=f"Table{i}", ref=f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}")
            t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True, showColumnStripes=False, showFirstColumn=False, showLastColumn=False)
            t.id = max((x.id for w in self.doc.wb.worksheets for x in w.tables.values()), default=0) + 1
            t._initialise_columns()
            for col, c in zip(t.tableColumns, range(c1, c2 + 1)):
                col.name = str(self.ws.cell(r1, c).value)
            self.ws.add_table(t)
            self._fit_headers(r1, c1, c2)
        self.sel.select((r1, c1, r2, c2), (r1, c1), scroll=False)
        return t

    def table_option(self, what: str, value: Any) -> None:
        """Change the table at the active cell: style, header, total, rows, columns, first, last, name, range."""
        t = self.model.table_at(*self.sel.current())
        if t is None or not self.tab.may_change():
            return
        c1, r1, c2, r2 = range_boundaries(t.ref)
        L = get_column_letter
        name = t.name
        with self.tab.change(tr("Thuộc tính bảng")):
            t = self.ws.tables[name]
            info = t.tableStyleInfo or TableStyleInfo(name=None)
            if what == "style":
                info.name = value
            elif what in ("rows", "columns", "first", "last"):
                setattr(info, {"rows": "showRowStripes", "columns": "showColumnStripes", "first": "showFirstColumn", "last": "showLastColumn"}[what], bool(value))
            elif what == "header":
                t.headerRowCount = None if value else 0
                t.autoFilter = AutoFilter(ref=f"{L(c1)}{r1}:{L(c2)}{r2 - (1 if t.totalsRowCount else 0)}") if value else None
            elif what == "total":
                self._total_row(t, r1, c1, r2, c2, bool(value))
            elif what == "filter":
                t.autoFilter = AutoFilter(ref=f"{L(c1)}{r1}:{L(c2)}{r2 - (1 if t.totalsRowCount else 0)}") if value else None
            t.tableStyleInfo = info
        self.tab.sync_format()

    def _total_row(self, t: Any, r1: int, c1: int, r2: int, c2: int, on: bool) -> None:
        L = get_column_letter
        if on and not t.totalsRowCount:
            r = r2 + 1
            if any((r, c) in self.ws._cells and self.ws._cells[(r, c)].value not in (None, "") for c in range(c1, c2 + 1)):
                self.doc.insert_rows(self.ws, r, 1)
            t.ref = f"{L(c1)}{r1}:{L(c2)}{r}"
            t.totalsRowCount = 1
            self.ws.cell(r, c1).value = tr("Tổng")
            t.tableColumns[0].totalsRowLabel = tr("Tổng")
            first = r1 + (0 if t.headerRowCount == 0 else 1)
            for c in range(c1 + 1, c2 + 1):
                if any(isinstance(self.doc.value(self.ws, k, c), (int, float)) for k in range(first, r)):
                    self.ws.cell(r, c).value = f"=SUBTOTAL(109,{L(c)}{first}:{L(c)}{r - 1})"
                    self.ws.cell(r, c).number_format = self.ws.cell(r - 1, c).number_format
                    t.tableColumns[c - c1].totalsRowFunction = "sum"
            self.doc.has_formulas = True
            self.doc.invalidate(force=True)
        elif not on and t.totalsRowCount:
            for c in range(c1, c2 + 1):
                self.ws.cell(r2, c).value = None
                t.tableColumns[c - c1].totalsRowFunction = t.tableColumns[c - c1].totalsRowLabel = None
            t.totalsRowCount = None
            t.ref = f"{L(c1)}{r1}:{L(c2)}{r2 - 1}"

    def table_to_range(self) -> None:
        t = self.model.table_at(*self.sel.current())
        if t is None or not self.tab.may_change():
            return
        with self.tab.change(tr("Chuyển bảng thành vùng thường"), cells=False):
            del self.ws.tables[t.name]

    # ----------------------------------------------------------- pivot
    def _records(self, a: Area) -> tuple[list[str], list[list[Any]]]:
        head = [format_value(self.doc.value(self.ws, a[0], c)).strip() or tr("Cột {n}", n=c - a[1] + 1) for c in range(a[1], a[3] + 1)]
        rows = [[self.doc.value(self.ws, r, c) for c in range(a[1], a[3] + 1)] for r in range(a[0] + 1, a[2] + 1)]
        return head, [r for r in rows if any(v not in (None, "") for v in r)]

    def pivot(self) -> None:
        from minioffice.modules.sheet.dialogs.insert_dialogs import PivotDialog

        a = self.sel.data_area()
        if a[2] <= a[0]:
            self.tab.info(tr("Hãy chọn một ô trong vùng dữ liệu có dòng tiêu đề."))
            return
        head, _rows = self._records(a)
        dlg = PivotDialog(head, self._numeric(a), area_text(a), self.tab)
        if self.tab.run(dlg):
            self.make_pivot(a, *dlg.values())

    def _numeric(self, a: Area) -> list[bool]:
        _h, rows = self._records(a)
        out = []
        for i in range(a[3] - a[1] + 1):
            vals = [r[i] for r in rows if r[i] not in (None, "")]
            out.append(bool(vals) and sum(isinstance(v, (int, float)) and not isinstance(v, bool) for v in vals) >= 0.8 * len(vals))
        return out

    def make_pivot(self, a: Area, row_fields: list[int], col_field: int | None, value_field: int, how: str) -> Any | None:
        """Write a static summary of *a* on a new sheet."""
        if not self.tab.may_change() or self.hub.cells._locked():
            return None
        head, rows = self._records(a)
        groups: OrderedDict[tuple, dict] = OrderedDict()
        heads: OrderedDict[Any, None] = OrderedDict()
        for r in rows:
            key = tuple(r[i] for i in row_fields)
            col = r[col_field] if col_field is not None else None
            heads[col] = None
            groups.setdefault(key, {}).setdefault(col, []).append(r[value_field])
        order = lambda v: (v is None, isinstance(v, str), v if not isinstance(v, str) else v.lower())  # noqa: E731
        cols = sorted(heads, key=lambda v: (str(type(v).__name__), order(v))) if col_field is not None else [None]
        keys = sorted(groups, key=lambda k: tuple((str(type(v).__name__), order(v)) for v in k))
        n = len(row_fields)
        fmt = self.ws._cells.get((a[0] + 1, a[1] + value_field))
        with self.tab.change(tr("Bảng tổng hợp"), whole=True, layout="sheets"):
            ws = self.doc.add_sheet(self._free_name(tr("Tổng hợp")))
            ws["A1"] = tr("{how} của {value} theo {rows}", how=AGGREGATES[how], value=head[value_field], rows=", ".join(head[i] for i in row_fields))
            with_font(ws["A1"], b=True, sz=13)
            line = [head[i] for i in row_fields] + ([format_value(c) or tr("(Trống)") for c in cols] + [tr("Tổng cộng")] if col_field is not None else [AGGREGATES[how]])
            for j, v in enumerate(line):
                ws.cell(3, j + 1, v)
            for i, k in enumerate(keys):
                r = 4 + i
                for j, v in enumerate(k):
                    ws.cell(r, j + 1, v if v not in (None, "") else tr("(Trống)"))
                    ws.cell(r, j + 1).number_format = self._fmt_of(a, row_fields[j])
                got = groups[k]
                for j, c in enumerate(cols):
                    ws.cell(r, n + 1 + j, aggregate(got.get(c, []), how))
                if col_field is not None:
                    ws.cell(r, n + 1 + len(cols), aggregate([v for vs in got.values() for v in vs], how))
            last = 4 + len(keys)
            ws.cell(last, 1, tr("Tổng cộng"))
            for j, c in enumerate(cols):
                ws.cell(last, n + 1 + j, aggregate([v for g in groups.values() for v in g.get(c, [])], how))
            if col_field is not None:
                ws.cell(last, n + 1 + len(cols), aggregate([r[value_field] for r in rows], how))
            width = len(line)
            for r in range(4, last + 1):
                for c in range(n + 1, width + 1):
                    if how != "count":
                        ws.cell(r, c).number_format = fmt.number_format if fmt is not None and fmt.number_format != "General" else "#,##0.##" if how == "average" else "#,##0"
            t = Table(displayName=self._table_name(), ref=f"A3:{get_column_letter(width)}{last}")
            t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True)
            names: set[str] = set()
            for c in range(1, width + 1):  # table headers must be unique text
                v, k = str(ws.cell(3, c).value), 2
                name = v
                while name.lower() in names:
                    name, k = f"{v}{k}", k + 1
                names.add(name.lower())
                ws.cell(3, c).value = name
            t.totalsRowCount = None
            t.id = max((x.id for w in self.doc.wb.worksheets for x in w.tables.values()), default=0) + 1
            t._initialise_columns()
            for col, c in zip(t.tableColumns, range(1, width + 1)):
                col.name = str(ws.cell(3, c).value)
            t.autoFilter = None
            ws.add_table(t)
            for c in range(1, width + 1):
                with_font(ws.cell(last, c), b=True)
                ws.column_dimensions[get_column_letter(c)].width = max(12.0, min(32.0, max(len(str(ws.cell(r, c).value or "")) for r in range(3, last + 1)) + 4))
        self.tab.show_sheet(ws)
        return ws

    def _fmt_of(self, a: Area, i: int) -> str:
        cell = self.ws._cells.get((a[0] + 1, a[1] + i))
        return cell.number_format if cell is not None else "General"

    def _table_name(self) -> str:
        used = {t.name.lower() for w in self.doc.wb.worksheets for t in w.tables.values()}
        i = 1
        while f"summary{i}" in used:
            i += 1
        return f"Summary{i}"

    def _free_name(self, base: str) -> str:
        name, i = base, 2
        while name in self.doc.wb.sheetnames:
            name, i = f"{base} {i}", i + 1
        return name

    def suggestions(self, a: Area) -> list[tuple[str, tuple]]:
        """Summaries that fit the data: (description, arguments of make_pivot)."""
        head, rows = self._records(a)
        numeric = self._numeric(a)
        values = [i for i, n in enumerate(numeric) if n]
        cats = []
        for i, n in enumerate(numeric):
            distinct = len({r[i] for r in rows if r[i] not in (None, "")})
            if not n and 1 < distinct <= max(12, len(rows) * 0.6):
                cats.append((distinct, i))
        cats.sort()
        out = []
        for _d, c in cats[:3]:
            for v in values[-2:]:
                out.append((tr("Tổng {v} theo {c}", v=head[v], c=head[c]), ([c], None, v, "sum")))
        if len(cats) >= 2 and values:
            (_a, c1), (_b, c2) = cats[1], cats[0]
            out.append((tr("Tổng {v} theo {c} và {d}", v=head[values[-1]], c=head[c1], d=head[c2]), ([c1], c2, values[-1], "sum")))
        for _d, c in cats[:2]:
            out.append((tr("Số dòng theo {c}", c=head[c]), ([c], None, c, "count")))
        return out[:8]

    def pivot_recommended(self) -> None:
        a = self.sel.data_area()
        found = self.suggestions(a) if a[2] > a[0] else []
        if not found:
            self.tab.info(tr("Chưa tìm được cách tổng hợp phù hợp. Vùng dữ liệu cần dòng tiêu đề, một cột phân loại và một cột số."))
            return
        from minioffice.modules.sheet.dialogs.edit_dialogs import ChoiceDialog

        dlg = ChoiceDialog(tr("Bảng tổng hợp đề xuất"), {str(i): t for i, (t, _x) in enumerate(found)}, self.tab)
        if self.tab.run(dlg):
            self.make_pivot(a, *found[int(dlg.value())][1])

    # -------------------------------------------------------- pictures
    def _place(self) -> tuple[float, float]:
        m = self.tab.metrics()
        r, c = self.sel.current()
        return m.x(c), m.y(r)

    def add_image_object(self, img: Any, text: str) -> None:
        with self.tab.change(text, cells=False, layout=False):
            self.ws._images.append(img)
        self.hub.obj.select([img])

    def image(self) -> None:
        if not self.tab.may_change():
            return
        path, _f = QFileDialog.getOpenFileName(self.tab, tr("Chèn hình ảnh"), "", tr("Hình ảnh (*.png *.jpg *.jpeg *.gif *.bmp *.webp *.tif *.tiff)"))
        if path:
            self.insert_image(Path(path).read_bytes())

    def insert_image(self, data: bytes) -> bool:
        q = QImage.fromData(data)
        if q.isNull():
            self.tab.info(tr("Không đọc được tệp ảnh này."))
            return False
        w, h = float(q.width()), float(q.height())
        k = min(1.0, 640 / w, 480 / h)
        try:
            img = ob.new_picture(data, self.tab.metrics(), *self._place(), w * k, h * k)
        except Exception:  # noqa: BLE001 - a format Pillow does not know: store it as PNG
            img = ob.new_picture(ob.png_bytes(q), self.tab.metrics(), *self._place(), w * k, h * k)
        self.add_image_object(img, tr("Chèn hình ảnh"))
        return True

    def image_from_clipboard(self) -> bool:
        q = QApplication.clipboard().image()
        if q.isNull() or not self.tab.may_change():
            return False
        buf = QBuffer()
        buf.open(QIODevice.OpenModeFlag.WriteOnly)
        q.save(buf, "PNG")
        return self.insert_image(bytes(buf.data().data()))

    def spec(self, spec: dict) -> Any | None:
        if not self.tab.may_change():
            return None
        img = ob.spec_picture(self.tab.metrics(), spec, *self._place())
        self.add_image_object(img, tr("Chèn hình"))
        return img

    def shape(self, key: str) -> None:
        from minioffice.modules.writer.insert_objects import default_spec

        self.spec(default_spec("shape", key))

    def textbox(self) -> None:
        from minioffice.modules.writer.insert_objects import ObjectDialog, default_spec

        if not self.tab.may_change():
            return
        dlg = ObjectDialog(default_spec("textbox"), self.tab)
        if self.tab.run(dlg):
            self.spec(dlg.spec())

    def icon(self) -> None:
        from minioffice.modules.sheet.dialogs.insert_dialogs import IconDialog

        dlg = IconDialog(self.tab)
        if self.tab.run(dlg) and dlg.name():
            self.spec({"kind": "icon", "name": dlg.name(), "fill": dlg.color()})

    def equation(self) -> None:
        from minioffice.modules.writer.equation import ParseError, parse
        from minioffice.modules.writer.insert_objects import EquationDialog

        if not self.tab.may_change():
            return
        dlg = EquationDialog("", 18, self.tab)
        if not self.tab.run(dlg):
            return
        source = dlg.edit.text().strip()
        try:
            parse(source)
        except ParseError:
            if source:
                self.tab.info(tr("Phương trình chưa đúng cú pháp nên không được chèn."))
            return
        self.spec({"kind": "equation", "source": source, "size": 18})

    def symbol(self) -> None:
        from minioffice.modules.writer.dialogs import SymbolDialog

        dlg = SymbolDialog(self.tab)
        dlg.picked.connect(self.insert_symbol)
        self.tab.run(dlg)

    def insert_symbol(self, ch: str) -> None:
        ed = self.tab.active_editor()
        if ed is not None:
            ed.insert(ch)
            return
        r, c = self.sel.current()
        if self.tab.may_edit(r, c):
            self.tab.commit_text(r, c, self.model.source_text(r, c) + ch)

    # ---------------------------------------------------------- charts
    def chart(self, kind: str) -> Any | None:
        if not self.tab.may_change():
            return None
        a = self.sel.data_area()
        vals = [self.doc.value(self.ws, r, c) for r in range(a[0], min(a[2], a[0] + 500) + 1) for c in range(a[1], a[3] + 1)]
        if a[:2] == a[2:] or not any(isinstance(v, (int, float)) and not isinstance(v, bool) for v in vals):
            self.tab.info(tr("Hãy chọn vùng dữ liệu có số (ít nhất 2 ô) để tạo biểu đồ."))
            return None
        info = ob.info_from_range(self.doc, self.ws, a, kind)
        ch = ob.build_chart(info, a[2] - a[0])
        ch.anchor = "A1"
        m = self.tab.metrics()
        from PySide6.QtCore import QRectF

        ob.place(m, ch, QRectF(m.x(max(a[3], self.sel.region(*a[:2])[3]) + 1) + 20,   # beside the data, not over it
                             m.y(a[0]) + 4, 480, 288), "move")
        with self.tab.change(tr("Chèn biểu đồ"), cells=False, layout=False):
            self.ws._charts.append(ch)
        self.hub.obj.select([ch])
        self.tab.show_properties("chart")
        return ch

    # ----------------------------------------------------------- links
    def hyperlink(self) -> None:
        self._link_dialog(False)

    def external_link(self) -> None:
        self._link_dialog(True)

    def _link_dialog(self, external: bool) -> None:
        from minioffice.modules.sheet.dialogs.insert_dialogs import LinkDialog

        r, c = self.sel.current()
        cell = self.ws._cells.get((r, c))
        dlg = LinkDialog(self.model.display(r, c), getattr(cell, "hyperlink", None), self.doc.wb.sheetnames, external, self.tab)
        if self.tab.run(dlg):
            if dlg.removed:
                self.hub.clip.clear_links()
            else:
                self.set_link(*dlg.values())

    def set_link(self, text: str, target: str, location: str, tip: str = "") -> None:
        """Link the active cell to *target* (web page, mail, file) or to a *location* such as Sheet2!A1."""
        r, c = self.sel.current()
        if not self.tab.may_change() or not self.tab.may_edit(r, c):
            return
        if target and not re.match(r"^[A-Za-z][A-Za-z0-9+.-]+:", target):
            target = "mailto:" + target if re.match(r"^[^@\s/]+@[^@\s/]+\.\w+$", target) else (
                Path(target).as_uri() if Path(target).is_absolute() else "https://" + target)
        with self.tab.change(tr("Liên kết")):
            cell = self.ws.cell(r, c)
            if text and text != self.model.display(r, c):
                cell.value = text
            elif cell.value in (None, ""):
                cell.value = target or location
            cell._hyperlink = Hyperlink(ref=cell.coordinate, target=target or None, location=location or None, tooltip=tip or None)
            from openpyxl.styles.colors import Color

            with_font(cell, color=Color(rgb="FF0563C1"), u="single")

    def open_link_at(self, r: int, c: int) -> bool:
        cell = self.ws._cells.get((r, c))
        link = getattr(cell, "hyperlink", None)
        if link is None:
            return False
        if link.location and not link.target:
            self.hub.fml.goto_text(link.location.lstrip("#"))
            return True
        url = QUrl(link.target or "")
        if url.scheme().lower() not in SAFE_SCHEMES:
            if url.scheme() or not self.tab.path:
                self.tab.info(tr("Không mở được liên kết này: {v}", v=link.target))
                return True
            url = QUrl.fromLocalFile(str(self.tab.path.parent / link.target))
        if url.isLocalFile() and not self.tab.ask(tr("Mở liên kết"), tr("Mở tệp {v} bằng ứng dụng mặc định?", v=url.toLocalFile())):
            return True
        QDesktopServices.openUrl(url)
        return True
