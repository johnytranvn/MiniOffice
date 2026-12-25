"""Tables: inserting, rows and columns, merging, borders, styles."""
from __future__ import annotations

from typing import Any

from PySide6.QtCore import QRectF

from minioffice.i18n import tr
from minioffice.modules.slides import objects
from minioffice.modules.slides import tables as tb
from minioffice.modules.slides.controllers.base import Controller
from minioffice.modules.slides.oox import child, drop, tag, xml
from minioffice.modules.slides.render import PX, Frame, shape_id
from minioffice.modules.slides.transfer import next_shape_id

BORDERS = {"all": tr("Tất cả viền"), "outside": tr("Viền ngoài"), "inside": tr("Viền trong"), "top": tr("Viền trên"), "bottom": tr("Viền dưới"), "left": tr("Viền trái"),
           "right": tr("Viền phải"), "none": tr("Không viền")}


class TableController(Controller):
    pen = {"color": "dk1", "width": 1.0, "dash": "solid"}

    def insert(self, rows: int, cols: int, rect: QRectF | None = None) -> None:
        if self.slide is None or not self.tab.may_change():
            return
        self.tab.finish_editing()
        w, h = self.tab.scene.paper.rect().width(), self.tab.scene.paper.rect().height()
        r = rect if rect is not None and rect.width() > 40 else QRectF(w * 0.1, h * 0.28, w * 0.8, min(h * 0.6, rows * 38.9))
        n = next_shape_id(objects.tree(self.slide))
        cw, rh = round(r.width() / cols * PX), round(max(r.height() / rows, 10) * PX)
        grid = "".join(f'<a:gridCol w="{cw}"/>' for _ in range(cols))
        cell = "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></a:txBody><a:tcPr/></a:tc>"
        body = f'<a:tr h="{rh}">{cell * cols}</a:tr>' * rows
        el = xml(f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{n}" name="{tr("Bảng")} {n}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/>'
                 f'</p:nvGraphicFramePr><p:xfrm><a:off x="{round(r.x() * PX)}" y="{round(r.y() * PX)}"/><a:ext cx="{cw * cols}" cy="{rh * rows}"/></p:xfrm><a:graphic>'
                 f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{tb.DEFAULT_STYLE}'
                 f'</a:tableStyleId></a:tblPr><a:tblGrid>{grid}</a:tblGrid>{body}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>')
        with self.tab.change(tr("Chèn bảng")):
            objects.add(self.slide, el)
        self.tab.sel.set([str(n)])

    def insert_dialog(self) -> None:
        from minioffice.modules.slides.dialogs.format_dialogs import NumbersDialog

        dlg = NumbersDialog(tr("Chèn bảng"), [(tr("Số hàng"), 3, 1, 50), (tr("Số cột"), 4, 1, 30)], self.tab)
        if self.tab.may_change() and self.tab.run(dlg):
            self.insert(*dlg.values())

    def draw(self) -> None:
        if self.tab.may_change():
            self.tab.canvas.set_tool(("table",))
            self.say(tr("Kéo trên slide để vẽ khung bảng"))

    # --------------------------------------------------------- current
    def current(self, change: bool = True) -> tuple[Any, tuple[int, int, int, int]] | None:
        """(graphic frame, selected cells) - the whole table when no cell is chosen."""
        ed = self.tab.canvas.editor
        cell = ed.cell if ed is not None else None
        self.tab.finish_editing(select=True)
        for e in self.els(change=change):
            tbl = tb.tbl_of(objects.core(e))
            if tbl is not None:
                n, m = len(tb.rows_of(tbl)), len(child(tbl, "tblGrid"))
                a = self.tab.sel.cells or ((*cell, *cell) if cell else (0, 0, n - 1, m - 1))
                return objects.core(e), (min(a[0], n - 1), min(a[1], m - 1), min(a[2], n - 1), min(a[3], m - 1))
        self.say(tr("Hãy chọn một bảng"))
        return None

    def _fit(self, el: Any) -> None:
        """The frame follows the size of rows and columns."""
        tbl = tb.tbl_of(el)
        ext = child(child(el, "xfrm"), "ext")
        ext.set("cx", str(sum(int(g.get("w")) for g in child(tbl, "tblGrid"))))
        ext.set("cy", str(sum(int(r.get("h")) for r in tb.rows_of(tbl))))

    def _rows(self, at_end: bool) -> None:
        got = self.current()
        if got:
            el, a = got
            with self.tab.change(tr("Chèn hàng")):
                for _ in range(a[2] - a[0] + 1 if self.tab.sel.cells else 1):
                    tb.insert_row(tb.tbl_of(el), a[2] + 1 if at_end else a[0], a[2] if at_end else a[0])
                self._fit(el)

    def row_above(self) -> None:
        self._rows(False)

    def row_below(self) -> None:
        self._rows(True)

    def insert_row_at(self, at: int) -> None:
        got = self.current()
        if got:
            with self.tab.change(tr("Chèn hàng")):
                tb.insert_row(tb.tbl_of(got[0]), at, at - 1)
                self._fit(got[0])

    def _cols(self, right: bool) -> None:
        got = self.current()
        if got:
            el, a = got
            with self.tab.change(tr("Chèn cột")):
                tbl = tb.tbl_of(el)
                total = sum(int(g.get("w")) for g in child(tbl, "tblGrid"))
                tb.insert_col(tbl, a[3] + 1 if right else a[1], a[3] if right else a[1])
                cols = list(child(tbl, "tblGrid"))
                now = sum(int(g.get("w")) for g in cols)
                if now * 1.0 > self.renderer.slide_w * 0.95:  # stay on the slide
                    for g in cols:
                        g.set("w", str(round(int(g.get("w")) * total / now)))
                self._fit(el)

    def col_left(self) -> None:
        self._cols(False)

    def col_right(self) -> None:
        self._cols(True)

    def delete_rows(self) -> None:
        got = self.current()
        if got:
            el, a = got
            with self.tab.change(tr("Xóa hàng")):
                if tb.delete_rows(tb.tbl_of(el), a[0], a[2]):
                    self._fit(el)
                else:
                    el.getparent().remove(el)
            self.tab.sel.set_cells(None)

    def delete_cols(self) -> None:
        got = self.current()
        if got:
            el, a = got
            with self.tab.change(tr("Xóa cột")):
                if tb.delete_cols(tb.tbl_of(el), a[1], a[3]):
                    self._fit(el)
                else:
                    el.getparent().remove(el)
            self.tab.sel.set_cells(None)

    def delete_table(self) -> None:
        self.tab.sel.set_cells(None)
        self.hub.edit.delete()

    def clear_cells(self) -> None:
        got = self.current()
        if got:
            el, a = got
            with self.tab.change(tr("Xóa nội dung ô")):
                for i, row in enumerate(tb.rows_of(tb.tbl_of(el))):
                    for j, tc in enumerate(tb.cells_of(row)):
                        if a[0] <= i <= a[2] and a[1] <= j <= a[3]:
                            body = child(tc, "txBody")
                            for p in [p for p in body if p.tag == tag("a:p")][1:]:
                                body.remove(p)
                            drop(child(body, "p"), "r", "br", "fld")

    def merge(self) -> None:
        got = self.current()
        if got:
            el, a = got
            if a[:2] == a[2:]:
                self.say(tr("Hãy kéo chọn từ 2 ô trở lên để gộp"))
                return
            with self.tab.change(tr("Gộp ô")):
                tb.merge(tb.tbl_of(el), a)
            self.tab.sel.set_cells(a)

    def split(self) -> None:
        got = self.current()
        if got:
            el, a = got
            done = False
            with self.tab.change(tr("Bỏ gộp")):
                for i in range(a[0], a[2] + 1):
                    for j in range(a[1], a[3] + 1):
                        done = tb.split_area(tb.tbl_of(el), i, j) or done
            if not done:
                self.say(tr("Ô đang chọn chưa được gộp"))

    def even_rows(self) -> None:
        got = self.current()
        if got:
            el, a = got
            with self.tab.change(tr("Chia đều hàng")):
                rows = tb.rows_of(tb.tbl_of(el))[a[0]:a[2] + 1]
                h = round(sum(int(r.get("h")) for r in rows) / len(rows))
                for r in rows:
                    r.set("h", str(h))

    def even_cols(self) -> None:
        got = self.current()
        if got:
            el, a = got
            with self.tab.change(tr("Chia đều cột")):
                cols = list(child(tb.tbl_of(el), "tblGrid"))[a[1]:a[3] + 1]
                w = round(sum(int(g.get("w")) for g in cols) / len(cols))
                for g in cols:
                    g.set("w", str(w))

    def cell_size(self, w: float | None = None, h: float | None = None) -> None:
        got = self.current()
        if got:
            el, a = got
            with self.tab.change(tr("Kích thước ô"), merge="cellsize"):
                if w is not None:
                    for g in list(child(tb.tbl_of(el), "tblGrid"))[a[1]:a[3] + 1]:
                        g.set("w", str(round(w * PX)))
                if h is not None:
                    for r in tb.rows_of(tb.tbl_of(el))[a[0]:a[2] + 1]:
                        r.set("h", str(round(h * PX)))
                self._fit(el)

    # ------------------------------------------------------------ look
    def option(self, name: str, on: bool) -> None:
        got = self.current()
        if got:
            with self.tab.change(tr("Tùy chọn kiểu bảng")):
                pr = child(tb.tbl_of(got[0]), "tblPr")
                pr.set(name, "1") if on else pr.attrib.pop(name, None)

    def style(self, sid: str) -> None:
        got = self.current()
        if got:
            with self.tab.change(tr("Kiểu bảng")):
                pr = child(tb.tbl_of(got[0]), "tblPr")
                drop(pr, "tableStyleId")
                pr.append(xml(f"<a:tableStyleId>{sid}</a:tableStyleId>"))

    def border(self, which: str) -> None:
        got = self.current()
        if got:
            with self.tab.change(tr("Đường viền")):
                tb.set_borders(tb.tbl_of(got[0]), got[1], which, self.pen["color"], self.pen["width"], self.pen["dash"])

    def set_pen(self, **kw: Any) -> None:
        self.pen = {**self.pen, **kw}

    def select(self, what: str) -> None:
        got = self.current(change=False)
        if got:
            el, a = got
            tbl = tb.tbl_of(el)
            n, m = len(tb.rows_of(tbl)), len(child(tbl, "tblGrid"))
            self.tab.sel.set([shape_id(el)])
            self.tab.sel.set_cells({"row": (a[0], 0, a[2], m - 1), "col": (0, a[1], n - 1, a[3]), "all": (0, 0, n - 1, m - 1)}[what])

    def properties(self) -> None:
        if self.current(change=False):
            self.tab.right.show_page("object")

    def from_rows(self, rows: list[list[str]], frame: Frame | None = None) -> None:
        """A table filled with text (AI outlines, pasted tab-separated text)."""
        self.insert(len(rows), max(len(r) for r in rows), frame.rect() if frame else None)
        el = objects.core(self.tab.selected()[0])
        with self.tab.change(tr("Chèn bảng")):
            for row, data in zip(tb.rows_of(tb.tbl_of(el)), rows):
                for tc, text in zip(tb.cells_of(row), data):
                    p = child(child(tc, "txBody"), "p")
                    p.insert(0, xml(f"<a:r><a:rPr/><a:t>{objects.esc(text)}</a:t></a:r>"))


