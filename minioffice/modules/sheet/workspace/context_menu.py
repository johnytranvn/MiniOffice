"""Context menus: they change with what is selected (cell, range, rows, columns, object, sheet tab)."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QPoint
from PySide6.QtWidgets import QMenu

from minioffice.i18n import tr
from minioffice.modules.sheet import objects as ob
from minioffice.modules.sheet.ribbon import menus

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.widget import SheetTab


class ContextMenus:
    def __init__(self, tab: "SheetTab") -> None:
        self.tab = tab

    def cells(self, pos: QPoint) -> None:
        m = self.build()
        m.exec(pos)
        m.deleteLater()

    def _menu(self, *items: Any) -> QMenu:
        return menus.menu_of(self.tab, [self.tab.commands.action(i) if isinstance(i, str) else i for i in items])

    def build(self) -> QMenu:
        """The menu for the current selection."""
        if self.tab.ctl.obj.selected:
            return self._object()
        kind = self.tab.sel.kind()
        t, a = self.tab, self.tab.commands.action
        c, cl = t.ctl.cells, t.ctl.clip
        cell = t.ws._cells.get(t.sel.current())
        comment, link = getattr(cell, "comment", None) is not None, getattr(cell, "hyperlink", None) is not None
        items: list[Any] = ["home.cut", "home.copy", "home.paste", "home.paste_special", None]
        if kind in ("rows", "all"):
            items += [(tr("Chèn hàng phía trên"), c.insert_rows, "insert"), (tr("Chèn hàng phía dưới"), c.insert_rows_below), a("home.delete_rows")]
        elif kind == "cols":
            items += [(tr("Chèn cột bên trái"), c.insert_cols, "insert"), (tr("Chèn cột bên phải"), c.insert_cols_right), a("home.delete_cols")]
        else:
            ins = self._menu("home.insert_cells", None, "home.insert_rows", "home.insert_cols")
            ins.setTitle(tr("Chèn"))
            rm = self._menu("home.delete_cells", None, "home.delete_rows", "home.delete_cols")
            rm.setTitle(tr("Xóa"))
            items += [ins, rm]
        items += [(tr("Xóa nội dung"), cl.clear_contents, "clear"), None, "home.format_cells"]
        if kind == "range":
            items += ["home.merge_center"] if not self._merged() else [(tr("Bỏ gộp ô"), c.unmerge, "merge")]
            items.append("insert.table")
        elif self._merged():
            items.append((tr("Bỏ gộp ô"), c.unmerge, "merge"))
        if kind in ("cell", "range"):
            items += [None, (tr("Sửa bình luận"), t.ctl.review.edit, "cedit") if comment else (tr("Chèn bình luận"), t.ctl.review.add, "comment")]
            if comment:
                items.append("review.delete")
            items.append((tr("Sửa liên kết"), t.ctl.ins.hyperlink, "link") if link else (tr("Liên kết"), t.ctl.ins.hyperlink, "link"))
            if link:
                items += [(tr("Mở liên kết"), lambda: t.ctl.ins.open_link_at(*t.sel.current())), (tr("Bỏ liên kết"), cl.clear_links)]
        sort = self._menu("data.sort_asc", "data.sort_desc", "data.sort")
        sort.setTitle(tr("Sắp xếp"))
        flt = self._menu("data.filter", (tr("Lọc theo giá trị ô đang chọn"), t.ctl.data.filter_by_value), "data.clear_filter", "data.reapply")
        flt.setTitle(tr("Bộ lọc"))
        items += [None, sort, flt]
        if kind in ("rows", "all"):
            items += [None, "home.row_height", "home.fit_rows", "home.hide_rows", "home.unhide_rows"]
        if kind in ("cols", "all"):
            items += [None, "home.col_width", "home.fit_cols", "home.hide_cols", "home.unhide_cols"]
        if kind in ("cell", "range"):
            hide = self._menu("home.hide_rows", "home.unhide_rows", "home.hide_cols", "home.unhide_cols")
            hide.setTitle(tr("Ẩn / hiện"))
            items += [None, hide, "home.row_height", "home.col_width"]
            items += [None, "formula.define"]
        if t.model().table_at(*t.sel.current()) is not None:
            items += [None, (tr("Thuộc tính bảng"), lambda: t.show_properties("table"), "table"), (tr("Chuyển thành vùng thường"), t.ctl.ins.table_to_range)]
        return self._menu(*items)

    def _merged(self) -> bool:
        areas = self.tab.sel.raw()
        return any(m.min_row <= a[2] and m.max_row >= a[0] and m.min_col <= a[3] and m.max_col >= a[1] for m in self.tab.ws.merged_cells.ranges for a in areas)

    def _object(self) -> QMenu:
        o = self.tab.ctl.obj
        obj = o.selected[0]
        kind = ob.kind_of(obj)
        items: list[Any] = [(tr("Cắt"), lambda: o.copy() and o.delete(), "cut"), (tr("Sao chép"), o.copy, "copy"), "home.paste", (tr("Xóa đối tượng"), o.delete, "trash"), None]
        if kind != "image":
            items.append((tr("Thiết kế biểu đồ...") if kind == "chart" else tr("Sửa hình..."), lambda: o.edit(obj)))
        items += [(tr("Thuộc tính..."), lambda: self.tab.show_properties(kind), "options"), None, "layout.forward", "layout.backward"]
        if len(o.selected) > 1:
            items.append("layout.group")
        items.append("layout.ungroup")
        if kind != "chart":
            items += [None, (tr("Xoay phải 90°"), lambda: o.rotate(90), "rotate"), (tr("Xoay trái 90°"), lambda: o.rotate(-90))]
        return self._menu(*items)

    def sheet(self, index: int) -> QMenu:
        """Menu of a sheet tab."""
        t = self.tab
        c, ws = t.ctl.cells, t.doc.wb.worksheets[index]
        color = menus.ColorMenu(t, lambda rgb: c.tab_color(rgb, ws), tr("Không màu"))
        color.setTitle(tr("Màu tab"))
        m = self._menu((tr("Thêm trang tính"), c.add_sheet, "newsheet"), (tr("Đổi tên..."), lambda: c.rename_sheet(ws)), (tr("Nhân bản"), lambda: c.duplicate_sheet(ws), "copy"),
                       (tr("Xóa"), lambda: c.delete_sheet(ws), "trash"), None, (tr("Chuyển sang trái"), lambda: c.move_sheet(-1, ws)),
                       (tr("Chuyển sang phải"), lambda: c.move_sheet(1, ws)), color, None, (tr("Ẩn trang tính"), lambda: c.hide_sheet(ws), "hide"),
                       (tr("Hiện trang tính ẩn..."), c.unhide_sheet, "show"), None,
                       (tr("Bỏ bảo vệ trang tính") if ws.protection.sheet else tr("Bảo vệ trang tính..."),
                        t.ctl.protect.unprotect_sheet if ws.protection.sheet else t.ctl.protect.protect_sheet, "protectsheet"))
        return m
