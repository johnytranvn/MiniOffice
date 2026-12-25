"""Floating objects: selection, move, size, order, align, group, rotate, edit."""
from __future__ import annotations

from copy import deepcopy
from typing import Any

from PySide6.QtCore import QMimeData, QPointF, QRectF
from PySide6.QtWidgets import QApplication

from minioffice.i18n import tr
from minioffice.modules.sheet import objects as ob
from minioffice.modules.sheet.controllers.base import Controller


class ObjectController(Controller):
    def __init__(self, hub: Any) -> None:
        super().__init__(hub)
        self.selected: list[Any] = []
        self.groups: list[list[Any]] = []

    # ------------------------------------------------------- selection
    def select(self, objs: list[Any]) -> None:
        if len(objs) == len(self.selected) and all(a is b for a, b in zip(objs, self.selected)):
            return
        self.selected = list(objs)
        self.tab.objects_changed()

    def toggle(self, obj: Any) -> None:
        self.selected = [o for o in self.selected if o is not obj] if any(o is obj for o in self.selected) else [*self.selected, obj]
        self.tab.objects_changed()

    def group_of(self, obj: Any) -> list[Any]:
        return next((list(g) for g in self.groups if any(o is obj for o in g)), [obj])

    def alive(self) -> None:
        """Forget objects that are no longer on the sheet (after undo or a sheet change)."""
        here = {id(o) for o in [*self.ws._images, *self.ws._charts]}
        self.select([o for o in self.selected if id(o) in here])

    def _need(self) -> bool:
        if not self.selected:
            self.tab.info(tr("Hãy bấm chọn một ảnh, hình hoặc biểu đồ trên trang tính trước."))
            return False
        return self.tab.may_change()

    def _change(self, text: str) -> Any:
        return self.tab.change(text, cells=False, layout=False)

    def rect(self, obj: Any = None) -> QRectF:
        return ob.rect_of(self.tab.metrics(), obj or self.selected[0])

    # ---------------------------------------------------- move and size
    def dragged(self, grip: str, delta: QPointF) -> None:
        from minioffice.modules.sheet.workspace.overlay import resized

        m = self.tab.metrics()
        with self._change(tr("Đổi kích thước") if grip else tr("Di chuyển")):
            for o in self.selected:
                ob.place(m, o, resized(ob.rect_of(m, o), grip, delta, keep_ratio=ob.kind_of(o) == "image"))
        self.tab.objects_changed()

    def nudge(self, dx: float, dy: float) -> None:
        if self.tab.may_change():
            self.dragged("", QPointF(dx, dy))

    def set_rect(self, r: QRectF, text: str = "") -> None:
        if self.selected and self.tab.may_change():
            with self._change(text or tr("Đổi kích thước")):
                ob.place(self.tab.metrics(), self.selected[0], r)
            self.tab.objects_changed()

    def placement(self, mode: str) -> None:
        if self.selected and self.tab.may_change():
            m = self.tab.metrics()
            with self._change(tr("Vị trí đối tượng")):
                for o in self.selected:
                    ob.place(m, o, ob.rect_of(m, o), mode)

    def delete(self) -> None:
        if not self.selected or not self.tab.may_change():
            return
        gone = {id(o) for o in self.selected}
        with self._change(tr("Xóa đối tượng")):
            self.ws._images[:] = [o for o in self.ws._images if id(o) not in gone]
            self.ws._charts[:] = [o for o in self.ws._charts if id(o) not in gone]
        self.select([])

    # ----------------------------------------------------------- order
    def _order(self, d: int) -> None:
        if not self._need():
            return
        with self._change(tr("Thứ tự đối tượng")):
            for o in self.selected if d < 0 else reversed(self.selected):
                items = self.ws._charts if ob.kind_of(o) == "chart" else self.ws._images
                i = next(k for k, x in enumerate(items) if x is o)
                j = max(0, min(len(items) - 1, i + d))
                items.insert(j, items.pop(i))

    def forward(self) -> None:
        self._order(1)

    def backward(self) -> None:
        self._order(-1)

    def align(self, how: str) -> None:
        """left/center/right/top/middle/bottom; one object aligns to its cell, several to each other."""
        if not self._need():
            return
        m = self.tab.metrics()
        rects = [ob.rect_of(m, o) for o in self.selected]
        if len(rects) == 1:
            r, c, _y, _x = m.cell_at(rects[0].center().x(), rects[0].center().y()) if how in ("center", "middle") else m.cell_at(rects[0].x(), rects[0].y())
            box = QRectF(m.x(c), m.y(r), m.col_width(c), m.row_height(r))
        else:
            box = rects[0]
            for q in rects[1:]:
                box = box.united(q)
        with self._change(tr("Căn đối tượng")):
            for o, q in zip(self.selected, rects):
                x = {"left": box.left(), "center": box.center().x() - q.width() / 2, "right": box.right() - q.width()}.get(how, q.x())
                y = {"top": box.top(), "middle": box.center().y() - q.height() / 2, "bottom": box.bottom() - q.height()}.get(how, q.y())
                ob.place(m, o, QRectF(x, y, q.width(), q.height()))
        self.tab.objects_changed()

    def group(self) -> None:
        if len(self.selected) < 2:
            self.tab.info(tr("Giữ Ctrl và bấm để chọn từ hai đối tượng trở lên rồi nhóm lại."))
            return
        chosen = {id(o) for o in self.selected}
        self.groups = [g for g in self.groups if not any(id(o) in chosen for o in g)] + [list(self.selected)]
        self.say(tr("Đã nhóm {n} đối tượng", n=len(self.selected)))

    def ungroup(self) -> None:
        chosen = {id(o) for o in self.selected}
        before = len(self.groups)
        self.groups = [g for g in self.groups if not any(id(o) in chosen for o in g)]
        self.say(tr("Đã bỏ nhóm") if len(self.groups) < before else tr("Đối tượng đang chọn không thuộc nhóm nào"))

    def rotate(self, degrees: float, absolute: bool = False) -> None:
        if not self._need():
            return
        if any(ob.kind_of(o) == "chart" for o in self.selected):
            self.tab.info(tr("Không thể xoay biểu đồ."))
            return
        with self._change(tr("Xoay")):
            for o in self.selected:
                ob.set_rotation(o, degrees if absolute else ob.rotation(o) + degrees)
        self.tab.objects_changed()

    # ------------------------------------------------------------ edit
    def replace(self, old: Any, new: Any, text: str) -> None:
        items = self.ws._charts if ob.kind_of(old) == "chart" else self.ws._images
        with self._change(text):
            items[next(i for i, x in enumerate(items) if x is old)] = new
        self.groups = [[new if o is old else o for o in g] for g in self.groups]
        self.selected = [new if o is old else o for o in self.selected]
        self.tab.objects_changed()

    def edit(self, obj: Any) -> None:
        self.select([obj])
        if not self.tab.can_change():
            return
        kind = ob.kind_of(obj)
        if kind == "chart":
            self.chart_design()
            return
        if kind == "image":
            self.tab.show_properties("image")
            return
        spec = ob.spec_of(obj)
        if spec["kind"] == "equation":
            from minioffice.modules.writer.insert_objects import EquationDialog

            dlg = EquationDialog(spec["source"], 18, self.tab)
            if self.tab.run(dlg):
                self.change_spec(source=dlg.edit.text(), w=None, h=None)
        elif spec["kind"] == "icon":
            self.tab.show_properties("shape")
        else:
            from minioffice.modules.writer.insert_objects import ObjectDialog

            r = self.rect(obj)
            dlg = ObjectDialog({**spec, **({"w": r.width(), "h": r.height()} if "w" in spec else {})}, self.tab)
            if self.tab.run(dlg):
                self.replace(obj, ob.redraw(self.tab.metrics(), obj, dlg.spec()), tr("Sửa hình"))

    def change_spec(self, **kw: Any) -> None:
        """Change settings of the selected drawing (fill, line...) and redraw it."""
        obj = self.selected[0] if self.selected else None
        spec = ob.spec_of(obj) if obj is not None else None
        if spec is None or not self.tab.may_change():
            return
        new = {**deepcopy(spec), **kw}
        new = {k: v for k, v in new.items() if not (k in ("w", "h") and v is None)}
        if "w" in new:
            r = self.rect(obj)
            new["w"], new["h"] = r.width(), r.height()
        m = self.tab.metrics()
        picture = ob.redraw(m, obj, new)
        if spec["kind"] == "equation" and "source" in kw:  # a new equation has its own natural size
            r = self.rect(obj)
            q = ob.qimage(picture)
            k = r.height() / max(1, ob.qimage(obj).height())
            ob.place(m, picture, QRectF(r.x(), r.y(), q.width() * k, q.height() * k))
        self.replace(obj, picture, tr("Sửa hình"))

    def change_chart(self, **kw: Any) -> None:
        obj = self.selected[0] if self.selected else None
        if obj is None or ob.kind_of(obj) != "chart" or not self.tab.may_change():
            return
        if ob.chart_info(obj) is None:
            self.tab.info(tr("Loại biểu đồ này chỉ được giữ nguyên, chưa sửa được trong MiniSpreadsheet."))
            return
        self.replace(obj, ob.change_chart(self.doc, self.ws, obj, **kw), tr("Sửa biểu đồ"))

    def _selected_chart(self) -> Any | None:
        got = next((o for o in self.selected if ob.kind_of(o) == "chart"), None)
        if got is None and self.ws._charts:
            got = self.ws._charts[-1]
            self.select([got])
        if got is None:
            self.tab.info(tr("Trang tính này chưa có biểu đồ. Chọn dữ liệu rồi vào Chèn → Biểu đồ."))
        return got

    def chart_design(self) -> None:
        from minioffice.modules.sheet.dialogs.insert_dialogs import ChartDialog

        ch = self._selected_chart()
        if ch is None:
            return
        info = ob.chart_info(ch)
        if info is None:
            self.tab.info(tr("Loại biểu đồ này chỉ được giữ nguyên, chưa sửa được trong MiniSpreadsheet."))
            return
        dlg = ChartDialog(self.doc, self.ws, info, self.tab)
        if self.tab.run(dlg):
            self.change_chart(**dlg.changes())

    def chart_format(self) -> None:
        if self._selected_chart() is not None:
            self.tab.show_properties("chart")

    # ------------------------------------------------------- clipboard
    def copy(self) -> bool:
        from minioffice.modules.sheet.controllers.clipboard_controller import ClipboardController

        if not self.selected:
            return False
        o = self.selected[0]
        if ob.kind_of(o) == "chart":
            r = self.rect(o)
            image = ob.render_chart(self.doc, self.ws, o, r.width(), r.height())
        else:
            image = ob.qimage(o)
        mime = QMimeData()
        if image is not None:
            mime.setImageData(image)
        QApplication.clipboard().setMimeData(mime)
        ClipboardController.shared = {"tab": self.tab, "ws": self.ws, "wb": self.doc.wb, "object": o, "text": "\0"}
        return True

    def paste(self, clip: dict) -> bool:
        if not self.tab.may_change():
            return False
        o = clip["object"]
        m = self.tab.metrics()
        if ob.kind_of(o) == "chart":
            if clip["wb"] is not self.doc.wb:
                return self.hub.ins.image_from_clipboard()  # its cells are in another file: paste a picture
            new = ob.change_chart(self.doc, clip["ws"], o)
            new = deepcopy(o) if new is o else new
        else:
            new = ob.new_picture_like(o)
        r = ob.rect_of(m, o) if clip["ws"] is self.ws else QRectF(*self.hub.ins._place(), 0, 0)
        size = ob.rect_of(m, o)
        ob.place(m, new, QRectF(r.x() + 20, r.y() + 20, size.width(), size.height()))
        with self._change(tr("Dán")):
            (self.ws._charts if ob.kind_of(new) == "chart" else self.ws._images).append(new)
        self.select([new])
        return True
