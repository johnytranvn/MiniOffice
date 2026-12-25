"""Form fields: placing, filling in, properties and data."""
from __future__ import annotations

from typing import Any

import pymupdf
from PySide6.QtGui import QCursor
from PySide6.QtWidgets import QMenu

from minioffice.core.file_manager import safe_save
from minioffice.i18n import tr
from minioffice.modules.pdf import content, forms
from minioffice.modules.pdf.controllers.base import Controller
from minioffice.modules.pdf.textbox import TextStyle

DATA_FILES = {"json": "JSON (*.json)", "csv": "CSV (*.csv)", "xfdf": "XFDF (*.xfdf)"}


class FormController(Controller):
    # ---------------------------------------------------------- design
    def new(self, kind: str, on: bool = True) -> None:
        if on and self.tab.may_change("modify"):
            self.tools.use("new_field", kind)
        else:
            self.tools.use("select")

    def place(self, i: int, where: Any) -> bool:
        """Put a new field at a point or into a frame, then show its properties."""
        kind = self.tools.option or "text"
        if isinstance(where, pymupdf.Point):
            where = self.hub.edit._upright(i, where, *content.shown_size(self.doc[i], *forms.SIZES[kind]) if self.doc[i].rotation in (90, 270) else forms.SIZES[kind])
        f = forms.Field(i, 0, kind, forms.free_name(self.doc, kind), where, border="6B7280" if kind != "signature" else "", size=0 if kind in ("check", "radio") else 11,
                        choices=[tr("Lựa chọn {n}", n=n) for n in (1, 2, 3)] if kind in ("combo", "list") else [], caption=tr("Nút bấm") if kind == "button" else "")
        if kind == "radio":                 # the next button joins the group used last
            last = [x for x in forms.every(self.doc) if x.kind == "radio"]
            if last:
                f.name = last[-1].name
            f.option = str(sum(1 for x in last if x.name == f.name) + 1)
        return self.add(f)

    def add(self, f: forms.Field) -> bool:
        made: list[int] = []
        ok = self.do(tr("Thêm trường"), lambda: made.append(forms.add(self.doc, f.page, f)), [f.page])
        if ok:
            self.tools.use("field", sticky=True)
            self.tools.select("field", f.page, made)
            self.tab.right.show_page("auto")
        return ok

    def chosen(self) -> list[forms.Field]:
        return self.tools.items() if self.tools.sel.kind == "field" else []

    def properties(self) -> None:
        x = self.chosen()
        if not x:
            self.say(tr("Hãy chọn một trường trước"))
            self.tools.use("field", sticky=True)
            return
        if self.tools.name != "field":
            keep = self.tools.sel
            self.tools.use("field", sticky=True)
            self.tools.select("field", keep.page, keep.ids)
        self.tab.right.show_page("auto")

    def change(self, **kw: Any) -> bool:
        """New properties for the selected field."""
        x = self.chosen()
        if len(x) != 1:
            return False
        old = x[0]
        new = forms.Field(**{**old.__dict__, **kw})
        got: list[int] = []
        ok = self.do(tr("Thuộc tính trường"), lambda: got.append(forms.change(self.doc, old.page, old.xref, new)), [old.page])
        if ok:
            self.tools.select("field", old.page, got)
        return ok

    def delete(self) -> None:
        x = self.chosen()
        if x and self.do(tr("Xóa trường"), lambda: forms.delete(self.doc, x[0].page, [f.xref for f in x]), [x[0].page]):
            self.tools.clear()

    def highlight(self, on: bool) -> None:
        self.tab.show_fields = on
        self.view.viewport().update()

    # ------------------------------------------------------------ fill
    def click(self, i: int, f: forms.Field) -> None:
        """A click on a field with the select tool or the hand: fill it in."""
        if f.kind == "signature":
            if f.signed:
                self.hub.protect.verify()
            else:
                self.hub.protect.sign(f.name)
            return
        if f.kind == "button":
            if f.action:
                self.hub.view.open_url(f.action)
            else:
                self.say(tr("Nút này không có liên kết; MiniPDF không chạy mã script trong PDF"))
            return
        if f.read_only or not self.tab.may_change("form"):
            return
        if f.kind == "check":
            self.set_value(i, f, not f.checked)
        elif f.kind == "radio":
            if not f.checked:
                self.set_value(i, f, True)
        elif f.kind == "text":
            st = TextStyle(size=f.size or min(12.0, f.rect.height * 0.7), color=f.color)
            many = bool(f.flags & forms.MULTILINE)
            self.hub.edit.open_editor(i, f.rect, f.value, st, lambda t: self.set_value(i, f, t) if t is not None and t != f.value else None, single=not many, grow=False)
        else:
            m = QMenu(self.tab)
            for c in f.choices:
                a = m.addAction(c, lambda c=c: self.set_value(i, f, c))
                a.setCheckable(True)
                a.setChecked(c == f.value)
            m.aboutToHide.connect(m.deleteLater)
            m.exec(QCursor.pos())

    def set_value(self, i: int, f: forms.Field, value: Any) -> bool:
        others = [x.page for x in forms.every(self.doc) if x.name == f.name] if f.kind == "radio" else [i]
        return self.do(tr("Điền biểu mẫu"), lambda: forms.set_value(self.doc, i, f.xref, value), sorted(set(others)), "form")

    def _any(self) -> bool:
        if forms.every(self.doc):
            return True
        self.say(tr("Tài liệu không có trường biểu mẫu nào"))
        return False

    def reset(self) -> None:
        if self._any() and self.tab.ask(tr("Xóa dữ liệu"), tr("Xóa nội dung đã điền trong mọi trường? Có thể Hoàn tác.")):
            self.do(tr("Xóa dữ liệu biểu mẫu"), lambda: forms.reset(self.doc), self._pages(), "form")

    def _pages(self) -> list[int]:
        return sorted({f.page for f in forms.every(self.doc)})

    def flatten(self) -> None:
        if self._any() and self.tab.ask(tr("Gộp vào trang"), tr("Các trường sẽ thành nội dung trang và không điền được nữa. Bạn vẫn có thể Hoàn tác trước khi đóng tệp. Tiếp tục?")):
            self.do(tr("Gộp biểu mẫu vào trang"), lambda: self.doc.bake(annots=False, widgets=True), None)

    # ------------------------------------------------------------ data
    def export_data(self) -> None:
        if not self._any():
            return
        from PySide6.QtWidgets import QFileDialog

        out, chosen = QFileDialog.getSaveFileName(self.tab, tr("Xuất dữ liệu biểu mẫu"), self.start(".json"), ";;".join(DATA_FILES.values()))
        if out:
            ext = next((e for e in DATA_FILES if out.lower().endswith("." + e)), "") or next(e for e, t in DATA_FILES.items() if t == (chosen or DATA_FILES["json"]))
            self.write_data(out if out.lower().endswith("." + ext) else f"{out}.{ext}", ext)

    def write_data(self, path: str, ext: str) -> bool:
        try:
            data = forms.export_data(self.doc, ext, self.tab.path.name if self.tab.path else "")
            safe_save(path, lambda tmp: tmp.write_bytes(data))
        except (OSError, ValueError) as exc:
            self.problem(tr("Xuất dữ liệu biểu mẫu"), exc)
            return False
        self.say(tr("Đã lưu {path}", path=path))
        return True

    def import_data(self) -> None:
        if not self._any() or not self.tab.may_change("form"):
            return
        p = self.ask_open(tr("Nhập dữ liệu biểu mẫu"), tr("Dữ liệu biểu mẫu") + " (*.json *.csv *.xfdf)")
        if p is not None:
            got = self.fill_from(p.read_bytes(), p.suffix.lower().lstrip("."))
            if got is not None:
                n, bad = got
                self.tab.info(tr("Đã điền {n} trường.", n=n) + ("\n\n" + tr("Không dùng được: {names}", names=", ".join(bad[:20])) if bad else ""))

    def fill_from(self, raw: bytes, ext: str) -> tuple[int, list[str]] | None:
        got: list[Any] = []
        ok = self.do(tr("Nhập dữ liệu biểu mẫu"), lambda: got.append(forms.fill(self.doc, forms.read_data(raw, ext))), self._pages(), "form")
        return got[0] if ok else None
