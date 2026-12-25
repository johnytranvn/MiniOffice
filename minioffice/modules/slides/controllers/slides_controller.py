"""Slides: adding, removing, order, layouts, sections, hiding, naming, copying and reusing."""
from __future__ import annotations

from pathlib import Path
from typing import Any

from PySide6.QtCore import QMimeData
from PySide6.QtWidgets import QApplication, QFileDialog, QInputDialog

from minioffice.i18n import tr
from minioffice.modules.slides import transfer
from minioffice.modules.slides.controllers import edit_controller as ec
from minioffice.modules.slides.controllers.base import Controller


class SlidesController(Controller):
    def chosen(self) -> list[int]:
        return self.tab.selected_slides()

    def last_layout(self) -> int:
        """Layout for a new slide: like the current one, but a content slide after a title slide."""
        s = self.slide
        layouts = list(self.doc.prs.slide_layouts)
        if s is None:
            return 0
        i = next((k for k, x in enumerate(layouts) if x.name == s.slide_layout.name), 1)
        return min(1, len(layouts) - 1) if i == 0 else i

    def add(self, layout: int | None = None) -> None:
        if not self.tab.may_change():
            return
        self.tab.finish_editing()
        at = self.tab.current_index() if len(self.doc) else -1
        with self.tab.change(tr("Thêm slide"), slides_changed=True):
            self.doc.add_slide(self.last_layout() if layout is None else layout, after=at)
        self.tab.go_to(at + 1)

    def duplicate(self) -> None:
        idx = self.chosen()
        if not idx or not self.tab.may_change():
            return
        self.tab.finish_editing()
        with self.tab.change(tr("Nhân bản slide"), slides_changed=True):
            for k, i in enumerate(idx):
                new = self.doc.duplicate_slide(i)
                cur = next(j for j, s in enumerate(self.doc.slides) if s.part is new.part)
                self.doc.move_slide(cur, idx[-1] + 1 + k)
        self.tab.go_to(idx[-1] + 1)

    def delete(self) -> None:
        idx = self.chosen()
        if not idx or not self.tab.may_change():
            return
        self.tab.finish_editing()
        with self.tab.change(tr("Xóa slide"), slides_changed=True):
            for i in reversed(idx):
                self.doc.delete_slide(i)
        self.tab.go_to(min(idx[0], len(self.doc) - 1))
        self.say(tr("Đã xóa {n} slide. Nhấn Ctrl+Z để lấy lại.", n=len(idx)))

    def move_to(self, idx: list[int], target: int) -> None:
        """Move slides so that they stand before the slide that is now at *target*."""
        if not self.tab.may_change():
            self.tab.panel.reload()
            return
        order = list(range(len(self.doc)))
        rest = [i for i in order if i not in idx]
        at = len([i for i in rest if i < target])
        new = rest[:at] + sorted(idx) + rest[at:]
        if new == order:
            return
        with self.tab.change(tr("Di chuyển slide"), slides_changed=True):
            for pos, i in enumerate(new):
                cur = order.index(i)
                if cur != pos:
                    self.doc.move_slide(cur, pos)
                    order.insert(pos, order.pop(cur))
        self.tab.go_to(at)
        self.tab.panel.select(list(range(at, at + len(idx))))

    def _shift(self, d: int) -> None:
        idx = self.chosen()
        if idx and 0 <= idx[0] + d and idx[-1] + d < len(self.doc):
            self.move_to(idx, idx[0] - 1 if d < 0 else idx[-1] + 2)

    def move_up(self) -> None:
        self._shift(-1)

    def move_down(self) -> None:
        self._shift(1)

    def move_first(self) -> None:
        self.move_to(self.chosen(), 0)

    def move_last(self) -> None:
        self.move_to(self.chosen(), len(self.doc))

    def hide(self, _on: bool = True) -> None:
        idx = self.chosen()
        if not idx or not self.tab.may_change():
            self.tab.sync_actions()
            return
        slides = [self.doc.slides[i] for i in idx]
        on = not all(self.doc.is_hidden(s) for s in slides)
        with self.tab.change(tr("Ẩn slide") if on else tr("Hiện slide"), slides=slides):
            for s in slides:
                self.doc.set_hidden(s, on)
        self.tab.panel.viewport().update()

    def rename(self) -> None:
        s = self.slide
        if s is None or not self.tab.may_change():
            return
        name, ok = QInputDialog.getText(self.tab, tr("Đổi tên slide"), tr("Tên slide (để trống để dùng tiêu đề):"), text=self.doc.slide_title(s))
        if ok:
            self.set_name(name)

    def set_name(self, name: str) -> None:
        with self.tab.change(tr("Đổi tên slide")):
            self.doc.rename_slide(self.slide, name)
        self.tab.panel.viewport().update()

    def reset(self) -> None:
        if not self.chosen() or not self.tab.may_change():
            return
        self.tab.finish_editing()
        slides = [self.doc.slides[i] for i in self.chosen()]
        with self.tab.change(tr("Đặt lại slide"), slides=slides):
            for s in slides:
                self.doc.reset_slide(s)

    def set_layout(self, index: int) -> None:
        if not self.chosen() or not self.tab.may_change():
            return
        self.tab.finish_editing()
        slides = [self.doc.slides[i] for i in self.chosen()]
        with self.tab.change(tr("Đổi bố cục"), slides=slides):
            for s in slides:
                self.doc.set_layout(s, self.doc.prs.slide_layouts[index])
        self.tab.refresh(everything=True)

    # ------------------------------------------------------- clipboard
    def copy(self) -> bool:
        idx = self.chosen()
        if not idx:
            return False
        data = [transfer.pack_slide(self.doc, self.doc.slides[i]) for i in idx]
        ec._clip.clear()
        ec._clip.update(kind="slides", data=data, stamp=id(data))
        md = QMimeData()
        md.setData(ec.MIME, str(id(data)).encode())
        QApplication.clipboard().setMimeData(md)
        self.say(tr("Đã sao chép {n} slide", n=len(idx)))
        return True

    def cut(self) -> None:
        if self.tab.may_change() and self.copy():
            self.delete()

    def paste(self) -> None:
        if self.hub.edit.has_own() != "slides":
            self.hub.edit.paste()
            return
        if self.tab.may_change():
            self.add_packed(ec._clip["data"], tr("Dán slide"))

    def add_packed(self, items: list[Any], text: str) -> None:
        self.tab.finish_editing()
        at = (self.chosen() or [-1])[-1] + 1
        with self.tab.change(text, slides_changed=True):
            for k, x in enumerate(items):
                transfer.unpack_slide(self.doc, x, at + k)
        self.tab.go_to(at)

    def reuse(self) -> None:
        if not self.tab.may_change():
            return
        path, _f = QFileDialog.getOpenFileName(self.tab, tr("Dùng lại slide từ tệp"), "", tr("Bản trình chiếu (*.pptx *.ppt *.odp)"))
        if path:
            self.reuse_from(Path(path))

    def reuse_from(self, path: Path) -> None:
        from minioffice.office_compatibility.document_importer import import_document
        from minioffice.ui.workers import run_task

        def done(got: Any) -> None:
            from minioffice.modules.slides.dialogs.slide_dialogs import PickSlidesDialog

            if got.module != "slides":
                self.tab.info(tr("Tệp này không phải bản trình chiếu."))
                return
            dlg = PickSlidesDialog(got.payload, tr("Chọn slide muốn dùng lại"), self.tab)
            if self.tab.run(dlg) and dlg.chosen():
                self.add_packed([transfer.pack_slide(got.payload, got.payload.slides[i]) for i in dlg.chosen()], tr("Dùng lại slide"))

        run_task(self.tab, tr("Đang đọc bản trình chiếu..."), lambda: import_document(path), done, lambda e: self.tab.info(tr("Không đọc được tệp: {exc}", exc=e)))

    # -------------------------------------------------------- sections
    def _sections(self) -> list[tuple[str, int]]:
        return [(name, idx[0]) for name, idx in self.doc.sections() if idx]

    def add_section(self) -> None:
        if self.slide is None or not self.tab.may_change():
            return
        name, ok = QInputDialog.getText(self.tab, tr("Thêm phần"), tr("Tên phần bắt đầu từ slide này:"), text=tr("Phần mới"))
        if ok:
            self.set_section(self.tab.current_index(), name.strip() or tr("Phần mới"))

    def set_section(self, first: int, name: str) -> None:
        with self.tab.change(tr("Thêm phần"), slides_changed=True):
            self.doc.set_sections([s for s in self._sections() if s[1] != first] + [(name, first)])

    def _here(self) -> int:
        """Index of the section that contains the current slide, or -1."""
        i = self.tab.current_index()
        return next((k for k, (_n, idx) in enumerate(self.doc.sections()) if i in idx), -1)

    def rename_section(self) -> None:
        k = self._here()
        if k < 0 or not self.tab.may_change():
            self.say(tr("Bản trình chiếu chưa chia phần"))
            return
        items = self._sections()
        name, ok = QInputDialog.getText(self.tab, tr("Đổi tên phần"), tr("Tên phần:"), text=items[k][0])
        if ok and name.strip():
            with self.tab.change(tr("Đổi tên phần"), slides_changed=True):
                items[k] = (name.strip(), items[k][1])
                self.doc.set_sections(items)

    def remove_section(self) -> None:
        k = self._here()
        if k < 0 or not self.tab.may_change():
            self.say(tr("Bản trình chiếu chưa chia phần"))
            return
        items = self._sections()
        items.pop(k)
        if k == 0 and items:
            items[0] = (items[0][0], 0)
        with self.tab.change(tr("Xóa phần"), slides_changed=True):
            self.doc.set_sections(items)

    def remove_sections(self) -> None:
        if self.tab.may_change():
            with self.tab.change(tr("Xóa mọi phần"), slides_changed=True):
                self.doc.set_sections([])

    def collapse_sections(self) -> None:
        self.tab.panel.collapse_all(True)

    def expand_sections(self) -> None:
        self.tab.panel.collapse_all(False)
