"""Comments and markup: highlights, notes, text comments, drawings, stamps."""
from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

import pymupdf

from minioffice.i18n import tr
from minioffice.modules.pdf import annots, engines, textbox
from minioffice.modules.pdf.controllers.base import Controller
from minioffice.modules.pdf.controllers.edit_controller import IMAGE_FILES
from minioffice.modules.pdf.textbox import TextStyle

COLORS = {"highlight": "FFE24A", "underline": "1E8E3E", "strikeout": "D93025", "squiggly": "D93025"}


class AnnotController(Controller):
    def __init__(self, hub: Any) -> None:
        super().__init__(hub)
        self.look: dict[str, Any] = {**COLORS, "color": "D93025", "fill": "", "width": 1.5, "opacity": 1.0, "ink_color": "1A66FF", "ink_width": 2.0, "note": "FFCC33"}
        self.text_style = TextStyle(size=12, color="C5221F", fill="FFF8DC", border="C5221F", border_width=0.8, pad=3)
        self._stamp: dict[str, Any] = {}

    def author(self) -> str:
        return engines.setting("author", "") or self.tab.user_name()

    # ------------------------------------------------------------- add
    def markup(self, kind: str, on: bool = True) -> None:
        """Mark the selected text at once; without a selection the button switches the tool on."""
        rects = self.tools.text_rects()
        if rects:
            self.mark_text(kind, rects)
            self.tools.clear()
            self.tab.sync_actions()
        elif on and self.tab.may_change("annotate"):
            self.tools.use(kind, sticky=True)
        else:
            self.tools.use("select")

    def mark_text(self, kind: str, rects: list[tuple[int, list[pymupdf.Rect]]]) -> bool:
        def work() -> None:
            for i, rs in rects:
                if rs:
                    annots.markup(self.doc, i, kind, [r.quad for r in rs], self.look[kind], self.author())
        return self.do(annots.NAMES[annots.MARKUP[kind]], work, [i for i, _r in rects], "annotate")

    def place_note(self, i: int, p: pymupdf.Point) -> None:
        from minioffice.modules.pdf.dialogs.edit_dialogs import NoteDialog

        if not self.tab.may_change("annotate"):
            return
        dlg = NoteDialog(tr("Ghi chú mới"), "", parent=self.tab)
        if self.tab.run(dlg) and dlg.text():
            self.add_note(i, p, dlg.text())

    def add_note(self, i: int, p: pymupdf.Point, text: str) -> bool:
        return self.do(tr("Thêm ghi chú"), lambda: annots.note(self.doc, i, p, text, self.look["note"], self.author()), [i], "annotate")

    def new_text(self, i: int, where: Any) -> None:
        """Type a text comment on the page."""
        if isinstance(where, pymupdf.Point):
            where = self.hub.edit._upright(i, where, 180, self.text_style.size * 1.2 + 8)

        def done(text: str | None) -> None:
            if text and text.strip():
                self.add_text(i, where, text)
                self.tools.use("select")
        self.hub.edit.open_editor(i, where, "", self.text_style, done)

    def add_text(self, i: int, r: pymupdf.Rect, text: str) -> bool:
        return self.do(tr("Thêm chú thích chữ"), lambda: annots.free_text(self.doc, i, r, text, self.text_style, self.author()), [i], "annotate")

    def add_shape(self, i: int, kind: str, pts: list[pymupdf.Point]) -> bool:
        k = self.look
        fill = k["fill"] if kind in ("rect", "ellipse", "polygon") else ""
        return self.do(tr("Vẽ hình"), lambda: annots.shape(self.doc, i, kind, pts, k["color"], self.author(), k["width"], fill, k["opacity"]), [i], "annotate")

    def add_ink(self, i: int, stroke: list[tuple[float, float]]) -> bool:
        return self.do(tr("Vẽ tay"), lambda: annots.ink(self.doc, i, [stroke], self.look["ink_color"], self.author(), self.look["ink_width"]), [i], "annotate")

    # ---------------------------------------------------------- stamps
    def use_stamp(self, key: str) -> None:
        text, color = annots.STAMPS[key]
        self._use({"text": text, "color": color, "sub": f"{self.author()} - {datetime.now():%d/%m/%Y %H:%M}"})

    def _use(self, stamp: dict[str, Any]) -> None:
        if self.tab.may_change("annotate"):
            self._stamp = stamp
            self.tools.use("stamp")

    def custom_stamp(self) -> None:
        from minioffice.modules.pdf.dialogs.edit_dialogs import StampDialog

        dlg = StampDialog(self.author(), self.tab)
        if self.tab.run(dlg) and dlg.values()["text"]:
            self._use(dlg.values())

    def image_stamp(self) -> None:
        p = self.ask_open(tr("Chọn hình ảnh"), IMAGE_FILES)
        if p is not None:
            try:
                data = p.read_bytes()
                textbox.image_page(data)
            except Exception as exc:  # noqa: BLE001 - not a picture
                self.problem(tr("Con dấu"), ValueError(tr("Không đọc được hình ảnh: {exc}", exc=exc)))
                return
            self._use({"image": data, "text": Path(p).stem})

    def place_stamp(self, i: int, p: pymupdf.Point) -> bool:
        return bool(self._stamp) and self.do(tr("Đóng dấu"), lambda: annots.stamp(self.doc, i, p, self.author(), **self._stamp), [i], "annotate")

    # ---------------------------------------------------------- change
    def chosen(self, need: bool = True) -> list[annots.Info]:
        x = self.tools.items() if self.tools.sel.kind == "annot" else []
        if need and not x:
            self.say(tr("Hãy chọn một chú thích trước"))
        return x

    def open(self, i: int, a: annots.Info) -> None:
        """Read or change the text of a comment."""
        if a.type == pymupdf.PDF_ANNOT_REDACT:
            return
        if a.type == pymupdf.PDF_ANNOT_FREE_TEXT and not self.tab.read_only:
            if self.tab.may_change("annotate"):
                st = annots.style_of(a)
                self.hub.edit.open_editor(i, a.rect, a.text, st, lambda t: self.set_text(i, a.xref, t) if t is not None and t != a.text else None)
            return
        from minioffice.modules.pdf.dialogs.edit_dialogs import NoteDialog

        dlg = NoteDialog(a.name, a.text, tr("{who}, {when}", who=a.author or "?", when=a.when), self.tab.read_only, self.tab)
        if self.tab.run(dlg) and dlg.text() != a.text:
            self.set_text(i, a.xref, dlg.text())

    def set_text(self, i: int, xref: int, text: str) -> bool:
        return self.do(tr("Sửa chú thích"), lambda: annots.set_text(self.doc, i, xref, text), [i], "annotate")

    def set_props(self, **kw: Any) -> None:
        """Colour, fill, opacity, line width or author of the selected comments; without a selection, of the next ones."""
        x = self.chosen(False)
        if not x:
            if self.tools.name in COLORS and kw.get("color"):
                self.look[self.tools.name] = kw["color"]
            elif self.tools.name == "ink":
                self.look.update({"ink_" + k: v for k, v in kw.items() if k in ("color", "width")})
            else:
                self.look.update({k: v for k, v in kw.items() if k in self.look})
            return

        def work() -> None:
            for a in x:
                annots.set_props(self.doc, a.page, a.xref, **kw)
        self.do(tr("Thuộc tính chú thích"), work, [x[0].page], "annotate", f"props{sorted(kw)}{[a.xref for a in x]}")

    def set_style(self, **changes: Any) -> None:
        """Font, size or alignment of the selected text comment; without one, of the next."""
        x = [a for a in self.chosen(False) if a.type == pymupdf.PDF_ANNOT_FREE_TEXT]
        if not x:
            self.text_style = TextStyle(**{**self.text_style.__dict__, **changes})
            return
        st = TextStyle(**{**annots.style_of(x[0]).__dict__, **changes})
        self.text_style = TextStyle(**st.__dict__)
        self.do(tr("Thuộc tính chú thích"), lambda: annots.set_style(self.doc, x[0], st), [x[0].page], "annotate", f"style{x[0].xref}")

    def reply(self) -> None:
        from minioffice.modules.pdf.dialogs.edit_dialogs import NoteDialog

        x = self.chosen()
        if x and self.tab.may_change("annotate"):
            dlg = NoteDialog(tr("Trả lời"), "", x[0].text, parent=self.tab)
            if self.tab.run(dlg) and dlg.text():
                self.add_reply(x[0], dlg.text())

    def add_reply(self, a: annots.Info, text: str) -> bool:
        return self.do(tr("Trả lời"), lambda: annots.reply(self.doc, a.page, a.xref, text, self.author()), [a.page], "annotate")

    def delete(self) -> None:
        x = self.chosen()
        if x and self.do(tr("Xóa chú thích"), lambda: annots.delete(self.doc, x[0].page, [a.xref for a in x]), [x[0].page], "annotate"):
            self.tools.clear()

    def delete_one(self, i: int, xref: int) -> bool:
        return self.do(tr("Xóa chú thích"), lambda: annots.delete(self.doc, i, [xref]), [i], "annotate")

    # ------------------------------------------------------- all of them
    def jump(self, d: int) -> None:
        every = [a for a in annots.every(self.doc) if not a.reply_to]
        if not every:
            self.say(tr("Tài liệu không có chú thích"))
            return
        cur = self.chosen(False)
        if cur:
            k = next((n for n, a in enumerate(every) if a.xref == cur[0].xref), 0) + d
        else:
            k = next((n for n, a in enumerate(every) if a.page >= self.pno), 0)
        self.show(every[k % len(every)])

    def show(self, a: annots.Info) -> None:
        self.view.go_to(a.page, a.rect.tl)
        if self.tools.name != "select":
            self.tools.use("select")
        self.tools.select("annot", a.page, [a.xref])

    def export(self) -> None:
        text = annots.export_text(annots.every(self.doc))
        if not text:
            self.say(tr("Tài liệu không có chú thích"))
            return
        p = self.ask_save(tr("Xuất nhận xét"), self.start("_nhan_xet.txt"), "TXT (*.txt)", "txt")
        if p is not None:
            from minioffice.core.file_manager import safe_save

            safe_save(p, lambda tmp: tmp.write_text(text, encoding="utf-8-sig"), backup=False)
            self.say(tr("Đã lưu {path}", path=p))

    def flatten(self) -> None:
        if not annots.every(self.doc):
            self.say(tr("Tài liệu không có chú thích"))
            return
        if self.tab.ask(tr("Gộp vào trang"), tr("Mọi chú thích sẽ thành một phần của trang và không sửa riêng được nữa. Bạn vẫn có thể Hoàn tác trước khi đóng tệp. Tiếp tục?")):
            self.do(tr("Gộp vào trang"), lambda: annots.flatten(self.doc), None, "annotate")
