"""Text, pictures, links and other objects on the page; clipboard, undo."""
from __future__ import annotations

from typing import Any

import pymupdf
from PySide6.QtCore import QBuffer, QIODevice
from PySide6.QtGui import QGuiApplication, QImage
from PySide6.QtWidgets import QFileDialog

from minioffice.i18n import tr
from minioffice.modules.pdf import annots, content, forms, outline, textbox, textedit
from minioffice.modules.pdf.controllers.base import Controller
from minioffice.modules.pdf.pdf_io import PdfError
from minioffice.modules.pdf.textbox import TextStyle

Rect, Point = pymupdf.Rect, pymupdf.Point
IMAGE_FILES = tr("Hình ảnh") + " (*.png *.jpg *.jpeg *.bmp *.gif *.tif *.tiff *.webp)"


def png_of(im: QImage) -> bytes:
    buf = QBuffer()
    buf.open(QIODevice.OpenModeFlag.WriteOnly)
    im.save(buf, "PNG")
    return bytes(buf.data())


class EditController(Controller):
    def __init__(self, hub: Any) -> None:
        super().__init__(hub)
        self.style = TextStyle(size=12)              # look of the next text box
        self.whole = False                           # edit whole paragraphs instead of single lines
        self._image: bytes | None = None

    # ------------------------------------------------------------ undo
    def undo(self) -> None:
        self.tools.finish_editor()
        self.tab.undo.undo()

    def redo(self) -> None:
        self.tools.finish_editor()
        self.tab.undo.redo()

    # ------------------------------------------------------- selection
    def select_all(self) -> None:
        self.tools.select_all()

    def copy(self) -> None:
        clip = QGuiApplication.clipboard()
        items = self.tools.items()
        if items and self.tools.sel.kind == "object":
            if not self.tab.allowed("copy"):
                return
            o = items[0]
            text = textbox.parse(o.data)[0] if o.tag == "text" else ""
            if text:
                clip.setText(text)
            elif o.kind == "image":
                clip.setImage(QImage.fromData(content.image_bytes(self.doc, o.xref)[0]))
            else:
                self.snapshot(o.page, o.rect)
                return
        elif items and self.tools.sel.kind == "annot":
            clip.setText("\n".join(a.text for a in items))
        elif self.tools.text_parts():
            if not self.tab.allowed("copy"):
                return
            clip.setText(self.tools.selected_text())
        else:
            self.say(tr("Hãy chọn chữ hoặc đối tượng trước"))
            return
        self.say(tr("Đã sao chép"))

    def snapshot(self, i: int, r: Rect) -> None:
        """A picture of a part of the page, at 200 dpi."""
        if not self.tab.allowed("copy"):
            return
        from minioffice.modules.pdf.workspace.pdf_view import qimage

        page = self.doc[i]
        shown = (r * page.rotation_matrix).normalize()
        QGuiApplication.clipboard().setImage(qimage(page.get_pixmap(dpi=200, alpha=False, clip=shown)))
        self.say(tr("Đã chụp vùng chọn vào bộ nhớ tạm"))

    def paste(self) -> None:
        data = QGuiApplication.clipboard().mimeData()
        if not self.tab.may_change("modify"):
            return
        i = self.pno
        c = self.doc[i].rect.br / 2 * self.doc[i].derotation_matrix
        if data.hasImage():
            im = QImage(QGuiApplication.clipboard().image())
            if not im.isNull():
                self._image = png_of(im)
                self.place_image(i, None)
                return
        if data.hasText() and data.text().strip():
            text = data.text().strip()
            w, h = content.shown_size(self.doc[i], *textbox.size_of(text, self.style, min(400.0, self.doc[i].rect.width * 0.7)))
            self._put_text(i, Rect(c.x - w / 2, c.y - h / 2, c.x + w / 2, c.y + h / 2), text, self.style)
            return
        self.say(tr("Bộ nhớ tạm không có chữ hoặc hình ảnh"))

    # ---------------------------------------------------- text of the page
    def text_at(self, i: int, p: Point, whole: bool = False) -> None:
        """Open the line (or paragraph) under the mouse for editing."""
        o = content.at([o for o in self.tools.objects(i) if o.tag == "text"], p)
        if o is not None:
            self.tools.select("object", i, [o.index])
            self.edit_own_text()
            return
        line = textedit.find(self.doc, i, p, whole or self.whole)
        if line is None:
            self.say(tr("Không có chữ ở đây. Nếu là trang quét, hãy chạy Nhận dạng chữ (OCR) hoặc thêm hộp chữ mới."))
            return
        self.tab.last_line = line
        st = line.style

        def done(text: str | None) -> None:
            if text is not None and text != line.text:
                self.change_line(line, text)
        self.open_editor(i, line.rect, line.text, st, done, single=line.rows == 1)
        self.tab.right.sync()

    def change_line(self, line: textedit.Line, text: str, style: TextStyle | None = None) -> bool:
        used: list[str] = []
        ok = self.do(tr("Sửa chữ"), lambda: used.append(textedit.replace(self.doc, line, text, style)), [line.page])
        if ok and used[0]:
            self.say(tr("Phông gốc \"{old}\" thiếu ký tự nên đã dùng phông \"{new}\"", old=line.font.split("+")[-1], new=used[0]))
        return ok

    def restyle_line(self, **changes: Any) -> None:
        """New font, size or colour for the line that was clicked last with Edit Text."""
        line = self.tab.last_line
        if line is None:
            return
        st = TextStyle(**{**line.style.__dict__, **changes})
        if self.change_line(line, line.text, st):
            again = textedit.find(self.doc, line.page, Point(line.origin[0] + 2, line.origin[1] - st.size * 0.3), line.rows > 1)
            self.tab.last_line = again
            self.tab.right.sync()

    def open_editor(self, i: int, rect: Rect, text: str, st: TextStyle, done: Any, single: bool = False, grow: bool = True) -> Any:
        from minioffice.modules.pdf.workspace.editors import InlineEditor

        self.tools.finish_editor()
        self.tools.editor = InlineEditor(self.view, i, rect, text, done, st.family, st.size, st.bold, st.italic, st.color, single, grow)
        return self.tools.editor

    # ------------------------------------------------------- text boxes
    def new_text(self, i: int, where: Point | Rect) -> None:
        """Type a new text box at a point or in a frame."""
        page = self.doc[i]
        if isinstance(where, Point):
            w, h = content.shown_size(page, 220, self.style.size * self.style.spacing + 4)
            where = self._upright(i, where, w, h)

        def done(text: str | None) -> None:
            if text and text.strip():
                self._put_text(i, where, text, self.style)
        self.open_editor(i, where, "", self.style, done)

    def _upright(self, i: int, p: Point, w: float, h: float) -> Rect:
        """A box whose upper left corner, as the reader sees it, is *p*."""
        page = self.doc[i]
        q = p * page.rotation_matrix
        a, b = (h, w) if page.rotation in (90, 270) else (w, h)
        return (Rect(q.x, q.y, q.x + a, q.y + b) * page.derotation_matrix).normalize()

    def _fitted(self, i: int, rect: Rect, text: str, st: TextStyle) -> Rect:
        """The box grows downwards (for the reader) until the text fits."""
        page = self.doc[i]
        shown = (rect * page.rotation_matrix).normalize()
        need = textbox.size_of(text, st, shown.width)[1]
        return (Rect(shown.x0, shown.y0, shown.x1, shown.y0 + max(need, shown.height if st.fill or st.border else need)) * page.derotation_matrix).normalize()

    def _draw_text(self, i: int, rect: Rect, text: str, st: TextStyle) -> None:
        page = self.doc[i]
        w, h = content.shown_size(page, rect.width, rect.height)
        content.place(self.doc, i, textbox.text_page(text, st, w, h), rect, "text", textbox.dump(text, st, width=w, height=h))

    def _put_text(self, i: int, rect: Rect, text: str, st: TextStyle) -> bool:
        rect = self._fitted(i, rect, text, st)
        if self.do(tr("Thêm chữ"), lambda: self._draw_text(i, rect, text, st), [i]):
            self.tools.use("select")
            self.tools.select("object", i, [len(self.tools.objects(i)) - 1])
            return True
        return False

    def own_text(self) -> tuple[content.Placed, str, TextStyle] | None:
        """The selected text box, if exactly one is selected."""
        x = self.tools.items() if self.tools.sel.kind == "object" else []
        if len(x) != 1 or x[0].tag != "text":
            return None
        text, st, _d = textbox.parse(x[0].data)
        return x[0], text, st

    def edit_own_text(self) -> None:
        got = self.own_text()
        if got is None or not self.tab.may_change("modify"):
            return
        o, text, st = got

        def done(new: str | None) -> None:
            if new is not None and new != text:
                self.change_own(o, new, st)
        self.open_editor(o.page, o.rect, text, st, done)

    def change_own(self, o: content.Placed, text: str, st: TextStyle) -> bool:
        def work() -> None:
            rect = self._fitted(o.page, o.rect, text, st) if text.strip() else o.rect
            content.delete(self.doc, [o])
            if text.strip():
                self._draw_text(o.page, rect, text, st)
        if self.do(tr("Sửa hộp chữ"), work, [o.page], merge=f"box{o.page}"):
            n = len(self.tools.objects(o.page))
            self.tools.select("object", o.page, [n - 1] if text.strip() and n else [])
            return True
        return False

    def restyle_own(self, **changes: Any) -> None:
        """Change the look of the selected text box; without one, of the next box."""
        got = self.own_text()
        if got is None:
            self.style = TextStyle(**{**self.style.__dict__, **changes})
            return
        o, text, st = got
        st = TextStyle(**{**st.__dict__, **changes})
        self.style = TextStyle(**st.__dict__)
        self.change_own(o, text, st)

    # -------------------------------------------------------- pictures
    def add_image(self) -> None:
        p = self.ask_open(tr("Chọn hình ảnh"), IMAGE_FILES) if self.tab.may_change("modify") else None
        if p is not None:
            try:
                self._image = p.read_bytes()
                textbox.image_page(self._image)
            except Exception as exc:  # noqa: BLE001 - not a picture
                self.problem(tr("Thêm ảnh"), PdfError(tr("Không đọc được hình ảnh: {exc}", exc=exc)))
                return
            self.tools.use("image")

    def place_image(self, i: int, where: Point | Rect | None) -> bool:
        if self._image is None:
            return False
        src = textbox.image_page(self._image)
        page, r = self.doc[i], src[0].rect
        shown = page.rect
        if isinstance(where, Rect):
            box = (where * page.rotation_matrix).normalize()
            k = min(box.width / r.width, box.height / r.height)
            c = (box.tl + box.br) / 2
        else:
            k = min(1.0, shown.width * 0.6 / r.width, shown.height * 0.6 / r.height)
            c = where * page.rotation_matrix if where is not None else shown.br / 2
        w, h = r.width * k, r.height * k
        rect = (Rect(c.x - w / 2, c.y - h / 2, c.x + w / 2, c.y + h / 2) * page.derotation_matrix).normalize()
        if self.do(tr("Thêm ảnh"), lambda: content.place(self.doc, i, src, rect, "image"), [i]):
            self.tools.use("select")
            self.tools.select("object", i, [len(self.tools.objects(i)) - 1])
            return True
        return False

    def _chosen(self, need: bool = True) -> list[content.Placed]:
        x = self.tools.items() if self.tools.sel.kind == "object" else []
        if need and not x:
            self.say(tr("Hãy chọn một hình ảnh hoặc đối tượng trên trang trước"))
            if self.tools.name != "object" and not self.tab.read_only:
                self.tools.use("object", sticky=True)
        return x

    def replace_image(self) -> None:
        x = [o for o in self._chosen() if o.kind == "image" or o.tag == "image"]
        p = self.ask_open(tr("Thay ảnh"), IMAGE_FILES) if x and self.tab.may_change("modify") else None
        if p is not None:
            self.swap_image(x[0], p.read_bytes())

    def swap_image(self, o: content.Placed, data: bytes) -> bool:
        ok = self.do(tr("Thay ảnh"), lambda: content.replace_image(self.doc, o, data), [o.page])
        if ok:
            self.tools.select("object", o.page, [len(self.tools.objects(o.page)) - 1])
        return ok

    def save_image(self) -> None:
        x = [o for o in self._chosen() if o.kind == "image" or o.tag == "image"]
        if not x or not self.tab.allowed("copy"):
            return
        try:
            xref = x[0].xref if x[0].kind == "image" else next(im[0] for im in self.doc.get_page_images(x[0].page, full=True) if im[9])
            data, ext = content.image_bytes(self.doc, xref)
        except Exception as exc:  # noqa: BLE001
            self.problem(tr("Lưu ảnh"), exc)
            return
        out = QFileDialog.getSaveFileName(self.tab, tr("Lưu ảnh"), self.start(f"_{x[0].page + 1}.{ext}"), f"{ext.upper()} (*.{ext})")[0]
        if out:
            from minioffice.core.file_manager import safe_save

            safe_save(out, lambda tmp: tmp.write_bytes(data), backup=False)
            self.say(tr("Đã lưu {path}", path=out))

    # ---------------------------------------------------- any object
    def delete(self) -> None:
        s = self.tools.sel
        if not s.kind:
            self._chosen()
            return
        if s.kind == "annot":
            self.hub.annot.delete()
        elif s.kind == "field":
            self.hub.form.delete()
        elif s.kind == "link":
            self.do(tr("Xóa liên kết"), lambda: [outline.delete_link(self.doc, s.page, x) for x in s.ids], [s.page])
        else:
            x = self._chosen()
            self.do(tr("Xóa đối tượng"), lambda: content.delete(self.doc, x), [s.page])
        self.tools.clear()

    def move_by(self, dx: float, dy: float) -> None:
        """Move what is selected (page coordinates)."""
        s, items = self.tools.sel, self.tools.items()
        if not items:
            return
        what = {"annot": "annotate"}.get(s.kind, "modify")

        def work() -> None:
            for x in items:
                r = Rect(self.tools.rect_of(x)) + (dx, dy, dx, dy)
                if s.kind == "object":
                    content.transform(self.doc, x, pymupdf.Matrix(1, 0, 0, 1, dx, dy))
                elif s.kind == "annot":
                    annots.set_rect(self.doc, s.page, x.xref, r)
                elif s.kind == "field":
                    forms.move(self.doc, s.page, x.xref, r)
                else:
                    self._move_link(s.page, x, r)
        self._keep_selection(tr("Di chuyển"), work, what, f"move{s.kind}{s.page}{s.ids}")

    def _keep_selection(self, text: str, work: Any, what: str, merge: str = "") -> bool:
        """Links and fields can get new object numbers: they are found again by their place in the list."""
        s = self.tools.sel
        order = [x["xref"] if isinstance(x, dict) else getattr(x, "xref", 0) for x in self.tools._get(s.kind, s.page)] if s.kind in ("field", "link") else []
        places = [order.index(x) for x in s.ids if x in order]
        ok = self.do(text, work, [s.page], what, merge)
        if ok and places:
            now = [x["xref"] if isinstance(x, dict) else x.xref for x in self.tools._get(s.kind, s.page)]
            if any(x not in now for x in s.ids) and len(now) == len(order):
                new = [x for x in now if x not in order]
                self.tools.select(s.kind, s.page, [x for x in s.ids if x in now] + new)
        self.tab.selection_changed()
        return ok

    def _move_link(self, i: int, x: dict, r: Rect) -> None:
        page = self.doc[i]
        link = dict(x)
        link["from"] = r
        page.update_link(link)

    def set_rect(self, r: Rect) -> None:
        """New place and size of the one selected thing."""
        s, items = self.tools.sel, self.tools.items()
        if len(items) != 1:
            return
        x = items[0]
        own = self.own_text() if s.kind == "object" else None
        if own is not None:                         # a text box wraps anew instead of being stretched
            o, text, st = own

            def reflow() -> None:
                fitted = self._fitted(o.page, r, text, st)
                content.delete(self.doc, [o])
                self._draw_text(o.page, fitted, text, st)
            if self.do(tr("Đổi cỡ"), reflow, [o.page]):
                self.tools.select("object", o.page, [len(self.tools.objects(o.page)) - 1])
            return

        def work() -> None:
            if s.kind == "object":
                content.set_rect(self.doc, x, r)
            elif s.kind == "annot":
                annots.set_rect(self.doc, s.page, x.xref, r)
            elif s.kind == "field":
                forms.move(self.doc, s.page, x.xref, r)
            else:
                self._move_link(s.page, x, r)
        self._keep_selection(tr("Đổi cỡ"), work, "annotate" if s.kind == "annot" else "modify")

    def turn(self, degrees: float) -> None:
        x = self._chosen()
        if x:
            self.do(tr("Xoay đối tượng"), lambda: [content.turn(self.doc, o, degrees) for o in x], [x[0].page])

    def flip(self, horizontal: bool) -> None:
        x = self._chosen()
        if x:
            self.do(tr("Lật đối tượng"), lambda: [content.flip(self.doc, o, horizontal) for o in x], [x[0].page])

    def restack(self, front: bool) -> None:
        x = self._chosen()
        if x and self.do(tr("Đổi thứ tự"), lambda: content.restack(self.doc, x[0], front), [x[0].page]):
            self.tools.select("object", x[0].page, [len(self.tools.objects(x[0].page)) - 1 if front else 0])

    # ----------------------------------------------------------- links
    def new_link(self, i: int, r: Rect) -> None:
        from minioffice.modules.pdf.dialogs.edit_dialogs import LinkDialog

        dlg = LinkDialog(self.doc.page_count, parent=self.tab)
        if self.tab.run(dlg):
            url, to = dlg.values()
            self.do(tr("Thêm liên kết"), lambda: outline.add_link(self.doc, i, r, url, to), [i])

    def edit_link(self) -> None:
        from minioffice.modules.pdf.dialogs.edit_dialogs import LinkDialog

        x = self.tools.items() if self.tools.sel.kind == "link" else []
        if not x:
            return
        i = self.tools.sel.page
        dlg = LinkDialog(self.doc.page_count, x[0].get("uri", ""), x[0].get("page", -1), self.tab)
        if self.tab.run(dlg):
            url, to = dlg.values()
            self.do(tr("Sửa liên kết"), lambda: outline.change_link(self.doc, i, x[0]["xref"], url, to), [i])
