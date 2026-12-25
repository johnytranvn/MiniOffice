"""Undo, clipboard, format painter, selection, find and replace."""
from __future__ import annotations

import copy
import re
from typing import Any

from PySide6.QtCore import QMimeData, QRectF
from PySide6.QtGui import QImage, QPainter
from PySide6.QtWidgets import QApplication

from minioffice.i18n import tr
from minioffice.modules.slides import objects, transfer
from minioffice.modules.slides.animation import effects as fx
from minioffice.modules.slides.controllers.base import Controller
from minioffice.modules.slides.oox import FILLS, SPPR_ORDER, child, drop, local, put, tag, xml
from minioffice.modules.slides.render import RenderOptions, shape_id
from minioffice.modules.slides.textmodel import body_paras, body_runs

MIME = "application/x-minioffice-slides"
_clip: dict[str, Any] = {}      # shared by all open presentations: {"kind": "objects"|"slides", "data", "stamp"}


class EditController(Controller):
    painter_data: dict[str, Any] | None = None
    painter_stay = False
    _shift = 0

    # ------------------------------------------------------------ undo
    def undo(self) -> None:
        ed = self.tab.canvas.editor
        if ed is not None:
            if ed.td.doc.isUndoAvailable():
                ed.td.doc.undo()
                return
            self.tab.finish_editing()
        self.tab.undo.undo()

    def redo(self) -> None:
        ed = self.tab.canvas.editor
        if ed is not None and ed.td.doc.isRedoAvailable():
            ed.td.doc.redo()
            return
        self.tab.finish_editing()
        self.tab.undo.redo()

    # ------------------------------------------------------- clipboard
    def copy(self) -> bool:
        ed = self.tab.canvas.editor
        if ed is not None:
            c = ed.textCursor()
            if c.hasSelection():
                QApplication.clipboard().setText(c.selectedText().replace("\u2029", "\n").replace("\u2028", "\n"))
            return c.hasSelection()
        if self.tab.panel_focused() or not self.tab.sel.ids:
            return self.hub.slides.copy()
        els = self.tab.selected()
        _clip.clear()
        _clip.update(kind="objects", data=transfer.pack(self.slide.part, els), stamp=id(els), slide=id(self.slide._element))
        md = QMimeData()
        md.setData(MIME, str(id(els)).encode())
        text = "\n".join(t for t in ("\n".join("".join(r.text or "" for r in p.iter(tag("a:t"))) for p in e.iter(tag("a:p"))) for e in els) if t.strip())
        if text:
            md.setText(text)
        md.setImageData(self.picture_of(els))
        QApplication.clipboard().setMimeData(md)
        EditController._shift = 0
        self.say(tr("Đã sao chép {n} đối tượng", n=len(els)))
        return True

    def picture_of(self, els: list[Any], scale: float = 2.0) -> QImage:
        """A transparent picture of some objects."""
        r = objects.bounds([f for f in (self.frame(e) for e in els) if f is not None]).adjusted(-6, -6, 6, 6)
        r = QRectF(r) if not r.isNull() else QRectF(0, 0, 10, 10)
        scale = min(scale, 4000 / max(r.width(), r.height(), 1))
        img = QImage(max(1, int(r.width() * scale)), max(1, int(r.height() * scale)), QImage.Format.Format_ARGB32_Premultiplied)
        img.fill(0)
        p = QPainter(img)
        self.renderer.hints(p)
        p.scale(scale, scale)
        p.translate(-r.topLeft())
        for e in els:
            self.renderer.paint_element(p, e, self.own, RenderOptions(edit_mode=False))
        p.end()
        return img

    def cut(self) -> None:
        ed = self.tab.canvas.editor
        if ed is not None:
            if self.copy():
                ed.textCursor().removeSelectedText()
            return
        if self.tab.may_change() and self.copy():
            self.delete()

    def has_own(self) -> str:
        """"objects" or "slides" when the clipboard still holds what MiniPresentation put there."""
        md = QApplication.clipboard().mimeData() or QMimeData()
        return _clip.get("kind", "") if md is not None and md.hasFormat(MIME) and bytes(md.data(MIME).data()).decode() == str(_clip.get("stamp")) else ""

    def paste(self) -> None:
        if not self.tab.may_change():
            return
        ed = self.tab.canvas.editor
        md = QApplication.clipboard().mimeData() or QMimeData()
        if ed is not None:
            if md.hasText():
                ed.insert(md.text())
            return
        own = self.has_own()
        if own == "slides":
            self.hub.slides.paste()
        elif own == "objects":
            self.paste_objects()
        elif md.hasImage():
            self.paste_picture()
        elif md.hasUrls() and any(u.isLocalFile() for u in md.urls()):
            self.hub.insert.drop(md, self.tab.scene.paper.rect().center())
        elif md.hasText() and md.text().strip():
            self.paste_text()
        else:
            self.say(tr("Bộ nhớ tạm đang trống"))

    def paste_objects(self) -> None:
        if self.slide is None or not self.has_own():
            return
        EditController._shift += 1 if _clip.get("slide") == id(self.slide._element) else 0
        d = 16.0 * EditController._shift
        with self.tab.change(tr("Dán")):
            tree = objects.tree(self.slide)
            new = transfer.unpack(self.slide.part, _clip["data"])
            transfer.renumber(tree, new)
            for e in new:
                self._free_placeholder(e)
                objects.add(self.slide, e)
                f = self.renderer.frame(e, self.renderer.owner(self.slide))
                if f is not None and d:
                    f = copy.copy(f)
                    f.x, f.y = f.x + d, f.y + d
                    objects.set_frame(e, f)
        self.tab.sel.set([shape_id(objects.core(e)) for e in new])

    def _free_placeholder(self, e: Any) -> None:
        """A pasted title next to an existing one becomes a normal text box."""
        from minioffice.modules.slides.render import placeholder

        ph = placeholder(objects.core(e))
        if ph is None:
            return
        used = [placeholder(objects.core(o)) for o in objects.objects(self.slide)]
        if any(o is not None and o.get("type") == ph.get("type") and o.get("idx", "0") == ph.get("idx", "0") for o in used):
            ph.getparent().remove(ph)
            pr = child(objects.core(e), "spPr")
            if pr is not None and child(pr, "prstGeom", "custGeom") is None:
                put(pr, xml('<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'), SPPR_ORDER)

    def paste_picture(self) -> None:
        img = QApplication.clipboard().image()
        if not img.isNull():
            self.hub.insert.add_image(img)

    def paste_text(self) -> None:
        self.hub.insert.textbox_with(QApplication.clipboard().text().rstrip())

    def paste_special(self) -> None:
        from minioffice.modules.sheet.dialogs.edit_dialogs import ChoiceDialog

        if not self.tab.may_change():
            return
        md = QApplication.clipboard().mimeData() or QMimeData()
        options = {}
        if self.has_own() == "objects":
            options["objects"] = tr("Đối tượng, giữ định dạng và sửa được")
        if self.has_own() == "slides":
            options["slides"] = tr("Slide")
        if md.hasImage():
            options["picture"] = tr("Hình ảnh")
        if md.hasText() and md.text().strip():
            options["text"] = tr("Chỉ văn bản")
        if not options:
            self.tab.info(tr("Bộ nhớ tạm không có gì để dán vào slide."))
            return
        dlg = ChoiceDialog(tr("Dán đặc biệt"), options, self.tab)
        if self.tab.run(dlg):
            {"objects": self.paste_objects, "slides": self.hub.slides.paste, "picture": self.paste_picture, "text": self.paste_text}[dlg.value()]()

    def duplicate(self) -> None:
        """Ctrl+D: objects on the slide, or whole slides when the panel is in use."""
        if self.tab.panel_focused() or not self.tab.sel.ids:
            self.hub.slides.duplicate()
        else:
            self.duplicate_by(20, 20)

    def duplicate_by(self, dx: float, dy: float) -> None:
        els = self.els()
        if not els:
            return
        with self.tab.change(tr("Nhân bản")):
            new = objects.duplicate(self.slide, els, dx, dy, self.renderer, self.own)
            for e in new:
                self._free_placeholder(e)
        self.tab.sel.set([shape_id(objects.core(e)) for e in new])

    def delete(self) -> None:
        if self.tab.panel_focused():
            self.hub.slides.delete()
            return
        els = self.els()
        if not els:
            return
        if self.tab.sel.cells is not None and len(els) == 1:
            self.hub.table.clear_cells()
            return
        with self.tab.change(tr("Xóa đối tượng")):
            for e in els:
                e.getparent().remove(e)
            fx.prune(self.slide)
        self.tab.sel.clear()

    # --------------------------------------------------------- painter
    def painter(self, on: bool = True) -> None:
        if not on:
            self.painter_data = None
            self.tab.canvas.set_tool(None)
            return
        els = self.els(change=False)
        if not els:
            self.tab.sync_actions()
            return
        el = objects.core(els[0])
        d: dict[str, Any] = {"spPr": {}, "style": copy.deepcopy(child(el, "style"))}
        pr = child(el, "spPr")
        for c in pr if pr is not None else ():
            if local(c) in (*FILLS, "ln", "effectLst"):
                d["spPr"][local(c)] = copy.deepcopy(c)
        body = child(el, "txBody")
        if body is not None:
            runs, paras = body_runs(body), body_paras(body)
            d["rPr"] = copy.deepcopy(runs[0]) if runs else None
            d["pPr"] = copy.deepcopy(paras[0]) if paras else None
        self.painter_data = d
        self.tab.canvas.set_tool(("pick", self._paint_on))
        self.say(tr("Nhấp vào đối tượng cần áp dụng định dạng, Esc để thôi"))

    def _paint_on(self, sid: str | None) -> None:
        d = self.painter_data
        self.painter_data = None
        self.tab.canvas.set_tool(None)
        el = objects.find(self.slide, sid) if sid else None
        if d is None or el is None or not self.tab.may_change():
            return
        with self.tab.change(tr("Sao chép định dạng")):
            c = objects.core(el)
            pr = child(c, "spPr")
            if pr is not None:
                drop(pr, *(() if local(c) == "pic" else FILLS), "ln", "effectLst")
                for name, e in d["spPr"].items():
                    if local(c) != "pic" or name in ("ln", "effectLst"):
                        put(pr, copy.deepcopy(e), SPPR_ORDER)
            if d["style"] is not None and local(c) in ("sp", "cxnSp"):
                old = child(c, "style")
                if old is not None:
                    c.replace(old, copy.deepcopy(d["style"]))
                elif pr is not None:
                    pr.addnext(copy.deepcopy(d["style"]))
            body = child(c, "txBody")
            if body is not None and d.get("rPr") is not None:
                for r in body_runs(body):
                    link = child(r, "hlinkClick")
                    for a in list(r.attrib):
                        del r.attrib[a]
                    r[:] = [copy.deepcopy(x) for x in d["rPr"] if local(x) != "hlinkClick"]
                    for a, v in d["rPr"].attrib.items():
                        r.set(a, v)
                    if link is not None:
                        r.append(link)
                if d.get("pPr") is not None and d["pPr"].get("algn"):
                    for p in body_paras(body):
                        p.set("algn", d["pPr"].get("algn"))
        self.tab.sel.set([sid])

    # ------------------------------------------------------- selection
    def select_all(self) -> None:
        ed = self.tab.canvas.editor
        if ed is not None:
            c = ed.textCursor()
            c.select(c.SelectionType.Document)
            ed.setTextCursor(c)
            self.tab.format_changed()
        elif self.tab.panel_focused():
            self.tab.thumbs.selectAll()
        else:
            self.tab.sel.set([i.sid for i in self.tab.scene.shapes if not objects.is_hidden(i.el)])

    def select_objects(self) -> None:
        self.tab.canvas.set_tool(None)
        self.tab.canvas.setFocus()
        self.say(tr("Kéo một khung quanh các đối tượng để chọn"))

    # ------------------------------------------------- find and replace
    def find(self) -> None:
        self._dialog(False)

    def replace(self) -> None:
        self._dialog(True)

    def _dialog(self, replace: bool) -> None:
        from minioffice.modules.slides.dialogs.find_dialog import FindDialog

        if self.tab.find_dialog is None:
            self.tab.find_dialog = FindDialog(self.tab)
        self.tab.find_dialog.open_for(replace)

    @staticmethod
    def pattern(needle: str, case: bool, whole: bool) -> re.Pattern:
        p = re.escape(needle)
        return re.compile(rf"(?<!\w){p}(?!\w)" if whole else p, 0 if case else re.I)

    def matches(self, needle: str, case: bool = False, whole: bool = False, notes: bool = True) -> list[tuple[int, str, Any]]:
        """(slide index, object id or "" for notes, paragraph element) for every paragraph with a hit."""
        if not needle:
            return []
        pat, out = self.pattern(needle, case, whole), []
        for i, s in enumerate(self.doc.slides):
            for e in objects.objects(s):
                sid = shape_id(objects.core(e))
                out += [(i, sid, p) for p in e.iter(tag("a:p")) for _m in pat.finditer(_text(p))]
            if notes and s.has_notes_slide and s.notes_slide.notes_text_frame is not None:
                out += [(i, "", p) for p in s.notes_slide.notes_text_frame._txBody.iter(tag("a:p")) for _m in pat.finditer(_text(p))]
        return out

    def show_match(self, m: tuple[int, str, Any]) -> None:
        self.tab.go_to(m[0])
        if m[1]:
            self.tab.sel.set([m[1]])
        else:
            self.tab.show_notes(True)

    def replace_all(self, needle: str, new: str, case: bool = False, whole: bool = False, only: Any = None) -> int:
        """Replace in place, keeping the formatting of the first replaced letter."""
        pat = self.pattern(needle, case, whole)
        self.tab.finish_editing()
        if not self.tab.may_change():
            return 0
        n, done = 0, set()
        found = self.matches(needle, case, whole)
        with self.tab.change(tr("Thay thế"), whole=True):
            for _i, _sid, p in found if only is None else [only]:
                if id(p) not in done:
                    done.add(id(p))
                    n += _replace(p, pat, new, 1 if only is not None else 0)
        return n


def _text(p: Any) -> str:
    return "".join(t.text or "" for t in p.iter(tag("a:t")))


def _replace(p: Any, pat: re.Pattern, new: str, limit: int) -> int:
    texts = list(p.iter(tag("a:t")))
    full = "".join(t.text or "" for t in texts)
    hits = list(pat.finditer(full))[:limit or None]
    for m in reversed(hits):
        at, first = 0, True
        a, b = m.span()
        for t in texts:
            s = t.text or ""
            lo, hi = max(a, at), min(b, at + len(s))
            if lo < hi:
                t.text = s[:lo - at] + (new if first else "") + s[hi - at:]
                first = False
            at += len(s)
    return len(hits)


