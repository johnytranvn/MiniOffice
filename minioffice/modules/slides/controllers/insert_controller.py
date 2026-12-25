"""Insert tab: shapes, text boxes, pictures, icons, diagrams, WordArt, links, symbols, dates, media and files."""
from __future__ import annotations

import copy
import io
import json
from pathlib import Path
from typing import Any

from PySide6.QtCore import QBuffer, QIODevice, QPointF, QRectF
from PySide6.QtGui import QColor, QImage, QPainterPath, QTransform
from PySide6.QtWidgets import QFileDialog, QInputDialog

from minioffice.i18n import tr
from minioffice.modules.slides import geometry, objects
from minioffice.modules.slides.controllers.base import Controller
from minioffice.modules.slides.oox import SPPR_ORDER, child, drop, gradient, local, put, solid, tag, xml
from minioffice.modules.slides.render import PX, Frame, nv, placeholder, shape_id
from minioffice.modules.slides.textmodel import body_runs, set_run_child
from minioffice.modules.slides.transfer import next_shape_id

IMAGES = (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp")
VIDEOS = {".mp4": "video/mp4", ".m4v": "video/mp4", ".mov": "video/quicktime", ".avi": "video/x-msvideo", ".wmv": "video/x-ms-wmv", ".webm": "video/webm"}
SOUNDS = {".mp3": "audio/mpeg", ".wav": "audio/wav", ".m4a": "audio/mp4", ".ogg": "audio/ogg", ".wma": "audio/x-ms-wma"}
EQ = "minioffice-equation:"
# name: (fill (stops or colour), outline, shadow)
WORDART: dict[str, tuple[Any, str | None, bool]] = {
    "solid1": ("accent1", None, False), "solid2": ("accent2", None, False), "shadow": ("dk1", None, True), "outline": ("lt1", "accent1", False),
    "grad1": ([(0, "accent1"), (1, "accent5")], None, False), "grad2": ([(0, "accent2"), (1, "accent4")], None, False),
    "gold": ([(0, "FFE08A"), (0.5, "D99A00"), (1, "8A5A00")], "7A4E00", False), "ice": ([(0, "DDF3FF"), (1, "3A9BDC")], "1F6FA8", False),
    "fire": ([(0, "FFD54A"), (0.6, "F26B1D"), (1, "B3150C")], None, True), "night": ([(0, "5B6B8C"), (1, "10182B")], None, True),
}


class InsertController(Controller):
    def __init__(self, hub: Any) -> None:
        super().__init__(hub)
        self.look: list[Any] = []          # default style for new shapes of this session

    def _ready(self) -> bool:
        if self.slide is None:
            self.say(tr("Bản trình chiếu chưa có slide"))
            return False
        return self.tab.may_change()

    # --------------------------------------------------- shapes, boxes
    def shape(self, key: str) -> None:
        """Choose a shape and drag it on the slide; a single click gives it the usual size."""
        if self._ready():
            self.tab.canvas.set_tool(("shape", key))
            self.say(tr("Kéo trên slide để vẽ, hoặc nhấp một lần để chèn cỡ mặc định"))

    def textbox(self) -> None:
        self.shape("textbox")

    def finish_tool(self, tool: tuple, rect: QRectF, start: QPointF, end: QPointF) -> None:
        self.tab.canvas.set_tool(None)
        small = rect.width() < 6 and rect.height() < 6
        if tool[0] == "table":
            if not small:
                self.hub.table.insert(max(1, round(rect.height() / 40)), max(1, round(rect.width() / 110)), rect)
            return
        key = tool[1]
        if key == "freeform":
            return
        if key in geometry.LINES:
            if small:
                end = start + QPointF(150, 0)
            f = Frame(min(start.x(), end.x()), min(start.y(), end.y()), abs(end.x() - start.x()), abs(end.y() - start.y()), 0, end.x() < start.x(), end.y() < start.y())
        elif key == "textbox":
            f = Frame(start.x(), start.y(), 260, 37) if small else Frame(rect.x(), rect.y(), max(40.0, rect.width()), max(37.0, rect.height()))
        else:
            if small:
                from minioffice.modules.writer import shapes_lib

                w, h = shapes_lib.default_size(key) if key in shapes_lib.SHAPES else (140, 100)
                f = Frame(start.x(), start.y(), w * 1.2, h * 1.2)
            else:
                f = Frame(rect.x(), rect.y(), max(4.0, rect.width()), max(4.0, rect.height()))
        self.put_shape(key, f, glue=(start, end))

    def put_shape(self, key: str, f: Frame, text: str = "", glue: tuple | None = None) -> str:
        with self.tab.change(tr("Thêm hộp văn bản") if key == "textbox" else tr("Thêm hình")):
            el = objects.new_shape(self.slide, key, f, text)
            pr = child(el, "spPr")
            if key != "textbox":
                for c in self.look:
                    if local(el) == "sp" or local(c) == "ln":
                        put(pr, copy.deepcopy(c), SPPR_ORDER)
            elif glue is not None:
                put(el.find(".//" + tag("a:bodyPr")), xml("<a:spAutoFit/>"), ["spAutoFit"])
            if local(el) == "cxnSp" and glue is not None:
                self._glue(el, *glue)
        sid = shape_id(el)
        self.tab.sel.set([sid])
        if key == "textbox" and not text:
            item = self.tab.scene.item_of(sid)
            if item is not None:
                self.tab.canvas.edit_text(item)
        return sid

    def _glue(self, el: Any, start: QPointF, end: QPointF) -> None:
        """Connect the ends of a new connector to the shapes under them."""
        cnv = child(child(el, "nvCxnSpPr"), "cNvCxnSpPr")
        f = self.frame(el)
        pts = [start, end]
        for k, name in ((0, "stCxn"), (1, "endCxn")):
            best = None
            for i in self.tab.scene.shapes:
                if i.kind == "line":
                    continue
                g = i.frame
                for idx, q in enumerate(((g.w / 2, 0), (0, g.h / 2), (g.w / 2, g.h), (g.w, g.h / 2))):
                    at = g.transform().map(QPointF(*q))
                    d = (at - pts[k]).manhattanLength()
                    if d < 18 and (best is None or d < best[0]):
                        best = (d, i.sid, idx, at)
            if best is not None:
                cnv.append(xml(f'<a:{name} id="{best[1]}" idx="{best[2]}"/>'))
                pts[k] = best[3]
        a, b = pts
        f = Frame(min(a.x(), b.x()), min(a.y(), b.y()), abs(a.x() - b.x()), abs(a.y() - b.y()), 0, a.x() > b.x(), a.y() > b.y())
        objects.set_frame(el, f)

    def textbox_with(self, text: str) -> None:
        if not self._ready():
            return
        r = self.tab.scene.paper.rect()
        w = r.width() * (0.7 if len(text) > 60 else 0.4)
        n = max(1, sum(1 + len(t) * 10 / w for t in text.split("\n")))
        self.put_shape("textbox", Frame(r.center().x() - w / 2, r.center().y() - 40, w, max(37.0, n * 24 + 12)), text)

    # -------------------------------------------------------- pictures
    def ask_image(self) -> str:
        return QFileDialog.getOpenFileName(self.tab, tr("Chèn hình ảnh"), "", tr("Hình ảnh (*.png *.jpg *.jpeg *.gif *.bmp *.tif *.tiff *.webp)"))[0]

    def image(self) -> None:
        if self._ready():
            path = self.ask_image()
            if path:
                self.add_file(path)

    def add_file(self, path: str, at: QPointF | None = None) -> bool:
        """A picture from a file; fills an empty picture placeholder when there is one."""
        img = QImage(path)
        if img.isNull() or Path(path).suffix.lower() == ".webp":
            from PIL import Image

            try:
                buf = io.BytesIO()
                Image.open(path).convert("RGBA").save(buf, "PNG")
                buf.seek(0)
            except Exception as exc:  # noqa: BLE001 - any unreadable picture
                self.tab.info(tr("Không chèn được hình: {exc}", exc=exc))
                return False
            data: Any = buf
        else:
            data = path
        return self._add(data, at, Path(path).name)

    def add_image(self, img: QImage, at: QPointF | None = None, name: str = "") -> bool:
        buf = QBuffer()
        buf.open(QIODevice.OpenModeFlag.WriteOnly)
        img.save(buf, "PNG")
        return self._add(io.BytesIO(bytes(buf.data().data())), at, name)

    def _add(self, data: Any, at: QPointF | None, name: str) -> bool:
        if not self._ready():
            return False
        self.tab.finish_editing()
        try:
            with self.tab.change(tr("Chèn hình ảnh")):
                pic = self.doc.add_picture(self.slide, data)
                el = pic._element
                if name:
                    nv(el).set("descr", name)
                holder = self._empty_holder()
                if holder is not None and at is None:
                    f, p = self.frame(holder), self.frame(el)
                    k = min(f.w / p.w, f.h / p.h)
                    objects.set_frame(el, Frame(f.x + (f.w - p.w * k) / 2, f.y + (f.h - p.h * k) / 2, p.w * k, p.h * k))
                    holder.getparent().remove(holder)
                elif at is not None:
                    f = self.frame(el)
                    f.x, f.y = at.x() - f.w / 2, at.y() - f.h / 2
                    objects.set_frame(el, f)
        except Exception as exc:  # noqa: BLE001 - any unreadable picture
            self.tab.info(tr("Không chèn được hình: {exc}", exc=exc))
            return False
        self.tab.sel.set([shape_id(el)])
        return True

    def _empty_holder(self) -> Any | None:
        for e in objects.objects(self.slide):
            ph = placeholder(e)
            if local(e) == "sp" and ph is not None and ph.get("type", "obj") in ("pic", "obj") and not any((t.text or "").strip() for t in e.iter(tag("a:t"))):
                if ph.get("type") == "pic" or shape_id(e) in self.tab.sel.ids:
                    return e
        return None

    def image_url(self) -> None:
        if not self._ready():
            return
        url, ok = QInputDialog.getText(self.tab, tr("Hình ảnh từ địa chỉ web"), tr("Địa chỉ ảnh (https://...):"))
        url = url.strip()
        if not ok or not url:
            return
        if not url.lower().startswith("https://"):
            self.tab.info(tr("Chỉ hỗ trợ địa chỉ bắt đầu bằng https://"))
            return
        from minioffice.ui.workers import run_task

        def work() -> bytes:
            from urllib.request import Request, urlopen

            with urlopen(Request(url, headers={"User-Agent": "Mozilla/5.0 (MiniOffice)"}), timeout=20) as r:  # noqa: S310 - https only
                data = r.read(25_000_001)
            if len(data) > 25_000_000:
                raise ValueError(tr("Ảnh lớn hơn 25 MB"))
            return data

        def done(data: bytes) -> None:
            img = QImage.fromData(data)
            if img.isNull():
                self.tab.info(tr("Địa chỉ này không trả về một hình ảnh."))
            else:
                self.add_image(img)

        run_task(self.tab, tr("Đang tải ảnh..."), work, done, lambda e: self.tab.info(tr("Không tải được ảnh: {exc}", exc=e)))

    def drop(self, md: Any, at: QPointF) -> None:
        if not self._ready():
            return
        files = [u.toLocalFile() for u in md.urls() if u.isLocalFile()]
        for k, path in enumerate(files):
            ext = Path(path).suffix.lower()
            if ext in IMAGES:
                self.add_file(path, at + QPointF(20 * k, 20 * k))
            elif ext in VIDEOS or ext in SOUNDS:
                self.media(path)
            else:
                self.say(tr("Không chèn được loại tệp này: {name}", name=Path(path).name))
        if not files and md.hasImage():
            self.add_image(QImage(md.imageData()), at)

    # ------------------------------------------------- icons, diagrams
    def icon(self) -> None:
        from minioffice.modules.sheet.dialogs.insert_dialogs import IconDialog

        if self._ready():
            dlg = IconDialog(self.tab)
            if self.tab.run(dlg) and dlg.name():
                self.add_icon(dlg.name(), dlg.color()[1:].upper())

    def add_icon(self, name: str, color: str = "accent1") -> None:
        """A built-in icon as a group of free-form shapes."""
        from minioffice.modules.slides.resources.icons import outlines

        r, size = self.tab.scene.paper.rect(), 110.0
        t = QTransform().translate(r.center().x() - size / 2, r.center().y() - size / 2).scale(size / 24, size / 24)
        with self.tab.change(tr("Chèn biểu tượng")):
            els = []
            for path, how in outlines(name):
                p: QPainterPath = t.map(path)
                if how == "line":
                    els.append(objects.freeform(self.slide, p, color, 1.7 * size / 24, name=tr("Biểu tượng")))
                else:
                    els.append(objects.freeform(self.slide, p, "FFFFFF" if how == "white" else color, 0 if how != "white" else 1.7 * size / 24, fill=how != "white",
                                                name=tr("Biểu tượng"), alpha=0.35 if how == "soft" else 1.0))
            el = els[0] if len(els) == 1 else objects.group(self.slide, els, self.renderer, self.own)
            objects.set_keep_ratio(el, True)
        self.tab.sel.set([shape_id(el)])

    def smartart(self, layout: str = "") -> None:
        from minioffice.modules.slides.dialogs.insert_dialogs import SmartArtDialog

        if self._ready():
            dlg = SmartArtDialog(layout or "process", None, self.own.theme, self.tab)
            if self.tab.run(dlg):
                self.add_smartart(*dlg.values())

    def add_smartart(self, layout: str, items: list[str], color: QColor, replace: Any | None = None) -> None:
        from minioffice.modules.slides import smartart

        r = self.tab.scene.paper.rect()
        area = QRectF(r.width() * 0.08, r.height() * 0.24, r.width() * 0.84, r.height() * 0.66)
        if replace is not None:
            f = self.frame(replace)
            area = f.rect()
        with self.tab.change(tr("Chèn SmartArt")):
            el = smartart.build(self.slide, layout, items, color, area)
            if replace is not None:
                replace.addprevious(el)
                replace.getparent().remove(replace)
        self.tab.sel.set([shape_id(el)])

    def edit_smartart(self) -> None:
        from minioffice.modules.slides import smartart
        from minioffice.modules.slides.dialogs.insert_dialogs import SmartArtDialog

        for e in self.els():
            s = smartart.spec_of(e)
            if s is not None:
                dlg = SmartArtDialog(s["layout"], s, self.own.theme, self.tab)
                if self.tab.run(dlg):
                    self.add_smartart(*dlg.values(), replace=e)
                return
        self.say(tr("Hãy chọn một sơ đồ được tạo bằng SmartArt của MiniOffice"))

    # ------------------------------------------------------------ text
    def wordart(self, key: str = "solid1", text: str = "") -> None:
        if not self._ready():
            return
        r = self.tab.scene.paper.rect()
        with self.tab.change(tr("Chèn chữ nghệ thuật")):
            el = objects.new_shape(self.slide, "textbox", Frame(r.width() * 0.15, r.height() * 0.42, r.width() * 0.7, 88), text or tr("Chữ của bạn"))
            nv(el).set("name", f"{tr('Chữ nghệ thuật')} {shape_id(el)}")
            body = child(el, "txBody")
            for p in body.iter(tag("a:pPr")):
                p.set("algn", "ctr")
            for p in [p for p in body if local(p) == "p" and child(p, "pPr") is None]:
                p.insert(0, xml('<a:pPr algn="ctr"/>'))
            self._wordart(body, key)
            for r_ in body_runs(body):
                r_.set("sz", "5400")
                r_.set("b", "1")
        self.tab.sel.set([shape_id(el)])

    @staticmethod
    def _wordart(body: Any, key: str) -> None:
        fill, line, shadow = WORDART[key]
        for r in body_runs(body):
            drop(r, "ln", "solidFill", "gradFill", "effectLst")
            if line:
                ln = xml('<a:ln w="12700"/>')
                ln.append(solid(line))
                set_run_child(ln)(r)
            set_run_child(gradient(fill, 90) if isinstance(fill, list) else solid(fill))(r)
            if shadow:
                set_run_child(xml('<a:effectLst><a:outerShdw blurRad="38100" dist="38100" dir="2700000" algn="tl"><a:srgbClr val="000000"><a:alpha val="43000"/></a:srgbClr>'
                                  '</a:outerShdw></a:effectLst>'))(r)

    def wordart_style(self, key: str) -> None:
        """Give the text of the selected objects a WordArt look."""
        self.tab.finish_editing(select=True)
        if self.els():
            with self.tab.change(tr("Kiểu chữ nghệ thuật")):
                for b in self.hub.txt.bodies():
                    self._wordart(b, key)

    def symbol(self) -> None:
        from minioffice.modules.writer.dialogs import SymbolDialog

        if self._ready():
            dlg = SymbolDialog(self.tab)
            dlg.picked.connect(self.hub.txt.insert)
            self.tab.run(dlg)

    def equation(self) -> None:
        from minioffice.modules.writer.equation import ParseError, parse
        from minioffice.modules.writer.insert_objects import EquationDialog

        if not self._ready():
            return
        old = next((e for e in self.tab.selected() if (nv(objects.core(e)).get("descr") or "").startswith(EQ)), None)
        dlg = EquationDialog(json.loads(nv(objects.core(old)).get("descr")[len(EQ):]) if old is not None else "", 28, self.tab)
        if not self.tab.run(dlg):
            return
        source = dlg.edit.text().strip()
        try:
            parse(source)
        except ParseError:
            if source:
                self.tab.info(tr("Phương trình chưa đúng cú pháp nên không được chèn."))
            return
        self.add_equation(source, old)

    def add_equation(self, source: str, replace: Any | None = None) -> None:
        from minioffice.modules.writer.equation import parse, render

        dark = (self.own.theme.get("tx1") or QColor("black")).name()
        img = render(parse(source), 28, dark)
        f = self.frame(replace) if replace is not None else None
        big = render(parse(source), 84, dark)
        w, h = img.width() / img.devicePixelRatio() * 96 / 72 * 0.75, img.height() / img.devicePixelRatio() * 96 / 72 * 0.75
        big.setDevicePixelRatio(1)
        with self.tab.change(tr("Phương trình")):
            if not self.add_image(big):
                return
            el = objects.core(self.tab.selected()[0])
            nv(el).set("descr", EQ + json.dumps(source, ensure_ascii=False))
            nv(el).set("name", f"{tr('Phương trình')} {shape_id(el)}")
            c = f.rect().center() if f is not None else self.tab.scene.paper.rect().center()
            if f is not None:
                h, w = f.h, f.h * w / max(1.0, h)
                replace.getparent().remove(replace)
            objects.set_frame(el, Frame(c.x() - w / 2, c.y() - h / 2, w, h))
        self.tab.sel.set([shape_id(el)])

    # ---------------------------------------------------------- fields
    def date(self) -> None:
        from minioffice.modules.slides.dialogs.insert_dialogs import DateDialog

        if self._ready():
            dlg = DateDialog(self.tab)
            if self.tab.run(dlg):
                text, live = dlg.values()
                self.field("datetime1", text) if live else self.hub.txt.insert(text)

    def slide_number(self) -> None:
        """At the cursor while typing; otherwise the slide-number box of the layout on every slide."""
        if not self._ready():
            return
        if self.tab.canvas.editor is not None:
            self.field("slidenum", str(self.own.number or 1))
        else:
            self.header_footer()

    def field(self, kind: str, text: str) -> None:
        """Insert a field PowerPoint keeps up to date."""
        from minioffice.modules.slides.textmodel import P_FLD

        ed = self.tab.canvas.editor
        if ed is None:
            self.textbox_with(" ")
            items = self.tab.canvas.items_selected()
            self.tab.canvas.edit_text(items[0], select_all=True)
            ed = self.tab.canvas.editor
        c = ed.textCursor()
        f = c.charFormat()
        f.setProperty(P_FLD, f"{kind}|")
        c.insertText(text, f)
        ed.setTextCursor(c)

    def header_footer(self) -> None:
        from minioffice.modules.slides.dialogs.slide_dialogs import HeaderFooterDialog

        if self._ready():
            self.tab.finish_editing()
            dlg = HeaderFooterDialog(self.tab)
            if self.tab.run(dlg):
                self.set_footer(**dlg.values())

    def set_footer(self, date: str | None = None, live: bool = True, number: bool = False, footer: str | None = None, skip_title: bool = False, everywhere: bool = True) -> None:
        """Date, slide number and footer boxes; None/False removes them."""
        slides = list(self.doc.slides) if everywhere else [self.slide]
        with self.tab.change(tr("Đầu trang và chân trang"), slides=slides):
            for s in slides:
                hide = skip_title and s.slide_layout is self.doc.prs.slide_layouts[0]
                self._footer(s, "dt", None if hide else date, live)
                self._footer(s, "sldNum", "" if number and not hide else None, True)
                self._footer(s, "ftr", None if hide else footer, False)

    def _footer(self, slide: Any, kind: str, text: str | None, live: bool) -> None:
        for e in objects.objects(slide):
            if placeholder(e) is not None and placeholder(e).get("type") == kind:
                e.getparent().remove(e)
        if text is None:
            return
        src = next((e for e in slide.slide_layout._element.cSld.spTree if isinstance(e.tag, str) and placeholder(e) is not None and placeholder(e).get("type") == kind), None)
        n = next_shape_id(objects.tree(slide))
        idx = placeholder(src).get("idx", "10") if src is not None else {"dt": "10", "ftr": "11", "sldNum": "12"}[kind]
        name = {"dt": tr("Ngày"), "ftr": tr("Chân trang"), "sldNum": tr("Số slide")}[kind]
        if live:
            ftype = "slidenum" if kind == "sldNum" else "datetime1"
            body = f'<a:fld id="{{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}}" type="{ftype}"><a:rPr/><a:t>{objects.esc(text) or "‹#›"}</a:t></a:fld>'
        else:
            body = f"<a:r><a:rPr/><a:t>{objects.esc(text)}</a:t></a:r>"
        place = ""
        if src is None:  # the layout has no such box: a place at the bottom of the slide
            w, h = self.renderer.slide_w, self.renderer.slide_h
            x = {"dt": 0.05, "ftr": 0.33, "sldNum": 0.72}[kind]
            place = f'<a:xfrm><a:off x="{int(w * x)}" y="{int(h * 0.92)}"/><a:ext cx="{int(w * (0.34 if kind == "ftr" else 0.23))}" cy="{int(h * 0.055)}"/></a:xfrm>'
        objects.add(slide, xml(f'<p:sp><p:nvSpPr><p:cNvPr id="{n}" name="{name} {n}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="{kind}" sz="quarter" idx="{idx}"/>'
                               f'</p:nvPr></p:nvSpPr><p:spPr>{place}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>{body}<a:endParaRPr/></a:p></p:txBody></p:sp>'))

    # ----------------------------------------------------------- links
    def link_info(self) -> tuple[str, str]:
        """("url"|"slide"|"action"|"", target) of the current selection."""
        ed = self.tab.canvas.editor
        node = None
        if ed is not None:
            from minioffice.modules.slides.textmodel import xml_of

            node = child(xml_of(ed.raw_rpr(), "rPr"), "hlinkClick")
        else:
            for e in self.tab.selected():
                c = objects.core(e)
                node = child(nv(c), "hlinkClick")
                if node is None:
                    node = next(c.iter(tag("a:hlinkClick")), None)
                if node is not None:
                    break
        if node is None:
            return "", ""
        act = node.get("action", "")
        rel = self.slide.part.rels._rels.get(node.get(tag("r:id"), ""))
        if "hlinksldjump" in act and rel is not None:
            i = next((k for k, s in enumerate(self.doc.slides) if s.part is rel.target_part), 0)
            return "slide", str(i)
        if "hlinkshowjump" in act:
            return "action", act.rpartition("=")[2]
        return ("url", rel.target_ref) if rel is not None and rel.is_external else ("", "")

    def link(self) -> None:
        from minioffice.modules.slides.dialogs.insert_dialogs import LinkDialog

        if not self._ready():
            return
        if self.tab.canvas.editor is None and not self.tab.sel.ids:
            self.say(tr("Hãy chọn chữ hoặc đối tượng cần gắn liên kết"))
            return
        dlg = LinkDialog(self.link_info(), self.doc, self.tab)
        if self.tab.run(dlg):
            self.set_link(*dlg.values())

    def set_link(self, kind: str, target: str = "", tip: str = "") -> None:
        """Link the selected text while typing, otherwise the whole object. kind "" removes the link."""
        rtype = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
        t = f' tooltip="{objects.esc(tip)}"' if tip else ""

        def node() -> Any | None:
            if kind == "url":
                rid = self.slide.part.relate_to(target, rtype + "hyperlink", is_external=True)
                return xml(f'<a:hlinkClick r:id="{rid}"{t}/>')
            if kind == "slide":
                rid = self.slide.part.relate_to(self.doc.slides[int(target)].part, rtype + "slide")
                return xml(f'<a:hlinkClick r:id="{rid}" action="ppaction://hlinksldjump"{t}/>')
            if kind == "action":
                return xml(f'<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump={target}"{t}/>')
            return None

        ed = self.tab.canvas.editor
        if ed is not None:
            c = ed.textCursor()
            if not c.hasSelection():
                c.select(c.SelectionType.WordUnderCursor)
                ed.setTextCursor(c)
            if c.hasSelection():
                ed.apply_run(set_run_child(node(), "hlinkClick"))
                ed.td.doc.setModified(True)
            return
        els = self.els()
        if els:
            with self.tab.change(tr("Liên kết")):
                for e in els:
                    c = nv(objects.core(e))
                    drop(c, "hlinkClick")
                    if kind == "":
                        for r in objects.core(e).iter(tag("a:rPr")):
                            drop(r, "hlinkClick")
                    n = node()
                    if n is not None:
                        c.insert(0, n)

    # ----------------------------------------------------------- media
    def video(self) -> None:
        if self._ready():
            path = QFileDialog.getOpenFileName(self.tab, tr("Chèn video"), "", tr("Video") + " (" + " ".join("*" + e for e in VIDEOS) + ")")[0]
            if path:
                self.media(path)

    def audio(self) -> None:
        if self._ready():
            path = QFileDialog.getOpenFileName(self.tab, tr("Chèn âm thanh"), "", tr("Âm thanh") + " (" + " ".join("*" + e for e in SOUNDS) + ")")[0]
            if path:
                self.media(path)

    def media(self, path: str) -> None:
        """Embed a video or sound; it plays in the slide show."""
        ext = Path(path).suffix.lower()
        sound = ext in SOUNDS
        r = self.tab.scene.paper.rect()
        w, h = (90.0, 90.0) if sound else (r.width() * 0.6, r.width() * 0.6 * 9 / 16)
        poster = self._poster(sound)
        try:
            with self.tab.change(tr("Chèn âm thanh") if sound else tr("Chèn video")):
                shp = self.slide.shapes.add_movie(path, *(round(v * PX) for v in (r.center().x() - w / 2, r.center().y() - h / 2, w, h)), poster_frame_image=poster,
                                                  mime_type=SOUNDS.get(ext) or VIDEOS[ext])
                el = shp._element
                if sound:
                    for m in list(el.iter(tag("a:videoFile"))):
                        m.tag = tag("a:audioFile")
                    for rel in self.slide.part.rels.values():
                        if rel.reltype.endswith("/video") and not rel.is_external and rel.target_part.content_type.startswith("audio/"):
                            rel._reltype = rel.reltype.replace("/video", "/audio")
                    for m in list(self.slide._element.iter(tag("p:video"))):
                        if next(m.iter(tag("p:spTgt"))).get("spid") == shape_id(el):
                            m.tag = tag("p:audio")
        except (OSError, KeyError, ValueError) as exc:
            self.tab.info(tr("Không chèn được tệp: {exc}", exc=exc))
            return
        self.tab.sel.set([shape_id(el)])
        self.say(tr("Đã nhúng tệp vào bản trình chiếu; nhấp vào đối tượng khi trình chiếu để phát"))

    @staticmethod
    def _poster(sound: bool) -> io.BytesIO:
        from PySide6.QtGui import QPainter

        from minioffice.modules.slides.resources.icons import icon

        img = QImage(240 if sound else 960, 240 if sound else 540, QImage.Format.Format_ARGB32)
        img.fill(QColor(0, 0, 0, 0) if sound else QColor("#1F2733"))
        p = QPainter(img)
        if sound:
            icon("p_sound", "#5B6472").paint(p, img.rect())
        else:
            icon("p_film", "#8A95A6").paint(p, 390, 180, 180, 180)
        p.end()
        buf = QBuffer()
        buf.open(QIODevice.OpenModeFlag.WriteOnly)
        img.save(buf, "PNG")
        return io.BytesIO(bytes(buf.data().data()))

    def embed(self) -> None:
        """Any file inside the presentation, shown as an icon with its name."""
        if self._ready():
            path = QFileDialog.getOpenFileName(self.tab, tr("Nhúng tệp"), "", tr("Tài liệu Office (*.xlsx *.docx *.pptx)"))[0]
            if path:
                self.embed_file(path)

    def embed_file(self, path: str) -> None:
        from pptx.enum.shapes import PROG_ID

        prog = {".xlsx": PROG_ID.XLSX, ".docx": PROG_ID.DOCX, ".pptx": PROG_ID.PPTX}[Path(path).suffix.lower()]
        r = self.tab.scene.paper.rect()
        try:
            with self.tab.change(tr("Nhúng tệp")):
                shp = self.slide.shapes.add_ole_object(path, prog, round((r.center().x() - 60) * PX), round((r.center().y() - 40) * PX))
                nv(shp._element).set("descr", Path(path).name)
        except (OSError, ValueError) as exc:
            self.tab.info(tr("Không chèn được tệp: {exc}", exc=exc))
            return
        self.tab.sel.set([shape_id(shp._element)])
