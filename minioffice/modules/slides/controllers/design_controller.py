"""Design tab: themes, variants, slide size, background and offline suggestions."""
from __future__ import annotations

import copy
import io
from typing import Any

from PySide6.QtWidgets import QFileDialog

from minioffice.i18n import tr
from minioffice.modules.slides import arrangements, objects, themes
from minioffice.modules.slides.controllers.base import Controller
from minioffice.modules.slides.oox import alpha_of, child, color_value, gradient, local, pattern, set_alpha, solid, tag, xml
from minioffice.modules.slides.render import PX, shape_id

SIZES = {"4x3": (9144000, 6858000), "16x9": (12192000, 6858000), "16x10": (10972800, 6858000), "a4": (9906000, 6858000)}


class DesignController(Controller):
    # ---------------------------------------------------------- themes
    def _all(self, text: str) -> Any:
        self.tab.finish_editing()
        return self.tab.change(text, whole=True)

    def theme(self, key: str) -> None:
        if self.tab.may_change():
            with self._all(tr("Áp dụng chủ đề")):
                themes.apply(self.doc, themes.THEMES[key])
            self.say(tr("Đã áp dụng chủ đề {name}", name=themes.THEMES[key].name))

    def colors(self, key: str) -> None:
        if self.tab.may_change():
            with self._all(tr("Màu của chủ đề")):
                themes.change(self.doc, colors=themes.THEMES[key].colors)

    def fonts(self, key: str) -> None:
        if self.tab.may_change():
            with self._all(tr("Phông chữ của chủ đề")):
                themes.change(self.doc, fonts=themes.FONTS[key])

    def effects(self, key: str) -> None:
        """Effects of the theme, and of the shapes that take their look from it."""
        if self.tab.may_change():
            with self._all(tr("Hiệu ứng của chủ đề")):
                themes.change(self.doc, effect=key)
                for s in self.doc.slides:
                    for ref in s._element.iter(tag("a:effectRef")):
                        ref.set("idx", "0" if key == "flat" else "2")

    def create_theme(self) -> None:
        from minioffice.modules.slides.dialogs.design_dialogs import ThemeDialog

        if self.tab.may_change():
            dlg = ThemeDialog(themes.current(self.doc), self.tab)
            if self.tab.run(dlg):
                with self._all(tr("Tạo chủ đề")):
                    themes.apply(self.doc, dlg.theme(), look=dlg.look())

    def save_theme(self) -> None:
        path = QFileDialog.getSaveFileName(self.tab, tr("Lưu chủ đề"), themes.current(self.doc).name + ".thmx", tr("Chủ đề Office (*.thmx)"))[0]
        if path:
            path += "" if path.lower().endswith(".thmx") else ".thmx"
            try:
                themes.save_file(self.doc, path)
            except OSError as exc:
                self.tab.info(tr("Không lưu được: {exc}", exc=exc))
                return
            self.say(tr("Đã lưu: {path}", path=path))

    def import_theme(self, path: str = "") -> None:
        if not self.tab.may_change():
            return
        path = path or QFileDialog.getOpenFileName(self.tab, tr("Nhập chủ đề"), "", tr("Chủ đề hoặc bản trình chiếu (*.thmx *.pptx *.potx)"))[0]
        if not path:
            return
        try:
            t = themes.load_file(path)
        except Exception as exc:  # noqa: BLE001 - damaged or foreign file
            self.tab.info(tr("Không đọc được chủ đề: {exc}", exc=exc))
            return
        with self._all(tr("Nhập chủ đề")):
            themes.apply(self.doc, t, look=False)
        self.say(tr("Đã áp dụng chủ đề {name}", name=t.name))

    # ------------------------------------------------------------ size
    def size(self, key: str) -> None:
        self.set_size(*SIZES[key])

    def set_size(self, w: int, h: int, scale: bool = True) -> None:
        if (w, h) != tuple(self.doc.size) and self.tab.may_change():
            with self._all(tr("Khổ slide")):
                self.doc.set_size(w, h, scale)

    def orientation(self, portrait: bool) -> None:
        w, h = self.doc.size
        if (h > w) != portrait:
            self.set_size(h, w)

    def custom_size(self) -> None:
        from minioffice.modules.slides.dialogs.design_dialogs import SizeDialog

        if self.tab.may_change():
            dlg = SizeDialog(*self.doc.size, self.tab)
            if self.tab.run(dlg):
                self.set_size(*dlg.values())

    # ------------------------------------------------------ background
    def _background(self, bg: Any | None, everywhere: bool = False, merge: str = "") -> None:
        if self.slide is None or not self.tab.may_change():
            return
        if everywhere:
            with self._all(tr("Nền slide")):
                for s in self.doc.slides:
                    themes.set_background(s, None)
                for m in self.doc.prs.slide_masters:
                    themes.set_background(m, copy.deepcopy(bg) if bg is not None else themes.background("bg1"))
            return
        slides = self.tab.chosen_slides()
        with self.tab.change(tr("Nền slide"), slides=slides, merge=merge):
            for s in slides:
                themes.set_background(s, copy.deepcopy(bg))

    def _bg(self, fill: Any, alpha: float = 1.0) -> Any:
        if alpha < 1:
            set_alpha(fill, alpha)
        bg = xml("<p:bg><p:bgPr><a:effectLst/></p:bgPr></p:bg>")
        bg[0].insert(0, fill)
        return bg

    def back_info(self) -> tuple[str, str | None, float]:
        """(kind, colour, transparency in percent) of the slide's own background; kind "" = the one of the theme."""
        bg = child(self.slide._element.cSld, "bg") if self.slide is not None else None
        pr = child(bg, "bgPr") if bg is not None else None
        if pr is None or not len(pr):
            return "", None, 0.0
        f = pr[0]
        a = alpha_of(f)
        if local(f) == "blipFill":
            m = next(f.iter(tag("a:alphaModFix")), None)
            a = int(m.get("amt", 100000)) / 100000 if m is not None else 1.0
        return {"solidFill": "solid", "gradFill": "gradient", "pattFill": "pattern", "blipFill": "picture"}.get(local(f), "solid"), color_value(f) if local(f) == "solidFill" else None, (1 - a) * 100

    def back_color(self, value: str, everywhere: bool = False, alpha: float = 1.0) -> None:
        self._background(self._bg(solid(value), alpha), everywhere, "bg")

    def back_gradient(self, c1: str, c2: str, angle: float = 90, everywhere: bool = False, alpha: float = 1.0) -> None:
        self._background(self._bg(gradient([(0, c1), (1, c2)], angle), alpha), everywhere, "bg")

    def back_pattern(self, name: str, fg: str = "accent1", bg: str = "bg1", everywhere: bool = False) -> None:
        self._background(self._bg(pattern(name, fg, bg)), everywhere, "bg")

    def back_picture(self, path: str = "", alpha: float = 1.0) -> None:
        if self.slide is None or not self.tab.may_change():
            return
        path = path or self.hub.insert.ask_image()
        if not path:
            return
        try:
            data = open(path, "rb").read()  # noqa: SIM115 - read at once
            with self.tab.change(tr("Nền slide"), slides=self.tab.chosen_slides()):
                for s in self.tab.chosen_slides():
                    _img, rid = s.part.get_or_add_image_part(io.BytesIO(data))
                    a = f'<a:alphaModFix amt="{round(alpha * 100000)}"/>' if alpha < 1 else ""
                    themes.set_background(s, self._bg(xml(f'<a:blipFill><a:blip r:embed="{rid}">{a}</a:blip><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill>')))
        except Exception as exc:  # noqa: BLE001 - any unreadable picture
            self.tab.info(tr("Không chèn được hình: {exc}", exc=exc))

    def back_alpha(self, alpha: float) -> None:
        """Transparency of the background of the selected slides."""
        if self.slide is None or not self.tab.may_change():
            return
        slides = self.tab.chosen_slides()
        with self.tab.change(tr("Nền slide"), slides=slides, merge="bga"):
            for s in slides:
                pr = child(child(s._element.cSld, "bg"), "bgPr")
                if pr is None:
                    themes.set_background(s, themes.background("bg1"))
                    pr = child(child(s._element.cSld, "bg"), "bgPr")
                set_alpha(pr[0], alpha)

    def back_reset(self) -> None:
        self._background(None)

    def back_to_all(self) -> None:
        """Use the background of this slide everywhere."""
        if self.slide is None:
            return
        bg = child(self.slide._element.cSld, "bg")
        if bg is None:
            self.say(tr("Slide này đang dùng nền chung của chủ đề"))
            return
        if self.tab.may_change():
            blips = [b.get(tag("r:embed")) for b in bg.iter(tag("a:blip"))]
            with self.tab.change(tr("Nền slide"), slides=list(self.doc.slides)):
                for s in self.doc.slides:
                    if s is self.slide:
                        continue
                    new = copy.deepcopy(bg)
                    for b, rid in zip(new.iter(tag("a:blip")), blips):
                        b.set(tag("r:embed"), s.part.relate_to(self.slide.part.related_part(rid), "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"))
                    themes.set_background(s, new)

    def hide_graphics(self, hide: bool) -> None:
        """Hide the decoration that comes from the master."""
        if self.slide is not None and self.tab.may_change():
            with self.tab.change(tr("Nền slide"), slides=self.tab.chosen_slides()):
                for s in self.tab.chosen_slides():
                    s._element.set("showMasterSp", "0") if hide else s._element.attrib.pop("showMasterSp", None)

    def format_background(self) -> None:
        self.tab.right.show_page("slide")

    # ----------------------------------------------------- suggestions
    def suggest_layout(self) -> None:
        from minioffice.modules.slides.dialogs.design_dialogs import SuggestDialog

        if self.slide is None or not self.tab.may_change():
            return
        self.tab.finish_editing()
        found = arrangements.suggest(self.slide, self.renderer, self.own, self._size())
        if not found:
            self.say(tr("Slide chưa có đối tượng để sắp xếp"))
            return
        dlg = SuggestDialog(found, self.tab)
        if self.tab.run(dlg):
            self.arrange(found[dlg.index()][1])

    def tidy(self) -> None:
        """Place the objects of the slide in the first tidy arrangement."""
        if self.slide is None or not self.tab.may_change():
            return
        found = arrangements.suggest(self.slide, self.renderer, self.own, self._size())
        if found:
            self.arrange(found[0][1])
        else:
            self.say(tr("Slide chưa có đối tượng để sắp xếp"))

    def _size(self) -> tuple[float, float]:
        w, h = self.doc.size
        return w / PX, h / PX

    def arrange(self, frames: dict[str, Any]) -> None:
        with self.tab.change(tr("Sắp xếp nội dung")):
            for e in objects.objects(self.slide):
                f = frames.get(shape_id(e))
                if f is not None and not self.hub.protect.blocked(e, quiet=True):
                    objects.set_frame(e, f)

    def recommend(self) -> None:
        """Themes that match the words of the presentation; a small offline rule, no AI."""
        from minioffice.modules.slides.dialogs.design_dialogs import RecommendDialog

        if self.tab.may_change():
            dlg = RecommendDialog(themes.suggest(self.tab.all_text())[:4], self.tab)
            if self.tab.run(dlg):
                self.theme(dlg.key())
