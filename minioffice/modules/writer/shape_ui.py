"""Commands of the contextual tab "Định dạng hình" (Shape Format), shown while a floating object is selected.

Mixed into WriterTab: uses ``self.layer``, ``self.commands`` and ``self.data``."""
from __future__ import annotations

from PySide6.QtGui import QColor
from PySide6.QtWidgets import QMessageBox

from minioffice.i18n import tr
from minioffice.modules.writer import shape_advanced as sa
from minioffice.modules.writer.commands import Status

FILL_COLORS = ("#FFFFFF", "#F2F2F2", "#D9D9D9", "#7F7F7F", "#404040", "#000000", "#DCE5F4", "#8EA9DB", "#3B6BC2",
               "#1F3864", "#FBE4D5", "#F4B183", "#D9692A", "#E2EFDA", "#A9D08E", "#5A9A3A", "#FFF2CC", "#FFD966",
               "#BF9000", "#FCE4EC", "#C00000", "#7030A0")
LINE_COLORS = ("#000000", "#404040", "#7F7F7F", "#BFBFBF", "#FFFFFF", "#2F5597", "#3B6BC2", "#0070C0", "#D9692A",
               "#C00000", "#5A9A3A", "#BF9000", "#7030A0")
LINE_WIDTHS_PT = (0.25, 0.5, 0.75, 1.0, 1.5, 2.25, 3.0, 4.5, 6.0)


class ShapeUIMixin:
    def _register_shape_format_commands(self) -> None:
        add = self.commands.add
        L = self.layer
        on = self._on_float
        spec_on = self._on_spec
        self.commands.current_tab = tr("Định dạng hình")
        for i, (label, _d) in enumerate(sa.quick_styles()):
            add(f"shp.style_{i}", label, spec_on(lambda i=i: self.shape_quick_style(i), ("textbox", "shape")), "▣",
                tr("Kiểu hình: {v}", v=label))
        add("shp.fill", tr("Tô hình"), None, "🪣", tr("Màu nền, chuyển màu, độ trong suốt"), edit=False)
        add("shp.outline", tr("Viền hình"), None, "▭", tr("Màu, độ dày và kiểu nét của viền"), edit=False)
        add("shp.effects", tr("Hiệu ứng hình"), None, "◩", tr("Bóng đổ, bo góc"), edit=False)
        for i, (label, _d) in enumerate(sa.text_styles()):
            add(f"shp.text_style_{i}", label, spec_on(lambda i=i: self.shape_text_style(i), ("textbox",)), "A",
                tr("Kiểu chữ: {v}", v=label))
        add("shp.text_fill", tr("Màu chữ"), None, "A", tr("Màu của chữ trong hộp"), edit=False)
        add("shp.text_outline", tr("Viền chữ"), None, "A", tr("Đường viền quanh nét chữ"), edit=False)
        add("shp.text_shadow", tr("Bóng chữ"), spec_on(self.toggle_text_shadow, ("textbox",)), "A",
            tr("Bật/tắt bóng đổ dưới chữ"), checkable=True)
        for key, label in sa.vert_labels().items():
            add(f"shp.vert_{key}", label, spec_on(lambda k=key: self.shape_set("vert", k), ("textbox",)), "⤾")
        for key, label in (("top", tr("Căn trên")), ("middle", tr("Căn giữa")), ("bottom", tr("Căn dưới"))):
            add(f"shp.valign_{key}", label, spec_on(lambda k=key: self.shape_set("valign", k), ("textbox",)), "↕")
        add("shp.text_dir", tr("Hướng chữ"), None, "⤾", tr("Chữ nằm ngang hoặc xoay 90° / 270° trong hộp"),
            edit=False)
        add("shp.align_text", tr("Căn chữ"), None, "↕", tr("Căn chữ theo chiều dọc trong hộp"), edit=False)
        add("shp.margins", tr("Lề chữ..."), spec_on(lambda: L.settings(start="text"), ("textbox",)), "⬚",
            tr("Khoảng cách từ viền hộp đến chữ"))
        add("shp.autofit", tr("Tự giãn theo chữ"), spec_on(self.toggle_autofit, ("textbox",)), "⇳",
            tr("Chiều cao hộp tự theo lượng chữ"), checkable=True)
        add("shp.link", tr("Tạo liên kết"), None, "🔗", status=Status.NOT_IMPLEMENTED,
            note=tr("Nối chữ chảy từ hộp này sang hộp khác chưa được hỗ trợ; hãy phóng to hộp hoặc bật Tự giãn theo "
                    "chữ."))
        add("shp.alt_text", tr("Văn bản thay thế"), on(lambda: L.settings(start="alt")), "💬",
            tr("Tiêu đề và mô tả cho trình đọc màn hình"))
        for v in ("top", "middle", "bottom"):
            for h in ("left", "center", "right"):
                add(f"shp.pos_{v}_{h}", self._pos_label(v, h), on(lambda v=v, h=h: self.position_preset(h, v)), "⊡")
        add("shp.position", tr("Vị trí"), None, "⊡", tr("Đặt hình vào một trong 9 vị trí trên trang"), edit=False)
        add("shp.position_more", tr("Tùy chọn bố cục khác..."), on(lambda: L.settings(start="position")), "⚙")
        add("shp.wrap", tr("Ngắt dòng"), None, "▭", tr("Cách hình nằm cùng chữ"), edit=False)
        for key, label in (("square", tr("Vuông")), ("tight", tr("Sát")), ("topbottom", tr("Trên và dưới"))):
            add(f"shp.wrap_{key}", label, None, "▭", status=Status.NOT_IMPLEMENTED,
                note=tr("Chữ chạy vòng quanh hình chưa được khung soạn thảo hỗ trợ; hãy dùng Trước chữ, Sau chữ hoặc "
                        "Cùng dòng chữ."))
        add("shp.wrap_more", tr("Tùy chọn ngắt dòng khác..."), on(lambda: L.settings(start="wrap")), "⚙")
        add("shp.selection_pane", tr("Ngăn chọn"), self.show_selection_pane, "☰",
            tr("Danh sách các đối tượng trên trang: chọn, ẩn/hiện, đổi thứ tự"), edit=False)
        add("shp.group", tr("Nhóm"), None, "⧉", status=Status.NOT_IMPLEMENTED,
            note=tr("Chọn nhiều đối tượng cùng lúc để nhóm chưa được hỗ trợ."))
        add("shp.rotate_more", tr("Tùy chọn xoay khác..."), on(lambda: L.settings(start="rotation")), "⚙")
        add("shp.size_more", tr("Kích thước..."), on(lambda: L.settings(start="size")), "⚙",
            tr("Mở Cài đặt nâng cao của hình"))
        add("shp.fill_more", tr("Tô và viền khác..."), spec_on(lambda: L.settings(start="fill"), ("textbox", "shape")),
            "⚙")

    @staticmethod
    def _pos_label(v: str, h: str) -> str:
        vv = {"top": tr("Trên"), "middle": tr("Giữa"), "bottom": tr("Dưới")}[v]
        hh = {"left": tr("trái"), "center": tr("giữa"), "right": tr("phải")}[h]
        return tr("{v} {h}", v=vv, h=hh)

    # ------------------------------------------------------------ guards
    def _on_float(self, fn):
        def run(*_a):
            if self.layer.sel is None:
                QMessageBox.information(self, tr("Định dạng hình"), tr("Hãy chọn một hộp chữ, chữ nghệ thuật, hình "
                                                                       "hoặc ảnh nổi trên trang."))
                return
            fn()
        return run

    def _on_spec(self, fn, kinds: tuple[str, ...]):
        def run(*_a):
            f = self.layer.sel or (self.layer._edit_target if self.layer.text_edit is not None else None)
            spec = self.data.session.specs.get(f.name) if f is not None else None
            if spec is None or spec.get("kind") not in kinds:
                msg = tr("Hãy chọn một hộp chữ trên trang.") if kinds == ("textbox",) else \
                    tr("Hãy chọn một hộp chữ hoặc hình vẽ trên trang.")
                QMessageBox.information(self, tr("Định dạng hình"), msg)
                self.sync_shape_tab()
                return
            fn()
        return run

    def _shape_target(self):
        return self.layer.sel or (self.layer._edit_target if self.layer.text_edit is not None else None)

    def shape_change(self, change) -> bool:
        f = self._shape_target()
        if f is None:
            return False
        ok = self.layer.update_spec(f, change)
        if self.layer.sel is None and f in self.layer.floats:
            self.layer.select(f)
        self.sync_shape_tab()
        return ok

    # ------------------------------------------------------------ styles
    def shape_quick_style(self, i: int) -> None:
        _label, d = sa.quick_styles()[i]

        def change(spec):
            for k, v in d.items():
                if k == "color":
                    if spec.get("kind") == "textbox":
                        sa.apply_text_color(spec, v)
                    elif spec.get("kind") == "shape":
                        spec["text_color"] = v
                elif k in ("round",) and spec.get("kind") != "textbox":
                    continue
                else:
                    spec[k] = v
        self.shape_change(change)

    def shape_text_style(self, i: int) -> None:
        _label, d = sa.text_styles()[i]

        def change(spec):
            sa.apply_text_color(spec, d["color"])
            spec["text_outline"] = d["text_outline"]
            spec["text_shadow"] = d["text_shadow"]
        self.shape_change(change)

    def shape_fill(self, color: QColor | None) -> None:
        def change(spec):
            spec["fill"] = color.name() if color is not None else None
            spec["grad"] = None
            spec["fill2"] = None
        self._spec_apply(change, ("textbox", "shape"))

    def shape_gradient(self, mode: str) -> None:
        def change(spec):
            base = QColor(spec.get("fill") or "#3B6BC2")
            if base.lightness() > 200:
                base = QColor("#3B6BC2")
            spec["fill"] = base.lighter(170).name() if mode != "radial" else "#FFFFFF"
            spec["fill2"] = base.name()
            spec["grad"] = mode
        self._spec_apply(change, ("textbox", "shape"))

    def shape_transparency(self, pct: int) -> None:
        self._spec_apply(lambda spec: spec.__setitem__("fill_alpha", 100 - pct), ("textbox", "shape"))

    def shape_line(self, color: QColor | None) -> None:
        def change(spec):
            spec["line"] = color.name() if color is not None else None
            if color is not None and not spec.get("line_w"):
                spec["line_w"] = 1.0
        self._spec_apply(change, ("textbox", "shape"))

    def shape_line_width(self, pt: float) -> None:
        def change(spec):
            spec["line_w"] = round(pt / 0.75, 2)
            if not spec.get("line"):
                spec["line"] = "#404040"
        self._spec_apply(change, ("textbox", "shape"))

    def shape_dash(self, dash: str) -> None:
        def change(spec):
            spec["dash"] = dash
            if not spec.get("line"):
                spec["line"] = "#404040"
        self._spec_apply(change, ("textbox", "shape"))

    def shape_shadow(self, key: str) -> None:
        self._spec_apply(lambda spec: spec.__setitem__("shadow", key), ("textbox", "shape", "textart"))

    def shape_round(self) -> None:
        self._spec_apply(lambda spec: spec.__setitem__("round", not spec.get("round")), ("textbox",))

    def shape_set(self, key: str, value) -> None:
        self.shape_change(lambda spec: spec.__setitem__(key, value))

    def shape_text_color(self, color: QColor | None) -> None:
        c = (color or QColor("#000000")).name()
        self._spec_apply(lambda spec: sa.apply_text_color(spec, c), ("textbox",))

    def shape_text_outline(self, color: QColor | None) -> None:
        self._spec_apply(lambda spec: spec.__setitem__("text_outline", color.name() if color is not None else None),
                         ("textbox",))

    def toggle_text_shadow(self, *_a) -> None:
        self.shape_change(lambda spec: spec.__setitem__("text_shadow", not spec.get("text_shadow")))

    def toggle_autofit(self, *_a) -> None:
        self.shape_change(lambda spec: spec.__setitem__("autofit", "none" if spec.get("autofit") == "shape"
                                                        else "shape"))

    def _spec_apply(self, change, kinds) -> None:
        self._on_spec(lambda: self.shape_change(change), kinds)()

    # ------------------------------------------------------------ arrange
    def position_preset(self, h: str, v: str) -> None:
        """One of the 9 positions on the page (inside the margins), as one undo step."""
        L = self.layer
        n = len(L.history)
        L.align(h)
        L.align(v)
        del L.history[n + 1:]
        L.undo_ready = bool(L.history)

    def show_selection_pane(self) -> None:
        pane = getattr(self, "selection_pane", None)
        if pane is None:
            self.selection_pane = pane = sa.SelectionPane(self)
        pane.refresh()
        pane.show()
        pane.raise_()

    def set_float_size_cm(self, which: str, cm: float) -> None:
        f = self.layer.sel
        if f is None or getattr(self, "_syncing_shape", False) or self.editor.isReadOnly():
            return
        px = cm * 96 / 2.54
        if abs((f.w if which == "w" else f.h) - px) < 0.5:
            return
        self.layer.remember()
        if which == "w":
            f.w = px
        else:
            f.h = px
        self.layer._finish_resize(f)
        self.layer.changed()

    # ------------------------------------------------------------ contextual tab
    def sync_shape_tab(self) -> None:
        idx = getattr(self, "shape_tab_index", None)
        f = self._shape_target()
        if f is not None and f.name not in self.data.session.specs:
            f = None   # a floating picture: it has the "Định dạng ảnh" tab instead
        if idx is not None:
            r = self.ribbon
            show = f is not None
            if r.tabs.isTabVisible(idx) != show:
                if not show and r.tabs.currentIndex() == idx:
                    r.tabs.setCurrentIndex(self.ribbon_index.get("home", 1))
                r.tabs.setTabVisible(idx, show)
        if f is None:
            return
        spec = self.data.session.specs.get(f.name) or {}
        self._syncing_shape = True
        try:
            for cid, value in (("shp.autofit", spec.get("autofit") == "shape"),
                               ("shp.text_shadow", bool(spec.get("text_shadow")))):
                a = self.commands.commands[cid].action
                a.blockSignals(True)
                a.setChecked(value)
                a.blockSignals(False)
            for name, value in (("shp_w_spin", f.w), ("shp_h_spin", f.h)):
                spin = getattr(self, name, None)
                if spin is not None and not spin.hasFocus():
                    spin.blockSignals(True)
                    spin.setValue(value * 2.54 / 96)
                    spin.blockSignals(False)
        finally:
            self._syncing_shape = False
