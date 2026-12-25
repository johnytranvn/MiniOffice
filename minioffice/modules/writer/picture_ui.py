"""Contextual "Picture Format" commands of MiniWriter (mixed into WriterTab): shown while a picture is selected,
whether it sits in the line of text or floats on the page."""
from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import QUrl, Qt
from PySide6.QtGui import QImage, QTextCursor, QTextDocument, QTextImageFormat
from PySide6.QtWidgets import QApplication, QFileDialog, QMessageBox

from minioffice.i18n import tr
from minioffice.modules.writer import picture_fx as pf
from minioffice.modules.writer.commands import Status
from minioffice.modules.writer.docx_session import NEW_IMG_PREFIX, ImageEntry

BORDER_COLORS = ("#000000", "#FFFFFF", "#7F7F7F", "#C00000", "#ED7D31", "#FFC000", "#70AD47", "#4472C4", "#7030A0")
BORDER_WIDTHS = (0.25, 0.5, 1.0, 1.5, 2.25, 3.0, 4.5, 6.0)      # border thickness in % of the picture size / 4
SAT_PRESETS = (0, 33, 66, 100, 150, 200, 300, 400)
TEMP_PRESETS = (-60, -30, 0, 30, 60)
TRANS_PRESETS = (0, 15, 30, 50, 65, 80, 95)
BC_STEPS = (-40, -20, 0, 20, 40)
SHARP_PRESETS = (-50, -25, 0, 25, 50)
GLOW_COLORS = ("#F5B342", "#5B9BD5", "#70AD47", "#C00000", "#7030A0")


class PictureUIMixin:
    # ================================================================ commands
    def _register_picture_format_commands(self) -> None:
        add = self.commands.add
        P = self._on_pic
        self.commands.current_tab = tr("Định dạng ảnh")
        self.pic_lock_ratio = True
        add("pic.remove_bg", tr("Xóa nền"), None, "✂", tr("Làm trong suốt phần nền đồng màu nối liền với mép ảnh"),
            edit=False)
        for tol, label in ((15, tr("Xóa nền (giống màu mép ảnh)")), (35, tr("Xóa nền (độ lệch màu vừa)")),
                           (60, tr("Xóa nền (độ lệch màu lớn)"))):
            add(f"pic.remove_bg_{tol}", label, P(lambda t=tol: self.pic_fx({"bg_remove": t}, tr("Đã xóa nền ảnh"))),
                "✂")
        add("pic.keep_bg", tr("Giữ lại nền"), P(lambda: self.pic_fx({"bg_remove": 0}, tr("Đã giữ lại nền ảnh"))), "↺")
        add("pic.corrections", tr("Hiệu chỉnh"), None, "☀", tr("Làm nét / làm mềm, độ sáng và độ tương phản"),
            edit=False)
        for v in SHARP_PRESETS:
            label = tr("Làm nét {v}%", v=v) if v > 0 else (tr("Làm mềm {v}%", v=-v) if v < 0 else tr("Giữ nguyên độ nét"))
            add(f"pic.sharpen_{v}", label, P(lambda v=v: self.pic_fx({"sharpen": v})), "◐")
        for b in BC_STEPS:
            for c in BC_STEPS:
                add(f"pic.bc_{b}_{c}", tr("Độ sáng {b}% · Tương phản {c}%", b=f"{b:+d}", c=f"{c:+d}"),
                    P(lambda b=b, c=c: self.pic_fx({"brightness": b, "contrast": c})), "☀")
        add("pic.color", tr("Màu"), None, "🎨", tr("Độ bão hòa, nhiệt độ màu, tô màu lại"), edit=False)
        for v in SAT_PRESETS:
            add(f"pic.sat_{v}", tr("Độ bão hòa {v}%", v=v), P(lambda v=v: self.pic_fx({"saturation": v})), "🎨")
        for v in TEMP_PRESETS:
            add(f"pic.temp_{v}", tr("Nhiệt độ màu {v}", v=f"{v:+d}"), P(lambda v=v: self.pic_fx({"temperature": v})),
                "🌡")
        for i, (key, label) in enumerate(pf.recolor_labels().items()):
            add(f"pic.recolor_{i}", label, P(lambda k=key: self.pic_fx({"recolor": k})), "🎨")
        add("pic.artistic", tr("Hiệu ứng nghệ thuật"), None, "🖌", tr("Làm mờ, phác thảo, áp phích, khảm..."),
            edit=False)
        for key, label in pf.artistic_labels().items():
            add(f"pic.art_{key}", label, P(lambda k=key: self.pic_fx({"artistic": k})), "🖌")
        add("pic.transparency", tr("Độ trong suốt"), None, "▒", tr("Làm ảnh trong suốt"), edit=False)
        for v in TRANS_PRESETS:
            add(f"pic.trans_{v}", tr("Trong suốt {v}%", v=v), P(lambda v=v: self.pic_fx({"transparency": v})), "▒")
        add("pic.format_dialog", tr("Tùy chọn hiệu chỉnh ảnh..."), P(self.pic_adjust_dialog), "⚙",
            tr("Chỉnh từng thông số với ảnh xem trước"))
        add("pic.compress", tr("Nén ảnh..."), P(self.pic_compress), "🗜", tr("Giảm dung lượng ảnh trong tài liệu"))
        add("pic.change", tr("Đổi ảnh"), None, "🖼", tr("Thay bằng ảnh khác, giữ kích thước và vị trí"), edit=False)
        add("pic.change_file", tr("Từ file..."), P(lambda: self.pic_change("file")), "🖼")
        add("pic.change_clipboard", tr("Từ bộ nhớ tạm"), P(lambda: self.pic_change("clipboard")), "📋")
        add("pic.reset", tr("Đặt lại ảnh"), P(lambda: self.pic_reset(False)), "↺",
            tr("Bỏ mọi hiệu chỉnh, màu, viền và hiệu ứng"))
        add("pic.reset_size", tr("Đặt lại ảnh và kích thước"), P(lambda: self.pic_reset(True)), "↺")
        add("pic.border", tr("Viền ảnh"), None, "▭", tr("Màu, độ dày và kiểu nét của viền ảnh"), edit=False)
        add("pic.effects", tr("Hiệu ứng ảnh"), None, "◩", tr("Bóng đổ, phản chiếu, phát sáng, cạnh mềm"), edit=False)
        add("pic.layout", tr("Bố cục ảnh"), None, "⧉", status=Status.NOT_IMPLEMENTED,
            note=tr("Chuyển ảnh thành sơ đồ SmartArt có chú thích chưa làm. Hãy chèn SmartArt rồi thêm ảnh bên cạnh."))
        add("pic.alt_text", tr("Văn bản thay thế"), P(self.pic_alt_text), "💬",
            tr("Mô tả ảnh cho người dùng trình đọc màn hình"))
        for v in ("top", "middle", "bottom"):
            for h in ("left", "center", "right"):
                add(f"pic.pos_{v}_{h}", tr("Vị trí: {v} {h}", v=_vl(v), h=_hl(h)),
                    P(lambda h=h, v=v: self.pic_position(h, v)), "⊡")
        add("pic.position", tr("Vị trí"), None, "⊡", tr("Đặt ảnh ở một trong 9 vị trí trên trang"), edit=False)
        add("pic.wrap", tr("Ngắt dòng"), None, "⊡", tr("Ảnh cùng dòng chữ, trước chữ hoặc sau chữ"), edit=False)
        for key, label in (("inline", tr("Cùng dòng chữ")), ("front", tr("Trước chữ")), ("behind", tr("Sau chữ"))):
            add(f"pic.wrap_{key}", label, lambda _on=False, k=key: self._on_pic(lambda: self.pic_wrap(k))(),
                "▭", checkable=True)
        for key, label in (("forward", tr("Đưa lên một lớp")), ("backward", tr("Đưa xuống một lớp")),
                           ("front", tr("Đưa lên trên cùng")), ("back", tr("Đưa xuống dưới cùng"))):
            add(f"pic.arrange_{key}", label, P(lambda k=key: self.pic_arrange(k)), "⧉")
        for key, label in (("left", tr("Căn trái")), ("center", tr("Căn giữa")), ("right", tr("Căn phải")),
                           ("top", tr("Căn trên")), ("middle", tr("Căn giữa theo chiều dọc")),
                           ("bottom", tr("Căn dưới"))):
            add(f"pic.align_{key}", label, P(lambda k=key: self.pic_align(k)), "≡")
        add("pic.align", tr("Căn"), None, "⫷", edit=False)
        for key, label, glyph in (("cw", tr("Xoay phải 90°"), "↻"), ("ccw", tr("Xoay trái 90°"), "↺"),
                                  ("flip_h", tr("Lật ngang"), "⇋"), ("flip_v", tr("Lật dọc"), "⇵")):
            add(f"pic.rotate_{key}", label, P(lambda k=key: self.pic_rotate(k)), glyph)
        add("pic.rotate", tr("Xoay"), None, "↻", edit=False)
        add("pic.crop", tr("Cắt"), P(lambda: self.crop_selected("crop")), "⌗",
            tr("Cắt ngay trên ảnh: kéo các vạch đen, Enter để áp dụng, Esc để hủy"))
        add("pic.crop_fill", tr("Lấp đầy"), P(lambda: self.crop_selected("fill")), "▣")
        add("pic.crop_fit", tr("Vừa khít"), P(lambda: self.crop_selected("fit")), "▢")
        for key in ("1:1", "4:3", "16:9", "3:4"):
            add(f"pic.crop_{key}", tr("Cắt theo tỷ lệ {v}", v=key), P(lambda k=key: self.pic_crop_ratio(k)), "⌗")
        add("pic.crop_oval", tr("Cắt theo hình elip"), P(lambda: self.pic_crop_ratio("oval")), "◯")
        add("pic.lock_ratio", tr("Khóa tỷ lệ"), lambda on=False: setattr(self, "pic_lock_ratio", bool(on)), "🔒",
            tr("Đổi chiều cao thì chiều rộng đổi theo"), checkable=True)
        self.commands.commands["pic.lock_ratio"].action.setChecked(True)
        add("pic.size_more", tr("Kích thước khác..."), P(self.pic_size_dialog), "⤢")

    # ================================================================ target
    def picture_target(self):
        """("float", FloatObject) or ("inline", cursor selecting it, name) of the selected picture, or None.
        Drawings, SmartArt and charts have their own tools; only real pictures count."""
        if getattr(self, "layer", None) is None:
            return None
        s = self.data.session
        f = self.layer.sel
        if f is not None:
            if f.name in s.images and f.name not in s.specs:
                return ("float", f)
            return None
        cands = []
        if self.layer.inline_sel is not None:
            cands.append(QTextCursor(self.layer.inline_sel))
        cur = self.editor.textCursor()
        if cur.hasSelection() and abs(cur.position() - cur.anchor()) == 1:
            cands.append(QTextCursor(cur))
        for c in cands:
            a = min(c.position(), c.anchor())
            sel = QTextCursor(self.data.qdoc)
            sel.setPosition(a)
            sel.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
            fmt = sel.charFormat()
            if fmt.isImageFormat():
                name = fmt.toImageFormat().name()
                if name in s.images and name not in s.specs and name not in s.objects:
                    return ("inline", sel, name)
        return None

    def _on_pic(self, fn):
        def run(*_a):
            if self.editor.isReadOnly():
                return
            if self.picture_target() is None:
                QMessageBox.information(self, tr("Định dạng ảnh"), tr("Hãy bấm chọn một ảnh trước."))
                self.sync_picture_tab()
                return
            fn()
        return run

    def _pic_display_size(self, tgt) -> tuple[float, float]:
        if tgt[0] == "float":
            return tgt[1].w, tgt[1].h
        fmt = tgt[1].charFormat().toImageFormat()
        img = self.layer.image(tgt[2])
        w = fmt.width() if fmt.width() > 0 else float(img.width())
        h = fmt.height() if fmt.height() > 0 else float(img.height())
        return w, h

    # ================================================================ effects
    def pic_fx(self, change: dict, message: str | None = None) -> bool:
        tgt = self.picture_target()
        if tgt is None:
            return False
        name = tgt[1].name if tgt[0] == "float" else tgt[2]
        entry = self.data.session.images[name]
        src_blob = getattr(entry, "fx_src", None) or entry.blob
        fx = dict(getattr(entry, "fx", None) or {})
        fx.update(change)
        fx = pf.clean(fx)
        base = getattr(entry, "fx_size", None) or self._content_size(tgt, entry)
        src = QImage.fromData(src_blob)
        if src.isNull():
            QMessageBox.information(self, tr("Định dạng ảnh"), tr("Không đọc được ảnh này."))
            return False
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            out, (ml, mt, mr, mb) = pf.render(src, fx)
        finally:
            QApplication.restoreOverrideCursor()
        blob = pf.png_bytes(out) if fx else src_blob
        w, h = base[0] * (1 + ml + mr), base[1] * (1 + mt + mb)
        offset = (base[0] * ml, base[1] * mt)
        self._pic_store(tgt, out, blob, w, h, fx=fx, src_blob=src_blob, base=base, offset=offset)
        self.statusMessage.emit(message or tr("Đã định dạng ảnh"))
        return True

    def _content_size(self, tgt, entry) -> tuple[float, float]:
        """Displayed size of the picture itself (without the frame / shadow of a style)."""
        w, h = self._pic_display_size(tgt)
        return w, h

    def _pic_store(self, tgt, img: QImage, blob: bytes, w: float, h: float, *, fx=None, src_blob=None, base=None,
                   offset=(0.0, 0.0), filename: str | None = None) -> None:
        s = self.data.session
        if tgt[0] == "float":
            f = tgt[1]
            L = self.layer
            L.remember()
            old = s.images.get(f.name)
            prev_off = getattr(old, "fx_offset", (0.0, 0.0)) if old is not None else (0.0, 0.0)
            f.x += prev_off[0] - offset[0]
            f.y += prev_off[1] - offset[1]
            f.w, f.h = w, h
            L.set_image(f, img, blob)
            new = s.images[f.name]
            if filename:
                new.filename = filename
            self._carry_fx(new, fx, src_blob, base, offset)
            L.changed()
            L.refresh()
            self.sync_picture_tab()
            return
        cur, name = tgt[1], tgt[2]
        old = s.images[name]
        new_name = f"{NEW_IMG_PREFIX}{s.next_id()}"
        entry = ImageEntry(blob, filename or old.filename, None, w, h)
        entry.title, entry.descr = old.title, old.descr
        self._carry_fx(entry, fx, src_blob, base, offset)
        s.images[new_name] = entry
        self.data.qdoc.addResource(QTextDocument.ResourceType.ImageResource, QUrl(new_name), img)
        old_fmt = cur.charFormat()
        fmt = QTextImageFormat()
        fmt.setName(new_name)
        fmt.setWidth(w)
        fmt.setHeight(h)
        if old_fmt.isAnchor():
            fmt.setAnchor(True)
            fmt.setAnchorHref(old_fmt.anchorHref())
        if old_fmt.toolTip():
            fmt.setToolTip(old_fmt.toolTip())
        cur.setCharFormat(fmt)
        a = min(cur.position(), cur.anchor())
        sel = QTextCursor(self.data.qdoc)
        sel.setPosition(a)
        sel.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
        self.editor.setTextCursor(sel)
        if self.layer.inline_sel is not None:
            self.layer.select_inline(sel)
        self.data.qdoc.setModified(True)
        self.layer.refresh()
        self.sync_picture_tab()

    @staticmethod
    def _carry_fx(entry, fx, src_blob, base, offset) -> None:
        if fx:
            entry.fx, entry.fx_src, entry.fx_size, entry.fx_offset = dict(fx), src_blob, base, offset
        else:
            entry.fx = entry.fx_src = entry.fx_size = None
            entry.fx_offset = (0.0, 0.0)

    def pic_border_color(self, color: str | None) -> None:
        if color is None:
            self.pic_fx({"border": 0.0}, tr("Đã bỏ viền ảnh"))
            return
        tgt = self.picture_target()
        cur = self._cur_fx(tgt)
        self.pic_fx({"border_color": color, "border": cur.get("border") or 0.5})

    def pic_border_width(self, w: float) -> None:
        self.pic_fx({"border": w})

    def pic_border_dash(self, dash: str) -> None:
        tgt = self.picture_target()
        cur = self._cur_fx(tgt)
        self.pic_fx({"border_dash": dash, "border": cur.get("border") or 0.5})

    def _cur_fx(self, tgt) -> dict:
        if tgt is None:
            return {}
        name = tgt[1].name if tgt[0] == "float" else tgt[2]
        return dict(getattr(self.data.session.images[name], "fx", None) or {})

    def pic_adjust_dialog(self) -> None:
        tgt = self.picture_target()
        name = tgt[1].name if tgt[0] == "float" else tgt[2]
        entry = self.data.session.images[name]
        src = QImage.fromData(getattr(entry, "fx_src", None) or entry.blob)
        dlg = pf.AdjustDialog(src, getattr(entry, "fx", None), self)
        if not dlg.exec():
            return
        fx = {k: v for k, v in (getattr(entry, "fx", None) or {}).items() if k in pf.STYLE_KEYS}
        fx.update(dlg.value())
        keep = {k: pf.DEFAULTS[k] for k in pf.DEFAULTS if k not in pf.STYLE_KEYS}
        keep.update(fx)
        self.pic_fx(keep, tr("Đã hiệu chỉnh ảnh"))

    def pic_reset(self, size: bool) -> None:
        tgt = self.picture_target()
        name = tgt[1].name if tgt[0] == "float" else tgt[2]
        entry = self.data.session.images[name]
        src_blob = getattr(entry, "fx_src", None) or entry.blob
        src = QImage.fromData(src_blob)
        base = getattr(entry, "fx_size", None) or self._pic_display_size(tgt)
        if size and not src.isNull():
            w, h = float(src.width()), float(src.height())
            body = self.data.session.page.body_width_px
            if w > body:
                h, w = h * body / w, body
            base = (w, h)
        self._pic_store(tgt, src, src_blob, base[0], base[1], fx=None)
        self.statusMessage.emit(tr("Đã đặt lại ảnh"))

    def pic_change(self, source: str) -> None:
        tgt = self.picture_target()
        blob, filename = None, "clipboard.png"
        if source == "file":
            path, _f = QFileDialog.getOpenFileName(self, tr("Đổi ảnh"), "",
                                                   tr('Hình ảnh (*.png *.jpg *.jpeg *.gif *.bmp *.tif *.tiff)'))
            if not path:
                return
            try:
                blob = Path(path).read_bytes()
            except OSError as exc:
                QMessageBox.warning(self, tr("Đổi ảnh"), str(exc))
                return
            img = QImage.fromData(blob)
            filename = Path(path).name
        else:
            img = QApplication.clipboard().image()
        if img.isNull():
            QMessageBox.information(self, tr("Đổi ảnh"), tr("Không có ảnh hợp lệ để thay."))
            return
        w, h = self._pic_display_size(tgt)
        h = w * img.height() / max(1, img.width())
        self._pic_store(tgt, img, blob or pf.png_bytes(img), w, h, fx=None, filename=filename)
        self.statusMessage.emit(tr("Đã đổi ảnh"))

    def pic_alt_text(self) -> None:
        tgt = self.picture_target()
        if tgt[0] == "float":
            self.layer.settings(tgt[1], start="alt")
        else:
            self.editor.setTextCursor(tgt[1])
            self.picture_settings()

    def pic_size_dialog(self) -> None:
        tgt = self.picture_target()
        if tgt[0] == "float":
            self.layer.settings(tgt[1], start="size")
        else:
            self.editor.setTextCursor(tgt[1])
            self.picture_settings()
        self.sync_picture_tab()

    def pic_compress(self) -> None:
        tgt = self.picture_target()
        dlg = pf.CompressDialog(True, self)
        if not dlg.exec():
            return
        ppi = dlg.ppi()
        before = after = 0
        done = 0
        targets = [tgt] if dlg.only.isChecked() else self._all_pictures()
        for t in targets:
            name = t[1].name if t[0] == "float" else t[2]
            entry = self.data.session.images.get(name)
            if entry is None:
                continue
            w, h = self._pic_display_size(t)
            res = pf.compress(entry.blob, w, h, ppi)
            if res is None:
                continue
            data, ext = res
            before += len(entry.blob)
            after += len(data)
            img = QImage.fromData(data)
            stem = Path(entry.filename or "image").stem or "image"
            self._pic_store(t, img, data, w, h, fx=None, filename=stem + ext)
            done += 1
        if done:
            self.statusMessage.emit(tr("Đã nén {n} ảnh: {a} → {b}", n=done, a=pf.bytes_label(before),
                                       b=pf.bytes_label(after)))
            QMessageBox.information(self, tr("Nén ảnh"), tr("Đã nén {n} ảnh: {a} → {b}.", n=done,
                                                           a=pf.bytes_label(before), b=pf.bytes_label(after)))
        else:
            QMessageBox.information(self, tr("Nén ảnh"), tr("Ảnh đã đủ nhỏ ở độ phân giải này, không cần nén."))

    def _all_pictures(self) -> list:
        s = self.data.session
        out = []
        b = self.data.qdoc.begin()
        while b.isValid():
            it = b.begin()
            while not it.atEnd():
                frag = it.fragment()
                if frag.isValid() and frag.charFormat().isImageFormat():
                    name = frag.charFormat().toImageFormat().name()
                    if name in s.images and name not in s.specs and name not in s.objects:
                        for i in range(frag.length()):
                            c = QTextCursor(self.data.qdoc)
                            c.setPosition(frag.position() + i)
                            c.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
                            out.append(("inline", c, name))
                it += 1
            b = b.next()
        for f in s.floats:
            if f.name in s.images and f.name not in s.specs:
                out.append(("float", f))
        return out

    # ================================================================ arrange / size
    def pic_position(self, h: str, v: str) -> None:
        tgt = self.picture_target()
        if tgt[0] == "inline":
            self.editor.setTextCursor(tgt[1])
            f = self.layer.to_float(tgt[1], False)
            if f is None:
                return
            self.layer.select(f)
        self.position_preset(h, v)
        self.sync_picture_tab()

    def pic_wrap(self, key: str) -> None:
        tgt = self.picture_target()
        if tgt[0] == "inline":
            if key != "inline":
                f = self.layer.to_float(tgt[1], key == "behind")
                if f is not None:
                    self.layer.select(f)
        else:
            self.layer.set_wrap(key)
            if key == "inline":
                self.layer.select(None)
        self.sync_picture_tab()

    def pic_arrange(self, key: str) -> None:
        tgt = self.picture_target()
        if tgt[0] == "inline":
            QMessageBox.information(self, tr("Sắp xếp"), tr("Ảnh đang cùng dòng chữ nên không có lớp trên/dưới. Chọn "
                                                           "Ngắt dòng > Trước chữ hoặc Sau chữ để ảnh nổi trên trang."))
            return
        self.layer.arrange(key)

    def pic_align(self, key: str) -> None:
        tgt = self.picture_target()
        if tgt[0] == "float":
            self.layer.align(key)
            return
        flags = {"left": Qt.AlignmentFlag.AlignLeft, "center": Qt.AlignmentFlag.AlignHCenter,
                 "right": Qt.AlignmentFlag.AlignRight}
        if key not in flags:
            QMessageBox.information(self, tr("Căn"), tr("Ảnh cùng dòng chữ chỉ căn được trái, giữa, phải theo đoạn."))
            return
        self.editor.setTextCursor(tgt[1])
        self._align_picture(flags[key])

    def pic_rotate(self, key: str) -> None:
        tgt = self.picture_target()
        if tgt[0] == "float":
            {"cw": lambda: self.layer.rotate(90), "ccw": lambda: self.layer.rotate(-90),
             "flip_h": lambda: self.layer.flip(True), "flip_v": lambda: self.layer.flip(False)}[key]()
            return
        self.editor.setTextCursor(tgt[1])
        self.rotate_picture({"cw": 90, "ccw": -90, "flip_h": "h", "flip_v": "v"}[key])
        self._reselect_inline()

    def pic_crop_ratio(self, key: str) -> None:
        tgt = self.picture_target()
        if tgt[0] == "float":
            QMessageBox.information(self, tr("Cắt ảnh"), tr("Cắt theo tỷ lệ dùng cho ảnh cùng dòng chữ; với ảnh nổi "
                                                           "hãy dùng Cắt, Lấp đầy hoặc Vừa khít."))
            return
        self.editor.setTextCursor(tgt[1])
        self.crop_picture_ratio(key)
        self._reselect_inline()

    def _reselect_inline(self) -> None:
        cur = self.editor.textCursor()
        a = min(cur.position(), cur.anchor())
        sel = QTextCursor(self.data.qdoc)
        sel.setPosition(a)
        sel.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
        self.editor.setTextCursor(sel)
        self.sync_picture_tab()

    def set_picture_size_cm(self, which: str, cm: float) -> None:
        if getattr(self, "_syncing_pic", False) or self.editor.isReadOnly():
            return
        tgt = self.picture_target()
        if tgt is None:
            return
        px = cm * 96 / 2.54
        w, h = self._pic_display_size(tgt)
        if (abs(w - px) if which == "w" else abs(h - px)) < 0.5:
            return
        ratio = h / w if w else 1.0
        ow, oh = w, h
        if which == "w":
            w = px
            if self.pic_lock_ratio:
                h = w * ratio
        else:
            h = px
            if self.pic_lock_ratio and ratio:
                w = h / ratio
        if tgt[0] == "float":
            f = tgt[1]
            self.layer.remember()
            f.w, f.h = w, h
            self.layer._finish_resize(f)
            self.layer.changed()
        else:
            fmt = tgt[1].charFormat().toImageFormat()
            fmt.setWidth(w)
            fmt.setHeight(h)
            tgt[1].setCharFormat(fmt)
            self.data.qdoc.setModified(True)
        name = tgt[1].name if tgt[0] == "float" else tgt[2]
        entry = self.data.session.images.get(name)
        if entry is not None and getattr(entry, "fx_size", None):
            # keep the style's frame proportional: scale the remembered picture size too
            entry.fx_size = (entry.fx_size[0] * w / max(1.0, ow), entry.fx_size[1] * h / max(1.0, oh))
        self.sync_picture_tab()

    # ================================================================ contextual tab
    def sync_picture_tab(self) -> None:
        idx = getattr(self, "picture_tab_index", None)
        tgt = self.picture_target()
        if idx is not None:
            r = self.ribbon
            show = tgt is not None
            if r.tabs.isTabVisible(idx) != show:
                if not show and r.tabs.currentIndex() == idx:
                    r.tabs.setCurrentIndex(self.ribbon_index.get("home", 1))
                r.tabs.setTabVisible(idx, show)
                if show and not r.collapsed:
                    # selecting a picture opens its tab right away (the user can still switch to another tab
                    # while the picture stays selected); a collapsed ribbon stays collapsed
                    r.tabs.setCurrentIndex(idx)
        if tgt is None:
            return
        self._syncing_pic = True
        try:
            w, h = self._pic_display_size(tgt)
            for name, value in (("pic_w_spin", w), ("pic_h_spin", h)):
                spin = getattr(self, name, None)
                if spin is not None and not spin.hasFocus():
                    spin.blockSignals(True)
                    spin.setValue(value * 2.54 / 96)
                    spin.blockSignals(False)
            wrap = "inline" if tgt[0] == "inline" else ("behind" if tgt[1].behind else "front")
            for key in ("inline", "front", "behind"):
                a = self.commands.commands[f"pic.wrap_{key}"].action
                a.blockSignals(True)
                a.setChecked(key == wrap)
                a.blockSignals(False)
        finally:
            self._syncing_pic = False


def _vl(v: str) -> str:
    return {"top": tr("trên"), "middle": tr("giữa"), "bottom": tr("dưới")}[v]


def _hl(h: str) -> str:
    return {"left": tr("trái"), "center": tr("giữa"), "right": tr("phải")}[h]
