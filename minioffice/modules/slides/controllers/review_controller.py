"""Comments, change list of this session, versions and comparison. Nothing here pretends to be online."""
from __future__ import annotations

import datetime as _dt
from pathlib import Path
from typing import Any

from PySide6.QtCore import QPointF
from PySide6.QtWidgets import QFileDialog

from minioffice.i18n import tr
from minioffice.modules.slides import comments as cm
from minioffice.modules.slides import objects
from minioffice.modules.slides.controllers.base import Controller
from minioffice.modules.slides.oox import tag


class Marker:
    def __init__(self, comment: cm.Comment, number: int) -> None:
        self.comment, self.number, self.pos = comment, number, QPointF(comment.x, comment.y)


class ReviewController(Controller):
    def __init__(self, hub: Any) -> None:
        super().__init__(hub)
        self.tracking = False
        self.changes: list[tuple[_dt.datetime, int, str]] = []
        self._cache: tuple[Any, list[Marker]] | None = None
        self.current: tuple[str, str] | None = None

    # -------------------------------------------------------- comments
    def forget(self) -> None:
        self._cache = None

    def comments(self) -> list[Marker]:
        s = self.slide
        if s is None:
            return []
        if self._cache is None or self._cache[0] is not s:
            self._cache = (s, [Marker(c, k + 1) for k, c in enumerate(cm.read(self.doc, s))])
        return self._cache[1]

    def count(self) -> int:
        return len(self.comments())

    def marker_at(self, at: QPointF, slack: float) -> Marker | None:
        z = self.tab.canvas.zoom()
        for m in self.comments() if self.tab.opts["comments"] else []:
            if -2 / z <= at.x() - m.pos.x() <= 20 / z + 2 / z and -2 / z <= at.y() - m.pos.y() <= max(16 / z, slack):
                return m
        return None

    def open(self, m: Marker) -> None:
        self.current = m.comment.key
        self.tab.right.show_page("comments")

    def pane(self, _on: bool = True) -> None:
        self.tab.right.toggle_page("comments")

    def _chosen(self) -> cm.Comment | None:
        items = [m.comment for m in self.comments()]
        got = next((c for c in items if c.key == self.current or any(r.key == self.current for r in c.replies)), None)
        if got is None and len(items) == 1:
            got = items[0]
        if got is None:
            self.say(tr("Hãy chọn một bình luận trong bảng Bình luận") if items else tr("Slide này chưa có bình luận"))
            if items:
                self.tab.right.show_page("comments")
        return got

    def _ask(self, quote: str, text: str = "") -> str | None:
        from minioffice.modules.writer.dialogs import CommentDialog

        dlg = CommentDialog(quote, text, self.tab.author(), self.tab)
        return dlg.value() if self.tab.run(dlg) else None

    def _may(self) -> bool:
        return self.slide is not None and self.tab.may_change()

    def add(self) -> None:
        if not self._may():
            return
        sel = self.tab.selected()
        text = self._ask(objects.name_of(sel[0]) if sel else tr("Slide {n}", n=self.tab.current_index() + 1))
        if text and text.strip():
            self.add_text(text.strip())

    def add_text(self, text: str) -> None:
        sel = self.tab.selected()
        n = sum(1 for m in self.comments())
        x, y = 8 + 26 * n, 8
        if sel:
            b = self.frame(sel[0]).bounds()
            x, y = b.right() - 10, b.top() - 8
        with self.tab.change(tr("Bình luận")):
            self.current = cm.add(self.doc, self.slide, self.tab.author() or tr("Tác giả"), text, max(0, x), max(0, y))
        self.tab.opts["comments"] = True
        self.tab.right.show_page("comments")

    def edit(self) -> None:
        c = self._chosen()
        if c is not None and self._old(c) and self._may():
            text = self._ask(c.text[:120], c.text)
            if text is not None:
                self.edit_text(c, text)

    def _old(self, c: cm.Comment) -> bool:
        if c.modern:
            self.tab.info(tr("Đây là bình luận kiểu mới của PowerPoint. MiniPresentation hiển thị và giữ nguyên, nhưng chưa sửa được."))
        return not c.modern

    def edit_text(self, c: cm.Comment, text: str) -> None:
        if not text.strip():
            self.delete_one(c)
            return
        with self.tab.change(tr("Bình luận")):
            cm.set_text(self.slide, c.key, text.strip())

    def reply(self) -> None:
        c = self._chosen()
        if c is not None and self._old(c) and self._may():
            text = self._ask(c.text[:120])
            if text and text.strip():
                self.reply_text(c, text.strip())

    def reply_text(self, c: cm.Comment, text: str) -> None:
        with self.tab.change(tr("Trả lời bình luận")):
            cm.add(self.doc, self.slide, self.tab.author() or tr("Tác giả"), text, c.x, c.y, parent=c)

    def delete(self) -> None:
        c = self._chosen()
        if c is not None and self._old(c) and self._may():
            self.delete_one(c)

    def delete_one(self, c: cm.Comment) -> None:
        with self.tab.change(tr("Xóa bình luận")):
            cm.remove(self.slide, c)

    def delete_slide(self) -> None:
        if self.comments() and self._may():
            with self.tab.change(tr("Xóa bình luận")):
                cm.remove(self.slide, None)

    def step(self, d: int) -> None:
        """Next or previous comment, also on other slides."""
        every = [(i, c.key) for i, s in enumerate(self.doc.slides) for c in cm.read(self.doc, s)]
        if not every:
            self.say(tr("Bản trình chiếu chưa có bình luận"))
            return
        here = self.tab.current_index()
        at = next((k for k, x in enumerate(every) if x == (here, self.current)), None)
        if at is None:
            at = next((k for k, x in enumerate(every) if x[0] >= here), 0) - (1 if d > 0 else 0)
        i, self.current = every[(at + d) % len(every)]
        self.tab.go_to(i)
        self.tab.right.show_page("comments")

    def next(self) -> None:
        self.step(1)

    def previous(self) -> None:
        self.step(-1)

    def show(self, on: bool) -> None:
        self.tab.opts["comments"] = on
        self.tab.canvas.viewport().update()
        self.tab.sync_actions()

    def show_all(self) -> None:
        self.show(True)

    def hide_all(self) -> None:
        self.show(False)

    # -------------------------------------------------------- tracking
    def track(self, on: bool) -> None:
        """A list of what was done since it was switched on; undo is the way back."""
        self.tracking = on
        self.say(tr("Đang ghi lại các thay đổi của phiên làm việc này") if on else tr("Đã tắt theo dõi thay đổi"))

    def record(self, text: str) -> None:
        if self.tracking:
            now = _dt.datetime.now()
            if self.changes and self.changes[-1][1:] == (self.tab.current_index(), text) and (now - self.changes[-1][0]).total_seconds() < 5:
                self.changes[-1] = (now, *self.changes[-1][1:])
            else:
                self.changes.append((now, self.tab.current_index(), text))
                del self.changes[:-2000]

    def change_list(self) -> None:
        from minioffice.modules.slides.dialogs.review_dialogs import ChangesDialog

        self.tab.run(ChangesDialog(self.changes, self.tab))

    # ------------------------------------------------------- versions
    def versions(self) -> None:
        from minioffice.modules.sheet.dialogs.review_dialogs import VersionsDialog
        from minioffice.services.backup_service import get_backup_service

        if self.tab.path is None:
            self.tab.info(tr("Hãy lưu bản trình chiếu trước. MiniOffice giữ bản sao lưu mỗi khi lưu đè lên tệp."))
            return
        found = get_backup_service().list_backups(self.tab.path)
        if not found:
            self.tab.info(tr("Chưa có bản sao lưu nào của tệp này."))
            return
        dlg = VersionsDialog(found, self.tab)
        if self.tab.run(dlg) and dlg.path():
            self.compare_with(Path(dlg.path()))

    def compare(self) -> None:
        path = QFileDialog.getOpenFileName(self.tab, tr("So sánh với tệp"), "", tr("Bản trình chiếu (*.pptx *.ppt *.odp)"))[0]
        if path:
            self.compare_with(Path(path))

    def compare_with(self, path: Path) -> None:
        from minioffice.office_compatibility.document_importer import import_document
        from minioffice.ui.workers import run_task

        def done(got: Any) -> None:
            from minioffice.modules.slides.dialogs.review_dialogs import CompareDialog

            if got.module != "slides":
                self.tab.info(tr("Tệp này không phải bản trình chiếu."))
                return
            self.tab.run(CompareDialog(got.payload, path.name, self.tab))

        run_task(self.tab, tr("Đang đọc bản trình chiếu..."), lambda: import_document(path), done, lambda e: self.tab.info(tr("Không đọc được tệp: {exc}", exc=e)))

    def differences(self, other: Any) -> list[tuple[int | None, int | None, str]]:
        """(slide here, slide there, what differs), slides matched by content."""
        import difflib

        def lines(doc: Any) -> list[tuple[str, ...]]:
            return [tuple("".join(t.text or "" for t in p.iter(tag("a:t"))) for p in s._element.iter(tag("a:p"))) for s in doc.slides]

        a, b = lines(self.doc), lines(other)
        out: list[tuple[int | None, int | None, str]] = []
        for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
            if op == "equal":
                for i, j in zip(range(i1, i2), range(j1, j2)):
                    x, y = (self._look(s) for s in (self.doc.slides[i], other.slides[j]))
                    if x != y:
                        out.append((i, j, tr("Khác vị trí, định dạng hoặc đối tượng")))
                continue
            n = min(i2 - i1, j2 - j1) if op == "replace" else 0
            for k in range(n):
                gone = [t for t in a[i1 + k] if t and t not in b[j1 + k]]
                new = [t for t in b[j1 + k] if t and t not in a[i1 + k]]
                out.append((i1 + k, j1 + k, tr("Khác chữ: {a} | {b}", a="; ".join(gone)[:120] or "-", b="; ".join(new)[:120] or "-")))
            out += [(i, None, tr("Chỉ có ở bản này")) for i in range(i1 + n, i2)]
            out += [(None, j, tr("Chỉ có ở tệp kia")) for j in range(j1 + n, j2)]
        return out

    @staticmethod
    def _look(slide: Any) -> bytes:
        from lxml import etree

        return etree.tostring(slide._element.cSld, method="c14n")
