"""Comments, change tracking (this session), versions and comparison. Nothing here pretends to be online."""
from __future__ import annotations

import datetime as _dt
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl.comments import Comment

from minioffice.i18n import tr
from minioffice.modules.sheet.controllers.base import Controller
from minioffice.modules.sheet.model import edit_text
from minioffice.modules.sheet.workspace.selection import area_text


@dataclass
class Change:
    ws: Any
    row: int
    col: int
    old: Any
    new: Any
    time: _dt.datetime


class ReviewController(Controller):
    def __init__(self, hub: Any) -> None:
        super().__init__(hub)
        self.tracking = False
        self.changes: list[Change] = []
        self._count: tuple[int, bool] | None = None

    # -------------------------------------------------------- comments
    def comments(self, ws: Any = None) -> list[tuple[int, int, Any]]:
        return sorted(((r, c, cell.comment) for (r, c), cell in (ws or self.ws)._cells.items() if getattr(cell, "comment", None) is not None),
                      key=lambda x: x[:2])

    def any_comment(self) -> bool:
        key = (id(self.ws), self.tab.revision)
        if self._count is None or self._count[0] != key:
            self._count = (key, bool(self.comments()))
        return self._count[1]

    def _cell_comment(self) -> Any | None:
        return getattr(self.ws._cells.get(self.sel.current()), "comment", None)

    def add(self) -> None:
        self._dialog(self._cell_comment())

    def edit(self) -> None:
        c = self._cell_comment()
        if c is None:
            self.say(tr("Ô này chưa có bình luận"))
            return
        self._dialog(c)

    def _dialog(self, old: Any | None) -> None:
        from minioffice.modules.writer.dialogs import CommentDialog

        if not self.tab.may_change():
            return
        r, c = self.sel.current()
        dlg = CommentDialog(area_text((r, c, r, c)), old.text if old is not None else "", self.tab.author(), self.tab)
        if self.tab.run(dlg):
            self.set_comment(dlg.value())

    def set_comment(self, text: str) -> None:
        r, c = self.sel.current()
        with self.tab.change(tr("Bình luận"), layout=False):
            cell = self.ws.cell(r, c)
            if type(cell).__name__ == "MergedCell":
                return
            old = cell.comment
            if not text.strip():
                cell.comment = None
                return
            n = Comment(text, old.author if old is not None else self.tab.author())
            n.width, n.height = 260, max(80, 22 * (text.count("\n") + 2 + len(text) // 36))
            cell.comment = n
        self.tab.comments_changed()

    def delete(self) -> None:
        if not any(getattr(self.ws._cells.get(k), "comment", None) is not None for k in self.sel.cells()):
            self.say(tr("Vùng chọn không có bình luận"))
            return
        self.hub.clip.clear_comments()
        self.tab.comments_changed()

    def reply(self, text: str = "") -> None:
        c = self._cell_comment()
        if c is None:
            self.say(tr("Ô này chưa có bình luận"))
            return
        if not text:
            from minioffice.modules.writer.dialogs import CommentDialog

            dlg = CommentDialog(c.text[:120], "", self.tab.author(), self.tab)
            if not self.tab.run(dlg):
                return
            text = dlg.value()
        if text.strip():
            now = _dt.datetime.now().strftime("%d/%m/%Y %H:%M")
            self.set_comment(f"{c.text}\n— {self.tab.author() or tr('Trả lời')} ({now}): {text.strip()}")

    def show_all(self) -> None:
        self.tab.show_comments = True
        self.tab.workspace.refresh()

    def hide_all(self) -> None:
        self.tab.show_comments = False
        self.tab.workspace.refresh()

    # -------------------------------------------------------- tracking
    def track(self, on: bool) -> None:
        self.tracking = on
        self.say(tr("Đang theo dõi thay đổi giá trị ô") if on else tr("Đã tắt theo dõi thay đổi"))

    def record(self, ws: Any, items: list[tuple[int, int, Any, Any]]) -> None:
        if not self.tracking:
            return
        now = _dt.datetime.now()
        for r, c, old, new in items[:5000]:
            same = next((x for x in self.changes if x.ws is ws and (x.row, x.col) == (r, c)), None)
            if same is not None:  # one entry per cell: from the first old value to the latest new one
                same.new, same.time = new, now
                if same.old == new:
                    self.changes.remove(same)
            else:
                self.changes.append(Change(ws, r, c, old, new, now))

    def changed_cells(self) -> list[tuple[int, int]]:
        return [(x.row, x.col) for x in self.changes if x.ws is self.ws]

    def _chosen(self) -> list[Change]:
        """Changes in the selection, or all of them when a single unchanged cell is selected."""
        areas = self.sel.areas()
        hit = [x for x in self.changes if x.ws is self.ws and any(a[0] <= x.row <= a[2] and a[1] <= x.col <= a[3] for a in areas)]
        if hit or not self.changes:
            return hit
        return list(self.changes) if self.tab.ask(tr("Theo dõi thay đổi"), tr("Vùng chọn không có thay đổi. Áp dụng cho tất cả {n} thay đổi?", n=len(self.changes))) else []

    def accept(self) -> None:
        got = self._chosen()
        self.changes = [x for x in self.changes if x not in got]
        self.tab.workspace.refresh()
        self.say(tr("Đã chấp nhận {n} thay đổi", n=len(got)) if got else tr("Không có thay đổi nào được ghi lại"))

    def reject(self) -> None:
        got = self._chosen()
        if not got:
            self.say(tr("Không có thay đổi nào được ghi lại"))
            return
        was, self.tracking = self.tracking, False
        try:
            for ws in {id(x.ws): x.ws for x in got}.values():
                self.tab.model_of(ws).set_values([(x.row, x.col, x.old) for x in got if x.ws is ws], tr("Từ chối thay đổi"))
        finally:
            self.tracking = was
        self.changes = [x for x in self.changes if x not in got]
        self.tab.workspace.refresh()
        self.say(tr("Đã từ chối {n} thay đổi", n=len(got)))

    # ------------------------------------------------------- versions
    def versions(self) -> None:
        from minioffice.modules.sheet.dialogs.review_dialogs import VersionsDialog
        from minioffice.services.backup_service import get_backup_service

        if self.tab.path is None:
            self.tab.info(tr("Hãy lưu bảng tính trước. MiniOffice giữ bản sao lưu mỗi khi lưu đè lên tệp."))
            return
        found = get_backup_service().list_backups(self.tab.path)
        if not found:
            self.tab.info(tr("Chưa có bản sao lưu nào của tệp này."))
            return
        dlg = VersionsDialog(found, self.tab)
        if self.tab.run(dlg) and dlg.path():
            self.compare_with(Path(dlg.path()))

    def compare(self) -> None:
        from PySide6.QtWidgets import QFileDialog

        path, _f = QFileDialog.getOpenFileName(self.tab, tr("So sánh với tệp"), "", tr("Bảng tính (*.xlsx *.xlsm *.xls *.ods *.csv)"))
        if path:
            self.compare_with(Path(path))

    def compare_with(self, path: Path) -> None:
        from minioffice.office_compatibility.document_importer import import_document
        from minioffice.ui.workers import run_task

        def done(got: Any) -> None:
            from minioffice.modules.sheet.dialogs.review_dialogs import DifferencesDialog

            if got.module != "sheet":
                self.tab.info(tr("Tệp này không phải bảng tính."))
                return
            self.tab.run(DifferencesDialog(self.differences(got.payload), path.name, self.tab))

        run_task(self.tab, tr("Đang đọc bảng tính..."), lambda: import_document(path), done,
                 lambda e: self.tab.info(tr("Không đọc được tệp: {exc}", exc=e)))

    def differences(self, other: Any, limit: int = 5000) -> list[tuple[str, str, str, str]]:
        """(sheet, cell, value here, value there) for every cell whose content differs."""
        out: list[tuple[str, str, str, str]] = []
        mine, theirs = {w.title: w for w in self.doc.wb.worksheets}, {w.title: w for w in other.wb.worksheets}
        for title in dict.fromkeys([*mine, *theirs]):
            a, b = mine.get(title), theirs.get(title)
            if a is None or b is None:
                out.append((title, "", tr("(có trang tính)") if a is not None else tr("(không có)"), tr("(có trang tính)") if b is not None else tr("(không có)")))
                continue
            for r, c in sorted({*a._cells, *b._cells}):
                x, y = self.doc.raw(a, r, c), other.raw(b, r, c)
                if x in (None, "") and y in (None, ""):
                    continue
                if x != y:
                    out.append((title, area_text((r, c, r, c)), edit_text(x), edit_text(y)))
                    if len(out) >= limit:
                        return out
        return out
