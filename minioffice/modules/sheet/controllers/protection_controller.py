"""Sheet and workbook protection."""
from __future__ import annotations

from copy import copy
from typing import Any

from openpyxl.workbook.protection import WorkbookProtection
from PySide6.QtWidgets import QInputDialog, QLineEdit

from minioffice.i18n import tr
from minioffice.modules.sheet.controllers.base import Controller


class ProtectionController(Controller):
    def protect_sheet(self) -> None:
        if self.tab.read_only:
            return
        if self.ws.protection.sheet:
            self.say(tr("Trang tính đã được bảo vệ"))
            return
        from minioffice.modules.sheet.dialogs.protect_dialogs import ProtectSheetDialog

        dlg = ProtectSheetDialog(self.tab)
        if self.tab.run(dlg):
            self.lock_sheet(dlg.password(), dlg.allowed())

    def lock_sheet(self, password: str = "", allowed: set[str] | None = None) -> None:
        allowed = {"selectLockedCells", "selectUnlockedCells"} if allowed is None else allowed
        with self.tab.change(tr("Bảo vệ trang tính"), cells=False, layout=False):
            p = self.ws.protection
            for k in ("formatCells", "formatColumns", "formatRows", "insertColumns", "insertRows", "insertHyperlinks", "deleteColumns",
                      "deleteRows", "sort", "autoFilter", "pivotTables", "selectLockedCells", "selectUnlockedCells", "objects", "scenarios"):
                setattr(p, k, k not in allowed)
            if password:
                p.set_password(password)
            p.enable()
        self.tab.protection_changed()
        self.say(tr("Đã bảo vệ trang tính"))

    def unprotect_sheet(self, password: str | None = None) -> bool:
        p = self.ws.protection
        if not p.sheet:
            self.say(tr("Trang tính chưa được bảo vệ"))
            return True
        if (p.password or p.hashValue) and password is None:
            password, ok = QInputDialog.getText(self.tab, tr("Bỏ bảo vệ trang tính"), tr("Mật khẩu:"), QLineEdit.EchoMode.Password)
            if not ok:
                return False
        if not password_matches(p, password or ""):
            self.tab.info(tr("Mật khẩu không đúng."))
            return False
        with self.tab.change(tr("Bỏ bảo vệ trang tính"), cells=False, layout=False):
            p.disable()
            p._password = None
            p.hashValue = p.saltValue = p.algorithmName = p.spinCount = None
        self.tab.protection_changed()
        self.say(tr("Đã bỏ bảo vệ trang tính"))
        return True

    def protect_workbook(self, on: bool) -> None:
        if self.tab.read_only:
            return
        with self.tab.change(tr("Bảo vệ sổ tính"), cells=False, layout=False):
            if self.doc.wb.security is None:
                self.doc.wb.security = WorkbookProtection()
            self.doc.wb.security.lockStructure = on
        self.say(tr("Đã khóa cấu trúc sổ tính") if on else tr("Đã bỏ khóa cấu trúc sổ tính"))

    # ----------------------------------------------------------- cells
    def _cells(self, text: str, **kw: Any) -> None:
        if self.ws.protection.sheet:
            self.tab.info(tr("Hãy bỏ bảo vệ trang tính trước khi đổi thiết lập khóa của ô."))
            return

        def fn(c: Any) -> None:
            p = copy(c.protection)
            for k, v in kw.items():
                setattr(p, k, v)
            c.protection = p

        self.hub.fmt.apply(fn, text)
        self.say(text)

    def lock_cells(self) -> None:
        self._cells(tr("Khóa ô"), locked=True)

    def unlock_cells(self) -> None:
        self._cells(tr("Mở khóa ô"), locked=False)

    def hide_formulas(self, _on: bool = False) -> None:
        self._cells(tr("Ẩn công thức"), hidden=not self.hub.fmt.current().hidden)

    def allow_ranges(self) -> None:
        from minioffice.modules.sheet import formula as fx
        from minioffice.modules.sheet.dialogs.protect_dialogs import AllowRangesDialog
        from minioffice.modules.sheet.workspace.selection import area_text

        dlg = AllowRangesDialog(area_text(self.sel.bounds()), self.tab)
        if self.tab.run(dlg):
            areas = [fx.parse_area(t.strip().replace("$", ""), self.ws.max_row, self.ws.max_column) for t in dlg.ranges() if t.strip()]
            areas = [a for a in areas if a]
            if areas:
                self.sel.select_many(areas)
                self.unlock_cells()


def password_matches(p: Any, password: str) -> bool:
    """Check a sheet password (legacy 16-bit hash, or salted SHA as written by current Excel)."""
    import base64
    import hashlib

    from openpyxl.utils.protection import hash_password

    if p.hashValue and p.saltValue and p.algorithmName:
        name = p.algorithmName.replace("-", "").lower()
        try:
            h = hashlib.new(name, base64.b64decode(p.saltValue) + password.encode("utf-16-le")).digest()
            for i in range(int(p.spinCount or 0)):
                h = hashlib.new(name, h + i.to_bytes(4, "little")).digest()
        except (ValueError, TypeError):
            return False
        return base64.b64encode(h).decode() == p.hashValue
    return not p.password or hash_password(password) == p.password
