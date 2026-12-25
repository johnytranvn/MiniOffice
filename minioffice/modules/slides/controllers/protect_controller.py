"""Read only, password for changing, locked objects and document inspection.

What is real: the read-only state, the modify password (the hash PowerPoint checks) and object locks, all kept in the
file. What is not: these do not encrypt anything, and that is said wherever they are offered.
"""
from __future__ import annotations

import base64
import hashlib
import os
from typing import Any

from PySide6.QtWidgets import QInputDialog, QLineEdit

from minioffice.i18n import tr
from minioffice.modules.slides import comments, objects
from minioffice.modules.slides.controllers.base import Controller
from minioffice.modules.slides.oox import child, drop, tag, xml

_AFTER = ("extLst",)


def hash_password(password: str, salt: bytes, spins: int) -> str:
    h = hashlib.sha512(salt + password.encode("utf-16-le")).digest()
    for i in range(spins):
        h = hashlib.sha512(h + i.to_bytes(4, "little")).digest()
    return base64.b64encode(h).decode()


class ProtectController(Controller):
    # ----------------------------------------------------------- state
    def verifier(self) -> Any | None:
        return child(self.doc.prs.part._element, "modifyVerifier")

    def is_final(self) -> bool:
        return (self.doc.prs.core_properties.content_status or "").lower() == "final"

    def opened(self) -> None:
        """Called once after opening: protected presentations start read-only."""
        self.tab.read_only = self.verifier() is not None or self.is_final()

    def blocked(self, el: Any, text: bool = False, quiet: bool = False) -> bool:
        """Is the object locked against moving, resizing and deleting? Its text can still be edited."""
        if text or not objects.is_locked(el):
            return False
        if not quiet:
            self.say(tr("Đối tượng này đang bị khóa. Mở khóa ở thẻ Bảo vệ hoặc trong menu chuột phải."))
        return True

    # ------------------------------------------------------- read only
    def read_only(self, on: bool) -> None:
        if not on and not self.unlock():
            self.tab.sync_actions()
            return
        self.tab.finish_editing()
        self.tab.read_only = on
        self.tab.mode_changed()
        self.say(tr("Đang ở chế độ chỉ đọc") if on else tr("Đã bật chỉnh sửa"))

    def unlock(self) -> bool:
        """Ask for the password when there is one."""
        v = self.verifier()
        if v is None or not self.tab.read_only or getattr(self, "_known", False):
            return True
        pw, ok = QInputDialog.getText(self.tab, tr("Bản trình chiếu được bảo vệ"), tr("Mật khẩu để chỉnh sửa:"), QLineEdit.EchoMode.Password)
        if not ok:
            return False
        if self.check(pw):
            self._known = True
            return True
        self.tab.info(tr("Mật khẩu không đúng."))
        return False

    def check(self, password: str) -> bool:
        v = self.verifier()
        if v is None:
            return True
        salt = v.get("saltData") or v.get("saltValue") or ""
        want = v.get("hashData") or v.get("hashValue") or ""
        algo = {"14": "sha512", "4": "sha1", "12": "sha256", "13": "sha384"}.get(v.get("cryptAlgorithmSid", ""), (v.get("algorithmName") or "").replace("-", "").lower())
        if algo not in ("sha512", "sha1", "sha256", "sha384"):
            return False
        fn = getattr(hashlib, algo)
        h = fn(base64.b64decode(salt) + password.encode("utf-16-le")).digest()
        for i in range(min(10_000_000, int(v.get("spinCount") or v.get("spinValue") or 0))):
            h = fn(h + i.to_bytes(4, "little")).digest()
        return base64.b64encode(h).decode() == want

    def protect(self) -> None:
        """Set a password that is needed for changing the presentation."""
        from minioffice.modules.slides.dialogs.review_dialogs import PasswordDialog

        if self.tab.may_change():
            dlg = PasswordDialog(self.tab)
            if self.tab.run(dlg):
                self.set_password(dlg.password())
                self.tab.info(tr("Đã đặt mật khẩu chỉnh sửa. Lần mở sau, bản trình chiếu ở chế độ chỉ đọc cho tới khi nhập đúng mật khẩu.\n\nNội dung tệp KHÔNG được mã hóa: "
                                 "người khác vẫn xem được."))

    def set_password(self, password: str) -> None:
        salt, spins = os.urandom(16), 100_000
        with self.tab.change(tr("Bảo vệ bản trình chiếu")):
            root = self.doc.prs.part._element
            drop(root, "modifyVerifier")
            v = xml(f'<p:modifyVerifier cryptProviderType="rsaAES" cryptAlgorithmClass="hash" cryptAlgorithmType="typeAny" cryptAlgorithmSid="14" spinCount="{spins}" '
                    f'saltData="{base64.b64encode(salt).decode()}" hashData="{hash_password(password, salt, spins)}"/>')
            ext = child(root, *_AFTER)
            root.append(v) if ext is None else ext.addprevious(v)
        self._known = True

    def unprotect(self) -> None:
        if self.verifier() is None:
            self.say(tr("Bản trình chiếu này không có mật khẩu"))
        elif self.unlock():
            self.tab.read_only = False
            with self.tab.change(tr("Bỏ bảo vệ")):
                drop(self.doc.prs.part._element, "modifyVerifier")
            self.tab.mode_changed()
            self.say(tr("Đã bỏ mật khẩu"))

    def final(self, on: bool) -> None:
        """Mark as final: opens read-only next time."""
        if on and self.tab.may_change():
            self.doc.prs.core_properties.content_status = "Final"
            self.tab.mark_dirty()
            self.tab.read_only = True
        elif not on and self.unlock():
            self.doc.prs.core_properties.content_status = ""
            self.tab.read_only = False
            self.tab.mark_dirty()
        self.tab.mode_changed()

    # ---------------------------------------------------------- locks
    def lock(self, on: bool) -> None:
        els = self.tab.selected()
        if not els:
            self.say(tr("Hãy chọn một đối tượng trên slide trước"))
        elif self.tab.may_change():
            with self.tab.change(tr("Khóa đối tượng") if on else tr("Mở khóa đối tượng")):
                for e in els:
                    objects.set_locked(e, on)

    def restrict(self, on: bool) -> None:
        """Lock or unlock every object of the presentation: text can be edited, the layout cannot."""
        if self.tab.may_change():
            with self.tab.change(tr("Hạn chế chỉnh sửa"), slides=list(self.doc.slides)):
                for s in self.doc.slides:
                    for e in objects.objects(s):
                        objects.set_locked(e, on)
            self.say(tr("Đã khóa bố cục mọi slide; chữ vẫn sửa được") if on else tr("Đã mở khóa mọi đối tượng"))
        self.tab.sync_actions()

    def is_restricted(self) -> bool:
        els = [e for s in self.doc.slides for e in objects.objects(s)]
        return bool(els) and all(objects.is_locked(e) for e in els)

    # ------------------------------------------------------ inspection
    def report(self) -> list[tuple[str, str, str]]:
        """(what, finding, key of what can be removed)"""
        p = self.doc.prs.core_properties
        slides = list(self.doc.slides)
        links = [r.target_ref for s in slides for r in s.part.rels.values() if r.is_external]
        who = ", ".join(x for x in (p.author, p.last_modified_by) if x)
        n_c = sum(len(comments.read(self.doc, s)) for s in slides)
        n_n = sum(1 for s in slides if self.doc.notes_text(s).strip())
        hid = sum(1 for s in slides if self.doc.is_hidden(s))
        inv = sum(1 for s in slides for e in objects.objects(s) if objects.is_hidden(e))
        ole = sum(1 for s in slides for _ in s._element.iter(tag("p:oleObj")))
        return [
            (tr("Mật khẩu chỉnh sửa"), tr("Có") if self.verifier() is not None else tr("Không"), ""),
            (tr("Mã hóa nội dung tệp"), tr("Không. MiniOffice chưa hỗ trợ mã hóa tệp trình chiếu."), ""),
            (tr("Tác giả, người sửa cuối"), who or tr("Không"), "author" if who else ""),
            (tr("Bình luận"), str(n_c), "comments" if n_c else ""),
            (tr("Ghi chú diễn giả"), tr("{n} slide", n=n_n), "notes" if n_n else ""),
            (tr("Slide ẩn"), str(hid), ""),
            (tr("Đối tượng ẩn"), str(inv), ""),
            (tr("Tệp nhúng"), str(ole), ""),
            (tr("Liên kết ra ngoài"), str(len(links)) + ("" if not links else ": " + ", ".join(links[:3])), ""),
        ]

    def security(self) -> None:
        from minioffice.modules.slides.dialogs.review_dialogs import SecurityDialog

        self.tab.run(SecurityDialog(self.tab))

    def clean(self, key: str) -> None:
        if not self.tab.may_change():
            return
        if key == "author":
            p = self.doc.prs.core_properties
            p.author = p.last_modified_by = ""
            self.tab.mark_dirty()
            return
        with self.tab.change(tr("Xóa thông tin riêng tư"), slides=list(self.doc.slides)):
            for s in self.doc.slides:
                if key == "comments":
                    comments.remove(s, None)
                elif self.doc.notes_text(s).strip():
                    self.doc.set_notes_text(s, "")
