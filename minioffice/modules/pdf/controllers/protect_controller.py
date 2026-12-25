"""Passwords and permissions, digital signatures, redaction and hidden information."""
from __future__ import annotations

from pathlib import Path
from typing import Any

import pymupdf

from minioffice.core.file_manager import safe_save
from minioffice.i18n import tr
from minioffice.modules.pdf import engines, forms, security, signatures, textbox, textsel
from minioffice.modules.pdf.controllers.base import Controller
from minioffice.modules.pdf.pdf_io import ALL_PERMISSIONS, PERMISSIONS, PdfError, Security

CERT_FILES = tr("Chứng thư số") + " (*.p12 *.pfx)"


class ProtectController(Controller):
    # ------------------------------------------------------- passwords
    def encrypt(self) -> None:
        from minioffice.modules.pdf.dialogs.protect_dialogs import EncryptDialog

        if self.tab.owner_needed():
            dlg = EncryptDialog(self.tab.pdf.security, self.tab)
            if self.tab.run(dlg):
                self.set_security(*dlg.values())

    def set_security(self, user_pw: str, owner_pw: str, allowed: list[str]) -> None:
        """Protection is written when the document is saved."""
        self.tab.pdf.security = Security(True, user_pw, owner_pw, security.permission_bits(allowed), True, "AES 256")
        self.tab.mark_dirty()
        self.say(tr("Đã đặt bảo vệ, có hiệu lực khi lưu tài liệu"))

    def password(self) -> None:
        """Only the password to open the file; permissions stay as they are."""
        from minioffice.modules.pdf.dialogs.protect_dialogs import PasswordDialog

        if self.tab.owner_needed():
            dlg = PasswordDialog(tr("Đặt mật khẩu"), tr("Mật khẩu mở tài liệu:"), True, self.tab)
            if self.tab.run(dlg):
                s = self.tab.pdf.security
                self.set_security(dlg.password(), s.owner_pw if s.encrypted else "", [k for k in PERMISSIONS if not s.encrypted or s.permissions & PERMISSIONS[k]])

    def remove(self) -> None:
        if not self.tab.pdf.security.encrypted:
            self.say(tr("Tài liệu không có mật khẩu"))
        elif self.tab.owner_needed() and self.tab.ask(tr("Gỡ mật khẩu"), tr("Gỡ mật khẩu và mọi giới hạn? Ai có tệp cũng mở và sửa được sau khi bạn lưu.")):
            self.clear_security()

    def clear_security(self) -> None:
        self.tab.pdf.security = Security()
        self.tab.mark_dirty()
        self.say(tr("Đã gỡ bảo vệ, có hiệu lực khi lưu tài liệu"))

    def restrict(self, what: str, on: bool) -> None:
        """Forbid printing or editing. Needs an owner password, or anyone could lift it."""
        from minioffice.modules.pdf.dialogs.protect_dialogs import PasswordDialog

        s = self.tab.pdf.security
        if self.tab.owner_needed():
            allowed = {k for k in PERMISSIONS if not s.encrypted or s.permissions & PERMISSIONS[k]}
            group = {"modify", "assemble", "annotate"} if what == "modify" else {what}
            allowed = allowed - group if on else allowed | group
            owner = s.owner_pw
            if on and not owner:
                dlg = PasswordDialog(tr("Mật khẩu chủ sở hữu"), tr("Đặt mật khẩu chủ sở hữu để giới hạn có tác dụng:"), True, self.tab)
                owner = dlg.password() if self.tab.run(dlg) else ""
            if owner or not on:
                if not on and not s.user_pw and allowed == set(PERMISSIONS):
                    self.clear_security()
                else:
                    self.set_security(s.user_pw, owner, sorted(allowed))
        self.tab.sync_actions()

    def forbids(self, what: str) -> bool:
        s = self.tab.pdf.security
        return s.encrypted and not s.permissions & PERMISSIONS[what] and s.permissions != ALL_PERMISSIONS

    # ------------------------------------------------------ signatures
    def _ready(self) -> bool:
        if not engines.enabled("signatures"):
            self.tab.info(tr("Phần chữ ký số đang tắt. Bật lại ở thẻ Tiện ích."))
        elif not signatures.available():
            self.tab.info(tr("Thiếu thư viện pyHanko nên không ký được. Cài bằng lệnh: pip install pyhanko"))
        else:
            return True
        return False

    def make_certificate(self) -> None:
        from minioffice.modules.pdf.dialogs.protect_dialogs import CertificateDialog

        if not self._ready():
            return
        dlg = CertificateDialog(self.hub.annot.author(), self.tab)
        if self.tab.run(dlg):
            p = self.ask_save(tr("Lưu chứng thư"), str(Path(self.folder()) / "chung_thu.p12"), CERT_FILES, "p12")
            if p is not None:
                got = self.work(tr("Tạo chứng thư"), lambda _p: signatures.make_certificate(**dlg.values()), False)
                if got:
                    safe_save(p, lambda tmp: tmp.write_bytes(got))
                    engines.put_setting("certificate", str(p))
                    self.tab.info(tr("Đã lưu chứng thư tự ký:\n{path}\n\nGiữ kín tệp này và mật khẩu. Vì tự ký, máy người nhận sẽ báo chưa xác minh được danh tính cho đến khi họ chọn tin chứng thư của bạn.", path=p))

    def sign(self, field: str = "") -> None:
        """Sign the document: in an empty signature field, or in a frame drawn with the mouse."""
        if not self._ready() or not self.tab.allowed("form"):
            return
        empty = [f for f in forms.every(self.doc) if f.kind == "signature" and not f.signed]
        if field:
            f = next(f for f in empty if f.name == field)
            self.tab.view.go_to(f.page)
            self._sign(f.page, f.rect, f.name, False)
        elif empty and self.tab.ask(tr("Ký số"), tr("Ký vào ô chữ ký có sẵn \"{name}\"? Chọn Không để tự kéo khung.", name=empty[0].name)):
            self.sign(empty[0].name)
        else:
            self.tools.use("sign")

    def sign_at(self, i: int, r: pymupdf.Rect) -> None:
        self._sign(i, r, "", True)

    def _sign(self, i: int, r: pymupdf.Rect, field: str, new: bool) -> None:
        from minioffice.modules.pdf.dialogs.protect_dialogs import SignDialog

        dlg = SignDialog(engines.setting("certificate", ""), self.tab)
        if not self.tab.run(dlg):
            return
        v = dlg.values()
        p = self.ask_save(tr("Lưu tài liệu đã ký"), self.start("_da_ky.pdf"), "PDF (*.pdf)", "pdf")
        if p is None:
            return
        engines.put_setting("certificate", v["path"])
        if self.sign_file(p, i, r, field, new, **v) and self.tab.ask(tr("Ký số"), tr("Đã ký và kiểm tra lại chữ ký:\n{path}\n\nMở tệp đã ký?", path=p)):
            self.hub.file.open_path(str(p))

    def sign_file(self, out: Path, i: int, r: pymupdf.Rect, field: str, new: bool, path: str, password: str, reason: str = "", location: str = "", image: bytes | None = None) -> bool:
        """Write a signed copy. The open document stays as it is; what was written is checked before success is reported."""
        page = self.doc[i]
        shown = (r * page.rotation_matrix).normalize()
        q = (r * ~page.transformation_matrix).normalize()
        # nothing changed since opening: sign the file as it is, so earlier signatures stay valid
        s = self.tab.pdf.security
        keep = self.tab.path is not None and not self.tab.is_modified() and self.tab.path.exists()
        data = self.tab.path.read_bytes() if keep else self.tab.pdf.final_bytes()
        pw = s.owner_pw or s.user_pw
        name = field or forms.free_name(self.doc, "signature")
        turned = page.rotation

        def work(_progress: Any) -> bool:
            p12 = Path(path).read_bytes()
            cert = signatures.read_certificate(p12, password)
            if not cert.valid_now:
                raise PdfError(tr("Chứng thư đã hết hạn hoặc chưa có hiệu lực"))
            look = self._look(cert.name, shown.width, shown.height, reason, location, image, turned)
            done = signatures.sign(data, p12, password, name, i, (q.x0, q.y0, q.x1, q.y1) if new else None, look, reason, location, pw)
            verdict = next(v for v in signatures.verify(done, pw) if v.field == name)
            if verdict.state == "bad":
                raise PdfError(verdict.summary)
            safe_save(out, lambda tmp: tmp.write_bytes(done))
            return True
        return bool(self.work(tr("Ký số"), work, False))

    @staticmethod
    def _look(who: str, w: float, h: float, reason: str, location: str, image: bytes | None, turned: int) -> bytes:
        """The visible part of the signature: a picture if given, and who signed when."""
        from datetime import datetime

        text = "\n".join(x for x in (tr("Ký số bởi: {who}", who=who), f"{datetime.now():%d/%m/%Y %H:%M}", tr("Lý do: {x}", x=reason) if reason else "", tr("Nơi ký: {x}", x=location) if location else "") if x)
        doc = pymupdf.open()
        page = doc.new_page(width=w, height=h)
        left = 0.0
        if image:
            src = textbox.image_page(image)
            left = w * 0.42
            page.show_pdf_page(pymupdf.Rect(3, 3, left - 2, h - 3), src)
        st = textbox.TextStyle(size=11, color="1A3E7A", pad=4)
        while st.size > 3 and textbox.size_of(text, st, w - left)[1] > h:
            st.size -= 0.5
        textbox.draw(page, pymupdf.Rect(left, 0, w, h), text, st, middle=True)
        page.draw_rect(page.rect + (0.5, 0.5, -0.5, -0.5), color=textbox.rgb("1A56C4"), width=0.8)
        if turned:
            out = pymupdf.open()
            a, b = (h, w) if turned in (90, 270) else (w, h)
            q = out.new_page(width=a, height=b)
            q.show_pdf_page(q.rect, doc, rotate=turned)        # the page turns it back when shown
            doc = out
        doc.subset_fonts()
        return doc.tobytes()

    def verify(self) -> None:
        from minioffice.modules.pdf.dialogs.protect_dialogs import VerifyDialog

        if not self._ready():
            return
        got = self.verdicts()
        if got is None:
            return
        if not got:
            self.tab.info(tr("Tài liệu không có chữ ký số nào."))
            return
        self.tab.run(VerifyDialog(got, self.tab.is_modified(), self.tab))

    def verdicts(self, trusted: list[bytes] | None = None) -> list[signatures.Verdict] | None:
        """Checks the file as it was saved: changes that are not saved do not count."""
        s = self.tab.pdf.security
        path = self.tab.path
        if path is None or not path.exists():
            return []
        return self.work(tr("Kiểm tra chữ ký"), lambda _p: signatures.verify(path.read_bytes(), s.owner_pw or s.user_pw, trusted), False)

    # ------------------------------------------------------- redaction
    def mark(self, rects: list[tuple[int, list[pymupdf.Rect]]]) -> bool:
        who = self.hub.annot.author()
        return self.do(tr("Đánh dấu xóa"), lambda: [security.mark(self.doc, i, rs, who) for i, rs in rects if rs], [i for i, _r in rects])

    def mark_selection(self) -> None:
        rects = self.tools.text_rects()
        if rects:
            self.mark(rects)
            self.tools.clear()

    def mark_find(self) -> None:
        from minioffice.modules.pdf.dialogs.protect_dialogs import FindMarkDialog

        if not self.tab.may_change("modify"):
            return
        dlg = FindMarkDialog(self.tab)
        if self.tab.run(dlg):
            n = self.mark_all(*dlg.values())
            if n is not None:
                self.tab.info(tr("Đã đánh dấu {n} chỗ. Xem lại, rồi chọn Áp dụng xóa để xóa hẳn.", n=n) if n else tr("Không tìm thấy chỗ nào phù hợp."))

    def mark_all(self, queries: list[tuple[str, bool]], case: bool = False, whole: bool = False) -> int | None:
        """Mark every place that fits one of the (text, is a pattern) queries."""
        n = [0]
        who = self.hub.annot.author()

        def work() -> None:
            for i in range(self.doc.page_count):
                t = textsel.read(self.doc[i])
                rects = [r for q, rx in queries for a, b in textsel.find(t, q, case, whole and not rx, regex=rx) for r in textsel.rects(t, a, b)]
                if rects:
                    n[0] += security.mark(self.doc, i, rects, who)
        return n[0] if self.do(tr("Đánh dấu xóa"), work, None) else None

    def apply(self) -> None:
        todo = security.marks(self.doc)
        n = sum(len(r) for r in todo.values())
        if not n:
            self.tab.info(tr("Chưa có vùng nào được đánh dấu. Dùng Đánh dấu xóa hoặc Tìm và đánh dấu trước."))
            return
        text = tr("Xóa hẳn nội dung ở {n} vùng trên {p} trang?\n\nChữ, hình ảnh, chú thích và trường biểu mẫu dưới các vùng này bị lấy ra khỏi tài liệu, không chỉ bị che. Sau khi lưu và đóng tệp sẽ không khôi phục được.\n\n"
                  "Lưu ý: tệp gốc trên đĩa và bản sao lưu tự động của MiniOffice vẫn còn nội dung cũ; hãy lưu thành tệp mới và xóa bản cũ nếu cần.", n=n, p=len(todo))
        if self.tab.ask(tr("Áp dụng xóa"), text) and self.redact():
            self.say(tr("Đã xóa nội dung ở {n} vùng và kiểm tra lại: không còn chữ dưới các vùng đó", n=n))
            info = security.hidden_info(self.doc)
            if (info["metadata"] or info["files"] or info["scripts"]) and self.tab.ask(tr("Áp dụng xóa"), tr("Tài liệu còn thông tin ẩn (siêu dữ liệu, tệp đính kèm hoặc mã script) có thể lộ nội dung. Xem và xóa luôn?")):
                self.clean()

    def redact(self) -> bool:
        return self.do(tr("Xóa nội dung nhạy cảm"), lambda: security.redact(self.doc), None)

    def clean(self) -> None:
        from minioffice.modules.pdf.dialogs.protect_dialogs import CleanDialog

        if not self.tab.may_change("modify"):
            return
        dlg = CleanDialog(security.hidden_info(self.doc), self.tab)
        if self.tab.run(dlg):
            self.do(tr("Xóa thông tin ẩn"), lambda: security.clean(self.doc, **dlg.values()), None)
