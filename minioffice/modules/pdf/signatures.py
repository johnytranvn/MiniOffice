"""Digital signatures with certificates (PAdES / PKCS#7 through pyHanko) and their verification. Loaded only when needed; nothing goes over the network."""
from __future__ import annotations

import io
import logging
import sys
import warnings
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

import pymupdf

from minioffice.modules.pdf.pdf_io import PdfError

from minioffice.i18n import tr


def available() -> bool:
    import importlib.util

    return importlib.util.find_spec("pyhanko") is not None


def _need() -> None:
    if not available():
        raise PdfError(tr("Thiếu thư viện pyHanko nên không ký được. Cài bằng lệnh: pip install pyhanko"))
    for name in ("pyhanko", "pyhanko_certvalidator"):          # what they log is shown as the result
        logging.getLogger(name).setLevel(logging.CRITICAL)
    warnings.filterwarnings("ignore", message=".*DSA is deprecated.*")


@dataclass
class Certificate:
    name: str
    issuer: str
    start: datetime
    end: datetime

    @property
    def valid_now(self) -> bool:
        return self.start <= datetime.now(timezone.utc) <= self.end


def _name_of(name: Any) -> str:
    from cryptography.x509.oid import NameOID

    got = name.get_attributes_for_oid(NameOID.COMMON_NAME)
    return str(got[0].value) if got else name.rfc4514_string()


def read_certificate(data: bytes, password: str) -> Certificate:
    """The certificate in a .p12 / .pfx file; PdfError when the password is wrong or there is no private key."""
    _need()
    from cryptography.hazmat.primitives.serialization import pkcs12

    try:
        key, cert, _more = pkcs12.load_key_and_certificates(data, password.encode() if password else None)
    except ValueError as exc:
        raise PdfError(tr("Không mở được chứng thư: sai mật khẩu hoặc tệp không đúng loại .p12/.pfx")) from exc
    if key is None or cert is None:
        raise PdfError(tr("Tệp này không có khóa riêng để ký"))
    return Certificate(_name_of(cert.subject), _name_of(cert.issuer), cert.not_valid_before_utc, cert.not_valid_after_utc)


def make_certificate(name: str, email: str, organisation: str, password: str, years: int = 3) -> bytes:
    """A self-signed certificate as .p12: proves that a file was not changed, but others must decide to trust it."""
    _need()
    from cryptography import x509
    from cryptography.hazmat.primitives import hashes, serialization
    from cryptography.hazmat.primitives.asymmetric import rsa
    from cryptography.hazmat.primitives.serialization import pkcs12
    from cryptography.x509.oid import NameOID

    key = rsa.generate_private_key(public_exponent=65537, key_size=3072)
    parts = [x509.NameAttribute(NameOID.COMMON_NAME, name)]
    if organisation:
        parts.append(x509.NameAttribute(NameOID.ORGANIZATION_NAME, organisation))
    if email:
        parts.append(x509.NameAttribute(NameOID.EMAIL_ADDRESS, email))
    who, now = x509.Name(parts), datetime.now(timezone.utc)
    use = dict.fromkeys(("digital_signature", "content_commitment"), True) | dict.fromkeys(
        ("key_encipherment", "data_encipherment", "key_agreement", "key_cert_sign", "crl_sign", "encipher_only", "decipher_only"), False)
    cert = (x509.CertificateBuilder().subject_name(who).issuer_name(who).public_key(key.public_key()).serial_number(x509.random_serial_number())
            .not_valid_before(now - timedelta(minutes=5)).not_valid_after(now + timedelta(days=365 * years))
            .add_extension(x509.BasicConstraints(ca=False, path_length=None), True).add_extension(x509.KeyUsage(**use), True)
            .add_extension(x509.SubjectKeyIdentifier.from_public_key(key.public_key()), False).sign(key, hashes.SHA256()))
    return pkcs12.serialize_key_and_certificates(name.encode("utf-8"), key, cert, None, serialization.BestAvailableEncryption(password.encode()))


def has_signatures(doc: pymupdf.Document) -> bool:
    if not doc.is_form_pdf:
        return False
    from minioffice.modules.pdf import forms

    return any(f.kind == "signature" and f.signed for f in forms.every(doc))


def sign(data: bytes, p12: bytes, password: str, field_name: str, page: int, box: tuple[float, float, float, float] | None, appearance: bytes | None = None, reason: str = "",
         location: str = "", open_password: str = "") -> bytes:
    """Sign the file *data*. The signature is appended, so what is signed stays byte for byte as it was.

    *box* (PDF coordinates) makes a new field; None signs the empty field *field_name*, or invisibly when there is no such field."""
    _need()
    from pyhanko.pdf_utils import content as pc
    from pyhanko.pdf_utils import layout
    from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
    from pyhanko.sign import fields, signers
    from pyhanko.stamp.static import StaticStampStyle

    read_certificate(p12, password)
    signer = signers.SimpleSigner.load_pkcs12_data(p12, other_certs=[], passphrase=password.encode() if password else None)
    w = IncrementalPdfFileWriter(io.BytesIO(data), strict=False)
    if w.prev.encrypted:
        w.encrypt(open_password.encode("utf-8"))
        if not hasattr(w._encrypt, "idnum"):        # MuPDF keeps the protection data in the trailer itself, pyHanko expects an object of its own
            w._encrypt.idnum = -1
    style = None
    if appearance:
        style = StaticStampStyle(background=_page_content(appearance, pc), border_width=0, background_opacity=1.0,
                                 background_layout=layout.SimpleBoxLayoutRule(x_align=layout.AxisAlignment.ALIGN_MID, y_align=layout.AxisAlignment.ALIGN_MID,
                                                                              margins=layout.Margins(0, 0, 0, 0), inner_content_scaling=layout.InnerScaling.STRETCH_TO_FIT))
    spec = fields.SigFieldSpec(field_name, on_page=page, box=tuple(round(v) for v in box)) if box else None
    meta = signers.PdfSignatureMetadata(field_name=field_name, reason=reason or None, location=location or None, md_algorithm="sha256", subfilter=fields.SigSeedSubFilter.PADES)
    try:
        out = signers.PdfSigner(meta, signer=signer, stamp_style=style, new_field_spec=spec).sign_pdf(w, existing_fields_only=False)
    except Exception as exc:  # noqa: BLE001 - reported to the user
        raise PdfError(tr("Không ký được: {exc}", exc=exc)) from exc
    return out.getvalue()


def _page_content(data: bytes, pc: Any) -> Any:
    """The picture of the signature; pyHanko wants a file name."""
    import tempfile

    from minioffice.core.paths import temp_dir

    p = Path(tempfile.mkdtemp(prefix="sig_", dir=temp_dir())) / "look.pdf"
    p.write_bytes(data)
    return pc.ImportedPdfPage(str(p))


@dataclass
class Verdict:
    field: str
    signer: str = ""
    issuer: str = ""
    when: str = ""
    reason: str = ""
    intact: bool = False            # the signed bytes are unchanged
    valid: bool = False             # the signature matches the certificate
    trusted: bool = False           # the certificate leads to an authority this computer trusts
    whole: bool = False             # nothing was added after signing
    changes: str = ""               # what was added after signing
    allowed: bool = True            # those additions are of the harmless kind
    error: str = ""
    notes: list[str] = field(default_factory=list)

    @property
    def state(self) -> str:
        """"good", "unknown" (unchanged, but nobody vouches for the signer) or "bad"."""
        if self.error or not (self.intact and self.valid and self.allowed):
            return "bad"
        return "good" if self.trusted else "unknown"

    @property
    def summary(self) -> str:
        if self.error:
            return tr("Không kiểm tra được chữ ký: {error}", error=self.error)
        if not self.intact or not self.valid:
            return tr("CHỮ KÝ KHÔNG HỢP LỆ: nội dung đã bị sửa sau khi ký hoặc chữ ký hỏng")
        if not self.allowed:
            return tr("Tài liệu đã bị thay đổi sau khi ký")
        return tr("Chữ ký hợp lệ, người ký được tin cậy") if self.trusted else tr("Nội dung nguyên vẹn từ lúc ký, nhưng chưa xác minh được danh tính người ký")


def _roots(extra: list[bytes]) -> list[Any]:
    """Authorities trusted by Windows (or the system), plus certificates chosen by the user."""
    import ssl

    from asn1crypto import pem, x509

    raw: list[bytes] = []
    if sys.platform == "win32":
        for store in ("ROOT", "CA"):
            try:
                raw += [c for c, enc, _t in ssl.enum_certificates(store) if enc == "x509_asn"]  # type: ignore[attr-defined]
            except OSError:
                pass
    else:
        try:
            raw = ssl.create_default_context().get_ca_certs(binary_form=True)
        except ssl.SSLError:
            pass
    for e in extra:
        raw.append(pem.unarmor(e)[2] if pem.detect(e) else e)
    out = []
    for c in raw:
        try:
            out.append(x509.Certificate.load(c))
        except ValueError:
            continue
    return out


def verify(data: bytes, password: str = "", trusted: list[bytes] | None = None) -> list[Verdict]:
    """Check every signature in the file. Revocation lists are not fetched (MiniOffice works offline), and the result says so."""
    _need()
    from pyhanko.pdf_utils.reader import PdfFileReader
    from pyhanko.sign.diff_analysis import ModificationLevel
    from pyhanko.sign.validation import validate_pdf_signature
    from pyhanko_certvalidator import ValidationContext

    try:
        r = PdfFileReader(io.BytesIO(data), strict=False)
        if r.encrypted:
            r.decrypt(password.encode("utf-8"))
        found = r.embedded_signatures
    except Exception as exc:  # noqa: BLE001
        raise PdfError(tr("Không đọc được chữ ký trong tệp: {exc}", exc=exc)) from exc
    roots = _roots(trusted or [])
    out = []
    for s in found:
        v = Verdict(s.field_name)
        try:
            vc = ValidationContext(trust_roots=roots, allow_fetching=False, revocation_mode="soft-fail")
            st = validate_pdf_signature(s, vc)
            cert = st.signing_cert
            v.signer = cert.subject.native.get("common_name") or cert.subject.human_friendly
            v.issuer = cert.issuer.native.get("common_name") or cert.issuer.human_friendly
            t = st.signer_reported_dt
            v.when = t.astimezone().strftime("%d/%m/%Y %H:%M") if t else ""
            v.reason = str(s.sig_object.get("/Reason", "") or "")
            v.intact, v.valid, v.trusted = bool(st.intact), bool(st.valid), bool(st.trusted)
            level = st.modification_level
            v.whole = level is None or level == ModificationLevel.NONE
            v.allowed = level is None or level != ModificationLevel.OTHER
            if not v.whole:
                v.changes = {ModificationLevel.LTA_UPDATES: tr("thông tin lưu trữ lâu dài"), ModificationLevel.FORM_FILLING: tr("điền biểu mẫu hoặc ký thêm"),
                             ModificationLevel.ANNOTATIONS: tr("chú thích")}.get(level, tr("thay đổi khác"))
            now = datetime.now(timezone.utc)
            if not cert.not_valid_before <= now <= cert.not_valid_after:
                v.notes.append(tr("Chứng thư hết hạn ngày {d}", d=cert.not_valid_after.strftime("%d/%m/%Y")))
            if st.timestamp_validity is None:
                v.notes.append(tr("Giờ ký lấy từ máy của người ký, không có dấu thời gian của bên thứ ba"))
            v.notes.append(tr("Chưa kiểm tra chứng thư có bị thu hồi hay không vì MiniOffice không kết nối mạng"))
        except Exception as exc:  # noqa: BLE001 - one damaged signature must not hide the others
            v.error = str(exc) or type(exc).__name__
        out.append(v)
    return out
