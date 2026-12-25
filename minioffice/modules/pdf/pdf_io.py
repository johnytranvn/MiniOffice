"""PDF operations: open/render/search with PyMuPDF; merge/split/extract with pypdf."""
from __future__ import annotations

import re
import secrets
from dataclasses import dataclass, field
from pathlib import Path

import pymupdf
from pypdf import PdfReader, PdfWriter

from minioffice.core.file_manager import safe_save

from minioffice.i18n import tr

STREAM_LIMIT = 300 * 1024 * 1024  # open from memory below this size (lets us overwrite the file on Windows)


class PdfError(Exception):
    pass


# What a PDF can allow or forbid to people who open it without the owner password
PERMISSIONS = {
    "print": pymupdf.PDF_PERM_PRINT | pymupdf.PDF_PERM_PRINT_HQ, "modify": pymupdf.PDF_PERM_MODIFY, "copy": pymupdf.PDF_PERM_COPY,
    "annotate": pymupdf.PDF_PERM_ANNOTATE, "form": pymupdf.PDF_PERM_FORM, "assemble": pymupdf.PDF_PERM_ASSEMBLE,
}
ALL_PERMISSIONS = -4      # every permission bit set, the two reserved low bits clear
OWNER = 4                 # bit of Document.authenticate(): the owner password was given


@dataclass
class Security:
    """How the file is protected; written again on every save."""

    encrypted: bool = False
    user_pw: str = ""
    owner_pw: str = ""
    permissions: int = ALL_PERMISSIONS
    owner: bool = True            # full rights (owner password known, or the file is not protected)
    method: str = ""

    def allows(self, what: str) -> bool:
        return self.owner or not self.encrypted or bool(self.permissions & PERMISSIONS[what])

    def save_options(self) -> dict:
        if not self.encrypted:
            return {"encryption": pymupdf.PDF_ENCRYPT_NONE}
        if not self.owner:         # the owner password is not known: nobody may get more rights through a saved copy
            return {"encryption": pymupdf.PDF_ENCRYPT_AES_256, "user_pw": self.user_pw or None, "owner_pw": secrets.token_hex(16), "permissions": self.permissions}
        return {"encryption": pymupdf.PDF_ENCRYPT_AES_256, "user_pw": self.user_pw or None, "owner_pw": self.owner_pw or self.user_pw or None,
                "permissions": self.permissions}


@dataclass
class PdfDocument:
    path: Path
    doc: pymupdf.Document
    needs_password: bool = False
    modified: bool = False
    from_stream: bool = True
    security: Security = field(default_factory=Security)

    def __post_init__(self) -> None:
        if not self.needs_password:
            self._read_security("", 0)

    @property
    def page_count(self) -> int:
        return self.doc.page_count

    def authenticate(self, password: str) -> bool:
        level = self.doc.authenticate(password)
        if not level:
            return False
        self.needs_password = False
        self._read_security(password, level)
        return True

    def _read_security(self, password: str, level: int) -> None:
        """Remember the protection and keep an unlocked copy in memory (editing needs one)."""
        method = (self.doc.metadata or {}).get("encryption") or ""
        if not method:
            self.security = Security()
            return
        owner = bool(level & OWNER)
        self.security = Security(True, password if level & 2 or not owner else "", password if owner else "", self.doc.permissions, owner, method)
        if not self.from_stream:
            return
        data = self.doc.tobytes(encryption=pymupdf.PDF_ENCRYPT_NONE, garbage=0)
        self.doc.close()
        self.doc = pymupdf.open(stream=data, filetype="pdf")

    def unlock(self, password: str) -> bool:
        """Get full rights with the owner password (read again from the file)."""
        probe = pymupdf.open(str(self.path), filetype="pdf")
        try:
            level = probe.authenticate(password)
        finally:
            probe.close()
        if not level & OWNER:
            return False
        self.security.owner, self.security.owner_pw = True, password
        return True

    # ---------------------------------------------------------- states
    def snapshot(self) -> bytes:
        """The whole document as it is now; object numbers stay the same."""
        return self.doc.tobytes(garbage=0, deflate=False, encryption=pymupdf.PDF_ENCRYPT_NONE)

    def restore(self, data: bytes) -> None:
        old, self.doc = self.doc, pymupdf.open(stream=data, filetype="pdf")
        self.from_stream = True
        old.close()

    # ----------------------------------------------------------- pages
    def page_size(self, index: int) -> tuple[float, float]:
        r = self.doc[index].rect
        return r.width, r.height

    def render(self, index: int, zoom: float, turn: int = 0, clip: tuple | None = None):
        """A PyMuPDF pixmap of page *index* at *zoom* (1.0 = 72 dpi), turned by *turn* degrees; *clip* in display points of the page."""
        m = pymupdf.Matrix(zoom, zoom)
        if turn:
            m.prerotate(turn)
        return self.doc[index].get_pixmap(matrix=m, alpha=False, clip=pymupdf.Rect(clip) if clip else None)

    def rotate(self, pages: list[int], degrees: int) -> None:
        for i in pages:
            page = self.doc[i]
            page.set_rotation((page.rotation + degrees) % 360)
        self.modified = True

    def search(self, text: str, max_hits: int = 5000) -> list[tuple[int, tuple[float, float, float, float]]]:
        hits: list[tuple[int, tuple[float, float, float, float]]] = []
        if not text:
            return hits
        for i in range(self.doc.page_count):
            page = self.doc[i]
            for r in page.search_for(text):
                # search_for returns unrotated coordinates; map to the displayed (rotated) page
                rr = r * page.rotation_matrix
                hits.append((i, (rr.x0, rr.y0, rr.x1, rr.y1)))
                if len(hits) >= max_hits:
                    return hits
        return hits

    def text(self, max_chars: int = 200_000) -> str:
        out = []
        total = 0
        for i in range(self.doc.page_count):
            t = self.doc[i].get_text()
            out.append(tr("[Trang {n}]", n=i + 1) + "\n" + t)
            total += len(t)
            if total > max_chars:
                break
        return "\n".join(out)

    # ------------------------------------------------------------ save
    def final_bytes(self, snapshot: bytes | None = None) -> bytes:
        """The file to write: unused objects dropped (so removed content is really gone), compressed, protected as chosen."""
        with pymupdf.open(stream=snapshot if snapshot is not None else self.snapshot(), filetype="pdf") as clone:
            return clone.tobytes(garbage=3, deflate=True, use_objstms=1, **self.security.save_options())

    def write(self, path: Path, data: bytes) -> None:
        """Replace *path*. A document that was opened straight from the disk is let go first and opened again."""
        same = not self.from_stream and path.resolve() == self.path.resolve()
        if not same:
            safe_save(path, lambda tmp: tmp.write_bytes(data))
            return
        self.doc.close()
        try:
            safe_save(path, lambda tmp: tmp.write_bytes(data))
        finally:
            self.doc = pymupdf.open(stream=data, filetype="pdf")
            if self.security.encrypted:
                self.doc.authenticate(self.security.owner_pw or self.security.user_pw)
            self.from_stream = True

    def save(self, path: Path) -> None:
        self.write(path, self.final_bytes())
        self.modified = False

    def export_page_image(self, index: int, path: Path, dpi: int = 150) -> None:
        pix = self.doc[index].get_pixmap(dpi=dpi, alpha=False)
        fmt = "jpg" if path.suffix.lower() in (".jpg", ".jpeg") else "png"
        safe_save(path, lambda tmp: tmp.write_bytes(pix.tobytes(fmt)), backup=False)

    def close(self) -> None:
        try:
            self.doc.close()
        except Exception:  # noqa: BLE001
            pass


def new_pdf(pages: int = 1, width: float = 595.0, height: float = 842.0) -> PdfDocument:
    """A blank document that has no file yet."""
    doc = pymupdf.open()
    for _ in range(max(1, pages)):
        doc.new_page(width=width, height=height)
    data = doc.tobytes()
    doc.close()
    return PdfDocument(Path("tai_lieu.pdf"), pymupdf.open(stream=data, filetype="pdf"))


def from_bytes(data: bytes, name: str = "tai_lieu.pdf") -> PdfDocument:
    try:
        doc = pymupdf.open(stream=data, filetype="pdf")
    except Exception as exc:  # noqa: BLE001
        raise PdfError(tr('PDF bị hỏng hoặc không hợp lệ: {exc}', exc=exc)) from exc
    return PdfDocument(Path(name), doc, needs_password=bool(doc.needs_pass))


def load(path: Path) -> PdfDocument:
    size = path.stat().st_size
    try:
        if size <= STREAM_LIMIT:
            doc = pymupdf.open(stream=path.read_bytes(), filetype="pdf")
            from_stream = True
        else:
            doc = pymupdf.open(str(path), filetype="pdf")
            from_stream = False
    except Exception as exc:  # noqa: BLE001
        raise PdfError(tr('PDF bị hỏng hoặc không hợp lệ: {exc}', exc=exc)) from exc
    if not doc.needs_pass and doc.page_count == 0:
        doc.close()
        raise PdfError(tr('PDF không có trang nào'))
    return PdfDocument(path, doc, needs_password=bool(doc.needs_pass), from_stream=from_stream)


# ------------------------------------------------------- page range parsing
def parse_ranges(spec: str, page_count: int) -> list[list[int]]:
    """'1-3, 5, 8-' -> [[0,1,2],[4],[7..n-1]] (0-based). Raises PdfError on bad input."""
    groups: list[list[int]] = []
    for part in [p.strip() for p in re.split(r"[;,]", spec) if p.strip()]:
        m = re.fullmatch(r"(\d*)\s*-\s*(\d*)", part)
        if m:
            a = int(m.group(1)) if m.group(1) else 1
            b = int(m.group(2)) if m.group(2) else page_count
        elif part.isdigit():
            a = b = int(part)
        else:
            raise PdfError(tr("Khoảng trang không hợp lệ: '{part}'", part=part))
        if a < 1 or b > page_count or a > b:
            raise PdfError(tr("Khoảng trang ngoài phạm vi 1-{page_count}: '{part}'", page_count=page_count, part=part))
        groups.append(list(range(a - 1, b)))
    if not groups:
        raise PdfError(tr('Chưa nhập khoảng trang'))
    return groups


# ------------------------------------------------------------ operations
def merge_pdfs(inputs: list[Path], output: Path) -> int:
    if len(inputs) < 2:
        raise PdfError(tr('Cần ít nhất 2 file PDF để ghép'))
    writer = PdfWriter()
    pages = 0
    for p in inputs:
        reader = PdfReader(str(p))
        if reader.is_encrypted:
            raise PdfError(tr('{name} được bảo vệ bằng mật khẩu, không thể ghép', name=p.name))
        writer.append(reader)
        pages += len(reader.pages)

    def write(tmp: Path) -> None:
        with tmp.open("wb") as fh:
            writer.write(fh)

    safe_save(output, write)
    return pages


def extract_pages(src: Path, pages: list[int], output: Path) -> None:
    reader = PdfReader(str(src))
    if reader.is_encrypted:
        raise PdfError(tr('PDF có mật khẩu, không thể tách trang'))
    writer = PdfWriter()
    for i in pages:
        writer.add_page(reader.pages[i])

    def write(tmp: Path) -> None:
        with tmp.open("wb") as fh:
            writer.write(fh)

    safe_save(output, write)


def split_pdf(src: Path, groups: list[list[int]], out_dir: Path, stem: str | None = None) -> list[Path]:
    stem = stem or src.stem
    outputs = []
    for g in groups:
        name = f"{stem}_trang_{g[0] + 1}" + (f"-{g[-1] + 1}" if len(g) > 1 else "") + ".pdf"
        out = out_dir / name
        extract_pages(src, g, out)
        outputs.append(out)
    return outputs


def split_each_page(src: Path, out_dir: Path) -> list[Path]:
    n = len(PdfReader(str(src)).pages)
    return split_pdf(src, [[i] for i in range(n)], out_dir)
