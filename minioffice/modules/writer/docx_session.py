"""State shared between DOCX import and export for one open document.

MiniWriter edits a QTextDocument. Everything in the original DOCX that the
editor cannot represent is kept here, keyed by ids stored in Qt format
properties, so that it can be written back unchanged:

* opaque objects (charts, SmartArt, OLE, equations, text boxes, fields,
  footnote/comment references, floating drawings) - shown as a placeholder
  box in the editor and re-inserted verbatim on save;
* original paragraph / run / table properties (pPr, rPr, tblPr) used as the
  base when writing, so borders, shading, keep-with-next, section breaks
  etc. survive;
* original images (blob + drawing XML) so that cropping, effects and
  alt-text are preserved when the picture is unchanged.

The original file is used as the save template, which keeps styles,
numbering definitions, headers/footers, page setup and every package part.
"""
from __future__ import annotations

import copy
import datetime as _dt
import itertools
import re
from dataclasses import dataclass, field
from pathlib import Path

from PySide6.QtCore import QRectF, Qt
from PySide6.QtGui import QColor, QFont, QImage, QPainter, QPen, QTextFormat

# Custom Qt format properties
PROP_PPR = QTextFormat.Property.UserProperty + 1     # block: id of original pPr
PROP_RPR = QTextFormat.Property.UserProperty + 2     # char: id of original rPr
PROP_TBL = QTextFormat.Property.UserProperty + 3     # table: id of original tbl
PROP_NUM = QTextFormat.Property.UserProperty + 4     # list: "numId:ilvl" of original list
PROP_STYLE = QTextFormat.Property.UserProperty + 5   # block: original paragraph style id
# (UserProperty + 6 is PROP_SPACER, defined in docx_reader)
PROP_TOC = QTextFormat.Property.UserProperty + 7     # block: part of a generated table of contents
PROP_CAPTION = QTextFormat.Property.UserProperty + 8  # block: "figure" / "table" caption
PROP_HR = QTextFormat.Property.UserProperty + 9      # block: horizontal line (bottom border)
PROP_COMMENT = QTextFormat.Property.UserProperty + 10  # char: id of the comment anchored on this text

OBJ_PREFIX = "mo-obj:"    # opaque preserved object (image name)
IMG_PREFIX = "mo-img:"    # imported picture
NEW_IMG_PREFIX = "mo-new:"  # picture inserted in MiniWriter

EMU_PER_PX = 9525  # at 96 DPI
PX_PER_PT = 96 / 72


@dataclass
class OpaqueObject:
    kind: str          # "run" | "pchild" | "block"
    element: object    # lxml element (deep copy)
    label: str


@dataclass
class ImageEntry:
    blob: bytes
    filename: str
    drawing: object | None  # original w:drawing / w:pict element, or None for new images
    width_px: float
    height_px: float
    title: str | None = None   # alternative text (wp:docPr title/descr); None = keep what the file has
    descr: str | None = None
    orig_blob: bytes | None = None   # picture before cropping in MiniWriter (kept so the crop can be redone)
    crop: tuple[float, float, float, float] | None = None  # crop rectangle in orig_blob pixels (x, y, w, h)
    # Picture Format effects (session only; the effects are baked into *blob* when saving):
    fx: dict | None = None                 # effect settings (picture_fx.DEFAULTS keys that differ)
    fx_src: bytes | None = None            # the picture before the effects (Reset puts it back)
    fx_size: tuple[float, float] | None = None   # displayed size of the picture itself, without frame/shadow
    fx_offset: tuple[float, float] = (0.0, 0.0)  # where the picture sits inside the rendered image (px)


@dataclass
class FloatObject:
    """A drawing placed freely on the page (text box, text art, shape, picture) - DOCX wp:anchor.

    *anchor* is a QTextCursor at the start of the paragraph that carries the object: Qt keeps it in place
    while the text is edited, so the object moves with its paragraph.  x/y are px (96 DPI) from the origin
    given by h_rel ("column" = left margin, "page" = page edge) and v_rel ("paragraph" = top of the
    anchor paragraph, "page" = top of its page, "margin" = top margin of its page)."""
    name: str          # image resource name (session.images / session.specs)
    anchor: object     # QTextCursor
    x: float
    y: float
    w: float
    h: float
    rot: float = 0.0          # degrees, clockwise
    behind: bool = False      # behind the text (else in front of it)
    h_rel: str = "column"
    v_rel: str = "paragraph"
    hidden: bool = False      # hidden from the Selection pane (not shown, not printed; kept in the file)


@dataclass
class Comment:
    author: str
    initials: str
    text: str
    date: str = ""   # ISO 8601 (UTC)


MM_PER_INCH = 25.4
PAPER_SIZES_MM = {  # name -> (width, height) portrait
    "A4": (210.0, 297.0),
    "A5": (148.0, 210.0),
    "A3": (297.0, 420.0),
    "B5": (176.0, 250.0),
    "Letter": (215.9, 279.4),
    "Legal": (215.9, 355.6),
}


HF_FIELDS = ("PAGE", "NUMPAGES", "DATE", "TIME", "TITLE", "AUTHOR", "FILENAME")
HF_TOKEN_RE = re.compile(r"\{(" + "|".join(HF_FIELDS) + r")\}")


def hf_resolve(text: str, n: int, total: int, info: dict | None = None) -> str:
    """Header/footer text with its {PAGE}, {NUMPAGES}, {DATE}... fields replaced by their values."""
    info = info or {}
    now = _dt.datetime.now()
    values = {"PAGE": str(n), "NUMPAGES": str(total), "DATE": now.strftime("%d/%m/%Y"), "TIME": now.strftime("%H:%M"),
              "TITLE": info.get("title", ""), "AUTHOR": info.get("author", ""), "FILENAME": info.get("filename", "")}
    return HF_TOKEN_RE.sub(lambda m: values[m.group(1)], text)


def mm_to_px(mm: float) -> float:
    return mm * 96 / MM_PER_INCH


@dataclass
class PageSetup:
    """Page size, margins, page colour, header/footer of the document (first section shown)."""

    width_mm: float = 210.0
    height_mm: float = 297.0
    top_mm: float = 25.4
    bottom_mm: float = 25.4
    left_mm: float = 25.4
    right_mm: float = 25.4
    color: str | None = None          # page background "#RRGGBB"
    header_text: str = ""
    footer_text: str = ""
    page_numbers: str = "none"        # none | "<header|footer>-<left|center|right>" (legacy: center | right = footer)
    page_number_format: str = "plain"  # plain ("3") | of ("Trang 3 / 10")
    header_editable: bool = True      # False when the original header/footer has pictures, tables...
    header_mm: float = 12.7           # header from top / footer from bottom of the page
    footer_mm: float = 12.7
    title_pg: bool = False            # different first page
    even_odd: bool = False            # different odd and even pages
    first_header_text: str = ""
    first_footer_text: str = ""
    even_header_text: str = ""
    even_footer_text: str = ""
    ln_mode: str = "none"             # line numbers: none | continuous | page | section
    ln_start: int = 1
    ln_count_by: int = 1
    ln_distance_mm: float = 0.0       # 0 = auto
    ln_changed: bool = False
    changed: bool = False             # size / margins edited in MiniWriter -> write to every section
    color_changed: bool = False
    hf_changed: bool = False

    def hf_attr(self, which: str, index: int) -> str:
        """Attribute holding the header/footer (*which*) text shown on page *index* (0-based)."""
        if self.title_pg and index == 0:
            return f"first_{which}_text"
        if self.even_odd and index % 2 == 1:  # pages 2, 4, ... are the even pages
            return f"even_{which}_text"
        return f"{which}_text"

    def hf_text(self, which: str, index: int) -> str:
        return getattr(self, self.hf_attr(which, index))

    def page_number_place(self) -> tuple[str, str] | None:
        """("header"|"footer", "left"|"center"|"right") or None when pages are not numbered."""
        v = self.page_numbers or "none"
        if v == "none":
            return None
        if "-" not in v:
            v = "footer-" + v
        where, _, align = v.partition("-")
        if where not in ("header", "footer") or align not in ("left", "center", "right"):
            return None
        return where, align

    def page_number_text(self, n: int, total: int) -> str:
        from minioffice.i18n import tr

        return tr("Trang {n} / {total}", n=n, total=total) if self.page_number_format == "of" else str(n)

    @property
    def landscape(self) -> bool:
        return self.width_mm > self.height_mm

    def paper_name(self) -> str:
        w, h = sorted((self.width_mm, self.height_mm))
        for name, (pw, ph) in PAPER_SIZES_MM.items():
            if abs(pw - w) < 1.5 and abs(ph - h) < 1.5:
                return name
        return ""

    @property
    def body_width_px(self) -> float:
        return mm_to_px(self.width_mm - self.left_mm - self.right_mm)

    @property
    def body_height_px(self) -> float:
        return mm_to_px(self.height_mm - self.top_mm - self.bottom_mm)


@dataclass
class DocxSession:
    template: Path | None = None
    objects: dict[str, OpaqueObject] = field(default_factory=dict)
    images: dict[str, ImageEntry] = field(default_factory=dict)
    ppr: dict[int, object] = field(default_factory=dict)
    rpr: dict[int, object] = field(default_factory=dict)
    tbl: dict[int, object] = field(default_factory=dict)
    page: PageSetup = field(default_factory=PageSetup)
    specs: dict[str, dict] = field(default_factory=dict)        # picture name -> MiniOffice drawing spec
    floats: list[FloatObject] = field(default_factory=list)     # floating objects, back to front (z-order)
    comments: dict[int, Comment] = field(default_factory=dict)  # comment id (PROP_COMMENT) -> comment
    core: dict[str, str] = field(default_factory=dict)  # title, author, subject, keywords, comments
    core_changed: bool = False
    restrict_editing: bool = False    # w:documentProtection w:edit="readOnly" in settings.xml
    restrict_changed: bool = False
    hyph_auto: bool = False           # w:autoHyphenation
    hyph_caps: bool = True            # not w:doNotHyphenateCaps
    hyph_min_len: int = 6
    hyph_lang: str = "en_US"
    hyph_changed: bool = False
    col_sects: dict[int, object] = field(default_factory=dict)  # original w:sectPr of column sections read
    col_body_reset: bool = False      # the last section's columns became a column block: write it as 1 column
    _ids: itertools.count = field(default_factory=lambda: itertools.count(1))

    def next_id(self) -> int:
        return next(self._ids)

    def keep_ppr(self, el: object | None) -> int | None:
        if el is None:
            return None
        i = self.next_id()
        self.ppr[i] = copy.deepcopy(el)
        return i

    def keep_rpr(self, el: object | None) -> int | None:
        if el is None:
            return None
        i = self.next_id()
        self.rpr[i] = copy.deepcopy(el)
        return i

    def keep_object(self, kind: str, element: object, label: str) -> str:
        name = f"{OBJ_PREFIX}{self.next_id()}"
        self.objects[name] = OpaqueObject(kind, copy.deepcopy(element), label)
        return name


def placeholder_image(label: str, width: float, height: float, marker: bool = False) -> QImage:
    """Render the editor placeholder for a preserved (non-editable) object."""
    w = max(3, int(width))
    h = max(3, int(height))
    img = QImage(w, h, QImage.Format.Format_ARGB32_Premultiplied)
    img.fill(Qt.GlobalColor.transparent)
    p = QPainter(img)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    if marker:
        p.fillRect(0, 0, w, h, QColor(90, 140, 220, 140))
        p.end()
        return img
    p.setBrush(QColor(236, 241, 248))
    p.setPen(QPen(QColor(120, 140, 170), 1, Qt.PenStyle.DashLine))
    p.drawRoundedRect(QRectF(0.5, 0.5, w - 1, h - 1), 4, 4)
    f = QFont()
    f.setPointSizeF(max(6.0, min(9.0, h / 3)))
    p.setFont(f)
    p.setPen(QColor(50, 70, 110))
    p.drawText(QRectF(4, 2, w - 8, h - 4), Qt.AlignmentFlag.AlignCenter | Qt.TextFlag.TextWordWrap, label)
    p.end()
    return img
