"""Capability matrix and document feature inspection.

Distinguishes four support levels for every format:
  * read      - content can be displayed
  * edit      - content can be edited in MiniOffice
  * save      - the format can be written back
  * preserve  - features MiniOffice does not edit are kept when saving
"""
from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path

from minioffice.office_compatibility.conversion_manager import libreoffice_available
from minioffice.office_compatibility.format_detector import DocFormat

from minioffice.i18n import tr


class Handling(str, Enum):
    EDITABLE = "editable"        # imported, editable and written back
    PRESERVED = "preserved"      # not editable, but kept unchanged on save
    CONVERTED = "converted"      # kept, but simplified (e.g. field -> static text)
    LOST = "lost"                # will be lost if saved in the target format


HANDLING_LABEL = {
    Handling.EDITABLE: tr('Chỉnh sửa được'),
    Handling.PRESERVED: tr('Giữ nguyên khi lưu (không chỉnh sửa)'),
    Handling.CONVERTED: tr('Bị đơn giản hóa khi lưu'),
    Handling.LOST: tr('Có thể bị mất khi lưu'),
}


@dataclass
class Capability:
    read: bool
    edit: bool
    save: bool
    preserve: str  # "full" | "partial" | "none"
    needs_libreoffice: bool = False
    note: str = ""


def capability_matrix() -> dict[DocFormat, Capability]:
    lo = libreoffice_available()
    return {
        DocFormat.DOCX: Capability(True, True, True, "partial",
                                   note=tr('Đối tượng không hỗ trợ (biểu đồ, SmartArt, OLE, công thức toán, chú thích) được giữ nguyên dạng khối.')),
        DocFormat.DOC: Capability(lo, lo, lo, "partial", True, tr('Chuyển đổi qua LibreOffice.')),
        DocFormat.RTF: Capability(lo, lo, lo, "partial", True, tr('Chuyển đổi qua LibreOffice.')),
        DocFormat.TXT: Capability(True, True, True, "full"),
        DocFormat.HTML: Capability(True, True, True, "partial", note=tr('HTML cơ bản (Qt rich text).')),
        DocFormat.XLSX: Capability(True, True, True, "partial", note=tr('Dùng openpyxl; hình khối (shape) và sparkline có thể mất.')),
        DocFormat.XLSM: Capability(True, True, True, "partial", note=tr('Macro không bao giờ chạy; VBA được giữ bằng keep_vba.')),
        DocFormat.XLS: Capability(True, True, lo, "partial", not lo,
                                  tr('Không có LibreOffice: chỉ đọc giá trị (mất công thức), lưu thành XLSX.')),
        DocFormat.CSV: Capability(True, True, True, "full", note=tr('CSV chỉ lưu giá trị của sheet đang mở.')),
        DocFormat.PPTX: Capability(True, True, True, "partial",
                                   note=tr('Thành phần không hiển thị (hoạt ảnh, SmartArt, biểu đồ, media) vẫn được giữ trong file.')),
        DocFormat.PPT: Capability(lo, lo, lo, "partial", True, tr('Chuyển đổi qua LibreOffice.')),
        DocFormat.PDF: Capability(True, True, True, "partial", note=tr('Sửa chữ theo từng dòng hoặc đoạn; phông nhúng thiếu ký tự được thay bằng phông gần giống.')),
    }


@dataclass
class Feature:
    key: str
    label: str
    count: int
    handling: Handling


@dataclass
class CompatibilityReport:
    path: Path | None
    format: DocFormat
    features: list[Feature] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    def add(self, key: str, label: str, count: int, handling: Handling) -> None:
        if count > 0:
            self.features.append(Feature(key, label, count, handling))

    def at_risk(self) -> list[Feature]:
        return [f for f in self.features if f.handling in (Handling.LOST, Handling.CONVERTED)]

    def get(self, key: str) -> Feature | None:
        return next((f for f in self.features if f.key == key), None)

    @property
    def has_risk(self) -> bool:
        return bool(self.at_risk()) or bool(self.notes)


def _count(pattern: str, text: str) -> int:
    return len(re.findall(pattern, text))


def _read_parts(zf: zipfile.ZipFile, prefix: str, suffix: str = ".xml", limit: int = 200 * 1024 * 1024) -> str:
    chunks: list[str] = []
    total = 0
    for name in zf.namelist():
        if name.startswith(prefix) and name.endswith(suffix):
            data = zf.read(name)
            total += len(data)
            if total > limit:
                break
            chunks.append(data.decode("utf-8", "replace"))
    return "\n".join(chunks)


def inspect_docx(path: Path) -> CompatibilityReport:
    rep = CompatibilityReport(path, DocFormat.DOCX)
    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        body = zf.read("word/document.xml").decode("utf-8", "replace") if "word/document.xml" in names else ""
        H = Handling
        rep.add("tables", tr('Bảng'), _count(r"<w:tbl>", body), H.EDITABLE)
        rep.add("images", tr('Hình ảnh'), len([n for n in names if n.startswith("word/media/")]), H.EDITABLE)
        rep.add("hyperlinks", "Hyperlink", _count(r"<w:hyperlink\b", body), H.EDITABLE)
        hf = len([n for n in names if re.match(r"word/(header|footer)\d*\.xml", n)])
        rep.add("header_footer", "Header/Footer", hf, H.PRESERVED)
        rep.add("charts", tr('Biểu đồ'), len([n for n in names if n.startswith("word/charts/chart")]), H.PRESERVED)
        rep.add("embedded", tr('Đối tượng nhúng (OLE)'), len([n for n in names if n.startswith("word/embeddings/")]), H.PRESERVED)
        rep.add("smartart", "SmartArt", len([n for n in names if n.startswith("word/diagrams/data")]), H.PRESERVED)
        rep.add("equations", tr('Công thức toán'), _count(r"<m:oMath\b", body), H.PRESERVED)
        rep.add("textboxes", tr('Hộp văn bản / hình vẽ'), _count(r"<wps:txbx\b|<v:textbox\b", body), H.PRESERVED)
        rep.add("footnotes", tr('Chú thích cuối trang'), _count(r"<w:footnoteReference\b|<w:endnoteReference\b", body), H.PRESERVED)
        rep.add("comments", tr('Nhận xét (comment)'), _count(r"<w:commentReference\b", body), H.PRESERVED)
        rep.add("fields", tr('Trường (field: mục lục, số trang...)'), _count(r"<w:fldChar w:fldCharType=\"begin\"|<w:fldSimple\b", body), H.PRESERVED)
        rep.add("floating", tr('Hình nổi (floating)'), _count(r"<wp:anchor\b", body), H.PRESERVED)
        rep.add("sections", tr('Phân đoạn (section)'), _count(r"<w:sectPr\b", body), H.PRESERVED)
        rep.add("tracked", tr('Theo dõi thay đổi (track changes)'), _count(r"<w:ins\b|<w:del\b", body), H.CONVERTED)
        rep.add("content_controls", "Content control", _count(r"<w:sdt>", body), H.CONVERTED)
        rep.add("bookmarks", "Bookmark", _count(r"<w:bookmarkStart\b(?![^>]*w:name=\"_GoBack\")", body), H.LOST)
        rep.add("macros", "Macro VBA", int("word/vbaProject.bin" in names), H.LOST)
        if "word/vbaProject.bin" in names:
            rep.notes.append(tr('Tài liệu chứa macro. MiniOffice không chạy macro và không ghi lại macro khi lưu DOCX.'))
        if _count(r"<w:vMerge\b|<w:gridSpan\b", body):
            rep.notes.append(tr('Bảng có ô gộp: được hỗ trợ cơ bản, nên kiểm tra lại sau khi lưu.'))
    return rep


SUPPORTED_FUNCTIONS = {
    "SUM", "AVERAGE", "COUNT", "COUNTA", "MIN", "MAX", "IF", "AND", "OR", "NOT", "ROUND", "ABS",
    "CONCATENATE", "CONCAT", "LEN", "UPPER", "LOWER", "TRIM", "IFERROR", "SUMIF", "COUNTIF", "AVERAGEIF",
    "INT", "MOD", "POWER", "SQRT", "TODAY", "NOW", "LEFT", "RIGHT", "MID", "PRODUCT", "ROUNDUP", "ROUNDDOWN",
    "PI", "TRUE", "FALSE",
}


def inspect_xlsx(path: Path, fmt: DocFormat = DocFormat.XLSX) -> CompatibilityReport:
    rep = CompatibilityReport(path, fmt)
    H = Handling
    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        sheets = _read_parts(zf, "xl/worksheets/sheet")
        drawings = _read_parts(zf, "xl/drawings/drawing")
        rep.add("sheets", "Sheet", len([n for n in names if re.match(r"xl/worksheets/sheet\d+\.xml$", n)]), H.EDITABLE)
        formulas = re.findall(r"<f(?:\s[^>]*)?>([^<]*)</f>", sheets)
        rep.add("formulas", tr('Công thức'), len(formulas), H.EDITABLE)
        unsupported: set[str] = set()
        for f in formulas:
            for fn in re.findall(r"([A-Z][A-Z0-9\.]*)\(", f.upper()):
                if fn not in SUPPORTED_FUNCTIONS:
                    unsupported.add(fn)
        if unsupported:
            rep.add("adv_functions", tr('Hàm nâng cao (giữ công thức, hiển thị giá trị đã lưu): ')
                    + ", ".join(sorted(unsupported)[:10]), len(unsupported), H.PRESERVED)
        rep.add("merged", tr('Ô gộp'), _count(r"<mergeCell\b", sheets), H.EDITABLE)
        rep.add("charts", tr('Biểu đồ'), len([n for n in names if re.match(r"xl/charts/chart\d+\.xml$", n)]), H.PRESERVED)
        rep.add("images", tr('Hình ảnh'), len([n for n in names if n.startswith("xl/media/")]), H.PRESERVED)
        rep.add("shapes", tr('Hình khối / hộp văn bản'), _count(r"<xdr:sp\b", drawings), H.LOST)
        rep.add("comments", tr('Ghi chú ô (comment)'), len([n for n in names if re.match(r"xl/comments\d*\.xml$", n)]), H.PRESERVED)
        rep.add("data_validation", tr('Kiểm tra dữ liệu (data validation)'), _count(r"<dataValidation\b", sheets), H.PRESERVED)
        rep.add("cond_format", tr('Định dạng có điều kiện'), _count(r"<conditionalFormatting\b", sheets), H.PRESERVED)
        rep.add("tables", tr('Bảng Excel (Table)'), len([n for n in names if n.startswith("xl/tables/")]), H.PRESERVED)
        rep.add("pivot", "PivotTable", len([n for n in names if n.startswith("xl/pivotTables/")]), H.PRESERVED)
        rep.add("external", tr('Liên kết ngoài'), len([n for n in names if n.startswith("xl/externalLinks/")]), H.PRESERVED)
        rep.add("hyperlinks", "Hyperlink", _count(r"<hyperlink\b", sheets), H.PRESERVED)
        rep.add("sparklines", "Sparkline", _count(r"<x14:sparklineGroup\b", sheets), H.LOST)
        rep.add("slicers", "Slicer/Timeline", len([n for n in names if n.startswith(("xl/slicers/", "xl/timelines/"))]), H.LOST)
        rep.add("form_controls", "Form control/ActiveX", len([n for n in names if n.startswith(("xl/ctrlProps/", "xl/activeX/"))]), H.LOST)
        has_vba = "xl/vbaProject.bin" in names
        rep.add("macros", "Macro VBA", int(has_vba), H.PRESERVED if fmt == DocFormat.XLSM else H.LOST)
        if has_vba:
            rep.notes.append(tr('Macro VBA không bao giờ được chạy trong MiniOffice.'))
            if fmt != DocFormat.XLSM:
                rep.notes.append(tr('File chứa VBA nhưng không phải XLSM: lưu thành .xlsm để giữ macro.'))
    return rep


def inspect_pptx(path: Path) -> CompatibilityReport:
    rep = CompatibilityReport(path, DocFormat.PPTX)
    H = Handling
    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        slides = _read_parts(zf, "ppt/slides/slide")
        rep.add("slides", "Slide", len([n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)]), H.EDITABLE)
        rep.add("images", tr('Hình ảnh'), _count(r"<p:pic>", slides), H.EDITABLE)
        rep.add("tables", tr('Bảng'), _count(r"<a:tbl>", slides), H.PRESERVED)
        rep.add("charts", tr('Biểu đồ'), len([n for n in names if n.startswith("ppt/charts/chart")]), H.PRESERVED)
        rep.add("smartart", "SmartArt", len([n for n in names if n.startswith("ppt/diagrams/data")]), H.PRESERVED)
        rep.add("media", tr('Âm thanh / video'), len([n for n in names if re.search(r"ppt/media/.*\.(mp4|wmv|avi|mov|mp3|wav|m4a)$", n, re.I)]), H.PRESERVED)
        rep.add("animations", tr('Hoạt ảnh (animation)'), _count(r"<p:timing\b", slides), H.PRESERVED)
        rep.add("transitions", tr('Hiệu ứng chuyển slide'), _count(r"<p:transition\b", slides), H.PRESERVED)
        rep.add("notes", tr('Ghi chú diễn giả'), len([n for n in names if re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", n)]), H.PRESERVED)
        rep.add("masters", "Slide master", len([n for n in names if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n)]), H.PRESERVED)
        rep.add("groups", tr('Nhóm hình (group)'), _count(r"<p:grpSp>", slides), H.PRESERVED)
        rep.add("embedded", tr('Đối tượng nhúng (OLE)'), len([n for n in names if n.startswith("ppt/embeddings/")]), H.PRESERVED)
        rep.add("hyperlinks", "Hyperlink", _count(r"<a:hlinkClick\b", slides), H.PRESERVED)
        rep.add("comments", tr('Nhận xét'), len([n for n in names if n.startswith(("ppt/comments/", "ppt/comments"))]), H.PRESERVED)
        if "ppt/vbaProject.bin" in names:
            rep.add("macros", "Macro VBA", 1, H.PRESERVED)
            rep.notes.append(tr('Macro VBA không bao giờ được chạy trong MiniOffice.'))
    return rep


def inspect(path: Path, fmt: DocFormat) -> CompatibilityReport:
    try:
        if fmt == DocFormat.DOCX:
            return inspect_docx(path)
        if fmt in (DocFormat.XLSX, DocFormat.XLSM):
            return inspect_xlsx(path, fmt)
        if fmt == DocFormat.PPTX:
            return inspect_pptx(path)
    except (zipfile.BadZipFile, KeyError, OSError) as exc:
        rep = CompatibilityReport(path, fmt)
        rep.notes.append(tr('Không kiểm tra được cấu trúc tài liệu: {exc}', exc=exc))
        return rep
    return CompatibilityReport(path, fmt)
