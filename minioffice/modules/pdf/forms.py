"""Form fields: create, change, fill in, export and import the data."""
from __future__ import annotations

import csv
import io
import json
import re
from dataclasses import dataclass, field
from typing import Any

import pymupdf

from minioffice.modules.pdf import content
from minioffice.modules.pdf.pdf_io import PdfError
from minioffice.modules.pdf.textbox import TextStyle, hex_of, rgb, text_page

from minioffice.i18n import tr

T = pymupdf
KINDS = {"text": T.PDF_WIDGET_TYPE_TEXT, "check": T.PDF_WIDGET_TYPE_CHECKBOX, "radio": T.PDF_WIDGET_TYPE_RADIOBUTTON, "combo": T.PDF_WIDGET_TYPE_COMBOBOX,
         "list": T.PDF_WIDGET_TYPE_LISTBOX, "button": T.PDF_WIDGET_TYPE_BUTTON, "signature": T.PDF_WIDGET_TYPE_SIGNATURE}
NAMES = {"text": tr("Ô nhập chữ"), "check": tr("Hộp kiểm"), "radio": tr("Nút chọn"), "combo": tr("Danh sách thả xuống"), "list": tr("Hộp danh sách"), "button": tr("Nút bấm"),
         "signature": tr("Ô chữ ký")}
BY_TYPE = {v: k for k, v in KINDS.items()}
SIZES = {"text": (160, 22), "check": (14, 14), "radio": (14, 14), "combo": (140, 22), "list": (140, 64), "button": (90, 26), "signature": (180, 56)}
READ_ONLY, REQUIRED, MULTILINE, PASSWORD = 1, 2, 1 << 12, 1 << 13
OPTION = "MOOption"


@dataclass
class Field:
    page: int
    xref: int
    kind: str
    name: str
    rect: pymupdf.Rect
    value: str = ""
    label: str = ""
    choices: list[str] = field(default_factory=list)
    flags: int = 0
    size: float = 0
    color: str = "000000"
    fill: str = ""
    border: str = ""
    maxlen: int = 0
    caption: str = ""
    option: str = ""               # what a radio button or check box stands for
    checked: bool = False
    signed: bool = False
    action: str = ""               # web address opened by a button

    @property
    def read_only(self) -> bool:
        return bool(self.flags & READ_ONLY)


def _top(doc: pymupdf.Document, xref: int) -> int:
    """The object that holds the name and the value (a widget can be one of several kids)."""
    kind, value = doc.xref_get_key(xref, "Parent")
    if kind == "xref" and doc.xref_get_key(xref, "T")[0] == "null":
        return int(value.split()[0])
    return xref


def _on_name(doc: pymupdf.Document, xref: int) -> str:
    kind, value = doc.xref_get_key(xref, "AP/N")
    if kind == "xref":
        value = doc.xref_object(int(value.split()[0]), compressed=True)
    names = re.findall(r"/([^\s/<>\[\]()]+)\s+\d+ \d+ R", value)
    return next((n for n in names if n != "Off"), "Yes")


def _read(doc: pymupdf.Document, pno: int, w: Any) -> Field:
    kind = BY_TYPE.get(w.field_type, "text")
    f = Field(pno, w.xref, kind, w.field_name or "", pymupdf.Rect(w.rect), label=w.field_label or "", flags=w.field_flags or 0, size=w.text_fontsize or 0,
              color=hex_of(w.text_color) or "000000", fill=hex_of(w.fill_color), border=hex_of(w.border_color), maxlen=w.text_maxlen or 0)
    if kind in ("combo", "list"):
        f.choices = [c if isinstance(c, str) else c[1] for c in (w.choice_values or [])]
    if kind in ("check", "radio"):
        on = _on_name(doc, w.xref)
        f.option = content._text_key(doc, w.xref, OPTION) or on
        f.checked = doc.xref_get_key(w.xref, "AS")[1] == "/" + on
        f.value = f.option if f.checked else ""
    elif kind == "signature":
        f.signed = doc.xref_get_key(_top(doc, w.xref), "V")[0] != "null"
    elif kind == "button":
        f.caption = w.button_caption or ""
        k, v = doc.xref_get_key(w.xref, "A/URI")
        f.action = v if k == "string" else ""
    else:
        v = w.field_value
        f.value = "\n".join(map(str, v)) if isinstance(v, (list, tuple)) else ("" if v is None else str(v))
    return f


def on_page(doc: pymupdf.Document, pno: int) -> list[Field]:
    return [_read(doc, pno, w) for w in doc[pno].widgets()]


def every(doc: pymupdf.Document) -> list[Field]:
    if not doc.is_form_pdf:
        return []
    return [f for i in range(doc.page_count) if doc.xref_get_key(doc.page_xref(i), "Annots")[0] != "null" for f in on_page(doc, i)]


def get(doc: pymupdf.Document, pno: int, xref: int) -> Field | None:
    return next((f for f in on_page(doc, pno) if f.xref == xref), None)


def _load(page: pymupdf.Page, xref: int) -> Any:
    for w in page.widgets():
        if w.xref == xref:
            w.held = page                # a field dies with its page
            return w
    raise PdfError(tr("Trường biểu mẫu không còn trên trang"))


def free_name(doc: pymupdf.Document, kind: str) -> str:
    base = {"text": "Text", "check": "Check", "radio": "Group", "combo": "Combo", "list": "List", "button": "Button", "signature": "Signature"}[kind]
    have = {f.name for f in every(doc)}
    return next(f"{base}{i}" for i in range(1, 100000) if f"{base}{i}" not in have)


def add(doc: pymupdf.Document, pno: int, f: Field) -> int:
    """Create a field; a radio button with the name of an existing group joins that group."""
    others = [x for x in every(doc) if x.name == f.name]
    if any(x.kind != f.kind for x in others) or (others and f.kind != "radio"):
        raise PdfError(tr("Đã có trường tên \"{name}\"", name=f.name))
    if not f.name.strip() or "." in f.name:
        raise PdfError(tr("Tên trường không được để trống hoặc chứa dấu chấm"))
    if f.kind == "radio":
        return _add_radio(doc, pno, f, others)
    page = doc[pno]
    w = pymupdf.Widget()
    w.field_type, w.field_name, w.rect = KINDS[f.kind], f.name, f.rect
    _apply(w, f)
    if f.kind == "check":
        w.field_value = f.checked
    page.add_widget(w)
    xref = w.xref
    if f.kind == "button":
        _button(doc, xref, f)
    if f.kind == "list":
        _list(doc, pno, xref)
    if f.kind == "check" and f.option:
        doc.xref_set_key(xref, OPTION, pymupdf.get_pdf_str(f.option))
    return xref


def _apply(w: Any, f: Field) -> None:
    w.field_label = f.label or f.name
    w.field_flags = f.flags | (1 << 17 if f.kind == "combo" else 0)
    w.text_fontsize = f.size
    w.text_color = rgb(f.color)
    w.fill_color = rgb(f.fill) if f.fill else None
    w.border_color = rgb(f.border) if f.border else None
    w.border_width = 1 if f.border else 0
    if f.kind == "text":
        w.text_maxlen = f.maxlen
        w.field_value = f.value
    elif f.kind in ("combo", "list"):
        w.choice_values = f.choices or [" "]
        w.field_value = f.value or (w.choice_values[0] if f.kind == "combo" else "")
    elif f.kind == "button":
        w.button_caption = f.caption


def _button(doc: pymupdf.Document, xref: int, f: Field) -> None:
    from minioffice.modules.pdf.annots import _appearance

    st = TextStyle(size=f.size or 11, color=f.color, align="center", fill=f.fill or "E9EDF3", border=f.border or "6B7280")
    _appearance(doc, xref, text_page(f.caption, st, f.rect.width, f.rect.height, middle=True))
    doc.xref_set_key(xref, "A", f"<</S/URI/URI {pymupdf.get_pdf_str(f.action)}>>" if f.action else "null")


def _list(doc: pymupdf.Document, pno: int, xref: int) -> None:
    """Picture of a list box: MuPDF draws none, so the choices would not be seen."""
    from minioffice.modules.pdf.annots import _appearance
    from minioffice.modules.pdf.textbox import draw

    f = get(doc, pno, xref)
    if f is None:
        return
    src = pymupdf.open()
    page = src.new_page(width=max(4, f.rect.width), height=max(4, f.rect.height))
    size = f.size or 11
    row, chosen = size * 1.25, f.value.split("\n")
    if f.fill or f.border:
        page.draw_rect(page.rect + (0.5, 0.5, -0.5, -0.5), color=rgb(f.border) if f.border else None, fill=rgb(f.fill) if f.fill else None)
    first = next((i for i, c in enumerate(f.choices) if c in chosen), 0)
    shown = max(1, int((page.rect.height - 3) / row))
    first = max(0, min(first, len(f.choices) - shown))
    for k, c in enumerate(f.choices[first:first + shown]):
        box = pymupdf.Rect(1.5, 1.5 + k * row, page.rect.width - 1.5, 1.5 + (k + 1) * row)
        if c in chosen:
            page.draw_rect(box, color=None, fill=rgb("BBD3F5"))
        draw(page, pymupdf.Rect(box.x0, box.y0, 10000, box.y1), c, TextStyle(size=size, color=f.color, pad=1, spacing=1.05))
    if any(not c.isascii() for c in "".join(f.choices)):
        src.subset_fonts()
    _appearance(doc, xref, src)
    content.refresh(doc, doc[pno])


def _circle(w: float, h: float, on: bool, f: Field) -> bytes:
    """Picture of a radio button."""
    def ring(r: float) -> str:
        k, x, y = r * 0.5523, w / 2, h / 2
        return (f"{x + r:.2f} {y:.2f} m {x + r:.2f} {y + k:.2f} {x + k:.2f} {y + r:.2f} {x:.2f} {y + r:.2f} c {x - k:.2f} {y + r:.2f} {x - r:.2f} {y + k:.2f} {x - r:.2f} {y:.2f} c "
                f"{x - r:.2f} {y - k:.2f} {x - k:.2f} {y - r:.2f} {x:.2f} {y - r:.2f} c {x + k:.2f} {y - r:.2f} {x + r:.2f} {y - k:.2f} {x + r:.2f} {y:.2f} c h ")
    r = min(w, h) / 2 - 0.8
    out = "q {} {} {} rg {} {} {} RG 1 w ".format(*(round(v, 3) for v in rgb(f.fill or "FFFFFF")), *(round(v, 3) for v in rgb(f.border or "404040"))) + ring(r) + "B "
    if on:
        out += "{} {} {} rg ".format(*(round(v, 3) for v in rgb(f.color))) + ring(r * 0.5) + "f "
    return (out + "Q").encode()


def _add_radio(doc: pymupdf.Document, pno: int, f: Field, group: list[Field]) -> int:
    """Radio buttons are written directly: one parent with the value, one kid for each button."""
    page = doc[pno]
    key = f"o{len(group) + 1}"
    while any(_on_name(doc, g.xref) == key for g in group):
        key += "x"
    if group:
        parent = _top(doc, group[0].xref)
    else:
        parent = doc.get_new_xref()
        doc.update_object(parent, f"<</FT/Btn/Ff {(1 << 15) | (1 << 14) | f.flags}/T {pymupdf.get_pdf_str(f.name)}/TU {pymupdf.get_pdf_str(f.label or f.name)}/V/Off/Kids[]>>")
        root = doc.pdf_catalog()
        kind, value = doc.xref_get_key(root, "AcroForm")
        if kind == "null":
            doc.xref_set_key(root, "AcroForm", "<</Fields[]/DA(/Helv 0 Tf 0 g)>>")
            owner, path = root, "AcroForm/Fields"
        elif kind == "xref":
            owner, path = int(value.split()[0]), "Fields"
        else:
            owner, path = root, "AcroForm/Fields"
        _append(doc, owner, path, parent)
    w, h = f.rect.width, f.rect.height
    pics = []
    for on in (True, False):
        x = doc.get_new_xref()
        doc.update_object(x, f"<</Type/XObject/Subtype/Form/BBox[0 0 {w:g} {h:g}]/Resources<<>>>>")
        doc.update_stream(x, _circle(w, h, on, f))
        pics.append(x)
    r = (f.rect * ~page.transformation_matrix).normalize()
    kid = doc.get_new_xref()
    mk = f"<</BC[{' '.join(f'{v:.3f}' for v in rgb(f.border or '404040'))}]/BG[{' '.join(f'{v:.3f}' for v in rgb(f.fill or 'FFFFFF'))}]/CA(l)>>"
    doc.update_object(kid, f"<</Type/Annot/Subtype/Widget/Parent {parent} 0 R/P {page.xref} 0 R/F 4/Rect[{r.x0:.2f} {r.y0:.2f} {r.x1:.2f} {r.y1:.2f}]/AS/Off/MK{mk}"
                           f"/{OPTION} {pymupdf.get_pdf_str(f.option or key)}/AP<</N<</{key} {pics[0]} 0 R/Off {pics[1]} 0 R>>>>>>")
    _append(doc, parent, "Kids", kid)
    kind, value = doc.xref_get_key(page.xref, "Annots")
    if kind == "xref":
        n = int(value.split()[0])
        doc.update_object(n, _joined(doc.xref_object(n), kid))
    else:
        doc.xref_set_key(page.xref, "Annots", _joined(value if kind == "array" else "[]", kid))
    content.refresh(doc, page)
    if f.checked:
        set_value(doc, pno, kid, True)
    return kid


def _joined(array: str, xref: int) -> str:
    return array.strip()[:-1] + f" {xref} 0 R]"


def _append(doc: pymupdf.Document, owner: int, path: str, xref: int) -> None:
    kind, value = doc.xref_get_key(owner, path)
    if kind == "xref":
        n = int(value.split()[0])
        doc.update_object(n, _joined(doc.xref_object(n), xref))
    else:
        doc.xref_set_key(owner, path, _joined(value if kind == "array" else "[]", xref))


def change(doc: pymupdf.Document, pno: int, xref: int, new: Field) -> int:
    """Give a field new properties. Returns its object number (a field that has to be made again gets a new one)."""
    old = get(doc, pno, xref)
    if old is None:
        raise PdfError(tr("Trường biểu mẫu không còn trên trang"))
    if old.signed:
        raise PdfError(tr("Ô chữ ký đã ký thì không sửa được"))
    if new.name != old.name and new.kind != "radio" and any(f.name == new.name for f in every(doc)):
        raise PdfError(tr("Đã có trường tên \"{name}\"", name=new.name))
    if new.kind in ("radio", "signature", "check", "button") or new.name != old.name:
        delete(doc, pno, [xref])
        return add(doc, pno, new)
    w = _load(doc[pno], xref)
    w.rect = new.rect
    _apply(w, new)
    w.update()
    if new.kind == "list":
        _list(doc, pno, xref)
    return xref


def move(doc: pymupdf.Document, pno: int, xref: int, rect: pymupdf.Rect) -> int:
    f = get(doc, pno, xref)
    if f is None:
        raise PdfError(tr("Trường biểu mẫu không còn trên trang"))
    if f.signed:
        raise PdfError(tr("Ô chữ ký đã ký thì không sửa được"))
    if abs(rect.width - f.rect.width) < 0.01 and abs(rect.height - f.rect.height) < 0.01:      # only moved: the field itself stays as it is
        page = doc[pno]
        r = (rect * ~page.transformation_matrix).normalize()
        doc.xref_set_key(xref, "Rect", f"[{r.x0:.3f} {r.y0:.3f} {r.x1:.3f} {r.y1:.3f}]")
        content.refresh(doc, page)
        return xref
    f.rect = pymupdf.Rect(rect)
    return change(doc, pno, xref, f)


def delete(doc: pymupdf.Document, pno: int, xrefs: list[int]) -> int:
    n = 0
    page = doc[pno]
    for x in xrefs:
        top = _top(doc, x)
        page.delete_widget(_load(page, x))
        page = doc[pno]
        n += 1
        if top != x:                    # leave no link to the deleted button in its group
            kind, value = doc.xref_get_key(top, "Kids")
            kids = [k for k in re.findall(r"(\d+) 0 R", value) if int(k) != x] if kind == "array" else []
            doc.xref_set_key(top, "Kids", "[" + " ".join(f"{k} 0 R" for k in kids) + "]")
            if not kids:
                _drop_field(doc, top)
        else:
            _drop_field(doc, x)
    return n


def _drop_field(doc: pymupdf.Document, xref: int) -> None:
    root = doc.pdf_catalog()
    kind, value = doc.xref_get_key(root, "AcroForm")
    owner, path = (int(value.split()[0]), "Fields") if kind == "xref" else (root, "AcroForm/Fields")
    kind, value = doc.xref_get_key(owner, path)
    if kind == "xref":
        n = int(value.split()[0])
        left = [k for k in re.findall(r"(\d+) 0 R", doc.xref_object(n)) if int(k) != xref]
        doc.update_object(n, "[" + " ".join(f"{k} 0 R" for k in left) + "]")
    elif kind == "array":
        left = [k for k in re.findall(r"(\d+) 0 R", value) if int(k) != xref]
        doc.xref_set_key(owner, path, "[" + " ".join(f"{k} 0 R" for k in left) + "]")


# -------------------------------------------------------------- fill
def _write(doc: pymupdf.Document, w: Any, text: str) -> None:
    w.field_value = text or " "            # MuPDF leaves the old value when the new one is empty
    w.update()
    if not text:
        doc.xref_set_key(_top(doc, w.xref), "V", "()")


def set_value(doc: pymupdf.Document, pno: int, xref: int, value: Any) -> None:
    """Fill in one field: text for text and lists, True or False for check boxes and radio buttons."""
    f = get(doc, pno, xref)
    if f is None:
        raise PdfError(tr("Trường biểu mẫu không còn trên trang"))
    if f.kind in ("check", "radio"):
        top = _top(doc, xref)
        on = _on_name(doc, xref)
        if f.kind == "radio" and not value:
            return                                 # one button of a group always stays chosen
        group = [g for g in every(doc) if g.name == f.name and g.kind == f.kind]
        for g in group:
            name = _on_name(doc, g.xref)
            mine = g.xref == xref or (f.kind == "check" and name == on)
            doc.xref_set_key(g.xref, "AS", "/" + (name if value and mine else "Off"))
        doc.xref_set_key(top, "V", "/" + (on if value else "Off"))
        content.refresh(doc, doc[pno])
        return
    if f.kind in ("button", "signature"):
        return
    w = _load(doc[pno], xref)
    text = str(value)
    if f.kind == "text" and f.maxlen:
        text = text[:f.maxlen]
    if f.kind == "list" and text and text not in f.choices:
        raise PdfError(tr("\"{v}\" không có trong danh sách", v=text))
    _write(doc, w, text)
    if f.kind == "list":
        _list(doc, pno, xref)


def reset(doc: pymupdf.Document) -> int:
    """Empty every field that can be filled in."""
    n = 0
    for f in every(doc):
        if f.kind == "list" and f.value:
            top = _top(doc, f.xref)
            for key in ("V", "I"):
                doc.xref_set_key(top, key, "null")
            _list(doc, f.page, f.xref)
            n += 1
        elif f.kind in ("text", "combo") and f.value:
            w = _load(doc[f.page], f.xref)
            _write(doc, w, f.choices[0] if f.kind == "combo" and f.choices else "")
            n += 1
        elif f.kind in ("check", "radio") and f.checked:
            doc.xref_set_key(f.xref, "AS", "/Off")
            doc.xref_set_key(_top(doc, f.xref), "V", "/Off")
            n += 1
    return n


# -------------------------------------------------------------- data
def values(doc: pymupdf.Document) -> dict[str, str]:
    out: dict[str, str] = {}
    for f in every(doc):
        if f.kind in ("button", "signature"):
            continue
        if f.kind in ("check", "radio"):
            if f.checked or f.name not in out:
                out[f.name] = f.option if f.checked else "Off"
        else:
            out[f.name] = f.value
    return out


def fill(doc: pymupdf.Document, data: dict[str, str]) -> tuple[int, list[str]]:
    """Fill in many fields. Returns how many were set, and names that fit no field or no choice."""
    n, bad = 0, []
    by_name: dict[str, list[Field]] = {}
    for f in every(doc):
        by_name.setdefault(f.name, []).append(f)
    for name, v in data.items():
        group = by_name.get(name)
        if not group:
            bad.append(name)
            continue
        f = group[0]
        if f.kind in ("check", "radio"):
            pick = next((g for g in group if v in (g.option, _on_name(doc, g.xref))), None)
            if pick is not None:
                set_value(doc, pick.page, pick.xref, True)
            elif v in ("Off", "", "0", "false", "False"):
                for g in group:
                    doc.xref_set_key(g.xref, "AS", "/Off")
                doc.xref_set_key(_top(doc, f.xref), "V", "/Off")
            elif f.kind == "check" and v.lower() in ("yes", "on", "1", "true", "x"):
                set_value(doc, f.page, f.xref, True)
            else:
                bad.append(name)
                continue
        elif f.kind in ("button", "signature"):
            continue
        else:
            try:
                for g in group:
                    set_value(doc, g.page, g.xref, v)
            except PdfError:
                bad.append(name)
                continue
        n += 1
    return n, bad


def export_data(doc: pymupdf.Document, ext: str, name: str = "") -> bytes:
    data = values(doc)
    if ext == "json":
        return json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8")
    if ext == "csv":
        buf = io.StringIO()
        w = csv.writer(buf)
        w.writerow(data)
        w.writerow(data.values())
        return buf.getvalue().encode("utf-8-sig")
    from lxml import etree

    ns = "http://ns.adobe.com/xfdf/"
    root = etree.Element(f"{{{ns}}}xfdf", nsmap={None: ns})
    if name:
        etree.SubElement(root, f"{{{ns}}}f", href=name)
    fields = etree.SubElement(root, f"{{{ns}}}fields")
    for k, v in data.items():
        node = fields
        for part in k.split("."):
            node = next((c for c in node if c.get("name") == part), None) if any(c.get("name") == part for c in node) else etree.SubElement(node, f"{{{ns}}}field", name=part)
        etree.SubElement(node, f"{{{ns}}}value").text = v
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", pretty_print=True)


def read_data(raw: bytes, ext: str) -> dict[str, str]:
    try:
        if ext == "json":
            d = json.loads(raw.decode("utf-8-sig"))
            if not isinstance(d, dict):
                raise ValueError
            return {str(k): str(v) for k, v in d.items()}
        if ext == "csv":
            rows = list(csv.reader(io.StringIO(raw.decode("utf-8-sig"))))
            return dict(zip(rows[0], rows[1]))
        from lxml import etree

        root = etree.fromstring(raw, etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False))
        out: dict[str, str] = {}

        def walk(node: Any, path: str) -> None:
            for c in node:
                if not isinstance(c.tag, str):
                    continue
                tag = etree.QName(c).localname
                if tag == "field":
                    walk(c, f"{path}.{c.get('name', '')}" if path else c.get("name", ""))
                elif tag == "value" and path:
                    out[path] = c.text or ""
                elif tag == "fields":
                    walk(c, path)
        walk(root, "")
        return out
    except Exception as exc:  # noqa: BLE001 - damaged file
        raise PdfError(tr("Không đọc được tệp dữ liệu biểu mẫu: {exc}", exc=exc)) from exc
