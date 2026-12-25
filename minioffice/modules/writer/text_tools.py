"""Editing tools of the MiniWriter ribbon that work directly on a QTextDocument.

Everything here keeps character formatting, pictures and preserved objects: text is
only rewritten fragment by fragment, never via plain-text round trips.
"""
from __future__ import annotations

import difflib
import html
import re
from dataclasses import dataclass

from PySide6.QtCore import QLocale
from PySide6.QtGui import (
    QFont,
    QTextBlock,
    QTextBlockFormat,
    QTextCharFormat,
    QTextCursor,
    QTextDocument,
    QTextFormat,
    QTextOption,
)

from minioffice.i18n import tr
from minioffice.modules.writer.docx_session import PROP_CAPTION, PROP_HR, PROP_TOC, PageSetup

OBJECT_CHAR = "\ufffc"
CASE_MODES = ("upper", "lower", "sentence", "title", "toggle")


# ------------------------------------------------------------------ case
def convert_case(text: str, mode: str) -> str:
    if mode == "upper":
        return text.upper()
    if mode == "lower":
        return text.lower()
    if mode == "toggle":
        return text.swapcase()
    if mode == "title":
        return re.sub(r"\w+", lambda m: m.group(0)[:1].upper() + m.group(0)[1:].lower(), text)
    if mode == "sentence":
        out, start = [], True
        for ch in text.lower():
            if start and ch.isalpha():
                out.append(ch.upper())
                start = False
            else:
                out.append(ch)
            if ch in ".!?\u2029\n":
                start = True
        return "".join(out)
    raise ValueError(mode)


def _fragments(doc: QTextDocument, start: int, end: int):
    """(position, length, char format) of every text fragment overlapping [start, end)."""
    block = doc.findBlock(start)
    while block.isValid() and block.position() < end:
        it = block.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid():
                fs, fe = frag.position(), frag.position() + frag.length()
                s, e = max(fs, start), min(fe, end)
                if s < e:
                    yield s, e - s, frag.charFormat()
            it += 1
        block = block.next()


def change_case(cursor: QTextCursor, mode: str) -> bool:
    """Change the case of the selection in place, keeping each fragment's formatting."""
    if not cursor.hasSelection():
        return False
    doc = cursor.document()
    start, end = cursor.selectionStart(), cursor.selectionEnd()
    original = cursor.selectedText()
    new = convert_case(original, mode)
    if len(new) != len(original) or new == original:
        return new != original and _replace_plain(cursor, new)
    edit = QTextCursor(doc)
    edit.beginEditBlock()
    try:
        for pos, length, fmt in list(_fragments(doc, start, end)):
            if fmt.isImageFormat():
                continue
            seg_old = original[pos - start:pos - start + length]
            seg_new = new[pos - start:pos - start + length]
            if seg_old == seg_new or OBJECT_CHAR in seg_old:
                continue
            edit.setPosition(pos)
            edit.setPosition(pos + length, QTextCursor.MoveMode.KeepAnchor)
            edit.insertText(seg_new, fmt)
    finally:
        edit.endEditBlock()
    cursor.setPosition(start)
    cursor.setPosition(end, QTextCursor.MoveMode.KeepAnchor)
    return True


def _replace_plain(cursor: QTextCursor, text: str) -> bool:
    if OBJECT_CHAR in cursor.selectedText():
        return False
    fmt = cursor.charFormat()
    cursor.insertText(text, fmt)
    return True


# -------------------------------------------------------------- blocks
def selected_blocks(cursor: QTextCursor) -> list[QTextBlock]:
    doc = cursor.document()
    start = doc.findBlock(cursor.selectionStart())
    end = doc.findBlock(cursor.selectionEnd() if cursor.hasSelection() else cursor.position())
    out = []
    b = start
    while b.isValid():
        out.append(b)
        if b == end:
            break
        b = b.next()
    return out


def sort_paragraphs(cursor: QTextCursor, descending: bool = False) -> int:
    """Sort the selected paragraphs alphabetically (Vietnamese/English collation).

    Returns how many paragraphs were sorted; 0 when the selection is not plain paragraphs.
    """
    from PySide6.QtCore import QCollator

    blocks = selected_blocks(cursor)
    if len(blocks) < 2:
        return 0
    doc = cursor.document()
    for b in blocks:
        if QTextCursor(b).currentTable() is not None:
            return 0
    items = []
    for b in blocks:
        c = QTextCursor(b)
        c.movePosition(QTextCursor.MoveOperation.EndOfBlock, QTextCursor.MoveMode.KeepAnchor)
        items.append((b.text(), c.selection(), b.blockFormat(), b.charFormat()))
    collator = QCollator(QLocale(QLocale.Language.Vietnamese))
    collator.setNumericMode(True)
    from functools import cmp_to_key

    items.sort(key=cmp_to_key(lambda a, b: collator.compare(a[0], b[0])), reverse=descending)
    edit = QTextCursor(doc)
    edit.beginEditBlock()
    try:
        edit.setPosition(blocks[0].position())
        edit.setPosition(blocks[-1].position() + blocks[-1].length() - 1, QTextCursor.MoveMode.KeepAnchor)
        edit.removeSelectedText()
        for i, (_text, frag, bf, cf) in enumerate(items):
            if i:
                edit.insertBlock(bf, cf)
            else:
                edit.setBlockFormat(bf)
                edit.setBlockCharFormat(cf)
            edit.insertFragment(frag)
    finally:
        edit.endEditBlock()
    return len(items)


def remove_empty_paragraphs(doc: QTextDocument) -> int:
    """Delete paragraphs that contain only spaces (outside tables and lists). Returns the count."""
    targets = []
    b = doc.begin().next()  # never the first paragraph
    while b.isValid():
        if not b.text().strip() and QTextCursor(b).currentTable() is None and b.textList() is None \
                and b.blockFormat().pageBreakPolicy() == QTextFormat.PageBreakFlag.PageBreak_Auto \
                and not b.blockFormat().property(PROP_HR) and QTextCursor(b.previous()).currentTable() is None:
            targets.append(b.blockNumber())
        b = b.next()
    if not targets:
        return 0
    edit = QTextCursor(doc)
    edit.beginEditBlock()
    try:
        for n in reversed(targets):  # from the end, so earlier block numbers stay valid
            blk = doc.findBlockByNumber(n)
            c = QTextCursor(doc)
            c.setPosition(blk.position() - 1)
            c.setPosition(blk.position() + len(blk.text()), QTextCursor.MoveMode.KeepAnchor)
            c.removeSelectedText()
    finally:
        edit.endEditBlock()
    return len(targets)


def collapse_spaces(doc: QTextDocument) -> int:
    """Replace runs of spaces by one space and trim spaces at paragraph ends."""
    edit = QTextCursor(doc)
    edit.beginEditBlock()
    count = 0
    try:
        for pattern in (r"(?<=\S) {2,}", r" +$", r"^ +"):
            rx_cursor = QTextCursor(doc)
            from PySide6.QtCore import QRegularExpression

            rx = QRegularExpression(pattern, QRegularExpression.PatternOption.MultilineOption)
            while True:
                rx_cursor = doc.find(rx, rx_cursor)
                if rx_cursor.isNull():
                    break
                if not rx_cursor.hasSelection():
                    rx_cursor.movePosition(QTextCursor.MoveOperation.NextCharacter)
                    continue
                rx_cursor.insertText(" " if pattern.startswith("(?<=") else "")
                count += 1
    finally:
        edit.endEditBlock()
    return count


def line_breaks_to_paragraphs(doc: QTextDocument) -> int:
    """Turn manual line breaks (Shift+Enter) into paragraph breaks."""
    count = 0
    edit = QTextCursor(doc)
    edit.beginEditBlock()
    try:
        cur = QTextCursor(doc)
        while True:
            cur = doc.find("\u2028", cur)
            if cur.isNull():
                break
            cur.insertBlock()
            count += 1
    finally:
        edit.endEditBlock()
    return count


# ---------------------------------------------------------- statistics
@dataclass
class Stats:
    pages: int
    words: int
    chars: int
    chars_no_spaces: int
    paragraphs: int
    lines_hint: int


def statistics(doc: QTextDocument, page: PageSetup | None, selection: str | None = None) -> Stats:
    from minioffice.modules.writer import writer_io

    text = selection if selection is not None else doc.toPlainText()
    text = text.replace("\u2029", "\n").replace("\u2028", "\n").replace(OBJECT_CHAR, "").replace("\u00ad", "")
    words = len(re.findall(r"\w+(?:[-'’]\w+)*", text))
    chars = len(text.replace("\n", ""))
    no_space = len(re.sub(r"\s", "", text))
    paragraphs = sum(1 for line in text.split("\n") if line.strip())
    pages = writer_io.block_pages(doc, page or PageSetup())[0] if selection is None else 0
    return Stats(pages, words, chars, no_space, paragraphs, text.count("\n") + 1)


# --------------------------------------------------------------- headings / TOC
def headings(doc: QTextDocument, max_level: int = 3) -> list[tuple[int, str, QTextBlock]]:
    out = []
    b = doc.begin()
    while b.isValid():
        lvl = b.blockFormat().headingLevel()
        if 0 < lvl <= max_level and b.text().strip() and not b.blockFormat().property(PROP_TOC):
            out.append((lvl, b.text().replace(OBJECT_CHAR, "").strip(), b))
        b = b.next()
    return out


def toc_blocks(doc: QTextDocument) -> list[QTextBlock]:
    out = []
    b = doc.begin()
    while b.isValid():
        if b.blockFormat().property(PROP_TOC):
            out.append(b)
        b = b.next()
    return out


def insert_toc(cursor: QTextCursor, page: PageSetup, max_level: int = 3) -> int:
    """Insert (or rebuild) a table of contents at the cursor. Returns the number of entries."""
    doc = cursor.document()
    entries = headings(doc, max_level)
    if not entries:
        return 0
    existing = toc_blocks(doc)
    old_entries = [b for b in existing if b.blockFormat().property(PROP_TOC) == "entry"]
    title = next((b for b in existing if b.blockFormat().property(PROP_TOC) == "title"), None)
    edit = QTextCursor(doc)
    edit.beginEditBlock()
    try:
        if old_entries:
            pos = old_entries[0].position()
            _remove_blocks(doc, old_entries)
        elif title is not None:
            nxt = title.next()
            pos = nxt.position() if nxt.isValid() else title.position() + title.length() - 1
        else:
            edit.setPosition(cursor.position())
            edit.movePosition(QTextCursor.MoveOperation.StartOfBlock)
            edit.insertBlock()
            edit.movePosition(QTextCursor.MoveOperation.PreviousBlock)
            tbf = QTextBlockFormat()
            tbf.setProperty(PROP_TOC, "title")
            tbf.setBottomMargin(6)
            tcf = QTextCharFormat()
            tcf.setFontWeight(QFont.Weight.Bold)
            tcf.setFontPointSize(14)
            edit.setBlockFormat(tbf)
            edit.setBlockCharFormat(tcf)
            edit.insertText(tr("Mục lục"), tcf)
            pos = edit.block().next().position()
        pos = min(pos, doc.characterCount() - 1)
        edit.setPosition(pos)
        if edit.block().text() or edit.block().blockFormat().property(PROP_TOC) == "title":
            edit.movePosition(QTextCursor.MoveOperation.StartOfBlock)
            edit.insertBlock()
            edit.movePosition(QTextCursor.MoveOperation.PreviousBlock)
        _write_entries(edit, entries, page, [0] * len(entries))
    finally:
        edit.endEditBlock()
    _refresh_toc_pages(doc, page)
    return len(entries)


def _write_entries(edit: QTextCursor, entries, page: PageSetup, pages: list[int]) -> None:
    width = page.body_width_px
    for i, (lvl, text, _block) in enumerate(entries):
        bf = QTextBlockFormat()
        bf.setProperty(PROP_TOC, "entry")
        bf.setLeftMargin((lvl - 1) * 24)
        bf.setTabPositions([QTextOption.Tab(max(50.0, width - (lvl - 1) * 24 - 2), QTextOption.TabType.RightTab)])
        cf = QTextCharFormat()
        cf.setFontWeight(QFont.Weight.Bold if lvl == 1 else QFont.Weight.Normal)
        if i:
            edit.insertBlock(bf, cf)
        else:
            edit.setBlockFormat(bf)
        edit.insertText(f"{text}\t{pages[i] or 1}", cf)


def _refresh_toc_pages(doc: QTextDocument, page: PageSetup) -> None:
    """Rewrite the page numbers of the TOC entries from the current pagination."""
    from minioffice.modules.writer import writer_io

    _count, pages = writer_io.block_pages(doc, page)
    targets = [pages[b.blockNumber()] for _l, _t, b in headings(doc)]
    entries = [b for b in toc_blocks(doc) if b.blockFormat().property(PROP_TOC) == "entry"]
    edit = QTextCursor(doc)
    edit.joinPreviousEditBlock()
    try:
        for b, num in zip(entries, targets):
            text = b.text()
            tab = text.rfind("\t")
            if tab < 0:
                continue
            c = QTextCursor(b)
            c.setPosition(b.position() + tab + 1)
            c.setPosition(b.position() + len(text), QTextCursor.MoveMode.KeepAnchor)
            fmt = c.charFormat()
            c.insertText(str(num), fmt)
    finally:
        edit.endEditBlock()


def remove_toc(doc: QTextDocument) -> int:
    blocks = toc_blocks(doc)
    if not blocks:
        return 0
    edit = QTextCursor(doc)
    edit.beginEditBlock()
    try:
        _remove_blocks(doc, blocks)
    finally:
        edit.endEditBlock()
    return len(blocks)


def _remove_blocks(doc: QTextDocument, blocks: list[QTextBlock]) -> None:
    for b in sorted(blocks, key=lambda x: x.position(), reverse=True):
        c = QTextCursor(b)
        c.movePosition(QTextCursor.MoveOperation.EndOfBlock, QTextCursor.MoveMode.KeepAnchor)
        if b.next().isValid():
            c.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
        elif b.previous().isValid():
            c.setPosition(b.previous().position() + b.previous().length() - 1)
            c.setPosition(b.position() + b.length() - 1, QTextCursor.MoveMode.KeepAnchor)
        c.removeSelectedText()
        if not b.isValid():
            continue
        c.setBlockFormat(QTextBlockFormat())


# ---------------------------------------------------------------- captions
def caption_label(kind: str) -> str:
    return tr("Hình") if kind == "figure" else tr("Bảng")


def insert_caption(cursor: QTextCursor, kind: str, text: str = "") -> int:
    """Insert a numbered caption paragraph after the current paragraph and renumber all captions."""
    doc = cursor.document()
    edit = QTextCursor(cursor)
    edit.beginEditBlock()
    try:
        edit.movePosition(QTextCursor.MoveOperation.EndOfBlock)
        bf = QTextBlockFormat()
        bf.setProperty(PROP_CAPTION, kind)
        from PySide6.QtCore import Qt

        bf.setAlignment(Qt.AlignmentFlag.AlignHCenter)
        cf = QTextCharFormat()
        cf.setFontItalic(True)
        edit.insertBlock(bf, cf)
        edit.insertText(f"{caption_label(kind)} 0: {text}".rstrip() + ("" if text else " "), cf)
        number = renumber_captions(doc, edit.block())
        cursor.setPosition(edit.block().position() + edit.block().length() - 1)
    finally:
        edit.endEditBlock()
    return number


_CAPTION_RE = re.compile(r"^(Hình|Figure|Bảng|Table) (\d+)")


def renumber_captions(doc: QTextDocument, target: QTextBlock | None = None) -> int:
    counters = {"figure": 0, "table": 0}
    result = 0
    b = doc.begin()
    edit = QTextCursor(doc)
    edit.joinPreviousEditBlock()
    try:
        while b.isValid():
            kind = b.blockFormat().property(PROP_CAPTION)
            if kind in counters:
                counters[kind] += 1
                m = _CAPTION_RE.match(b.text())
                if m and int(m.group(2)) != counters[kind]:
                    c = QTextCursor(b)
                    c.setPosition(b.position() + m.start(2))
                    c.setPosition(b.position() + m.end(2), QTextCursor.MoveMode.KeepAnchor)
                    c.insertText(str(counters[kind]), c.charFormat())
                if target is not None and b == target:
                    result = counters[kind]
            b = b.next()
    finally:
        edit.endEditBlock()
    return result


# ---------------------------------------------------------------- compare
def compare_html(old: str, new: str) -> tuple[str, int, int]:
    """Word-level comparison. Returns (HTML, words inserted, words deleted)."""
    tok = re.compile(r"\s+|\w+|[^\w\s]", re.UNICODE)
    a = tok.findall(old.replace("\u2029", "\n"))
    b = tok.findall(new.replace("\u2029", "\n"))
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    out, ins, dele = [], 0, 0

    def esc(parts):
        return html.escape("".join(parts)).replace("\n", "<br>")

    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            out.append(esc(a[i1:i2]))
            continue
        if op in ("delete", "replace"):
            dele += sum(1 for t in a[i1:i2] if t.strip())
            out.append(f'<span style="background:#FFD7D5;color:#9B1C1C;text-decoration:line-through">{esc(a[i1:i2])}</span>')
        if op in ("insert", "replace"):
            ins += sum(1 for t in b[j1:j2] if t.strip())
            out.append(f'<span style="background:#D3F5DC;color:#1B5E20;text-decoration:underline">{esc(b[j1:j2])}</span>')
    return "".join(out), ins, dele


# ------------------------------------------------------------------ comments
def comment_spans(doc: QTextDocument) -> dict[int, list[tuple[int, int]]]:
    """comment id -> [(start, end), ...] of the text carrying that comment, in document order."""
    from minioffice.modules.writer.docx_session import PROP_COMMENT

    spans: dict[int, list[tuple[int, int]]] = {}
    block = doc.begin()
    while block.isValid():
        it = block.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid():
                cid = frag.charFormat().property(PROP_COMMENT)
                if isinstance(cid, int):
                    start, end = frag.position(), frag.position() + frag.length()
                    lst = spans.setdefault(cid, [])
                    if lst and lst[-1][1] >= start - 1:  # same range continued (also across a paragraph end)
                        lst[-1] = (lst[-1][0], end)
                    else:
                        lst.append((start, end))
            it += 1
        block = block.next()
    return spans


def clear_comment(doc: QTextDocument, cid: int) -> int:
    """Remove comment *cid* from the text (the text stays). Returns the number of fragments changed."""
    from minioffice.modules.writer.docx_session import PROP_COMMENT

    n = 0
    cur = QTextCursor(doc)
    cur.beginEditBlock()
    for start, end in comment_spans(doc).get(cid, []):
        pos = start
        while pos < end:
            cur.setPosition(pos)
            cur.movePosition(QTextCursor.MoveOperation.NextCharacter, QTextCursor.MoveMode.KeepAnchor)
            cf = cur.charFormat()
            if cf.property(PROP_COMMENT) == cid:
                cf.clearProperty(PROP_COMMENT)
                cur.setCharFormat(cf)
                n += 1
            pos += 1
    cur.endEditBlock()
    return n


# ------------------------------------------------------------- text from file
def merge_document(cursor: QTextCursor, src: QTextDocument, src_session, dst_session) -> int:
    """Insert the whole of *src* (opened with its own session) at *cursor*.

    Pictures, equations, fields and comments are carried over under new names in
    *dst_session*; the original-XML ids of *src* (paragraph/run/table properties,
    list numbering, style ids) are dropped because they belong to the other file.
    Preserved objects that point into the other file's package (charts, OLE...)
    cannot be copied and are left out. Returns how many objects were left out.
    """
    import copy as _copy

    from PySide6.QtCore import QUrl
    from PySide6.QtGui import QTextDocumentFragment

    from minioffice.modules.writer.docx_session import (
        NEW_IMG_PREFIX,
        PROP_COMMENT,
        PROP_NUM,
        PROP_PPR,
        PROP_RPR,
        PROP_STYLE,
        PROP_TBL,
        Comment,
        ImageEntry,
    )

    dst = cursor.document()
    skipped: list[int] = []
    comment_map: dict[int, int] = {}
    res = QTextDocument.ResourceType.ImageResource
    edit = QTextCursor(src)
    seen_tables = set()
    seen_lists = set()
    block = src.begin()
    while block.isValid():
        bf = block.blockFormat()
        if any(bf.hasProperty(p) for p in (PROP_PPR, PROP_STYLE, PROP_TOC)):
            for prop in (PROP_PPR, PROP_STYLE, PROP_TOC):
                bf.clearProperty(prop)
            edit.setPosition(block.position())
            edit.setBlockFormat(bf)
        lst = block.textList()
        if lst is not None and id(lst) not in seen_lists:
            seen_lists.add(id(lst))
            lf = lst.format()
            if lf.hasProperty(PROP_NUM):
                lf.clearProperty(PROP_NUM)
                lst.setFormat(lf)
        edit.setPosition(block.position())
        table = edit.currentTable()
        if table is not None and id(table) not in seen_tables:
            seen_tables.add(id(table))
            tf = table.format()
            if tf.hasProperty(PROP_TBL):
                tf.clearProperty(PROP_TBL)
                table.setFormat(tf)
        frags = []
        it = block.begin()
        while not it.atEnd():
            if it.fragment().isValid():
                frags.append((it.fragment().position(), it.fragment().length(), it.fragment().charFormat()))
            it += 1
        for f_pos, f_len, cf in frags:
            changed = False
            for prop in (PROP_RPR,):
                if cf.hasProperty(prop):
                    cf.clearProperty(prop)
                    changed = True
            cid = cf.property(PROP_COMMENT)
            if isinstance(cid, int):
                c = src_session.comments.get(cid)
                if c is not None:
                    if cid not in comment_map:
                        comment_map[cid] = dst_session.next_id()
                        dst_session.comments[comment_map[cid]] = Comment(c.author, c.initials, c.text, c.date)
                    cf.setProperty(PROP_COMMENT, comment_map[cid])
                else:
                    cf.clearProperty(PROP_COMMENT)
                changed = True
            if cf.isImageFormat():
                imf = cf.toImageFormat()
                name = imf.name()
                new_name = None
                if name in src_session.images:
                    e = src_session.images[name]
                    new_name = f"{NEW_IMG_PREFIX}{dst_session.next_id()}"
                    dst_session.images[new_name] = ImageEntry(e.blob, e.filename, None, e.width_px, e.height_px)
                    if name in src_session.specs:
                        dst_session.specs[new_name] = dict(src_session.specs[name])
                elif name in src_session.objects:
                    obj = src_session.objects[name]
                    linked = any(k.endswith("}id") or k.endswith("}embed") or k.endswith("}link")
                                 for el in obj.element.iter() for k in el.attrib
                                 if k.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"))
                    if linked:
                        skipped.extend(range(f_pos, f_pos + f_len))
                        continue
                    new_name = dst_session.keep_object(obj.kind, _copy.deepcopy(obj.element), obj.label)
                if new_name is not None:
                    img = src.resource(res, QUrl(name))
                    if img is not None:
                        dst.addResource(res, QUrl(new_name), img)
                    imf.setName(new_name)
                    cf = imf
                    changed = True
            if changed:
                edit.setPosition(f_pos)
                edit.setPosition(f_pos + f_len, QTextCursor.MoveMode.KeepAnchor)
                edit.setCharFormat(cf)
        block = block.next()
    for pos in sorted(skipped, reverse=True):
        edit.setPosition(pos)
        edit.setPosition(pos + 1, QTextCursor.MoveMode.KeepAnchor)
        edit.removeSelectedText()
    edit.select(QTextCursor.SelectionType.Document)
    cursor.insertFragment(QTextDocumentFragment(edit))
    return len(skipped)
