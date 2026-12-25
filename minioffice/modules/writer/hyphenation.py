"""Hyphenation (Layout > Hyphenation): optional hyphens placed in long words so lines can break inside them.

Qt breaks lines at soft hyphens (U+00AD) and shows a hyphen only where a line breaks.  Automatic
hyphenation inserts soft hyphens at the break points of a hyphenation dictionary (Pyphen, offline) and
marks them with PROP_AUTO_HYPH: they are removed again when hyphenation is turned off, they are not
written to DOCX (Word hyphenates the text itself when w:autoHyphenation is on) nor to TXT/HTML, and
searching ignores them.  Manual hyphenation proposes the break points of each word that starts a line
and inserts the one the user picks as an ordinary optional hyphen (kept in every format)."""
from __future__ import annotations

import re
from dataclasses import dataclass
from functools import lru_cache

from PySide6.QtGui import QTextCharFormat, QTextCursor, QTextDocument, QTextFormat
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from minioffice.i18n import tr

PROP_AUTO_HYPH = QTextFormat.Property.UserProperty + 46   # char: soft hyphen put there by automatic hyphenation
SHY = "\u00ad"
WORD_RE = re.compile(r"[^\W\d_]+")
# letters that only Vietnamese uses: Vietnamese is not hyphenated (one-syllable words)
_VI = set("ăâđêôơưĂÂĐÊÔƠƯ") | {chr(c) for c in range(0x1EA0, 0x1EFA)}

LANGUAGES = {"en_US": "English (US)", "en_GB": "English (UK)", "fr": "Français", "de_DE": "Deutsch",
             "es": "Español", "it_IT": "Italiano", "pt_PT": "Português", "nl_NL": "Nederlands", "pl_PL": "Polski",
             "ru_RU": "Русский"}


@dataclass
class HyphenSettings:
    auto: bool = False
    caps: bool = True            # hyphenate words in CAPITALS
    min_len: int = 6             # shortest word that is hyphenated
    lang: str = "en_US"


def available() -> bool:
    try:
        import pyphen  # noqa: F401
    except ImportError:
        return False
    return True


def languages() -> dict[str, str]:
    try:
        import pyphen
    except ImportError:
        return {}
    return {k: v for k, v in LANGUAGES.items() if k in pyphen.LANGUAGES}


@lru_cache(maxsize=8)
def _dic(lang: str):
    import pyphen

    if lang not in pyphen.LANGUAGES:
        lang = "en_US"
    return pyphen.Pyphen(lang=lang, left=2, right=3)


def points(word: str, st: HyphenSettings) -> list[int]:
    """Indexes in *word* where it may be hyphenated (empty when it is not hyphenated)."""
    if len(word) < st.min_len or (not st.caps and word.isupper()):
        return []
    if any(ch in _VI for ch in word):
        return []
    if st.lang.startswith("en") and not word.isascii():
        return []
    try:
        return list(_dic(st.lang).positions(word))
    except Exception:  # noqa: BLE001 - a broken dictionary must never break editing
        return []


def _auto_format(cur: QTextCursor) -> QTextCharFormat:
    fmt = QTextCharFormat(cur.charFormat())
    fmt.setProperty(PROP_AUTO_HYPH, True)
    fmt.clearProperty(QTextFormat.Property.ObjectType)
    return fmt


def clear_block(block) -> int:
    """Remove the automatic soft hyphens of *block*. Returns how many were removed."""
    doc = block.document()
    removed = 0
    spots = []
    it = block.begin()
    while not it.atEnd():
        frag = it.fragment()
        if frag.isValid() and frag.charFormat().property(PROP_AUTO_HYPH):
            text = frag.text()
            for i, ch in enumerate(text):
                if ch == SHY:
                    spots.append(frag.position() + i)
        it += 1
    cur = QTextCursor(doc)
    for pos in reversed(spots):
        cur.setPosition(pos)
        cur.deleteChar()
        removed += 1
    return removed


def hyphenate_block(block, st: HyphenSettings) -> int:
    """Put automatic soft hyphens in the long words of *block* (after removing the old ones)."""
    if not block.isValid():
        return 0
    clear_block(block)
    text = block.text()
    if SHY in text and not text.replace(SHY, ""):
        return 0
    base = block.position()
    spots = []
    for m in WORD_RE.finditer(text):
        a, b = m.span()
        if (a > 0 and text[a - 1] == SHY) or (b < len(text) and text[b] == SHY):
            continue                      # the user hyphenated this word by hand
        for p in points(m.group(), st):
            spots.append(base + a + p)
    if not spots:
        return 0
    cur = QTextCursor(block.document())
    for pos in reversed(spots):
        cur.setPosition(pos)
        cur.insertText(SHY, _auto_format(cur))
    return len(spots)


def hyphenate_blocks(doc: QTextDocument, st: HyphenSettings, first: int = 0, last: int | None = None) -> int:
    """Hyphenate the blocks numbered first..last (all by default)."""
    total = 0
    b = doc.findBlockByNumber(first)
    end = doc.blockCount() - 1 if last is None else last
    while b.isValid() and b.blockNumber() <= end:
        total += hyphenate_block(b, st)
        b = b.next()
    return total


def clear_all(doc: QTextDocument) -> int:
    total = 0
    if SHY not in doc.toPlainText():
        return 0
    b = doc.begin()
    while b.isValid():
        total += clear_block(b)
        b = b.next()
    return total


def strip_auto_text(block) -> str:
    """Text of *block* without its automatic soft hyphens."""
    out = []
    it = block.begin()
    while not it.atEnd():
        frag = it.fragment()
        if frag.isValid():
            t = frag.text()
            out.append(t.replace(SHY, "") if frag.charFormat().property(PROP_AUTO_HYPH) else t)
        it += 1
    return "".join(out)


def plain_text(doc: QTextDocument) -> str:
    """The document's plain text without automatic soft hyphens."""
    text = doc.toPlainText()
    if SHY not in text:
        return text
    lines = []
    b = doc.begin()
    while b.isValid():
        lines.append(strip_auto_text(b))
        b = b.next()
    return "\n".join(lines)


def line_start_words(doc: QTextDocument, st: HyphenSettings, start: int = 0, end: int | None = None) -> list:
    """(position, word) of the words that begin a line (the ones that hyphenating could pull up)."""
    out = []
    b = doc.findBlock(start)
    end = doc.characterCount() if end is None else end
    while b.isValid() and b.position() <= end:
        text = b.text()
        tl = b.layout()
        for i in range(1, tl.lineCount()):
            s = tl.lineAt(i).textStart()
            m = WORD_RE.match(text, s)
            if m and SHY not in text[max(0, s - 1):m.end() + 1] and points(m.group(), st):
                out.append((b.position() + s, m.group()))
        b = b.next()
    return out


class HyphenationDialog(QDialog):
    """Hyphenation options."""

    def __init__(self, st: HyphenSettings, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Ngắt từ"))
        lay = QVBoxLayout(self)
        self.auto = QCheckBox(tr("Tự động ngắt từ trong văn bản"))
        self.auto.setChecked(st.auto)
        lay.addWidget(self.auto)
        self.caps = QCheckBox(tr("Ngắt cả từ viết HOA"))
        self.caps.setChecked(st.caps)
        lay.addWidget(self.caps)
        form = QFormLayout()
        self.min_len = QSpinBox()
        self.min_len.setRange(4, 20)
        self.min_len.setValue(st.min_len)
        self.min_len.setSuffix(tr(" chữ cái"))
        form.addRow(tr("Chỉ ngắt từ dài từ:"), self.min_len)
        self.lang = QComboBox()
        for key, label in languages().items():
            self.lang.addItem(label, key)
        self.lang.setCurrentIndex(max(0, self.lang.findData(st.lang)))
        form.addRow(tr("Ngôn ngữ ngắt từ:"), self.lang)
        lay.addLayout(form)
        note = QLabel(tr("Tiếng Việt là tiếng đơn âm tiết nên không bị ngắt; từ có dấu tiếng Việt luôn được giữ "
                         "nguyên."))
        note.setWordWrap(True)
        lay.addWidget(note)
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def value(self) -> HyphenSettings:
        return HyphenSettings(self.auto.isChecked(), self.caps.isChecked(), self.min_len.value(),
                              self.lang.currentData() or "en_US")


class ManualHyphenDialog(QDialog):
    """Manual hyphenation: choose where (or whether) to hyphenate one word."""

    def __init__(self, word: str, pts: list[int], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("Ngắt từ thủ công"))
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(tr("Ngắt từ ở vị trí:")))
        self.choice = QComboBox()
        for p in reversed(pts):
            self.choice.addItem(word[:p] + "-" + word[p:], p)
        lay.addWidget(self.choice)
        row = QHBoxLayout()
        self.result_code = "cancel"
        for code, label in (("yes", tr("Có")), ("no", tr("Không")), ("cancel", tr("Hủy"))):
            b = QPushButton(label)
            b.clicked.connect(lambda _c=False, code=code: self._done(code))
            row.addWidget(b)
            if code == "yes":
                b.setDefault(True)
        lay.addLayout(row)

    def _done(self, code: str) -> None:
        self.result_code = code
        self.accept() if code != "cancel" else self.reject()

    def point(self) -> int:
        return int(self.choice.currentData())
