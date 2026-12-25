"""Find / replace dialog for QTextEdit-based editors."""
from __future__ import annotations

from PySide6.QtGui import QTextCursor, QTextDocument
from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QTextEdit,
    QWidget,
)

from minioffice.i18n import tr


def find_flags(case: bool, whole: bool, backward: bool = False) -> QTextDocument.FindFlag:
    flags = QTextDocument.FindFlag(0)
    if case:
        flags |= QTextDocument.FindFlag.FindCaseSensitively
    if whole:
        flags |= QTextDocument.FindFlag.FindWholeWords
    if backward:
        flags |= QTextDocument.FindFlag.FindBackward
    return flags


def pattern(doc: QTextDocument, text: str, case: bool):
    """What to search for: the text itself, or a pattern that skips optional hyphens (U+00AD) when the document
    has some (hyphenated words must still be found)."""
    from PySide6.QtCore import QRegularExpression

    if "\u00ad" not in doc.toPlainText():
        return text
    rx = "\u00ad?".join(QRegularExpression.escape(ch) for ch in text)
    opts = QRegularExpression.PatternOption.NoPatternOption if case else \
        QRegularExpression.PatternOption.CaseInsensitiveOption
    return QRegularExpression(rx, opts)


def replace_all(doc: QTextDocument, needle: str, replacement: str, case: bool = False, whole: bool = False) -> int:
    """Replace every occurrence in *doc* as one undo step. Returns the count."""
    if not needle:
        return 0
    count = 0
    cur = QTextCursor(doc)
    cur.beginEditBlock()
    pos = 0
    while True:
        found = doc.find(pattern(doc, needle, case), pos, find_flags(case, whole))
        if found.isNull():
            break
        found.insertText(replacement)
        pos = found.position()
        count += 1
    cur.endEditBlock()
    return count


class FindReplaceDialog(QDialog):
    def __init__(self, editor: QTextEdit, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.editor = editor
        self.setWindowTitle(tr('Tìm và thay thế'))
        self.setModal(False)
        g = QGridLayout(self)
        g.addWidget(QLabel(tr('Tìm:')), 0, 0)
        self.find_edit = QLineEdit()
        g.addWidget(self.find_edit, 0, 1)
        g.addWidget(QLabel(tr('Thay bằng:')), 1, 0)
        self.repl_edit = QLineEdit()
        g.addWidget(self.repl_edit, 1, 1)
        opts = QHBoxLayout()
        self.case = QCheckBox(tr('Phân biệt hoa/thường'))
        self.whole = QCheckBox(tr('Cả từ'))
        opts.addWidget(self.case)
        opts.addWidget(self.whole)
        g.addLayout(opts, 2, 1)
        btns = QHBoxLayout()
        for text, slot in ((tr('Tìm trước'), lambda: self.find(True)), (tr('Tìm tiếp'), lambda: self.find(False)),
                           (tr('Thay thế'), self.replace_one), (tr('Thay tất cả'), self.replace_all)):
            b = QPushButton(text)
            b.clicked.connect(slot)
            btns.addWidget(b)
        g.addLayout(btns, 3, 0, 1, 2)
        self.info = QLabel()
        g.addWidget(self.info, 4, 0, 1, 2)
        self.find_edit.returnPressed.connect(lambda: self.find(False))

    def find(self, backward: bool) -> bool:
        text = self.find_edit.text()
        if not text:
            return False
        what = pattern(self.editor.document(), text, self.case.isChecked())
        ok = self.editor.find(what, find_flags(self.case.isChecked(), self.whole.isChecked(), backward))
        if not ok:
            cur = self.editor.textCursor()
            cur.movePosition(QTextCursor.MoveOperation.End if backward else QTextCursor.MoveOperation.Start)
            self.editor.setTextCursor(cur)
            ok = self.editor.find(what, find_flags(self.case.isChecked(), self.whole.isChecked(), backward))
        self.info.setText("" if ok else tr('Không tìm thấy'))
        return ok

    def replace_one(self) -> None:
        cur = self.editor.textCursor()
        text = self.find_edit.text()
        sel = cur.selectedText().replace("\u00ad", "")
        matches = sel == text if self.case.isChecked() else sel.lower() == text.lower()
        if cur.hasSelection() and matches:
            cur.insertText(self.repl_edit.text())
        self.find(False)

    def replace_all(self) -> None:
        n = replace_all(self.editor.document(), self.find_edit.text(), self.repl_edit.text(),
                        self.case.isChecked(), self.whole.isChecked())
        self.info.setText(tr('Đã thay {n} chỗ', n=n))
