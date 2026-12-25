"""Typing directly on the slide: a text item that uses the same layout as the drawing."""
from __future__ import annotations

import copy
from typing import TYPE_CHECKING, Any, Callable

from PySide6.QtCore import QPointF, Qt
from PySide6.QtGui import QKeySequence, QPainter, QTextCursor, QTransform
from PySide6.QtWidgets import QApplication, QGraphicsTextItem, QStyle

from minioffice.modules.slides.oox import child, xml
from minioffice.modules.slides.render import Frame
from minioffice.modules.slides.tables import cells_of
from minioffice.modules.slides.textmodel import K, P_FLD, P_PPR, P_RPR, TextDoc, _parsed, edit_props, props_xml

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.slides.widget import SlidesTab


class TextEditor(QGraphicsTextItem):
    """Edits a copy of a <p:txBody>; nothing is written to the slide before ``finish``."""

    def __init__(self, tab: "SlidesTab", el: Any, frame: Frame, cell: tuple[int, int] | None = None, table: Any = None) -> None:
        super().__init__()
        self.tab, self.el, self.frame, self.cell = tab, el, frame, cell
        self.busy = False
        self.own = tab.scene.own
        r = tab.renderer
        if cell is None:
            if child(el, "txBody") is None:
                el.append(xml('<p:txBody><a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/></a:p></p:txBody>'))
            self.body = child(el, "txBody")
            self.area, self.turn, chain = r.text_box(el, self.own, frame)
            w, h = (self.area.height(), self.area.width()) if self.turn else (self.area.width(), self.area.height())
        else:
            self.table = table
            tc = cells_of(table.rows[cell[0]])[cell[1]]
            self.body = child(tc, "txBody")
            chain = table.chain(cell[0], cell[1], tc)
            self.area, self.turn = table.cell_rect(*cell), 0.0
            ins = table.insets(tc)
            w, h = (self.area.width() - ins[0] - ins[2]) * K, 1e7
        self.td = TextDoc(chain, w, h, r.tone, self.own.number)
        self.setDocument(self.td.doc)
        self.td.doc.setUndoRedoEnabled(True)
        self.td.doc.setModified(False)
        self.setTextInteractionFlags(Qt.TextInteractionFlag.TextEditorInteraction)
        self.setAcceptedMouseButtons(Qt.MouseButton.LeftButton)
        self.setZValue(10000)
        self.setScale(1 / K)
        self.place()
        self.td.doc.contentsChanged.connect(self._changed)
        self.td.doc.documentLayout().documentSizeChanged.connect(lambda _s: self.place())

    # ----------------------------------------------------------- place
    def place(self) -> None:
        """Keep the text where it will be drawn, also when it grows."""
        h = self.td.text_height()
        f = self.frame
        if self.cell is not None:
            self.setPos(f.transform().map(self.table.text_origin(*self.cell)))
            self.setRotation(f.rot)
            return
        a, turn = self.area, self.turn + (180 if f.flip_v else 0)
        ah = a.width() if self.turn else a.height()
        w = self.td.doc.textWidth() if self.td.wrap else max(self.td.doc.idealWidth(), 4 * K)
        if not self.td.wrap and abs(self.td.doc.textWidth() - w) > 0.5:
            self.td.doc.setTextWidth(w)
        y = {"ctr": -h / 2, "b": ah / 2 - h}.get(self.td.chain.body_attr("anchor", "t"), -ah / 2)
        x = -w / 2
        if not self.td.wrap:
            aw = a.height() if self.turn else a.width()
            align = self.td.chain.para(self.td.ppr(self.td.doc.begin())).align
            x = {"ctr": -w / 2, "r": aw / 2 - w}.get(align, -aw / 2)
        t = QTransform().translate(a.center().x() / K, a.center().y() / K).rotate(turn)
        self.setPos(f.transform().map(t.map(QPointF(x / K, y / K))))
        self.setRotation(f.rot + turn)

    def _changed(self) -> None:
        if self.busy:
            return
        self.busy = True
        try:
            first = self.td.doc.begin()
            if self.td.chain.autofit() == "normAutofit":
                self.td.fit() if self.td.text_height() > self.td.height + K or self.td.factor < 1 else None
            if first.blockFormat().topMargin():
                self.td.restyle()
        finally:
            self.busy = False
        self.place()
        self.update()
        self.tab.format_changed()

    def boundingRect(self) -> Any:  # noqa: N802 - Qt API
        return super().boundingRect().adjusted(-30 * K, -4, 4, 4)

    def paint(self, p: QPainter, opt: Any, w: Any = None) -> None:
        opt.state &= ~(QStyle.StateFlag.State_Selected | QStyle.StateFlag.State_HasFocus)
        super().paint(p, opt, w)
        for _i, pos, text, font, color in self.td.bullets():
            p.setFont(font)
            p.setPen(color)
            p.drawText(pos, text)

    # --------------------------------------------------------- editing
    def modified(self) -> bool:
        return self.td.doc.isModified()

    def is_empty(self) -> bool:
        return self.td.doc.isEmpty()

    def write(self) -> None:
        self.td.write_back(self.body)

    def _positions(self) -> tuple[int, int]:
        c = self.textCursor()
        return c.selectionStart(), c.selectionEnd()

    def apply_run(self, op: Callable[[Any], None]) -> None:
        """Change run properties of the selection, or of what is typed next."""
        cur = self.textCursor()
        if not cur.hasSelection():
            f = cur.charFormat()
            level = self.td.chain.para(self.td.ppr(cur.block())).level
            nf = self.td._cf(edit_props(f.property(P_RPR), "rPr", op), level)
            cur.setCharFormat(nf)
            if not cur.block().text():
                cur.setBlockCharFormat(nf)
            self.setTextCursor(cur)
            self.tab.format_changed()
            return
        a, b = self._positions()
        jobs = []
        block = self.td.doc.findBlock(a)
        while block.isValid() and block.position() <= b:
            level = self.td.chain.para(self.td.ppr(block)).level
            it = block.begin()
            while not it.atEnd():
                fr = it.fragment()
                s, e = max(a, fr.position()), min(b, fr.position() + fr.length())
                if s < e:
                    jobs.append((s, e, fr.charFormat(), level))
                it += 1
            if block.position() + block.length() - 1 < b or not block.text():
                jobs.append((block.position(), -1, block.charFormat(), level))
            block = block.next()
        w = QTextCursor(self.td.doc)
        w.beginEditBlock()
        for s, e, f, level in jobs:
            nf = self.td._cf(edit_props(f.property(P_RPR), "rPr", op), level)
            if f.property(P_FLD):
                nf.setProperty(P_FLD, f.property(P_FLD))
            w.setPosition(s)
            if e < 0:
                w.setBlockCharFormat(nf)
            else:
                w.setPosition(e, QTextCursor.MoveMode.KeepAnchor)
                w.setCharFormat(nf)
        w.endEditBlock()
        self._keep(a, b)

    def _keep(self, a: int, b: int) -> None:
        c = self.textCursor()
        c.setPosition(a)
        c.setPosition(b, QTextCursor.MoveMode.KeepAnchor)
        self.setTextCursor(c)
        self.tab.format_changed()

    def apply_para(self, op: Callable[[Any], None]) -> None:
        a, b = self._positions()
        w = QTextCursor(self.td.doc)
        w.beginEditBlock()
        block = self.td.doc.findBlock(a)
        while block.isValid() and block.position() <= b:
            bf = block.blockFormat()
            bf.setProperty(P_PPR, edit_props(bf.property(P_PPR), "pPr", op))
            w.setPosition(block.position())
            w.setBlockFormat(bf)
            block = block.next()
        w.endEditBlock()
        self.busy = True
        self.td.restyle()
        self.busy = False
        self._keep(a, b)
        self.place()

    def current(self) -> tuple[Any, Any]:
        """(RunStyle, ParaStyle) at the cursor."""
        c = self.textCursor()
        if c.hasSelection():
            d = QTextCursor(c)
            d.setPosition(c.selectionStart() + 1)
            f, block = d.charFormat(), self.td.doc.findBlock(c.selectionStart())
        else:
            f, block = c.charFormat(), c.block()
        ps = self.td.chain.para(self.td.ppr(block))
        return self.td.chain.run(_parsed(f.property(P_RPR) or props_xml(None, "rPr")), ps.level), ps

    def raw_rpr(self) -> str:
        c = self.textCursor()
        if c.hasSelection():
            d = QTextCursor(c)
            d.setPosition(c.selectionStart() + 1)
            c = d
        return c.charFormat().property(P_RPR) or props_xml(None, "rPr")

    def insert(self, text: str) -> None:
        c = self.textCursor()
        self._no_field(c)
        c.insertText(text.replace("\r\n", "\n").replace("\r", "\n").replace("\v", "\u2028"))
        self.setTextCursor(c)

    def _no_field(self, c: QTextCursor) -> None:
        f = c.charFormat()
        if f.property(P_FLD) and not c.hasSelection():
            f = copy.copy(f)
            f.clearProperty(P_FLD)
            c.setCharFormat(f)
            self.setTextCursor(c)

    def sceneEvent(self, e: Any) -> bool:  # noqa: N802 - Qt API
        """The text item itself would swallow the Tab key before keyPressEvent."""
        if e.type() == e.Type.KeyPress and e.key() in (Qt.Key.Key_Tab, Qt.Key.Key_Backtab):
            self.keyPressEvent(e)
            return True
        return super().sceneEvent(e)

    def keyPressEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        k, mod = e.key(), e.modifiers()
        ctrl = bool(mod & Qt.KeyboardModifier.ControlModifier)
        if k == Qt.Key.Key_Escape:
            self.tab.finish_editing(select=True)
            return
        if e.matches(QKeySequence.StandardKey.Paste):
            md = QApplication.clipboard().mimeData()
            if md.hasText():
                self.insert(md.text())
            return
        if k == Qt.Key.Key_Tab or k == Qt.Key.Key_Backtab:
            if self.cell is not None:
                self.tab.canvas.next_cell(-1 if k == Qt.Key.Key_Backtab else 1)
                return
            c = self.textCursor()
            if c.atBlockStart() or c.hasSelection() or k == Qt.Key.Key_Backtab:
                self.tab.ctl.txt.level(-1 if k == Qt.Key.Key_Backtab else 1)
            else:
                c.insertText("\t")
            return
        if k in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            c = self.textCursor()
            self._no_field(c)
            if mod & Qt.KeyboardModifier.ShiftModifier:
                c.insertText("\u2028")
            else:
                c.insertBlock()
            self.setTextCursor(c)
            return
        if ctrl and k in (Qt.Key.Key_B, Qt.Key.Key_I, Qt.Key.Key_U):
            e.ignore()
            return
        if e.text() and not ctrl:
            self._no_field(self.textCursor())
        super().keyPressEvent(e)
        self.tab.format_changed()

    def mouseReleaseEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        super().mouseReleaseEvent(e)
        self.tab.format_changed()

    def contextMenuEvent(self, e: Any) -> None:  # noqa: N802 - Qt API
        self.tab.menus.text().exec(e.screenPos())

