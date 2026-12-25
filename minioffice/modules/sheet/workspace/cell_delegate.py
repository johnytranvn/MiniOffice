"""Item delegate of the grid: draws single cells and creates the in-cell editor."""
from __future__ import annotations

from typing import TYPE_CHECKING, Any

from PySide6.QtCore import QEvent, QModelIndex, QRectF, Qt
from PySide6.QtGui import QKeyEvent, QPainter
from PySide6.QtWidgets import QAbstractItemDelegate, QLineEdit, QStyledItemDelegate

from minioffice.modules.sheet.formula_bar.references import ReferenceEdit
from minioffice.modules.sheet.workspace.cell_painter import CellPainter, screen_colors, text_color

if TYPE_CHECKING:  # pragma: no cover
    from minioffice.modules.sheet.workspace.grid_view import GridView


class CellEditor(ReferenceEdit):
    """Line editor over a cell; Alt+Enter adds a line break."""

    def keyPressEvent(self, e: QKeyEvent) -> None:  # noqa: N802 - Qt API
        if e.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and e.modifiers() & Qt.KeyboardModifier.AltModifier:
            self.insert("\n")
            return
        super().keyPressEvent(e)


class CellDelegate(QStyledItemDelegate):
    def __init__(self, view: "GridView") -> None:
        super().__init__(view)
        self.view = view
        self.editor: CellEditor | None = None
        self.typed = False     # the edit began by typing: arrow keys then move to another cell
        self.move = (0, 0)     # where to go after the commit

    def paint(self, p: QPainter, option: Any, index: QModelIndex) -> None:
        """One cell (the grid itself paints blocks of cells with the same CellPainter)."""
        m, r, c = index.model(), index.row() + 1, index.column() + 1
        rect = QRectF(option.rect)
        painter = CellPainter(m, lambda _c: rect.x(), lambda _c: rect.width(), lambda _r: rect.y(), lambda _r: rect.height(),
                              screen_colors(), m.zoom)
        st = painter.look(r, c)
        if st.fill is not None:
            p.fillRect(rect, st.fill)
        painter.text(p, r, c, rect, st, None)

    # ---------------------------------------------------------- editor
    def createEditor(self, parent: Any, _option: Any, index: QModelIndex) -> CellEditor:  # noqa: N802 - Qt API
        ed = CellEditor(self.view.tab, parent)
        ed.setFrame(False)
        m = index.model()
        st = m.base_style(index.row() + 1, index.column() + 1)
        ed.setFont(st.qfont(m.zoom))
        colors = screen_colors()
        back = st.fill or colors.base
        ed.setStyleSheet(f"QLineEdit {{ background: {back.name()}; color: {text_color(st, colors).name()}; border: none;"
                         " border-radius: 0; padding: 0 1px; }")
        self.editor = ed
        self.move = (0, 0)
        self.view.tab.edit_started(ed)
        ed.textChanged.connect(lambda _t: self._grow(ed))
        return ed

    def _grow(self, ed: QLineEdit) -> None:
        """The editor widens over the neighbours while typing."""
        need = ed.fontMetrics().horizontalAdvance(ed.text()) + 14
        room = self.view.viewport().width() - ed.x()
        if need > ed.width():
            ed.resize(min(need, max(ed.width(), room)), ed.height())

    def setEditorData(self, editor: CellEditor, index: QModelIndex) -> None:  # noqa: N802 - Qt API
        if not editor.property("loaded"):
            editor.setProperty("loaded", True)
            editor.setText(str(index.data(Qt.ItemDataRole.EditRole) or ""))
            editor.deselect()

    def setModelData(self, editor: CellEditor, model: Any, index: QModelIndex) -> None:  # noqa: N802 - Qt API
        self.view.tab.commit_text(index.row() + 1, index.column() + 1, editor.text())

    def updateEditorGeometry(self, editor: CellEditor, option: Any, index: QModelIndex) -> None:  # noqa: N802 - Qt API
        rect = self.view.visualRect(index)
        editor.setGeometry(rect.adjusted(0, 0, -1, -1))
        self._grow(editor)

    def destroyEditor(self, editor: Any, index: QModelIndex) -> None:  # noqa: N802 - Qt API
        self.view.tab.edit_finished(editor)
        if self.editor is editor:
            self.editor = None
        super().destroyEditor(editor, index)

    def finish(self, editor: CellEditor, dr: int = 0, dc: int = 0) -> bool:
        """Commit and close; False (and the editor stays) when the formula is invalid."""
        if not self.view.tab.check_formula(editor.text()):
            return False
        self.move = (dr, dc)
        self.commitData.emit(editor)
        self.closeEditor.emit(editor, QAbstractItemDelegate.EndEditHint.NoHint)
        if dr or dc:
            self.view.step(dr, dc)
        return True

    def eventFilter(self, editor: Any, e: QEvent) -> bool:  # noqa: N802 - Qt API
        if not isinstance(editor, CellEditor):
            return super().eventFilter(editor, e)
        t = e.type()
        if t == QEvent.Type.ShortcutOverride:
            # typing Ctrl+B, Delete... while editing belongs to the editor
            if e.key() in (Qt.Key.Key_Delete, Qt.Key.Key_Home, Qt.Key.Key_End, Qt.Key.Key_F4, Qt.Key.Key_Escape):
                e.accept()
                return True
            return False
        if t == QEvent.Type.KeyPress:
            key, mod = e.key(), e.modifiers()
            shift = bool(mod & Qt.KeyboardModifier.ShiftModifier)
            if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter) and not mod & Qt.KeyboardModifier.AltModifier:
                if mod & Qt.KeyboardModifier.ControlModifier:
                    text = editor.text()
                    self.closeEditor.emit(editor, QAbstractItemDelegate.EndEditHint.RevertModelCache)
                    self.view.tab.ctl.clip.fill_selection(text)
                    return True
                self.finish(editor, -1 if shift else 1, 0)
                return True
            if key in (Qt.Key.Key_Tab, Qt.Key.Key_Backtab):
                self.finish(editor, 0, -1 if key == Qt.Key.Key_Backtab or shift else 1)
                return True
            if key == Qt.Key.Key_Escape:
                self.closeEditor.emit(editor, QAbstractItemDelegate.EndEditHint.RevertModelCache)
                return True
            if key in (Qt.Key.Key_Up, Qt.Key.Key_Down) or (self.typed and key in (Qt.Key.Key_Left, Qt.Key.Key_Right)):
                if editor.text().startswith("="):
                    return False
                d = {Qt.Key.Key_Up: (-1, 0), Qt.Key.Key_Down: (1, 0), Qt.Key.Key_Left: (0, -1), Qt.Key.Key_Right: (0, 1)}[key]
                self.finish(editor, *d)
                return True
            return False
        if t == QEvent.Type.FocusOut:
            if self.view.tab.keep_editing(editor):
                return False  # a click on the grid adds a reference to the formula being typed
            if self.view.tab.check_formula(editor.text(), quiet=True):
                self.commitData.emit(editor)
                self.closeEditor.emit(editor, QAbstractItemDelegate.EndEditHint.NoHint)
            else:
                self.closeEditor.emit(editor, QAbstractItemDelegate.EndEditHint.RevertModelCache)
            return False
        return False
