"""Functions, defined names, auditing and calculation."""
from __future__ import annotations

import re
from typing import Any

from openpyxl.utils.cell import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

from minioffice.i18n import tr
from minioffice.modules.sheet import formula as fx
from minioffice.modules.sheet import functions
from minioffice.modules.sheet.controllers.base import Controller
from minioffice.modules.sheet.model import format_value
from minioffice.modules.sheet.objects import quote
from minioffice.modules.sheet.workbook_io import cell_formula
from minioffice.modules.sheet.workspace.selection import Area, area_text

NAME = re.compile(r"^[A-Za-z_\\\u00C0-\u1EF9][\w.\\\u00C0-\u1EF9]*$")


def name_error(name: str) -> str:
    """Why *name* cannot be used as a defined name ('' when it can)."""
    if not NAME.match(name) or len(name) > 255:
        return tr("Tên chỉ gồm chữ, số, dấu gạch dưới, dấu chấm và không bắt đầu bằng số.")
    if re.match(r"^[A-Za-z]{1,3}\d+$", name) or name.upper() in ("R", "C") or re.match(r"^[Rr]\d*[Cc]\d*$", name):
        return tr("Tên này trùng với địa chỉ ô.")
    return ""


class FormulaController(Controller):
    # ----------------------------------------------------- going places
    def goto_text(self, text: str) -> bool:
        """Go to a cell, range, several ranges or a name; the sheet may be given (Sheet2!B3)."""
        text = text.strip().lstrip("=")
        if not text:
            return False
        names = {k.upper(): k for k in self.doc.names()}
        if text.upper() in names:
            return self.goto_name(names[text.upper()])
        parts = [text] if "'" in text else re.split(r"[;,]", text)
        areas, sheet = [], None
        for part in parts:
            try:
                sh, addr = fx.split_sheet(part.strip())
            except Exception:  # noqa: BLE001
                return False
            sheet = sheet or sh
            if not re.match(r"^\$?[A-Za-z]{0,3}\$?\d*(:\$?[A-Za-z]{0,3}\$?\d*)?$", addr) or not addr:
                return False
            area = self._area(addr, self.doc.wb[sheet] if sheet in self.doc.wb.sheetnames else self.ws)
            if area is None:
                return False
            areas.append(area)
        if sheet:
            target = next((w for w in self.doc.wb.worksheets if w.title.lower() == sheet.lower()), None)
            if target is None:
                return False
            self.tab.show_sheet(target)
        self.sel.select_many(areas)
        self.tab.view.setFocus()
        return True

    def _area(self, addr: str, ws: Any) -> Area | None:
        addr = addr.replace("$", "").upper()
        try:
            if re.match(r"^\d+$", addr):
                addr = f"{addr}:{addr}"
            elif re.match(r"^[A-Z]+$", addr):
                return None
            a = fx.parse_area(addr, max(self.model.rowCount(), ws.max_row), max(self.model.columnCount(), ws.max_column))
        except Exception:  # noqa: BLE001
            return None
        if a is None or a[0] < 1 or a[1] < 1 or a[2] > 1_048_576 or a[3] > 16_384:
            return None
        return a

    def name_box_entered(self, text: str) -> None:
        text = text.strip()
        if self.goto_text(text):
            return
        if text and not name_error(text) and not self.tab.read_only:
            self.set_name(text, self._selection_ref())
            self.say(tr("Đã đặt tên {v} cho vùng đang chọn", v=text))
            self.tab.view.setFocus()
        else:
            self.say(tr("Không hiểu địa chỉ \"{v}\".", v=text))
        self.tab.sync_name_box()

    def goto_name(self, name: str) -> bool:
        ref = self.doc.names().get(name)
        try:
            sheet, addr = fx.split_sheet((ref or "").lstrip("="))
            ws = self.doc.wb[sheet] if sheet else self.ws
            area = self._area(addr, ws)
        except Exception:  # noqa: BLE001 - a name can also hold a constant or a formula
            area = None
        if area is None:
            self.say(tr("Tên {v} không trỏ tới một vùng ô", v=name))
            return False
        self.tab.show_sheet(ws)
        self.sel.select(area)
        self.tab.view.setFocus()
        return True

    def _selection_ref(self) -> str:
        return f"{quote(self.ws.title)}!{area_text(self.sel.used(self.sel.bounds()), absolute=True)}"

    # ----------------------------------------------------------- names
    def set_name(self, name: str, ref: str, old: str = "") -> None:
        with self.tab.change(tr("Đặt tên"), cells=False, layout=False):
            if old and old in self.doc.wb.defined_names:
                del self.doc.wb.defined_names[old]
            for k in [k for k in self.doc.wb.defined_names if k.lower() == name.lower()]:
                del self.doc.wb.defined_names[k]
            self.doc.wb.defined_names[name] = DefinedName(name, attr_text=ref.lstrip("="))
            self._names_changed()

    def _names_changed(self) -> None:
        self.doc.refresh_names()
        self.doc.invalidate(force=True)
        self.tab.names_changed()

    def delete_name(self, name: str) -> None:
        if name in self.doc.wb.defined_names and self.tab.may_change():
            with self.tab.change(tr("Xóa tên"), cells=False, layout=False):
                del self.doc.wb.defined_names[name]
                self._names_changed()

    def define_name(self) -> None:
        from minioffice.modules.sheet.dialogs.formula_dialogs import NameDialog

        if not self.tab.may_change():
            return
        r, c = self.sel.current()
        guess = re.sub(r"\W+", "_", self.model.display(r, c - 1) if c > 1 else "").strip("_")
        dlg = NameDialog("" if name_error(guess) else guess, self._selection_ref(), self.tab)
        if self.tab.run(dlg):
            self.set_name(*dlg.values())

    def name_manager(self) -> None:
        from minioffice.modules.sheet.dialogs.formula_dialogs import NameManagerDialog

        self.tab.run(NameManagerDialog(self, self.tab))

    def names_from_selection(self) -> None:
        a = self.sel.used(self.sel.bounds())
        if a[0] == a[2] and a[1] == a[3]:
            self.tab.info(tr("Hãy chọn vùng gồm cả dòng tiêu đề hoặc cột tiêu đề."))
            return
        from minioffice.modules.sheet.dialogs.edit_dialogs import ChoiceDialog

        dlg = ChoiceDialog(tr("Tạo tên từ vùng chọn"), {"top": tr("Dòng trên cùng"), "left": tr("Cột bên trái"), "both": tr("Cả hai")}, self.tab)
        if self.tab.run(dlg):
            self.create_names(a, dlg.value())

    def create_names(self, a: Area, where: str) -> int:
        L, sheet = get_column_letter, quote(self.ws.title)
        found = {}
        top, left = where in ("top", "both"), where in ("left", "both")
        if top:
            for c in range(a[1] + (1 if left else 0), a[3] + 1):
                found[self.model.display(a[0], c)] = f"{sheet}!${L(c)}${a[0] + 1}:${L(c)}${a[2]}"
        if left:
            for r in range(a[0] + (1 if top else 0), a[2] + 1):
                found[self.model.display(r, a[1])] = f"{sheet}!${L(a[1] + 1)}${r}:${L(a[3])}${r}"
        good = {}
        for k, ref in found.items():
            name = re.sub(r"[^\w.]+", "_", k.strip()).strip("_")
            if name and not name_error(name):
                good[name] = ref
        if good and self.tab.may_change():
            with self.tab.change(tr("Tạo tên từ vùng chọn"), cells=False, layout=False):
                for name, ref in good.items():
                    self.doc.wb.defined_names[name] = DefinedName(name, attr_text=ref)
                self._names_changed()
        self.say(tr("Đã tạo {n} tên", n=len(good)))
        return len(good)

    def use_name(self, name: str) -> None:
        self.insert_text(name)

    # ------------------------------------------------------- functions
    def insert_text(self, text: str, caret_back: int = 0) -> None:
        """Put *text* into the formula being edited, or start a formula with it."""
        ed = self.tab.active_editor()
        if ed is None:
            r, c = self.sel.current()
            if not self.tab.may_edit(r, c):
                return
            now = self.model.source_text(r, c)
            ed = self.tab.formula
            ed.setFocus()
            self.tab.edit_started(ed)
            ed.setText(now if now.startswith("=") else "=")
            ed.setCursorPosition(len(ed.text()))
        if not ed.text().startswith("="):
            ed.setText("=")
        ed.insert(text)
        ed.setCursorPosition(ed.cursorPosition() - caret_back)
        ed.setFocus()

    def insert_named(self, name: str) -> None:
        """A function from the ribbon menus: ask for its arguments, or put it straight into the formula being typed."""
        if self.tab.active_editor() is not None:
            self.insert_text(f"{name}()", 1)
            return
        self._arguments(name)

    def insert_function(self) -> None:
        from minioffice.modules.sheet.dialogs.formula_dialogs import FunctionDialog

        dlg = FunctionDialog(self.tab)
        if self.tab.run(dlg) and dlg.name():
            self.insert_named(dlg.name())

    def function_arguments(self) -> None:
        r, c = self.sel.current()
        text = self.model.source_text(r, c)
        m = re.match(r"^=\s*([A-Za-z][\w.]*)\(", text)
        if m and m.group(1).upper() in functions.CATALOG:
            self._arguments(m.group(1).upper(), split_arguments(text[m.end():]))
        else:
            self.insert_function()

    def _arguments(self, name: str, values: list[str] | None = None) -> None:
        from minioffice.modules.sheet.dialogs.formula_dialogs import ArgumentsDialog

        r, c = self.sel.current()
        if not self.tab.may_edit(r, c):
            return
        if values is None:
            first = self._guess_range(r, c)
            values = [first] if first and name in ("SUM", "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "MEDIAN", "STDEV") else []
        dlg = ArgumentsDialog(name, values, self.preview, self.tab)
        if self.tab.run(dlg):
            self.tab.commit_text(r, c, dlg.formula())

    def preview(self, formula: str) -> str:
        """The result of *formula* at the active cell, as text."""
        if not formula.strip("= "):
            return ""
        try:
            before, self.doc.engine.current = self.doc.engine.current, self.sel.current()
            try:
                return format_value(self.doc.engine.evaluate(formula, self.ws.title))
            finally:
                self.doc.engine.current = before
        except fx.Unsupported:
            return tr("(hàm chưa hỗ trợ tính)")
        except Exception:  # noqa: BLE001
            return tr("(chưa hoàn chỉnh)")

    def formula_builder(self) -> None:
        from minioffice.modules.sheet.dialogs.formula_dialogs import BuilderDialog

        r, c = self.sel.current()
        if not self.tab.may_edit(r, c):
            return
        text = self.model.source_text(r, c)
        dlg = BuilderDialog(text if text.startswith("=") else "=", self, self.tab)
        if self.tab.run(dlg):
            self.tab.commit_text(r, c, dlg.formula())

    def _guess_range(self, r: int, c: int) -> str:
        num = lambda rr, cc: isinstance(self.doc.value(self.ws, rr, cc), (int, float)) and not isinstance(self.doc.value(self.ws, rr, cc), bool)  # noqa: E731
        top = r - 1
        while top >= 1 and num(top, c):
            top -= 1
        if top < r - 1:
            return area_text((top + 1, c, r - 1, c))
        left = c - 1
        while left >= 1 and num(r, left):
            left -= 1
        return area_text((r, left + 1, r, c - 1)) if left < c - 1 else ""

    def autosum(self, fn: str = "SUM") -> None:
        """Totals under/right of a selected block at once; for a single cell the formula is offered for editing."""
        a = self.sel.used(self.sel.bounds())
        if self.sel.kind() == "range":
            items = []
            rows, cols = range(a[0], a[2] + 1), range(a[1], a[3] + 1)
            empty_row = a[2] > a[0] and all(self.doc.raw(self.ws, a[2], c) in (None, "") for c in cols)
            empty_col = a[3] > a[1] and all(self.doc.raw(self.ws, r, a[3]) in (None, "") for r in rows)
            if a[2] == a[0] and a[3] > a[1]:
                end = a[3] - 1 if empty_col else a[3]
                items.append((a[0], end + 1, f"={fn}({area_text((a[0], a[1], a[0], end))})"))
            else:
                last = a[2] - 1 if empty_row else a[2]
                last_c = a[3] - 1 if empty_col else a[3]
                for c in range(a[1], last_c + 1):
                    items.append((last + 1, c, f"={fn}({area_text((a[0], c, last, c))})"))
                if empty_col:
                    items += [(r, a[3], f"={fn}({area_text((r, a[1], r, last_c))})") for r in range(a[0], last + 2)]
            busy = [i for i in items if self.doc.raw(self.ws, i[0], i[1]) not in (None, "")]
            if not busy or self.tab.ask(tr("Tự tính tổng"), tr("Các ô bên cạnh vùng chọn đã có dữ liệu. Ghi đè?")):
                self.model.set_values(items, tr("Tự tính tổng"))
            return
        r, c = self.sel.current()
        if not self.tab.may_edit(r, c):
            return
        self.tab.formula.setFocus()
        self.tab.edit_started(self.tab.formula)
        guess = self._guess_range(r, c)
        self.tab.formula.setText(f"={fn}({guess})")
        self.tab.formula.setCursorPosition(len(self.tab.formula.text()) - 1)
        if guess:
            self.tab.formula.setSelection(len(fn) + 2, len(guess))

    # -------------------------------------------------------- auditing
    def _areas_of(self, r: int, c: int) -> list[tuple]:
        f = cell_formula(self.doc.raw(self.ws, r, c))
        return (self.doc.precedents(self.ws.title, f) or []) if f else []

    def trace_precedents(self) -> None:
        """Each press goes one level further back."""
        r, c = self.sel.current()
        cells = {(r, c)} | {(x, y) for s, _d, _b in self.tab.arrows for x, y in [(s[0], s[1])] if s[:2] == s[2:]}
        new, outside = [], 0
        for cell in cells:
            for sheet, *a in self._areas_of(*cell):
                a = (a[0], a[1], min(a[2], self.model.rowCount()), min(a[3], self.model.columnCount()))
                if sheet != self.ws.title:
                    outside += 1
                    continue
                bad = isinstance(self.doc.value(self.ws, a[0], a[1]), fx.XlError)
                if (a, cell, bad) not in self.tab.arrows and (a, cell, bad) not in new:
                    new.append((a, cell, bad))
        self.tab.arrows = [*self.tab.arrows, *new]
        self.tab.workspace.refresh()
        self.say(tr("{n} vùng nguồn, {m} vùng ở trang tính khác", n=len(new), m=outside) if new or outside else tr("Ô này không có công thức tham chiếu ô khác"))

    def trace_dependents(self) -> None:
        r, c = self.sel.current()
        new, outside = [], 0
        for (sheet, rr, cc), areas in self.doc._precedent_index().items():
            for s, r1, c1, r2, c2 in areas or []:
                if s == self.ws.title and r1 <= r <= r2 and c1 <= c <= c2:
                    if sheet != self.ws.title:
                        outside += 1
                    else:
                        new.append(((r, c, r, c), (rr, cc), isinstance(self.doc.value(self.ws, rr, cc), fx.XlError)))
        self.tab.arrows = list(dict.fromkeys([*self.tab.arrows, *new]))
        self.tab.workspace.refresh()
        self.say(tr("{n} công thức dùng ô này, {m} ở trang tính khác", n=len(new), m=outside) if new or outside else tr("Không có công thức nào dùng ô này"))

    def remove_arrows(self) -> None:
        self.tab.arrows = []
        self.tab.workspace.refresh()

    def show_formulas(self, on: bool) -> None:
        self.model.show_formulas = on
        self.ws.sheet_view.showFormulas = on or None
        self.model.refresh_all()

    def errors(self) -> list[tuple[Any, int, int, str]]:
        return [(ws, cell.row, cell.column, str(v)) for ws, cell in self.doc.all_formula_cells()
                if isinstance(v := self.doc.value(ws, cell.row, cell.column), fx.XlError)]

    def error_check(self) -> None:
        found = self.errors()
        if not found:
            self.tab.info(tr("Không có công thức nào bị lỗi."))
            return
        from minioffice.modules.sheet.dialogs.formula_dialogs import ErrorsDialog

        self.tab.run(ErrorsDialog(found, self.tab))

    def evaluate_steps(self) -> None:
        r, c = self.sel.current()
        f = cell_formula(self.doc.raw(self.ws, r, c))
        if not f or self.model.formula_hidden(r, c):
            self.tab.info(tr("Hãy chọn một ô có công thức."))
            return
        from minioffice.modules.sheet.dialogs.formula_dialogs import EvaluateDialog

        self.tab.run(EvaluateDialog(f, evaluation_steps(self.doc, self.ws, f, (r, c)), self.tab))

    # ----------------------------------------------------- calculation
    def calculate_now(self) -> None:
        self.doc.invalidate(force=True)
        self.tab.recalculated()
        self.say(tr("Đã tính lại"))

    def calculate_sheet(self) -> None:
        for k in [k for k in self.doc._memo if k[0] == self.ws.title]:
            del self.doc._memo[k]
        self.doc.epoch += 1
        self.tab.recalculated()
        self.say(tr("Đã tính lại trang tính này"))

    def set_automatic(self, _on: bool = True) -> None:
        self._mode(False)

    def set_manual(self, _on: bool = True) -> None:
        self._mode(True)

    def _mode(self, manual: bool) -> None:
        self.doc.set_manual(manual)
        calc = self.doc.wb.calculation
        if calc is not None:
            calc.calcMode = "manual" if manual else "auto"
        self.tab.commands.action("formula.auto").setChecked(not manual)
        self.tab.commands.action("formula.manual").setChecked(manual)
        self.tab.recalculated()

    def explain_error(self, code: str) -> str:
        return ERROR_HELP.get(code, "")


ERROR_HELP = {
    "#DIV/0!": tr("Phép chia cho 0 hoặc cho ô trống."), "#N/A": tr("Không tìm thấy giá trị cần tra."), "#NAME?": tr("Tên hàm hoặc tên vùng không đúng, hoặc hàm chưa hỗ trợ."),
    "#NUM!": tr("Số không hợp lệ hoặc không tính được."), "#REF!": tr("Công thức trỏ tới ô đã bị xóa."), "#VALUE!": tr("Sai kiểu dữ liệu, ví dụ cộng chữ với số."),
    "#CIRC!": tr("Công thức tham chiếu vòng tới chính nó."), "#NULL!": tr("Hai vùng không giao nhau."),
}


def split_arguments(rest: str) -> list[str]:
    """Top-level arguments of "a, b, c)..."."""
    out, cur, depth, quoted = [], "", 0, False
    for ch in rest:
        if ch == '"':
            quoted = not quoted
        if not quoted:
            if ch in "({":
                depth += 1
            elif ch in ")}":
                if depth == 0:
                    break
                depth -= 1
            elif ch in ",;" and depth == 0:
                out.append(cur.strip())
                cur = ""
                continue
        cur += ch
    return [*out, cur.strip()]


def evaluation_steps(doc: Any, ws: Any, formula: str, at: tuple[int, int]) -> list[tuple[str, str]]:
    """(part, value) from the innermost brackets out to the whole formula."""
    parts: list[str] = [ref for ref, _a, _b in fx.references(formula)]
    stack: list[int] = []
    text, quoted = formula[1:], False
    for i, ch in enumerate(text):
        if ch == '"':
            quoted = not quoted
        elif quoted:
            continue
        elif ch == "(":
            stack.append(i)
        elif ch == ")" and stack:
            a = stack.pop()
            while a > 0 and (text[a - 1].isalnum() or text[a - 1] in "._"):
                a -= 1
            parts.append(text[a:i + 1])
    parts.append(text)
    out = []
    before, doc.engine.current = doc.engine.current, at
    try:
        for p in dict.fromkeys(parts):
            try:
                v = doc.engine._eval(fx.parse("=" + p), ws.title)
                if isinstance(v, fx.Range):
                    flat = [format_value(x) for x in list(v.flat())[:8]]
                    s = "{" + "; ".join(flat) + ("; ..." if len(list(v.flat())) > 8 else "") + "}"
                else:
                    s = format_value(v)
            except fx._Raise as exc:
                s = str(exc.err)
            except Exception:  # noqa: BLE001
                s = "?"
            out.append((p, s))
    finally:
        doc.engine.current = before
    return out


__all__ = ["FormulaController", "evaluation_steps", "name_error", "split_arguments"]
