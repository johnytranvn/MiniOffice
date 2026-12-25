"""Paragraph dialog and a small dialog that asks for numbers."""
from __future__ import annotations

from typing import Any, Callable

from PySide6.QtWidgets import QDialog, QDoubleSpinBox, QFormLayout, QSpinBox

from minioffice.i18n import tr
from minioffice.modules.sheet.dialogs.common import buttons, combo
from minioffice.modules.slides.oox import xml
from minioffice.modules.slides.textmodel import ParaStyle, set_para_child

CM = 360000


class NumbersDialog(QDialog):
    def __init__(self, title: str, fields: list[tuple[str, int, int, int]], tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(title)
        f = QFormLayout(self)
        self.boxes = []
        for label, value, lo, hi in fields:
            b = QSpinBox()
            b.setRange(lo, hi)
            b.setValue(value)
            f.addRow(label + ":", b)
            self.boxes.append(b)
        f.addRow(buttons(self))

    def values(self) -> list[int]:
        return [b.value() for b in self.boxes]


class ParagraphDialog(QDialog):
    def __init__(self, p: ParaStyle, tab: Any) -> None:
        super().__init__(tab)
        self.setWindowTitle(tr("Đoạn văn"))
        f = QFormLayout(self)

        def spin(value: float, lo: float, hi: float, suffix: str, step: float = 1) -> QDoubleSpinBox:
            b = QDoubleSpinBox()
            b.setRange(lo, hi)
            b.setSuffix(suffix)
            b.setSingleStep(step)
            b.setValue(value)
            return b
        self.align = combo({"l": tr("Căn trái"), "ctr": tr("Căn giữa"), "r": tr("Căn phải"), "just": tr("Căn đều")}, p.align)
        to_cm = 2.54 / 96
        self.left = spin(p.left * to_cm, 0, 40, " cm", 0.25)
        self.special = combo({"none": tr("Không"), "first": tr("Thụt dòng đầu"), "hanging": tr("Dòng đầu nhô ra")}, "none" if abs(p.indent) < 0.01 else ("first" if p.indent > 0 else "hanging"))
        self.by = spin(abs(p.indent) * to_cm, 0, 20, " cm", 0.25)
        self.before, self.after = spin(p.before * 0.75, 0, 500, " pt"), spin(p.after * 0.75, 0, 500, " pt")
        self.rule = combo({"pct": tr("Bội số dòng"), "pts": tr("Chính xác (pt)")}, p.line[0])
        self.line = spin(p.line[1] / 100 if p.line[0] == "pct" else p.line[1] * 0.75, 0.1, 500, "", 0.1)
        self.rule.currentIndexChanged.connect(lambda _i: self.line.setValue(1.0 if self.rule.currentData() == "pct" else 24))
        for text, w in ((tr("Căn lề:"), self.align), (tr("Thụt trước chữ:"), self.left), (tr("Đặc biệt:"), self.special), (tr("Khoảng thụt:"), self.by), (tr("Trước đoạn:"), self.before),
                        (tr("Sau đoạn:"), self.after), (tr("Giãn dòng:"), self.rule), (tr("Giá trị:"), self.line)):
            f.addRow(text, w)
        f.addRow(buttons(self))
        self.old = self._state()

    def _state(self) -> dict[str, Any]:
        return {"algn": self.align.currentData(), "left": self.left.value(), "indent": (self.special.currentData(), self.by.value()), "before": self.before.value(), "after": self.after.value(),
                "line": (self.rule.currentData(), self.line.value())}

    def op(self) -> Callable[[Any], None]:
        """Changes only what was changed in the dialog."""
        new = self._state()
        todo: list[Callable[[Any], None]] = []

        def attr(name: str, value: str) -> None:
            todo.append(lambda el: el.set(name, value))
        if new["algn"] != self.old["algn"]:
            attr("algn", new["algn"])
        if new["left"] != self.old["left"]:
            attr("marL", str(round(new["left"] * CM)))
        if new["indent"] != self.old["indent"]:
            how, by = new["indent"]
            attr("indent", str(round(by * CM * {"none": 0, "first": 1, "hanging": -1}[how])))
        for key, name in (("before", "spcBef"), ("after", "spcAft")):
            if new[key] != self.old[key]:
                todo.append(lambda el, name=name, v=new[key]: set_para_child(xml(f'<a:{name}><a:spcPts val="{round(v * 100)}"/></a:{name}>'), name)(el))
        if new["line"] != self.old["line"]:
            how, v = new["line"]
            tag = f'<a:spcPct val="{round(v * 100000)}"/>' if how == "pct" else f'<a:spcPts val="{round(v * 100)}"/>'
            todo.append(lambda el: set_para_child(xml(f"<a:lnSpc>{tag}</a:lnSpc>"), "lnSpc")(el))
        return lambda el: [fn(el) for fn in todo] and None
