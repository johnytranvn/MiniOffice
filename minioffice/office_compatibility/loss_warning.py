"""Turns a compatibility report + target format into a pre-save warning."""
from __future__ import annotations

from dataclasses import dataclass, field

from minioffice.office_compatibility.compatibility_checker import (
    HANDLING_LABEL,
    CompatibilityReport,
    Feature,
    Handling,
)
from minioffice.office_compatibility.format_detector import DocFormat

from minioffice.i18n import tr

# Target formats that can only carry plain content
_PLAIN_TARGETS = {DocFormat.TXT: tr('văn bản thuần (TXT)'), DocFormat.CSV: "CSV",
                  DocFormat.HTML: "HTML", DocFormat.PDF: "PDF"}


@dataclass
class LossWarning:
    target: DocFormat
    items: list[tuple[str, str]] = field(default_factory=list)  # (feature text, consequence)
    notes: list[str] = field(default_factory=list)
    severity: str = "none"  # none | info | warning

    @property
    def needed(self) -> bool:
        return self.severity == "warning"

    def as_text(self) -> str:
        lines = []
        for feat, cons in self.items:
            lines.append(f"• {feat}: {cons}")
        lines += [f"• {n}" for n in self.notes]
        return "\n".join(lines)


def _feat_text(f: Feature) -> str:
    return f"{f.label} ({f.count})" if f.count > 1 else f.label


def build_warning(report: CompatibilityReport | None, source: DocFormat, target: DocFormat,
                  extra_notes: list[str] | None = None) -> LossWarning:
    """Decide whether saving *report*'s document as *target* risks losing data."""
    w = LossWarning(target)
    if extra_notes:
        w.notes += extra_notes
    if report is not None:
        if target in _PLAIN_TARGETS and target != source and target != DocFormat.PDF:
            for f in report.features:
                if f.key in ("sheets", "slides", "formulas") and target != DocFormat.CSV:
                    continue
                w.items.append((_feat_text(f), tr('không được lưu trong định dạng {v}', v=_PLAIN_TARGETS[target])))
        else:
            same_family = (source == target) or {source, target} <= {DocFormat.XLSX, DocFormat.XLSM} \
                or (source in (DocFormat.DOC, DocFormat.RTF) and target == DocFormat.DOCX) \
                or (source == DocFormat.PPT and target == DocFormat.PPTX) \
                or (source == DocFormat.XLS and target in (DocFormat.XLSX, DocFormat.XLSM))
            for f in report.features:
                if f.handling in (Handling.LOST, Handling.CONVERTED):
                    w.items.append((_feat_text(f), HANDLING_LABEL[f.handling]))
                elif f.key == "macros" and target == DocFormat.XLSX and source == DocFormat.XLSM:
                    w.items.append((_feat_text(f), tr('XLSX không chứa macro - macro sẽ bị loại bỏ')))
                elif not same_family and f.handling == Handling.PRESERVED:
                    w.items.append((_feat_text(f), tr('có thể không được chuyển sang định dạng đích')))
        w.notes += report.notes
    if target in (DocFormat.DOC, DocFormat.XLS, DocFormat.PPT, DocFormat.RTF):
        w.notes.append(tr('Định dạng cũ được tạo qua LibreOffice; một số định dạng có thể thay đổi.'))
    if w.items:
        w.severity = "warning"
    elif w.notes:
        w.severity = "info"
    return w
