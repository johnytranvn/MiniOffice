"""Write the feature status table of MiniWriter, MiniSpreadsheet, MiniPresentation or MiniPDF (from the CommandManager) as Markdown.

Usage: python tools/command_report.py [--sheet | --slides | --pdf] [output.md]   (MINIOFFICE_LANG=en for English labels)
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))


def _writer():
    from minioffice.modules.writer.widget import WriterTab

    tab = WriterTab()
    tab.ribbon.build_all()
    return "MiniWriter", tab


def _sheet():
    from minioffice.modules.sheet.widget import SheetTab

    return "MiniSpreadsheet", SheetTab()


def _slides():
    from minioffice.modules.slides.widget import SlidesTab

    return "MiniPresentation", SlidesTab()


def _pdf():
    from minioffice.modules.pdf.widget import PdfTab

    return "MiniPDF", PdfTab()


def _cell(text: str) -> str:
    return text.replace("&&", "&").replace("|", "/").replace("\n", " ")


def main() -> int:
    from PySide6.QtWidgets import QApplication

    app = QApplication.instance() or QApplication([])  # noqa: F841 - needed by the widgets
    from minioffice.modules.writer.commands import Status

    args = [a for a in sys.argv[1:] if a not in ("--sheet", "--slides", "--pdf")]
    name, tab = _sheet() if "--sheet" in sys.argv else (_slides() if "--slides" in sys.argv else _pdf() if "--pdf" in sys.argv else _writer())
    rows = tab.commands.report()
    counts = {s.label: sum(1 for r in rows if r[2] == s.label) for s in Status}
    lines = [f"# {name} - trạng thái lệnh / command status", "",
             "Sinh tự động bởi `tools/command_report.py` từ CommandManager (không viết tay).", "",
             " · ".join(f"**{k}**: {v}" for k, v in counts.items()), ""]
    if name != "MiniWriter":   # short lists first: what is only a prototype or missing
        for status in (Status.PROTOTYPE, Status.NOT_IMPLEMENTED):
            lines += [f"## {status.label}", ""]
            lines += [f"- **{_cell(tab_name)} → {_cell(text)}**: {_cell(note)}" for tab_name, text, label, note in rows if label == status.label]
            lines.append("")
        lines += ["## Tất cả lệnh / All commands", ""]
    lines += ["| Thẻ / Tab | Lệnh / Command | Trạng thái / Status | Ghi chú / Note |", "|---|---|---|---|"]
    lines += [f"| {_cell(tab_name)} | {_cell(text)} | {status} | {_cell(note)} |" for tab_name, text, status, note in rows]
    out = "\n".join(lines) + "\n"
    if args:
        Path(args[0]).write_text(out, encoding="utf-8")
    else:
        print(out)
    tab.set_unmodified()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
