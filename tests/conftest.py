"""Shared fixtures. Uses an isolated MINIOFFICE_HOME and the offscreen Qt platform."""
from __future__ import annotations

import os
import shutil
import sys
import tempfile
from pathlib import Path

_HOME = tempfile.mkdtemp(prefix="minioffice_test_home_")
os.environ["MINIOFFICE_HOME"] = _HOME
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import pytest  # noqa: E402

DATA = Path(__file__).resolve().parent / "data"


def pytest_configure(config):
    if not (DATA / "simple.docx").exists():
        import subprocess

        subprocess.run([sys.executable, str(DATA / "generate_test_data.py")], check=True)


@pytest.fixture(scope="session")
def qapp():
    from PySide6.QtWidgets import QApplication

    app = QApplication.instance() or QApplication([])
    yield app
    app.clipboard().clear()  # Qt frees what was copied after Python has ended, which crashes the interpreter


@pytest.fixture()
def data_dir() -> Path:
    return DATA


@pytest.fixture()
def work(tmp_path: Path) -> Path:
    """Copy of the test corpus in a temporary folder (tests may modify files)."""
    dst = tmp_path / "data"
    shutil.copytree(DATA, dst, ignore=shutil.ignore_patterns("*.py", "__pycache__"))
    return dst


@pytest.fixture(scope="session")
def has_lo() -> bool:
    from minioffice.office_compatibility.conversion_manager import libreoffice_available

    return libreoffice_available()


@pytest.fixture()
def no_dialogs(monkeypatch):
    """Make message boxes non-blocking and record them."""
    from PySide6.QtWidgets import QMessageBox

    calls: list[tuple[str, str]] = []

    def rec(kind, ret=QMessageBox.StandardButton.Yes):
        def f(*args, **kwargs):
            calls.append((kind, str(args[2]) if len(args) > 2 else ""))
            return ret
        return f

    monkeypatch.setattr(QMessageBox, "information", rec("info"))
    monkeypatch.setattr(QMessageBox, "warning", rec("warning"))
    monkeypatch.setattr(QMessageBox, "critical", rec("critical"))
    monkeypatch.setattr(QMessageBox, "question", rec("question"))
    return calls


@pytest.fixture(scope="session")
def large_files(tmp_path_factory):
    """Large documents generated once per session (not committed to the repo)."""
    import docx
    import openpyxl
    import pymupdf

    d = tmp_path_factory.mktemp("large")
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("Data")
    ws.append([f"Cột {i}" for i in range(1, 11)])
    for r in range(2, 50_002):
        ws.append([r, r * 1.5, f"Hàng {r}", r % 7, r * 2, r / 3, "abc", r % 100, r * 3, f"=A{r}+B{r}"])
    wb.save(d / "large.xlsx")
    doc = docx.Document()
    for i in range(3000):
        p = doc.add_paragraph(f"Đoạn văn số {i}: MiniOffice kiểm thử hiệu năng với tài liệu dài. ")
        p.add_run("Phần in đậm. ").bold = True
        if i % 200 == 0:
            doc.add_heading(f"Chương {i // 200 + 1}", 1)
    doc.save(d / "large.docx")
    pdf = pymupdf.open()
    for i in range(300):
        pdf.new_page().insert_text((72, 72), f"Trang lon {i + 1} MiniOffice")
    pdf.save(d / "large.pdf")
    return d

