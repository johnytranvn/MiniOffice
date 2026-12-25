"""GUI smoke tests (offscreen): every module opens, edits and saves through its tab."""
from __future__ import annotations

import http.server
import json
import threading
from pathlib import Path

import docx
import openpyxl
import pytest
from pptx import Presentation
from PySide6.QtCore import Qt
from PySide6.QtGui import QTextCursor

from minioffice.office_compatibility.document_importer import import_document
from minioffice.office_compatibility.format_detector import DocFormat


@pytest.fixture()
def window(qapp, no_dialogs):
    from minioffice.ui.main_window import MainWindow
    from minioffice.ui.theme import apply_theme

    apply_theme(qapp, "light")
    w = MainWindow()
    w.show()
    qapp.processEvents()
    yield w
    for i in range(w.tabs.count() - 1, 0, -1):
        tab = w.tabs.widget(i)
        if hasattr(tab, "set_unmodified"):
            tab.set_unmodified()
    w.close()


def test_main_window_and_dashboard(window, qapp):
    assert window.tabs.count() == 1
    for key in ("writer", "sheet", "slides"):
        window.new_document(key)
    qapp.processEvents()
    assert window.tabs.count() == 4
    assert window.tabs.tabText(1).startswith("Văn bản")
    window.toggle_theme()
    window.toggle_theme()
    window.toggle_ai()
    assert window.ai_dock is not None


def test_lazy_module_loading():
    import subprocess
    import sys

    code = ("import os,sys;os.environ['QT_QPA_PLATFORM']='offscreen';"
            "from PySide6.QtWidgets import QApplication;a=QApplication([]);"
            "from minioffice.ui.main_window import MainWindow;w=MainWindow();"
            "mods=[m for m in ('minioffice.modules.writer.widget','minioffice.modules.sheet.widget',"
            "'minioffice.modules.slides.widget','minioffice.modules.pdf.widget','openpyxl','pptx','pymupdf','docx') "
            "if m in sys.modules];print(mods)")
    out = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=60,
                         cwd=str(Path(__file__).resolve().parents[1]))
    assert out.stdout.strip() == "[]", out.stdout + out.stderr


def test_writer_tab_edit_save(window, qapp, work):
    from minioffice.modules.writer.widget import WriterTab

    tab = WriterTab(import_document(work / "complex.docx"))
    window._add_tab(tab)
    cur = tab.editor.textCursor()
    cur.movePosition(QTextCursor.MoveOperation.End)
    tab.editor.setTextCursor(cur)
    tab.editor.insertPlainText("Thêm cuối văn bản")
    tab.act_bold.trigger()
    assert tab.is_modified() and tab.display_name().startswith("●")
    assert tab.save()  # same format, preserved objects -> no warning dialog needed
    assert not tab.is_modified()
    d = docx.Document(str(work / "complex.docx"))
    assert any("Thêm cuối văn bản" in p.text for p in d.paragraphs)
    assert d.sections[0].header.paragraphs[0].text == "HEADER MiniOffice"


def test_writer_loss_warning_on_txt(window, qapp, work, monkeypatch):
    from minioffice.modules.writer.widget import WriterTab
    from minioffice.ui.dialogs import loss_warning_dialog

    seen = {}

    def fake_exec(self):
        seen["text"] = self.findChildren(type(self.children()[1]))  # dialog was built
        return "cancel"

    monkeypatch.setattr(loss_warning_dialog.LossWarningDialog, "exec_choice", fake_exec)
    tab = WriterTab(import_document(work / "images.docx"))
    window._add_tab(tab)
    assert tab.save_to(work / "images.txt", DocFormat.TXT) is False  # user cancelled at the warning
    assert "text" in seen and not (work / "images.txt").exists()


def test_sheet_tab_edit_sort_save(window, qapp, work):
    from minioffice.modules.sheet.widget import SheetTab

    tab = SheetTab(import_document(work / "formulas.xlsx"))
    window._add_tab(tab)
    m = tab.model()
    m.setData(m.index(1, 1), "1120")
    assert m.data(m.index(8, 1)) == "1860"
    tab.view.setCurrentIndex(m.index(15, 0))
    tab.formula.setText("=SUM(B2:B3)")
    tab._commit_formula()
    assert tab.ws["A16"].value == "=SUM(B2:B3)"
    tab.add_sheet()
    assert len(tab.doc.wb.worksheets) == 4
    assert tab.save()
    wb = openpyxl.load_workbook(work / "formulas.xlsx")
    assert wb["Doanh thu"]["B2"].value == 1120 and wb["Doanh thu"]["B9"].value == "=SUM(B2:B7)"
    assert len(wb.sheetnames) == 4


def test_slides_tab_edit_save(window, qapp, work):
    from minioffice.modules.slides.widget import SlidesTab

    tab = SlidesTab(import_document(work / "multi_slides.pptx"))
    window._add_tab(tab)
    tab.thumbs.setCurrentRow(1)
    tab.title_edit.setPlainText("Tiêu đề qua giao diện")
    tab.add_slide(1)
    tab.add_shape("rect")
    qapp.processEvents()
    assert tab.is_modified()
    assert tab.save()
    prs = Presentation(str(work / "multi_slides.pptx"))
    assert len(prs.slides) == 7 and prs.slides[1].shapes.title.text == "Tiêu đề qua giao diện"


def test_pdf_tab_rotate_search_save(window, qapp, work):
    from minioffice.modules.pdf.widget import PdfTab

    tab = PdfTab(import_document(work / "multipage.pdf"))
    window._add_tab(tab)
    qapp.processEvents()
    tab.search_box.setText("chia het")
    tab.search_next()
    assert len(tab.view.hits) == 3 and tab.view._current == 2
    tab.rotate(90)
    assert tab.is_modified()
    assert tab.save()
    import pymupdf

    assert pymupdf.open(work / "multipage.pdf")[2].rotation == 90
    tab.close_resources()


def test_settings_dialog_builds(window, qapp):
    from minioffice.ui.dialogs.settings_dialog import SettingsDialog

    dlg = SettingsDialog(window)
    assert dlg.tabs.count() == 5
    assert not dlg.ai_enabled.isChecked()


# ------------------------------------------------------------------ AI
class _Handler(http.server.BaseHTTPRequestHandler):
    received: list = []

    def do_POST(self):  # noqa: N802
        body = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
        _Handler.received.append((self.path, dict(self.headers), body))
        reply = json.dumps({"choices": [{"message": {"content": "# Slide A\n- ý 1\n# Slide B\n- ý 2"}}]}).encode()
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(reply)))
        self.end_headers()
        self.wfile.write(reply)

    def log_message(self, *a):
        pass


def test_ai_disabled_sends_nothing(qapp, monkeypatch):
    from minioffice.core.config import load_config
    from minioffice.modules.ai import client

    assert load_config().ai.enabled is False
    with pytest.raises(client.AIError):
        client.chat([client.ChatMessage("user", "hi")])


def test_ai_openai_compatible_local_server(qapp, caplog):
    from minioffice.core.config import load_config, save_api_key
    from minioffice.modules.ai import client

    srv = http.server.HTTPServer(("127.0.0.1", 0), _Handler)
    th = threading.Thread(target=srv.serve_forever, daemon=True)
    th.start()
    cfg = load_config()
    cfg.ai.enabled = True
    cfg.ai.endpoint = f"http://127.0.0.1:{srv.server_port}/v1"
    cfg.ai.model = "test-model"
    save_api_key("sk-local-secret-key-999")
    try:
        with caplog.at_level("INFO", logger="minioffice"):
            reply = client.chat([client.ChatMessage("user", "Tạo slide")])
        assert reply.startswith("# Slide A")
        path, headers, body = _Handler.received[-1]
        assert path == "/v1/chat/completions" and body["model"] == "test-model"
        assert headers["Authorization"] == "Bearer sk-local-secret-key-999"
        assert "sk-local-secret-key-999" not in caplog.text
        with pytest.raises(client.AIError):
            client.validate_endpoint("http://example.com/v1")  # plain http only for localhost
    finally:
        cfg.ai.enabled = False
        save_api_key("")
        srv.shutdown()
