"""1.2 interface: English mode stays editable, start page, templates, Writer rulers, panels and zoom."""
from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import docx
import pytest
from PySide6.QtCore import QMimeData, QPointF, Qt, QUrl
from PySide6.QtGui import QDropEvent, QTextCursor
from PySide6.QtTest import QTest

from minioffice.modules.writer import writer_io
from minioffice.office_compatibility.format_detector import DocFormat

ROOT = Path(__file__).resolve().parents[1]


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


# ------------------------------------------------------------------ English mode
ENGLISH_SESSION = r"""
import json, os, sys
from PySide6.QtCore import QTimer, Qt, QPoint
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication
import minioffice.app as A
from minioffice.ui import main_window as MW

result = {}

def drive():
    app = QApplication.instance()
    w = next(x for x in app.topLevelWidgets() if isinstance(x, MW.MainWindow))
    from minioffice.i18n import language
    result["language"] = language()
    result["menu"] = w.menuBar().actions()[0].text()
    for key in ("writer", "sheet", "slides"):
        w.new_document(key)
    app.processEvents()
    writer = w.tabs.widget(1)
    w.tabs.setCurrentIndex(1)
    QTest.mouseClick(writer.editor.viewport(), Qt.MouseButton.LeftButton, pos=QPoint(60, 40))
    QTest.keyClicks(writer.editor, "Typed in English mode")
    result["writer_text"] = writer.editor.toPlainText()
    result["writer_readonly"] = writer.editor.isReadOnly()
    result["disabled_actions"] = [a.text() for a in writer._edit_actions if not a.isEnabled()]
    result["disabled_widgets"] = [type(x).__name__ for x in writer._edit_widgets if not x.isEnabled()]
    result["window_enabled"] = w.isEnabled() and writer.isEnabled()
    result["modal"] = app.activeModalWidget() is not None
    sheet = w.tabs.widget(2)
    sheet.view.setCurrentIndex(sheet.view.model().index(0, 0))
    sheet.formula.setText("42")
    QTest.keyClick(sheet.formula, Qt.Key.Key_Return)
    result["sheet_a1"] = str(sheet.view.model().index(0, 0).data())
    slides = w.tabs.widget(3)
    QTest.keyClicks(slides.title_edit, "Slide title")
    result["slide_title"] = slides.title_edit.toPlainText()
    for i in range(w.tabs.count() - 1, 0, -1):
        tab = w.tabs.widget(i)
        tab.set_unmodified()
    print("RESULT=" + json.dumps(result), flush=True)
    app.quit()

_show = MW.MainWindow.show
def show(self):
    _show(self)
    QTimer.singleShot(300, drive)
MW.MainWindow.show = show
sys.exit(A.main([sys.argv[0]]))
"""


def test_english_from_settings_is_editable(tmp_path):
    """Language chosen in Settings (config file, no environment override) after a restart:
    typing works in every editor and no command is greyed out."""
    home = tmp_path / "home"
    home.mkdir()
    env = {k: v for k, v in __import__("os").environ.items() if k != "MINIOFFICE_LANG"}
    env.update({"MINIOFFICE_HOME": str(home), "QT_QPA_PLATFORM": "offscreen", "PYTHONPATH": str(ROOT)})
    probe = subprocess.run([sys.executable, "-c", "from minioffice.core.paths import config_file;print(config_file())"],
                           capture_output=True, text=True, env=env, cwd=str(ROOT), timeout=60)
    cfg = Path(probe.stdout.strip())
    cfg.parent.mkdir(parents=True, exist_ok=True)
    cfg.write_text(json.dumps({"language": "en"}), encoding="utf-8")
    out = subprocess.run([sys.executable, "-c", ENGLISH_SESSION], capture_output=True, text=True, encoding="utf-8",
                         errors="replace", env=env, cwd=str(ROOT), timeout=120)
    line = next((ln for ln in out.stdout.splitlines() if ln.startswith("RESULT=")), None)
    assert line, out.stdout + out.stderr
    r = json.loads(line[len("RESULT="):])
    assert r["language"] == "en" and r["menu"] == "&File"
    assert "Typed in English mode" in r["writer_text"]
    assert not r["writer_readonly"]
    assert r["disabled_actions"] == [] and r["disabled_widgets"] == []
    assert r["window_enabled"] and not r["modal"]
    assert r["sheet_a1"] == "42"
    assert r["slide_title"] == "Slide title"


RESTART_SESSION = r"""
import sys
from PySide6.QtCore import QProcess, QTimer
from PySide6.QtWidgets import QApplication, QMessageBox
import minioffice.app as A
from minioffice.ui import main_window as MW

events = []
QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.StandardButton.Yes)
QProcess.startDetached = staticmethod(lambda prog, args: events.append(("start", prog, list(args))) or True)

def drive():
    app = QApplication.instance()
    app.aboutToQuit.connect(lambda: events.append(("quit",)))
    w = next(x for x in app.topLevelWidgets() if isinstance(x, MW.MainWindow))
    w._offer_restart()

_show = MW.MainWindow.show
def show(self):
    _show(self)
    QTimer.singleShot(200, drive)
MW.MainWindow.show = show
code = A.main([sys.argv[0]])
print("EVENTS=" + repr(events), flush=True)
"""


def test_restart_starts_new_instance_after_quit(tmp_path):
    env = dict(__import__("os").environ)
    env.update({"MINIOFFICE_HOME": str(tmp_path), "QT_QPA_PLATFORM": "offscreen", "PYTHONPATH": str(ROOT)})
    out = subprocess.run([sys.executable, "-c", RESTART_SESSION], capture_output=True, text=True, encoding="utf-8",
                         errors="replace", env=env, cwd=str(ROOT), timeout=120)
    line = next((ln for ln in out.stdout.splitlines() if ln.startswith("EVENTS=")), None)
    assert line, out.stdout + out.stderr
    events = eval(line[len("EVENTS="):])  # noqa: S307 - our own repr
    assert events[0] == ("quit",), events
    kind, prog, args = events[1]
    assert kind == "start" and prog == sys.executable
    assert args[0] == "-c" and "from minioffice.app import main" in args[1]


def test_english_inprocess_actions_enabled(qapp, no_dialogs):
    from minioffice import i18n
    from minioffice.modules.writer.widget import WriterTab

    old = i18n.language()
    i18n.set_language("en")
    try:
        tab = WriterTab()
        tab.show()
        assert tab.ribbon.tabs.tabText(0) == "File" and tab.ribbon.tabs.tabText(1) == "Home"
        assert all(a.isEnabled() for a in tab._edit_actions)
        QTest.keyClicks(tab.editor, "abc")
        assert tab.editor.toPlainText() == "abc"
        tab.set_unmodified()
    finally:
        i18n.set_language(old)


# -------------------------------------------------------------------- start page
def test_start_page_rail_cards_and_drop(window, qapp, tmp_path, monkeypatch):
    dash = window.dashboard
    for key in ("open", "templates", "about", "home"):
        dash.rail_buttons[key].click()
        assert dash.pages.currentIndex() == dash.PAGES.index(key)
    assert "LibreOffice" in dash.about_text.text() or dash.pages.currentIndex() == 0
    opened = []
    monkeypatch.setattr(window, "open_settings", lambda *a: opened.append("settings"))
    dash.settingsRequested.disconnect()
    dash.settingsRequested.connect(window.open_settings)
    dash.rail_buttons["settings"].click()
    assert opened == ["settings"]
    n = window.tabs.count()
    dash.cards["writer"].click()
    assert window.tabs.count() == n + 1 and window.current_doc().module_key == "writer"
    # drop a file on the drop zone
    src = Path(__file__).parent / "data" / "simple.docx"
    got = []
    dash.drop.filesDropped.connect(got.append)
    md = QMimeData()
    md.setUrls([QUrl.fromLocalFile(str(src)), QUrl.fromLocalFile(str(tmp_path / "x.exe"))])
    ev = QDropEvent(QPointF(10, 10), Qt.DropAction.CopyAction, md, Qt.MouseButton.LeftButton,
                    Qt.KeyboardModifier.NoModifier)
    dash.drop.dropEvent(ev)
    assert got == [[str(src)]]  # unsupported extensions are ignored


def test_home_tab_stays_first(window, qapp):
    window.new_document("writer")
    window.tabs.tabBar().moveTab(1, 0)
    assert window.tabs.widget(0) is window.dashboard


@pytest.mark.parametrize("key", ["vn_admin", "letter", "report", "minutes", "resume", "budget", "todo",
                                 "presentation"])
def test_templates_open_and_save(window, qapp, tmp_path, key):
    from minioffice.services.templates import get_template

    tpl = get_template(key)
    window.new_from_template(key)
    tab = window.current_doc()
    assert tab.module_key == tpl.module and tab.path is None and not tab.is_modified()
    if tpl.module == "writer":
        text = tab.editor.toPlainText()
        assert len(text) > 80
        out = tmp_path / f"{key}.docx"
        writer_io.save(tab.data, out, DocFormat.DOCX)
        d = docx.Document(str(out))
        assert d.paragraphs or d.tables
        if key == "vn_admin":
            sec = d.sections[0]
            assert round(sec.left_margin.mm) == 30 and round(sec.right_margin.mm) == 15
            assert "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" in text
        if key == "report":
            from minioffice.modules.writer import text_tools

            assert len(list(text_tools.headings(tab.data.qdoc, 3))) >= 5
    elif tpl.module == "sheet":
        from minioffice.modules.sheet import workbook_io

        ws = tab.doc.wb.active
        if key == "budget":
            assert tab.doc.value(ws, 6, 2) == 17000000
            assert tab.doc.value(ws, 15, 2) == 15200000
            assert tab.doc.value(ws, 17, 2) == 1800000
        else:
            assert tab.doc.value(ws, 3, 7) == 3
        out = tmp_path / f"{key}.xlsx"
        workbook_io.save(tab.doc, out, DocFormat.XLSX)
        assert out.stat().st_size > 1000
    else:
        from pptx import Presentation

        from minioffice.modules.slides import pptx_io

        assert len(tab.doc) == 6
        out = tmp_path / f"{key}.pptx"
        pptx_io.save(tab.doc, out, DocFormat.PPTX)
        assert len(Presentation(str(out)).slides) == 6
    tab.set_unmodified()


def test_template_previews(window, qapp):
    window.dashboard.show_page("templates")
    writer_cards = [c for c in window.dashboard.template_cards if c.kind == "writer"]
    assert writer_cards and all(c.preview is not None and not c.preview.isNull() for c in writer_cards)


# ------------------------------------------------------------------ Writer chrome
@pytest.fixture()
def wtab(qapp, no_dialogs):
    from PySide6.QtWidgets import QMainWindow

    from minioffice.modules.writer.widget import WriterTab

    win = QMainWindow()
    tab = WriterTab()
    win.setCentralWidget(tab)
    win.resize(1300, 800)
    win.show()
    tab.editor.setPlainText("Đoạn một\nĐoạn hai\nĐoạn ba")
    qapp.processEvents()
    yield tab
    tab.set_unmodified()
    win.close()


def test_zoom_keeps_document_and_editing(wtab, qapp):
    doc = wtab.data.qdoc
    h1 = doc.size().height()
    pages1 = writer_io.block_pages(doc, wtab.data.session.page)
    wtab.set_zoom(2.0)
    qapp.processEvents()
    assert wtab.zoom == 2.0 and "200%" in wtab.zoom_btn.text()
    assert doc.size().height() > h1 * 1.7
    assert writer_io.block_pages(doc, wtab.data.session.page) == pages1  # printing is not affected
    c = wtab.editor.textCursor()
    c.movePosition(QTextCursor.MoveOperation.End)
    wtab.editor.setTextCursor(c)
    QTest.keyClicks(wtab.editor, " zoom")
    assert wtab.editor.toPlainText().endswith("Đoạn ba zoom")
    wtab.zoom_step(1)
    assert wtab.zoom == 2.5
    wtab.zoom_step(-1)
    wtab.zoom_step(-1)
    assert wtab.zoom == 1.75
    wtab.set_zoom(1.0)
    assert abs(doc.size().height() - h1) < 3
    wtab.set_zoom(10)
    assert wtab.zoom == 3.0
    wtab.zoom_fit_width()
    assert 0.5 <= wtab.zoom <= 3.0
    wtab.set_zoom(1.0)


def test_ruler_drags_change_margins_and_indents(wtab, qapp):
    page = wtab.data.session.page
    g = wtab.hruler.geometry_info()
    unit = g["unit"]
    wtab.hruler.apply_drag("left", g["left"] + 10 * unit)  # 1 cm to the right
    assert abs(page.left_mm - 35.4) < 0.6 and page.changed
    g = wtab.hruler.geometry_info()
    wtab.hruler.apply_drag("right", g["right"] - 5 * unit)
    assert abs(page.right_mm - 30.4) < 0.6
    g = wtab.hruler.geometry_info()
    wtab.hruler.apply_drag("indent", g["left"] + 2 * 96 / 2.54 * wtab.zoom)  # 2 cm
    bf = wtab.editor.textCursor().blockFormat()
    assert abs(bf.leftMargin() - 2 * 96 / 2.54) < 1
    g = wtab.hruler.geometry_info()
    wtab.hruler.apply_drag("first", g["left"] + 3 * 96 / 2.54)
    bf = wtab.editor.textCursor().blockFormat()
    assert abs(bf.leftMargin() + bf.textIndent() - 3 * 96 / 2.54) < 1
    wtab.set_web_layout(True)
    assert wtab.hruler.geometry_info() is None and not wtab.hruler.isVisible()
    wtab.set_web_layout(False)
    assert wtab.hruler.isVisible()
    wtab.act_rulers.trigger()
    assert not wtab.hruler.isVisible() and not wtab.vruler.isVisible()
    wtab.act_rulers.trigger()
    assert wtab.vruler.isVisible()


def test_style_gallery(wtab, qapp):
    wtab.gallery.buttons[1].click()
    assert wtab.editor.textCursor().blockFormat().headingLevel() == 1
    c = wtab.editor.textCursor()
    c.movePosition(QTextCursor.MoveOperation.End)
    wtab.editor.setTextCursor(c)
    assert wtab.gallery.buttons[0].isChecked()
    c.movePosition(QTextCursor.MoveOperation.Start)
    wtab.editor.setTextCursor(c)
    assert wtab.gallery.buttons[1].isChecked()


def test_side_panels(wtab, qapp, monkeypatch):
    wtab.show_panel("paragraph")
    assert wtab.panels.isVisible() and wtab.panel_buttons["paragraph"].isChecked()
    p = wtab.panels.panels["paragraph"]
    p.before.setValue(12)
    p.first.setValue(1.0)
    p.line.setCurrentIndex(p.line.findData(150))
    p.line.activated.emit(p.line.currentIndex())
    bf = wtab.editor.textCursor().blockFormat()
    assert abs(bf.topMargin() - 16) < 0.01 and abs(bf.textIndent() - 96 / 2.54) < 0.1 and round(bf.lineHeight()) == 150
    # page panel
    wtab.show_panel("page")
    pp = wtab.panels.panels["page"]
    pp.spins["left"].setValue(3.0)
    assert wtab.data.session.page.left_mm == 30.0
    pp.orient.setCurrentIndex(1)
    pp.orient.activated.emit(1)
    assert wtab.data.session.page.landscape
    pp.paper.setCurrentIndex(pp.paper.findData("A5"))
    pp.paper.activated.emit(pp.paper.currentIndex())
    assert sorted((wtab.data.session.page.width_mm, wtab.data.session.page.height_mm)) == [148.0, 210.0]
    # table panel
    wtab.insert_table_size(2, 2)
    wtab.show_panel("table")
    tp = wtab.panels.panels["table"]
    assert all(b.isVisibleTo(tp) for b in tp.op_buttons)
    tp.op_buttons[1].click()  # insert row below
    assert wtab.editor.textCursor().currentTable().rows() == 3
    # image panel
    from PySide6.QtGui import QColor, QImage

    img = QImage(40, 20, QImage.Format.Format_RGB32)
    img.fill(QColor("red"))
    c = wtab.editor.textCursor()
    c.movePosition(QTextCursor.MoveOperation.End)
    wtab.editor.setTextCursor(c)
    wtab.insert_qimage(img, "red.png")
    wtab.show_panel("image")
    ip = wtab.panels.panels["image"]
    assert ip.form_box.isVisibleTo(ip)
    ip.width.setValue(80)
    fmt = ip.image_cursor().charFormat().toImageFormat()
    assert int(fmt.width()) == 80 and int(fmt.height()) == 40  # aspect ratio kept
    wtab.show_panel(None)
    assert not wtab.panels.isVisible()


def test_left_rail_and_status_bar(wtab, qapp, monkeypatch):
    wtab.nav_btn.click()
    assert wtab.act_nav.isChecked() and wtab.nav.isVisible()
    wtab.act_nav.trigger()
    assert not wtab.nav_btn.isChecked() and not wtab.nav.isVisible()
    shown = []
    from minioffice.modules.writer import dialogs as wd

    monkeypatch.setattr(wd.StatsDialog, "exec", lambda self: shown.append(1) or 0)
    wtab._update_counts()
    assert "6" in wtab.count_btn.text()  # 6 words
    wtab.count_btn.click()
    assert shown == [1]
    wtab.act_web_view.trigger()
    assert wtab.web_layout
    wtab.act_page_view.trigger()
    assert not wtab.web_layout


def test_ribbon_labels_not_elided(qapp, no_dialogs):
    from PySide6.QtWidgets import QToolButton

    from minioffice.modules.writer.widget import WriterTab

    tab = WriterTab()
    tab.resize(900, 700)
    tab.show()
    qapp.processEvents()
    for b in tab.ribbon.findChildren(QToolButton):
        if b.toolButtonStyle() == Qt.ToolButtonStyle.ToolButtonTextUnderIcon:
            assert b.width() >= b.sizeHint().width() - 1, b.text()
    tab.set_unmodified()


def test_writer_shortcuts_unique(qapp, no_dialogs):
    """Two actions with the same shortcut would both stop working (ambiguous shortcut)."""
    from collections import Counter

    from PySide6.QtGui import QAction

    from minioffice.modules.writer.widget import WriterTab

    tab = WriterTab()
    seqs = [a.shortcut().toString() for a in tab.findChildren(QAction) if not a.shortcut().isEmpty()]
    dup = [s for s, n in Counter(seqs).items() if n > 1]
    assert dup == [], dup
    tab.set_unmodified()
