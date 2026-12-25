"""MiniWriter 1.4: ONLYOFFICE-style document UI (11 ribbon tabs, command statuses, side bars, pages)."""
from __future__ import annotations

from pathlib import Path

import docx
import pytest
from PySide6.QtCore import QEvent, QPointF, Qt
from PySide6.QtGui import QImage, QMouseEvent, QTextCursor, QTextDocument
from PySide6.QtWidgets import QApplication, QDialog, QToolButton

from minioffice.modules.writer import writer_io
from minioffice.modules.writer.commands import Status
from minioffice.office_compatibility.document_importer import import_document
from minioffice.office_compatibility.format_detector import DocFormat

TAB_KEYS = ("file", "home", "insert", "draw", "layout", "references", "collaboration", "protection", "view",
            "plugins", "ai")


def _tab(imported=None):
    from minioffice.modules.writer.widget import WriterTab

    return WriterTab(imported)


def _long_text(tab, paragraphs=120):
    tab.editor.setPlainText("\n".join(f"Đoạn văn số {i} " * 10 for i in range(paragraphs)))


def test_eleven_tabs_lazy_and_stable_height(qapp, no_dialogs):
    tab = _tab()
    tab.resize(1400, 900)
    tab.show()
    r = tab.ribbon
    assert tuple(tab.ribbon_index) == TAB_KEYS and r.tabs.count() == 16
    assert not any(r.tabs.isTabVisible(i) for i in (11, 12, 13, 14, 15))   # contextual tabs start hidden
    assert r.tabs.currentIndex() == tab.ribbon_index["home"]
    assert not r.is_built(tab.ribbon_index["insert"]) and not r.is_built(tab.ribbon_index["ai"])  # lazy
    heights = set()
    for i in range(r.tabs.count()):
        r.tabs.setCurrentIndex(i)
        qapp.processEvents()
        assert r.is_built(i)
        assert r.page_at(i).findChildren(QToolButton), r.tabs.tabText(i)
        heights.add(r.stack.height())
    assert len(heights) == 1  # switching tabs never resizes the ribbon
    tab.set_unmodified()
    tab.hide()


def test_ribbon_collapse_from_header_and_view(qapp, no_dialogs):
    tab = _tab()
    tab.header.collapse.click()
    assert tab.ribbon.collapsed
    tab.header.collapse.click()
    assert not tab.ribbon.collapsed
    tab.act_hide_ribbon.trigger()
    assert tab.ribbon.collapsed
    tab.act_hide_ribbon.trigger()
    assert not tab.ribbon.collapsed


def test_header_bar_commands_and_mode(qapp, no_dialogs):
    tab = _tab()
    assert tab.header.name.text()
    tab.editor.insertPlainText("abc")
    tab.commands.trigger("header.undo")
    assert tab.editor.toPlainText() == ""
    tab.commands.trigger("header.redo")
    assert tab.editor.toPlainText() == "abc"
    tab.header.mode.setCurrentIndex(1)  # viewing
    assert tab.editor.isReadOnly() and tab.act_lock.isChecked()
    tab.header.mode.setCurrentIndex(0)
    assert not tab.editor.isReadOnly()
    tab.set_unmodified()


def test_left_sidebar_pages(qapp, no_dialogs):
    tab = _tab()
    tab.editor.setHtml("<h1>Mở đầu</h1><p>xin chào thế giới</p><h2>Phần một</h2><p>xin chào lần nữa</p>"
                       "<table border=1><tr><td>a</td></tr></table>")
    for kind in ("search", "navigation", "headings", "comments", "pages"):
        tab.left_buttons[kind].click()
        assert tab.left_panel.current == kind and not tab.left_panel.isHidden()
        assert tab.left_buttons[kind].isChecked()
    tab.left_buttons["pages"].click()  # second click closes the panel
    assert tab.left_panel.isHidden()
    # search
    tab.show_left("search")
    sp = tab.left_panel.pages["search"]
    sp.edit.setText("xin chào")
    sp.search()
    assert sp.results.count() == 2
    sp.results.itemClicked.emit(sp.results.item(1))
    assert tab.editor.textCursor().selectedText().lower() == "xin chào"
    # navigation tree lists headings and tables
    tab.show_left("navigation")
    tree = tab.left_panel.pages["navigation"].tree
    tops = {tree.topLevelItem(i).text(0) for i in range(tree.topLevelItemCount())}
    assert any("(2)" in t for t in tops) and any("(1)" in t for t in tops), tops
    # moving the caret into a normal paragraph must not restyle it (style gallery sync)
    assert tab.data.qdoc.findBlockByNumber(3).blockFormat().headingLevel() == 0
    # headings is the old navigation pane, kept in sync with View > Navigation
    tab.act_nav.trigger()
    assert tab.act_nav.isChecked()
    assert tab.left_panel.current == "headings" and tab.nav.topLevelItemCount() == 1
    tab.act_nav.trigger()
    assert tab.left_panel.isHidden()
    tab.set_unmodified()


def test_pages_thumbnails(qapp, no_dialogs):
    tab = _tab()
    _long_text(tab)
    tab.show_left("pages")
    lst = tab.left_panel.pages["pages"].list
    assert lst.count() >= 2
    tab.set_unmodified()


def test_right_panels_follow_context(qapp, no_dialogs):
    tab = _tab()
    tab.show()
    for kind in ("text", "paragraph", "table", "image", "shape", "page"):
        tab.panel_buttons[kind].click()
        assert tab.panels.current == kind and not tab.panels.isHidden()
    tab.panel_buttons["page"].click()
    assert tab.panels.isHidden()
    tab.show_panel("paragraph")
    tab.insert_table_size(2, 2)
    assert tab.context_panel_kind() == "table"
    tab._cursor_moved()
    assert tab.panels.current == "table"
    tab.set_unmodified()
    tab.hide()


def test_pages_in_editor_zoom_slider_and_gridlines(qapp, no_dialogs):
    tab = _tab()
    tab.resize(1200, 800)
    tab.show()
    _long_text(tab, 150)
    for _ in range(5):
        qapp.processEvents()
    doc = tab.data.qdoc
    assert doc.pageSize().height() > 0 and doc.pageCount() >= 3  # the editor shows separate pages
    tab.resize(1000, 700)
    for _ in range(5):
        qapp.processEvents()
    assert doc.pageSize().height() > 0  # kept after QTextEdit re-lays the text out
    tab.zoom_slider.setValue(150)
    assert abs(tab.zoom - 1.5) < 0.01
    tab.set_zoom(0.8)
    assert tab.zoom_slider.value() == 80
    tab.act_grid.trigger()
    assert tab.gridlines
    assert not tab.editor.overlay.grab().isNull()
    tab.act_grid.trigger()
    assert not tab.gridlines
    tab.set_web_layout(True)
    for _ in range(3):
        qapp.processEvents()
    assert doc.pageSize().height() < 0  # web layout: no pages
    tab.set_web_layout(False)
    tab.act_draft.trigger()
    assert tab.draft and tab.web_layout
    tab.act_page_view.trigger()
    assert not tab.draft and not tab.web_layout
    tab.set_unmodified()
    tab.hide()


def test_status_bar(qapp, no_dialogs):
    tab = _tab()
    tab.editor.setPlainText("The quick brown fox")
    tab._update_counts()
    assert tab.lang_label.text() == "English (US)"
    tab.editor.setPlainText("Xin chào các bạn")
    tab._update_counts()
    assert "4" in tab.count_btn.text()
    tab.commands.trigger("status.spell")
    assert no_dialogs and no_dialogs[-1][0] == "info"  # not implemented: it says so
    tab.set_unmodified()


def test_every_command_has_a_status_and_not_implemented_ones_explain(qapp, no_dialogs):
    tab = _tab()
    tab.ribbon.build_all()
    report = tab.commands.report()
    statuses = {row[2] for row in report}
    assert {Status.AVAILABLE.label, Status.PROTOTYPE.label, Status.NOT_IMPLEMENTED.label} <= statuses
    tab.editor.setPlainText("nội dung")
    before = tab.data.qdoc.toPlainText()
    tab.set_unmodified()
    ni = tab.commands.by_status(Status.NOT_IMPLEMENTED)
    assert len(ni) >= 10
    for cmd in ni:
        n = len(no_dialogs)
        assert Status.NOT_IMPLEMENTED.label in cmd.action.toolTip()
        cmd.action.trigger()
        assert len(no_dialogs) == n + 1, cmd.text  # explains itself ...
        assert tab.data.qdoc.toPlainText() == before and not tab.is_modified()  # ... and changes nothing
    for cmd in tab.commands.by_status(Status.PROTOTYPE):
        assert Status.PROTOTYPE.label in cmd.action.toolTip()
    # every tab has at least one working command
    tabs_with_work = {row[0] for row in report if row[2] == Status.AVAILABLE.label}
    assert len(tabs_with_work) >= 10


def test_core_properties_and_restrict_editing_roundtrip(qapp, no_dialogs, monkeypatch, tmp_path):
    from minioffice.modules.writer import dialogs as wd

    tab = _tab()
    tab.editor.setPlainText("Báo cáo")
    monkeypatch.setattr(wd.PropertiesDialog, "exec", lambda self: 1)
    monkeypatch.setattr(wd.PropertiesDialog, "values", lambda self: {
        "title": "Báo cáo quý", "author": "Nguyễn An", "subject": "Tài chính", "keywords": "quý, báo cáo",
        "comments": "bản nháp"})
    tab.document_properties()
    tab.ribbon.page_at(tab.ribbon_index["protection"])
    tab.act_restrict.trigger()
    out = tmp_path / "props.docx"
    assert writer_io.save(tab.data, out, DocFormat.DOCX) is not None
    d = docx.Document(str(out))
    assert d.core_properties.title == "Báo cáo quý" and d.core_properties.author == "Nguyễn An"
    prot = d.settings.element.find(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}documentProtection")
    assert prot is not None
    again = _tab(import_document(out))
    assert again.data.session.core["subject"] == "Tài chính" and again.data.session.restrict_editing
    tab.set_unmodified()
    again.set_unmodified()


def _mouse(widget, kind, x, y):
    ev = QMouseEvent(kind, QPointF(x, y), widget.mapToGlobal(QPointF(x, y)), Qt.MouseButton.LeftButton,
                     Qt.MouseButton.LeftButton if kind != QEvent.Type.MouseButtonRelease else Qt.MouseButton.NoButton,
                     Qt.KeyboardModifier.NoModifier)
    QApplication.sendEvent(widget, ev)


def test_draw_ink_insert_and_reedit(qapp, no_dialogs, monkeypatch, tmp_path):
    from minioffice.modules.writer import drawing

    def fake_exec(dlg):
        _mouse(dlg.canvas, QEvent.Type.MouseButtonPress, 20, 20)
        for x in range(30, 200, 20):
            _mouse(dlg.canvas, QEvent.Type.MouseMove, x, x / 2)
        _mouse(dlg.canvas, QEvent.Type.MouseButtonRelease, 200, 100)
        return 1

    monkeypatch.setattr(drawing.InkDialog, "exec", fake_exec)
    tab = _tab()
    tab.ribbon.page_at(tab.ribbon_index["draw"])
    tab.draw_actions["pen"].trigger()
    specs = [s for s in tab.data.session.specs.values() if s.get("kind") == "ink"]
    assert len(specs) == 1 and len(specs[0]["strokes"]) == 1 and len(specs[0]["strokes"][0]["points"]) > 5
    assert tab.draw_actions["select"].isChecked()
    out = tmp_path / "ink.docx"
    assert writer_io.save(tab.data, out, DocFormat.DOCX) is not None
    again = _tab(import_document(out))
    name = next(n for n, s in again.data.session.specs.items() if s.get("kind") == "ink")
    assert again.edit_object(name)  # double-click opens the drawing again
    tab.set_unmodified()
    again.set_unmodified()


def test_rotate_picture(qapp, no_dialogs):
    tab = _tab()
    img = QImage(40, 20, QImage.Format.Format_RGB32)
    img.fill(0xFF0000)
    tab.editor.insertPlainText("\ufffc")
    cur = tab.editor.textCursor()
    cur.setPosition(0)
    cur.setPosition(1, QTextCursor.MoveMode.KeepAnchor)
    tab.insert_qimage_at(cur, img, "a.png", 40, 20)
    cur = tab.editor.textCursor()
    cur.setPosition(0)
    tab.editor.setTextCursor(cur)
    tab.rotate_picture(90)
    cur = QTextCursor(tab.data.qdoc)
    cur.setPosition(1)
    fmt = cur.charFormat().toImageFormat()
    assert (fmt.width(), fmt.height()) == (20, 40)
    res = tab.data.qdoc.resource(QTextDocument.ResourceType.ImageResource, fmt.name())
    assert res.width() == 20 and res.height() == 40
    tab.set_unmodified()


def test_comment_reply_and_delete(qapp, no_dialogs, monkeypatch):
    from minioffice.modules.writer import dialogs as wd

    tab = _tab()
    tab.editor.setPlainText("Một đoạn cần xem lại")
    monkeypatch.setattr(QDialog, "exec", lambda self: 1)
    monkeypatch.setattr(wd.CommentDialog, "value", lambda self: "Kiểm tra")
    c = tab.editor.textCursor()
    c.setPosition(0)
    c.setPosition(3, QTextCursor.MoveMode.KeepAnchor)
    tab.editor.setTextCursor(c)
    tab.add_comment()
    assert tab.left_panel.current == "comments"
    cid = next(iter(tab.data.session.comments))
    c.setPosition(1)
    tab.editor.setTextCursor(c)
    monkeypatch.setattr(wd.CommentDialog, "value", lambda self: "Đã sửa")
    tab.reply_comment()
    assert "Đã sửa" in tab.data.session.comments[cid].text and "Kiểm tra" in tab.data.session.comments[cid].text
    tab.delete_current_comment()
    assert not tab.data.session.comments
    assert tab.data.qdoc.toPlainText() == "Một đoạn cần xem lại"
    tab.set_unmodified()


def test_ai_tools_open_panel_without_sending(qapp, no_dialogs, monkeypatch):
    from minioffice.modules.ai import panel as ai_panel
    from minioffice.ui.main_window import MainWindow

    sent = []
    monkeypatch.setattr(ai_panel.AIPanel, "send", lambda self: sent.append(1))
    w = MainWindow()
    w.new_document("writer")
    tab = w.tabs.currentWidget()
    tab.editor.setPlainText("Nội dung cần tóm tắt")
    tab.ribbon.page_at(tab.ribbon_index["ai"])
    for key in ("summarize", "rewrite", "translate", "explain", "generate"):
        tab.ai_action(key)
        p = w.ai_dock.widget()
        assert p.action.currentData() == key
    assert "Nội dung cần tóm tắt" in w.ai_dock.widget().context.toPlainText()
    assert not sent
    tab.set_unmodified()
    w.close()


def test_file_tab_new_and_recent(qapp, no_dialogs, monkeypatch, tmp_path):
    from minioffice.services import recent_files
    from minioffice.ui.main_window import MainWindow

    w = MainWindow()
    w.new_document("writer")
    tab = w.tabs.currentWidget()
    n = w.tabs.count()
    tab.window_call("new_document", "sheet")
    assert w.tabs.count() == n + 1
    target = tmp_path / "x.docx"
    monkeypatch.setattr(recent_files, "list_recent", lambda **k: [str(target)])
    page = tab.ribbon.page_at(tab.ribbon_index["file"])
    recent = next(b.menu() for b in page.findChildren(QToolButton)
                  if b.defaultAction() and b.defaultAction().property("mo_command") == "Tệp:Gần đây")
    recent.aboutToShow.emit()
    opened = []
    monkeypatch.setattr(w, "open_path", lambda p: opened.append(p))
    assert recent.actions()[0].text() == "x.docx"
    recent.actions()[0].trigger()
    assert opened == [str(target)]
    for i in range(w.tabs.count() - 1, 0, -1):
        if hasattr(w.tabs.widget(i), "set_unmodified"):
            w.tabs.widget(i).set_unmodified()
    w.close()


def test_dark_theme_styles_new_parts(qapp):
    from minioffice.ui.theme import stylesheet

    for name in ("light", "dark"):
        css = stylesheet(name)
        for obj in ("#DocHeader", "#HeaderBrand", "#LeftPanel"):
            assert obj in css


def test_english_labels_for_new_tabs(qapp):
    import subprocess
    import sys
    import os

    code = ("from PySide6.QtWidgets import QApplication;a=QApplication([]);"
            "from minioffice.modules.writer.widget import WriterTab;t=WriterTab();"
            "print('|'.join(t.ribbon.tabs.tabText(i).replace('&&', '&') for i in range(t.ribbon.tabs.count())))")
    env = dict(os.environ, MINIOFFICE_LANG="en", QT_QPA_PLATFORM="offscreen")
    out = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, encoding="utf-8",
                         timeout=120, cwd=str(Path(__file__).resolve().parents[1]), env=env)
    assert out.returncode == 0, out.stderr
    assert out.stdout.strip().splitlines()[-1] == ("File|Home|Insert|Draw|Layout|References|Collaboration|"
                                                   "Protection|View|Plugins|AI Tools|Header & Footer|"
                                                   "Table Design|Table Layout|Shape Format|Picture Format")


@pytest.mark.parametrize("key", TAB_KEYS)
def test_each_tab_builds_in_isolation(qapp, no_dialogs, key):
    tab = _tab()
    page = tab.ribbon.page_at(tab.ribbon_index[key])
    for b in page.findChildren(QToolButton):
        act = b.defaultAction()
        if act is not None:
            assert act.receivers("2triggered(bool)") > 0 or b.menu() is not None, act.text()
    tab.set_unmodified()
