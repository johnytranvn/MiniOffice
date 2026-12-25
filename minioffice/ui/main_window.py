"""MiniHub main window: sidebar, document tabs, menus and status bar."""
from __future__ import annotations

import sys

from pathlib import Path

from PySide6.QtCore import QSize, Qt, QTimer
from PySide6.QtGui import QAction, QCloseEvent, QDragEnterEvent, QDropEvent, QIcon, QKeySequence
from PySide6.QtWidgets import (
    QApplication,
    QDockWidget,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMessageBox,
    QMenu,
    QTabWidget,
    QToolButton,
    QWidget,
)

from minioffice import APP_DISPLAY_NAME, APP_VERSION
from minioffice.core.config import load_config, save_config
from minioffice.core.logger import get_logger
from minioffice.core.paths import resource_dir
from minioffice.modules import MODULES, load_tab_class
from minioffice.ui.dashboard import Dashboard
from minioffice.ui.document_tab import DocumentTab
from minioffice.ui.theme import apply_theme

from minioffice.i18n import tr

log = get_logger("ui.main")

OPEN_FILTER = (tr('Tất cả tài liệu hỗ trợ (*.docx *.doc *.rtf *.txt *.html *.htm *.md *.xlsx *.xlsm *.xls *.ods *.csv *.pptx *.ppt *.odp *.pdf);;Văn bản (*.docx *.doc *.rtf *.txt *.html *.htm *.md);;Bảng tính (*.xlsx *.xlsm *.xls *.ods *.csv);;Trình chiếu (*.pptx *.ppt *.odp);;PDF (*.pdf);;Tất cả (*.*)'))


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle(f"{APP_DISPLAY_NAME} {APP_VERSION}")
        icon = resource_dir() / "icons" / "minioffice.png"
        if icon.exists():
            self.setWindowIcon(QIcon(str(icon)))
        self.resize(1280, 800)
        self.setAcceptDrops(True)
        self._untitled = {k: 0 for k in MODULES}
        self.ai_dock: QDockWidget | None = None
        self.status_module = QLabel()

        self.tabs = QTabWidget()
        self.tabs.setObjectName("DocTabs")
        self.tabs.setDocumentMode(True)
        self.tabs.setTabsClosable(True)
        self.tabs.setMovable(True)
        self.tabs.setIconSize(QSize(16, 16))
        self.tabs.tabCloseRequested.connect(self.close_tab)
        self.tabs.currentChanged.connect(self._tab_changed)
        self.tabs.tabBar().tabMoved.connect(self._keep_home_first)
        self.tabs.tabBar().setDrawBase(False)
        self.dashboard = Dashboard()
        self.dashboard.newRequested.connect(self.new_document)
        self.dashboard.openRequested.connect(lambda p: self.open_path(p) if p else self.open_dialog())
        self.dashboard.templateRequested.connect(self.new_from_template)
        self.dashboard.settingsRequested.connect(self.open_settings)
        self.tabs.addTab(self.dashboard, self.windowIcon(), "MiniOffice")
        self.tabs.setTabToolTip(0, tr('Trang chủ'))
        self.tabs.tabBar().setTabButton(0, self.tabs.tabBar().ButtonPosition.RightSide, None)
        self.setCentralWidget(self.tabs)
        self._build_menus()
        self.tabs.setCornerWidget(self._build_corner(), Qt.Corner.TopRightCorner)
        self.statusBar().addPermanentWidget(self.status_module)
        self.statusBar().showMessage(tr('Sẵn sàng'), 3000)
        self._tab_changed(0)

    # ---------------------------------------------------------------- UI
    def _build_corner(self) -> QWidget:
        """Right end of the tab row: AI assistant, light/dark theme and the main menu."""
        from minioffice.ui.icons import line_icon

        box = QWidget()
        box.setObjectName("TabCorner")
        h = QHBoxLayout(box)
        h.setContentsMargins(4, 0, 6, 0)
        h.setSpacing(2)
        self.ai_btn = QToolButton()
        self.ai_btn.setIcon(line_icon("ai"))
        self.ai_btn.setToolTip(tr('Trợ lý AI') + " (Ctrl+Shift+A)")
        self.ai_btn.setAutoRaise(True)
        self.ai_btn.clicked.connect(self.toggle_ai)
        h.addWidget(self.ai_btn)
        self.theme_btn = QToolButton()
        self.theme_btn.setAutoRaise(True)
        self.theme_btn.clicked.connect(self.toggle_theme)
        h.addWidget(self.theme_btn)
        self._update_theme_button()
        self.menu_btn = QToolButton()
        self.menu_btn.setIcon(line_icon("menu"))
        self.menu_btn.setToolTip(tr('Menu'))
        self.menu_btn.setAutoRaise(True)
        self.menu_btn.setPopupMode(QToolButton.ToolButtonPopupMode.InstantPopup)
        main = QMenu(self.menu_btn)
        for m in self._menus:
            main.addMenu(m)
        self.menu_btn.setMenu(main)
        h.addWidget(self.menu_btn)
        return box

    def _keep_home_first(self, _from: int, _to: int) -> None:
        """The start page always stays the first tab."""
        if getattr(self, "_moving_home", False):
            return
        index = self.tabs.indexOf(self.dashboard)
        if index > 0:
            self._moving_home = True
            try:
                self.tabs.tabBar().moveTab(index, 0)
            finally:
                self._moving_home = False

    def _act(self, menu, text: str, slot, shortcut=None) -> QAction:
        a = QAction(text, self)
        if shortcut is not None:
            a.setShortcut(QKeySequence(shortcut))
        a.triggered.connect(slot)
        menu.addAction(a)
        self.addAction(a)  # shortcuts keep working while the menu bar is hidden
        return a

    def _build_menus(self) -> None:
        mb = self.menuBar()
        mb.setVisible(False)  # the same menus are under the menu button at the right of the tab row
        f = mb.addMenu(tr('&Tệp'))
        new = f.addMenu(tr('Mới'))
        self._act(new, tr('Văn bản (Writer)'), lambda: self.new_document("writer"), QKeySequence.StandardKey.New)
        self._act(new, tr('Bảng tính (Sheet)'), lambda: self.new_document("sheet"), "Ctrl+Shift+N")
        self._act(new, tr('Trình chiếu (Slides)'), lambda: self.new_document("slides"), "Ctrl+Alt+N")
        self._act(new, tr('PDF trống'), lambda: self.new_document("pdf"))
        new.addSeparator()
        self._act(new, tr('Từ mẫu...'), lambda: (self.tabs.setCurrentIndex(0), self.dashboard.show_page("templates")))
        self._act(f, tr('Mở...'), self.open_dialog, QKeySequence.StandardKey.Open)
        f.addSeparator()
        self._act(f, tr('Lưu'), lambda: self._call("save"), QKeySequence.StandardKey.Save)
        self._act(f, tr('Lưu thành...'), lambda: self._call("save_as"), "Ctrl+Shift+S")
        self._act(f, tr('Xuất PDF...'), lambda: self._call("export_pdf"), "Ctrl+Shift+E")
        self._act(f, "In...", lambda: self._call("print_document"), QKeySequence.StandardKey.Print)
        f.addSeparator()
        self._act(f, tr('Đóng tab'), lambda: self.close_tab(self.tabs.currentIndex()), "Ctrl+W")
        self._act(f, tr('Thoát'), self.close, "Ctrl+Q")
        e = mb.addMenu(tr('&Chỉnh sửa'))
        self._act(e, tr('Tìm / Thay thế...'), lambda: self._call("show_find"), QKeySequence.StandardKey.Find)
        v = mb.addMenu(tr('&Xem'))
        self._act(v, tr('Trang chủ'), lambda: self.tabs.setCurrentIndex(0), "Ctrl+Home")
        self._act(v, tr('Đổi giao diện sáng/tối'), self.toggle_theme, "Ctrl+Shift+T")
        self._act(v, tr('Trợ lý AI'), self.toggle_ai, "Ctrl+Shift+A")
        self._act(v, tr('Tab tiếp theo'), lambda: self.tabs.setCurrentIndex((self.tabs.currentIndex() + 1) % self.tabs.count()),
                  "Ctrl+Tab")
        t = mb.addMenu(tr('C&ông cụ'))
        self._act(t, tr('Thông tin tương thích của tài liệu...'), self.show_compatibility)
        self._act(t, tr('Cài đặt...'), self.open_settings, "Ctrl+,")
        h = mb.addMenu(tr('Trợ &giúp'))
        self._act(h, tr('Phím tắt'), self.show_shortcuts, "F1")
        self._act(h, tr('Giới thiệu'), self.show_about)
        self._menus = [f, e, v, t, h]

    # --------------------------------------------------------- helpers
    def current_doc(self) -> DocumentTab | None:
        w = self.tabs.currentWidget()
        return w if isinstance(w, DocumentTab) else None

    def _call(self, method: str) -> None:
        doc = self.current_doc()
        if doc is None:
            if method in ("save", "save_as"):
                self.statusBar().showMessage(tr('Không có tài liệu nào đang mở'), 3000)
            return
        fn = getattr(doc, method, None)
        if callable(fn):
            fn()
        else:
            self.statusBar().showMessage(tr('Chức năng này không áp dụng cho loại tài liệu hiện tại'), 3000)

    def _tab_changed(self, index: int) -> None:
        doc = self.current_doc()
        if doc is None:
            self.status_module.setText("MiniHub")
        else:
            self.status_module.setText(f"{MODULES[doc.module_key][2]} · {doc.source_format.value.upper()}"
                                       if doc.source_format.value != "unknown" else MODULES[doc.module_key][2])
        if self.ai_dock is not None:
            self.ai_dock.widget().set_document(doc)

    def _add_tab(self, tab: DocumentTab) -> None:
        from minioffice.ui.dashboard import Dashboard as _D

        from minioffice.ui.icons import line_icon

        idx = self.tabs.addTab(tab, _D._kind_icon(tab.module_key), tab.display_name())
        close = QToolButton()
        close.setObjectName("TabClose")
        close.setIcon(line_icon("close"))
        close.setIconSize(QSize(12, 12))
        close.setFixedSize(QSize(18, 18))
        close.setAutoRaise(True)
        close.setToolTip(tr('Đóng tab'))
        close.clicked.connect(lambda _=False, t=tab: self.close_tab(self.tabs.indexOf(t)))
        self.tabs.tabBar().setTabButton(idx, self.tabs.tabBar().ButtonPosition.RightSide, close)
        tab.titleChanged.connect(lambda t=tab: self._update_title(t))
        tab.statusMessage.connect(lambda m: self.statusBar().showMessage(m, 5000))
        if tab.path:
            self.tabs.setTabToolTip(idx, str(tab.path))
        self.tabs.setCurrentIndex(idx)

    def _update_title(self, tab: DocumentTab) -> None:
        i = self.tabs.indexOf(tab)
        if i >= 0:
            self.tabs.setTabText(i, tab.display_name())
            if tab.path:
                self.tabs.setTabToolTip(i, str(tab.path))
        if self.tabs.currentWidget() is tab:
            self._tab_changed(i)

    # ------------------------------------------------------ documents
    def new_document(self, key: str) -> None:
        try:
            cls = load_tab_class(key)
        except Exception as exc:  # noqa: BLE001
            log.exception("Cannot load module %s", key)
            QMessageBox.critical(self, "MiniOffice", tr('Không nạp được phân hệ {key}: {exc}', key=key, exc=exc))
            return
        self.add_document(key, cls(None))

    def add_document(self, key: str, tab: DocumentTab) -> None:
        """Show a document that has no file yet."""
        self._untitled[key] += 1
        tab.untitled_index = self._untitled[key]
        self._add_tab(tab)
        tab.titleChanged.emit()

    def new_from_template(self, key: str) -> None:
        from minioffice.services.templates import get_template

        tpl = get_template(key)
        try:
            cls = load_tab_class(tpl.module)
            payload = tpl.build()
        except Exception as exc:  # noqa: BLE001
            log.exception("Cannot build template %s", key)
            QMessageBox.critical(self, "MiniOffice", tr('Không tạo được tài liệu từ mẫu: {exc}', exc=exc))
            return
        self._untitled[tpl.module] += 1
        tab = cls(None, payload=payload)
        tab.untitled_index = self._untitled[tpl.module]
        self._add_tab(tab)
        self.statusBar().showMessage(tr('Đã tạo tài liệu từ mẫu "{name}"', name=tpl.title), 5000)

    def open_dialog(self) -> None:
        paths, _ = QFileDialog.getOpenFileNames(self, tr('Mở tài liệu'), "", OPEN_FILTER)
        for p in paths:
            self.open_path(p)

    def find_open_tab(self, path: Path) -> int:
        for i in range(1, self.tabs.count()):
            w = self.tabs.widget(i)
            if isinstance(w, DocumentTab) and w.path is not None:
                try:
                    if w.path.resolve() == path.resolve():
                        return i
                except OSError:
                    continue
        return -1

    def open_path(self, path_str: str) -> None:
        from minioffice.core.file_manager import human_size
        from minioffice.office_compatibility.document_importer import ImportError_, import_document
        from minioffice.ui.workers import run_task

        path = Path(path_str)
        existing = self.find_open_tab(path)
        if existing >= 0:
            self.tabs.setCurrentIndex(existing)
            return
        if not path.exists():
            if QMessageBox.question(self, "MiniOffice", tr('Không tìm thấy file:\n{path}\n\nXóa khỏi danh sách gần đây?', path=path)) \
                    == QMessageBox.StandardButton.Yes:
                from minioffice.services.recent_files import remove_recent

                remove_recent(str(path))
                self.dashboard.refresh()
            return
        try:
            size = path.stat().st_size
        except OSError:
            size = 0
        if size > load_config().large_file_warning_mb * 1024 * 1024:
            if QMessageBox.question(self, tr('File lớn'), tr('File có dung lượng {v}. Mở có thể mất thời gian và dùng nhiều bộ nhớ. Tiếp tục?', v=human_size(size))) != QMessageBox.StandardButton.Yes:
                return

        def done(imported) -> None:
            from minioffice.services.recent_files import add_recent

            try:
                cls = load_tab_class(imported.module)
                tab = cls(imported)
            except Exception as exc:  # noqa: BLE001
                log.exception("Cannot create tab")
                QMessageBox.critical(self, "MiniOffice", tr('Không hiển thị được tài liệu: {exc}', exc=exc))
                return
            self._add_tab(tab)
            add_recent(path)
            self.dashboard.refresh()
            if imported.notes:
                self.statusBar().showMessage(" ".join(imported.notes), 10000)

        def failed(exc: Exception) -> None:
            msg = str(exc) if isinstance(exc, ImportError_) else f"{type(exc).__name__}: {exc}"
            QMessageBox.warning(self, tr('Không mở được tài liệu'), f"{path.name}\n\n{msg}")

        run_task(self, tr('Đang mở {name}...', name=path.name), lambda progress: import_document(path, progress), done, failed,
                 with_progress=True)

    def close_tab(self, index: int) -> bool:
        if index <= 0:
            return False
        w = self.tabs.widget(index)
        if isinstance(w, DocumentTab):
            self.tabs.setCurrentIndex(index)
            if not w.maybe_close():
                return False
            w.close_resources()
        self.tabs.removeTab(index)
        w.deleteLater()
        return True

    # ----------------------------------------------------------- tools
    def toggle_theme(self) -> None:
        cfg = load_config()
        cfg.theme = "dark" if cfg.theme == "light" else "light"
        save_config(cfg)
        apply_theme(QApplication.instance(), cfg.theme)
        self._update_theme_button()

    def _update_theme_button(self) -> None:
        from minioffice.ui.icons import line_icon

        dark = load_config().theme == "dark"
        self.theme_btn.setIcon(line_icon("sun" if dark else "moon"))
        self.theme_btn.setToolTip(tr('Giao diện sáng') if dark else tr('Giao diện tối'))

    def open_settings(self, tab: str = "") -> None:
        from minioffice.ui.dialogs.settings_dialog import SettingsDialog

        dlg = SettingsDialog(self, tab)
        if dlg.exec():
            apply_theme(QApplication.instance(), load_config().theme)
            self._update_theme_button()
            self.dashboard.refresh()
            if self.ai_dock is not None:
                self.ai_dock.widget().refresh_state()
            if getattr(dlg, "language_changed", False):
                self._offer_restart()

    def _offer_restart(self) -> None:
        """The interface language applies after a restart; offer to do it now."""
        from PySide6.QtCore import QProcess

        answer = QMessageBox.question(
            self, tr("Đổi ngôn ngữ"),
            tr("Ngôn ngữ mới sẽ được áp dụng sau khi khởi động lại MiniOffice. Khởi động lại ngay?\n\n"
               "The new language applies after MiniOffice restarts. Restart now?"))
        if answer != QMessageBox.StandardButton.Yes:
            return
        if not self.close():  # the user cancelled closing a modified document
            return
        if getattr(sys, "frozen", False) or "__compiled__" in globals():
            program, args = sys.executable, sys.argv[1:]
        else:
            import minioffice

            root = str(Path(minioffice.__file__).resolve().parent.parent)
            program = sys.executable
            args = ["-c", f"import sys; sys.path.insert(0, {root!r}); from minioffice.app import main; "
                          "sys.exit(main(sys.argv))"] + sys.argv[1:]
        app = QApplication.instance()
        # Start the new instance only once this one has finished shutting down, so the two
        # never run side by side (database, open files, window focus).
        app.aboutToQuit.connect(lambda: QProcess.startDetached(program, args))
        app.quit()

    def toggle_ai(self) -> None:
        if self.ai_dock is None:
            from minioffice.modules.ai.panel import AIPanel

            panel = AIPanel(self)
            panel.settingsRequested.connect(lambda: self.open_settings("ai"))
            self.ai_dock = QDockWidget(tr('Trợ lý AI'), self)
            self.ai_dock.setObjectName("AIDock")
            self.ai_dock.setWidget(panel)
            self.addDockWidget(Qt.DockWidgetArea.RightDockWidgetArea, self.ai_dock)
            panel.set_document(self.current_doc())
            return
        self.ai_dock.setVisible(not self.ai_dock.isVisible())

    def ai_run(self, action: str) -> None:
        """Open the AI panel ready for *action* on the current document (sending still needs the user)."""
        if self.ai_dock is None or not self.ai_dock.isVisible():
            self.toggle_ai()
        panel = self.ai_dock.widget()
        panel.set_document(self.current_doc())
        panel.refresh_state()
        panel.preset(action)

    def show_templates(self) -> None:
        self.tabs.setCurrentIndex(0)
        self.dashboard.show_page("templates")

    def show_compatibility(self) -> None:
        from minioffice.ui.dialogs.compat_dialog import CompatibilityDialog

        doc = self.current_doc()
        if doc is None:
            QMessageBox.information(self, "MiniOffice", tr('Hãy mở một tài liệu trước.'))
            return
        CompatibilityDialog(doc.report, doc.source_format, self).exec()

    def show_shortcuts(self) -> None:
        QMessageBox.information(self, tr('Phím tắt'), (
            tr('Ctrl+N  Văn bản mới\nCtrl+Shift+N  Bảng tính mới\nCtrl+Alt+N  Trình chiếu mới\nCtrl+O  Mở\nCtrl+S  Lưu\nCtrl+Shift+S  Lưu thành\nCtrl+Shift+E  Xuất PDF\nCtrl+P  In\nCtrl+F  Tìm/Thay thế\nCtrl+W  Đóng tab\nCtrl+Tab  Tab tiếp theo\nCtrl+Shift+T  Đổi giao diện\nCtrl+Shift+A  Trợ lý AI\nCtrl+B/I/U  Đậm/Nghiêng/Gạch chân (Writer)\nF5  Trình chiếu (Slides)')))

    def show_about(self) -> None:
        from minioffice.ui.legal import legal_html
        from minioffice.office_compatibility.conversion_manager import find_libreoffice

        lo = find_libreoffice()
        QMessageBox.about(self, tr('Giới thiệu'), (
            tr('<b>{APP_DISPLAY_NAME} {APP_VERSION}</b><br>Bộ ứng dụng văn phòng cá nhân, ngoại tuyến.<br><br>Python · PySide6 (Qt) · SQLite · python-docx · openpyxl · python-pptx · PyMuPDF · pypdf · pyHanko<br>LibreOffice: {v}<br><br>Không liên kết với Microsoft hay WPS Office. Tương thích Office ở mức đã kiểm thử, không phải 100%.', APP_DISPLAY_NAME=APP_DISPLAY_NAME, APP_VERSION=APP_VERSION, v=lo or 'không có (tùy chọn)') + legal_html()))

    # ---------------------------------------------------------- events
    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent) -> None:
        for url in event.mimeData().urls():
            if url.isLocalFile():
                self.open_path(url.toLocalFile())

    def closeEvent(self, event: QCloseEvent) -> None:
        for i in range(self.tabs.count() - 1, 0, -1):
            w = self.tabs.widget(i)
            if isinstance(w, DocumentTab) and w.is_modified():
                self.tabs.setCurrentIndex(i)
                if not w.maybe_close():
                    event.ignore()
                    return
        for i in range(self.tabs.count() - 1, 0, -1):
            w = self.tabs.widget(i)
            if isinstance(w, DocumentTab):
                w.close_resources()
        self.dashboard.shutdown()
        event.accept()

    def open_initial(self, paths: list[str]) -> None:
        for p in paths:
            QTimer.singleShot(0, lambda p=p: self.open_path(p))
