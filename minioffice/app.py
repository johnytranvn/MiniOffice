"""Application bootstrap."""
from __future__ import annotations

import os
import sys
import time

_T0 = time.perf_counter()


def _safe_console() -> None:
    """Console output must never crash the app (cp1252 consoles, or no console in the windowed exe)."""
    for stream in (sys.stdout, sys.stderr):
        if stream is None:
            continue
        try:
            stream.reconfigure(errors="replace")
        except (AttributeError, ValueError):
            pass


def main(argv: list[str] | None = None) -> int:
    argv = list(sys.argv if argv is None else argv)
    _safe_console()
    if sys.platform == "win32":
        try:  # taskbar icon grouping
            import ctypes

            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("MiniOffice.Personal.1")  # type: ignore[attr-defined]
        except Exception:  # noqa: BLE001
            pass
    from PySide6.QtCore import QLocale, Qt, QTimer
    from PySide6.QtWidgets import QApplication

    from minioffice import APP_DISPLAY_NAME, APP_NAME, APP_VERSION
    from minioffice.core.config import load_config
    from minioffice.core.logger import get_logger, setup_logging

    setup_logging()
    log = get_logger("app")
    QApplication.setHighDpiScaleFactorRoundingPolicy(Qt.HighDpiScaleFactorRoundingPolicy.PassThrough)
    app = QApplication(argv)
    app.setApplicationName(APP_NAME)
    app.setApplicationDisplayName(APP_DISPLAY_NAME)
    app.setApplicationVersion(APP_VERSION)
    app.setOrganizationName(APP_NAME)
    QLocale.setDefault(QLocale(QLocale.Language.Vietnamese, QLocale.Country.Vietnam))
    if sys.platform == "win32":
        app.setStyle("Fusion")

    from minioffice.ui.main_window import MainWindow
    from minioffice.ui.theme import apply_theme

    apply_theme(app, load_config().theme)
    win = MainWindow()
    win.show()
    # Bring the window to the front: after a restart (e.g. a language change) Windows may
    # otherwise leave it behind other windows without keyboard focus.
    win.raise_()
    win.activateWindow()
    files = [a for a in argv[1:] if not a.startswith("-")]
    if files:
        win.open_initial(files)

    bench = os.environ.get("MINIOFFICE_BENCH", "")

    def print_rss() -> None:
        try:
            import psutil  # optional, benchmark only

            print(f"RSS_MB={psutil.Process().memory_info().rss / 1048576:.1f}", flush=True)
        except ImportError:
            print("RSS_MB=unavailable (psutil not installed)", flush=True)

    def report_startup() -> None:
        ms = (time.perf_counter() - _T0) * 1000
        log.info("Startup time: %.0f ms", ms)
        if bench:
            print(f"STARTUP_MS={ms:.0f}", flush=True)
            if bench == "exit":
                print_rss()
                app.quit()
            elif bench == "open":  # wait until every file given on the command line is open
                t_open = time.perf_counter()

                def poll() -> None:
                    from minioffice.ui.document_tab import DocumentTab

                    opened = [w for i in range(win.tabs.count()) if isinstance(w := win.tabs.widget(i), DocumentTab)]
                    if len(opened) >= len(files) or time.perf_counter() - t_open > 120:
                        print(f"OPENED={len(opened)}/{len(files)} in {(time.perf_counter() - t_open) * 1000:.0f} ms", flush=True)
                        print_rss()
                        app.quit()
                    else:
                        QTimer.singleShot(100, poll)

                poll()

    QTimer.singleShot(0, report_startup)
    return app.exec()
