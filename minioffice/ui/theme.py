"""Light / dark themes (white, navy, light grey, blue accent)."""
from __future__ import annotations

import re
from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import QApplication

from minioffice.core.paths import resource_dir

NAVY = "#1B2A4A"
ACCENT = "#2F6FED"

PALETTES = {
    "light": {
        "bg": "#FFFFFF", "panel": "#F4F6F9", "panel2": "#E9EDF3", "border": "#D5DBE5", "text": "#1F2937",
        "muted": "#6B7280", "sidebar": NAVY, "sidebar_text": "#DCE3F0", "sidebar_hover": "#2A3D66",
        "accent": ACCENT, "accent_text": "#FFFFFF", "input": "#FFFFFF", "selection": "#CFE0FF", "page": "#F0F1F3",
        "chrome": "#E8E9EC", "card": "#FFFFFF", "rail_hover": "#DADCE1",
    },
    "dark": {
        "bg": "#1E2129", "panel": "#252933", "panel2": "#2E3340", "border": "#3A4050", "text": "#E5E7EB",
        "muted": "#9CA3AF", "sidebar": "#141823", "sidebar_text": "#C9D2E3", "sidebar_hover": "#253150",
        "accent": "#4C8DFF", "accent_text": "#FFFFFF", "input": "#2A2F3A", "selection": "#2F4A80", "page": "#171A21",
        "chrome": "#16191F", "card": "#1E2129", "rail_hover": "#323846",
    },
}


def stylesheet(name: str) -> str:
    c = PALETTES.get(name, PALETTES["light"])
    icons = (resource_dir() / "icons").as_posix()
    chevron = f"{icons}/chevron_{'dark' if name == 'dark' else 'light'}.png"
    up = chevron.replace("chevron_", "chevron_up_")
    css = f"""
    QWidget {{ background: {c['bg']}; color: {c['text']}; font-size: 10pt; }}
    QMainWindow, QDialog {{ background: {c['bg']}; }}
    QToolTip {{ background: {c['panel2']}; color: {c['text']}; border: 1px solid {c['border']}; }}
    #Sidebar {{ background: {c['sidebar']}; }}
    #Sidebar QPushButton {{ background: transparent; color: {c['sidebar_text']}; border: none; text-align: left;
        padding: 9px 16px; border-radius: 6px; font-size: 10.5pt; }}
    #Sidebar QPushButton:hover {{ background: {c['sidebar_hover']}; }}
    #Sidebar QPushButton:checked {{ background: {c['accent']}; color: white; }}
    #Sidebar QLabel {{ background: transparent; color: white; }}
    #LogoText {{ font-size: 15pt; font-weight: 700; color: white; background: transparent; }}
    #LogoSub {{ font-size: 8.5pt; color: {c['sidebar_text']}; background: transparent; }}
    #DashTitle {{ font-size: 18pt; font-weight: 600; }}
    #SectionTitle {{ font-size: 12pt; font-weight: 600; margin-top: 8px; }}
    #Muted {{ color: {c['muted']}; }}
    #NewCard {{ background: {c['panel']}; border: 1px solid {c['border']}; border-radius: 10px; padding: 12px;
        text-align: left; font-size: 10.5pt; }}
    #NewCard:hover {{ border: 1px solid {c['accent']}; background: {c['panel2']}; }}
    QPushButton {{ background: {c['panel']}; border: 1px solid {c['border']}; border-radius: 6px; padding: 5px 12px; }}
    QPushButton:hover {{ border-color: {c['accent']}; }}
    QPushButton:default, QPushButton#Primary {{ background: {c['accent']}; color: {c['accent_text']}; border: none; }}
    QPushButton:disabled, QPushButton#Primary:disabled {{ color: {c['muted']}; background: {c['panel2']}; }}
    QToolBar {{ background: {c['panel']}; border: none; border-bottom: 1px solid {c['border']}; spacing: 3px; padding: 3px; }}
    QToolBar QToolButton {{ background: transparent; border: 1px solid transparent; border-radius: 4px; padding: 3px 6px; }}
    QToolBar QToolButton:hover {{ background: {c['panel2']}; border-color: {c['border']}; }}
    QToolBar QToolButton:checked {{ background: {c['selection']}; border-color: {c['accent']}; }}
    #Ribbon, #Ribbon QWidget {{ background: {c['chrome']}; }}
    #Ribbon {{ border: none; }}
    #RibbonTabs::tab {{ background: transparent; border: none; border-bottom: 2px solid transparent; padding: 6px 12px;
        margin: 0; border-radius: 0; color: {c['text']}; }}
    #RibbonTabs::tab:selected {{ color: {c['accent']}; border-bottom: 2px solid {c['accent']}; }}
    #RibbonTabs::tab:hover {{ color: {c['accent']}; }}
    #RibbonBody, #RibbonBody QWidget {{ background: {c['card']}; }}
    #RibbonBody {{ border: 1px solid {c['border']}; border-radius: 8px; margin: 2px 8px 6px 8px; }}
    #RibbonScroll QScrollBar:horizontal {{ height: 6px; background: transparent; }}
    #RibbonScroll QScrollBar::handle:horizontal {{ background: {c['border']}; border-radius: 3px; min-width: 30px; }}
    #RibbonScroll QScrollBar::add-line, #RibbonScroll QScrollBar::sub-line {{ width: 0; }}
    #RibbonGroupTitle {{ color: {c['muted']}; font-size: 8pt; padding-top: 1px; }}
    #RibbonSeparator {{ color: {c['border']}; margin: 4px 2px; }}
    #Ribbon QToolButton {{ background: transparent; border: 1px solid transparent; border-radius: 4px; padding: 2px 4px; }}
    #Ribbon QToolButton:hover {{ background: {c['panel2']}; border-color: {c['border']}; }}
    #Ribbon QToolButton:checked {{ background: {c['selection']}; border-color: {c['accent']}; }}
    #Ribbon QToolButton:disabled {{ color: {c['muted']}; }}
    #NavPane {{ background: {c['panel']}; border-right: 1px solid {c['border']}; }}
    #SideRail, #RulerCorner {{ background: {c['chrome']}; }}
    #SideRailButton {{ border: none; border-radius: 6px; }}
    #SideRailButton:hover {{ background: {c['rail_hover']}; }}
    #SideRailButton:checked {{ background: {c['selection']}; }}
    #SidePanel, #SidePanel QStackedWidget, #SidePanel QStackedWidget > QWidget {{ background: {c['card']}; }}
    #SidePanel {{ border: none; border-left: 1px solid {c['border']}; }}
    #PanelTitle {{ font-weight: 600; font-size: 10.5pt; }}
    #LeftPanel, #LeftPanel QStackedWidget, #LeftPanel QStackedWidget > QWidget {{ background: {c['card']}; }}
    #LeftPanel {{ border: none; border-right: 1px solid {c['border']}; }}
    #DocHeader, #DocHeader QWidget {{ background: {c['panel']}; }}
    #DocHeader {{ border-bottom: 1px solid {c['border']}; }}
    #DocHeader QToolButton {{ border: none; border-radius: 4px; padding: 3px; }}
    #DocHeader QToolButton:hover {{ background: {c['rail_hover']}; }}
    #HeaderBrand {{ font-weight: 600; font-size: 10.5pt; }}
    #HeaderDocName {{ font-weight: 500; }}
    #SheetTabRow, #SheetTabRow QWidget {{ background: {c['chrome']}; }}
    #SheetTabRow {{ border-top: 1px solid {c['border']}; }}
    #SheetTabRow QToolButton {{ border: none; border-radius: 4px; padding: 3px; }}
    #SheetTabRow QToolButton:hover {{ background: {c['rail_hover']}; }}
    #SheetTabs::tab {{ background: transparent; border: none; border-radius: 0; padding: 5px 14px; margin: 0 1px; color: {c['text']}; }}
    #SheetTabs::tab:hover {{ background: {c['rail_hover']}; }}
    #SheetTabs::tab:selected {{ background: {c['card']}; color: {c['accent']}; font-weight: 600; border-bottom: 2px solid {c['accent']}; }}
    #FormulaBar {{ background: {c['card']}; border-top: 1px solid {c['border']}; border-bottom: 1px solid {c['border']}; }}
    #FormulaBar QToolButton {{ border: none; border-radius: 4px; padding: 3px; }}
    #FormulaBar QToolButton:hover {{ background: {c['rail_hover']}; }}
    #FormulaBar QToolButton::menu-indicator {{ image: none; }}
    #FormulaEdit, #NameBox {{ border: 1px solid transparent; }}
    #NameBox, #FormulaEdit:focus, #FormulaEdit:hover {{ border: 1px solid {c['border']}; }}
    #SheetRoot QScrollBar {{ background: {c['chrome']}; border: none; margin: 0; }}
    #SheetRoot QScrollBar:vertical {{ width: 12px; }}
    #SheetRoot QScrollBar:horizontal {{ height: 12px; }}
    #SheetRoot QScrollBar::handle {{ background: {c['border']}; border-radius: 4px; margin: 2px; min-height: 30px; min-width: 30px; }}
    #SheetRoot QScrollBar::handle:hover {{ background: {c['muted']}; }}
    #SheetRoot QScrollBar::add-line, #SheetRoot QScrollBar::sub-line {{ width: 0; height: 0; }}
    #SheetRoot QScrollBar::add-page, #SheetRoot QScrollBar::sub-page {{ background: transparent; }}
    #SheetRoot QToolButton::menu-button {{ border: none; background: transparent; }}
    #SheetRoot QComboBox {{ padding: 2px 4px; }}
    QRadioButton::indicator {{ width: 13px; height: 13px; border: 1px solid {c['muted']}; border-radius: 7px; background: {c['input']}; }}
    QRadioButton::indicator:checked {{ width: 7px; height: 7px; border: 4px solid {c['accent']}; border-radius: 7px; background: #FFFFFF; }}
    QRadioButton::indicator:disabled {{ border-color: {c['border']}; }}
    #SheetRoot QCheckBox::indicator {{ width: 13px; height: 13px; border: 1px solid {c['muted']}; border-radius: 3px; background: {c['input']}; }}
    #SheetRoot QCheckBox::indicator:checked {{ background: {c['accent']}; border-color: {c['accent']}; image: url("{icons}/tick.png"); }}
    #SheetRoot QCheckBox::indicator:disabled {{ border-color: {c['border']}; }}
    #SheetRoot QSlider::groove:horizontal {{ height: 4px; border-radius: 2px; background: {c['border']}; }}
    #SheetRoot QSlider::sub-page:horizontal {{ height: 4px; border-radius: 2px; background: {c['accent']}; }}
    #SheetRoot QSlider::handle:horizontal {{ width: 12px; margin: -5px 0; border-radius: 6px; background: {c['accent']}; }}
    #SheetRoot QSpinBox::up-button, #SheetRoot QSpinBox::down-button, #SheetRoot QDoubleSpinBox::up-button,
    #SheetRoot QDoubleSpinBox::down-button {{ border: none; background: transparent; width: 16px; }}
    #SheetRoot QSpinBox::up-arrow, #SheetRoot QDoubleSpinBox::up-arrow {{ image: url("{up}"); width: 8px; height: 8px; }}
    #SheetRoot QSpinBox::down-arrow, #SheetRoot QDoubleSpinBox::down-arrow {{ image: url("{chevron}"); width: 8px; height: 8px; }}
    #SheetRoot QComboBox::drop-down {{ border: none; width: 16px; }}
    #SheetRoot QComboBox::down-arrow {{ image: url("{chevron}"); width: 10px; height: 10px; }}
    #SheetGrid {{ border: none; border-radius: 0; }}
    #PropertySection {{ color: {c['muted']}; font-size: 9pt; font-weight: 600; margin-top: 6px; }}
    #WriterStatus, #WriterStatus QWidget {{ background: {c['chrome']}; }}
    #WriterStatus QToolButton {{ border: none; border-radius: 4px; padding: 2px 4px; }}
    #WriterStatus QToolButton:hover {{ background: {c['rail_hover']}; }}
    #WriterStatus QToolButton:checked {{ background: {c['selection']}; }}
    #WriterStatus QToolButton::menu-indicator {{ image: none; }}
    #StyleGallery {{ border: 1px solid {c['border']}; border-radius: 4px; }}
    #StyleItem {{ border: 1px solid transparent; border-radius: 0; background: {c['card']}; }}
    #StyleItem:hover {{ background: {c['panel2']}; }}
    #StyleItem:checked {{ border: 2px solid {c['accent']}; background: {c['card']}; }}
    QTabWidget::pane {{ border: none; }}
    QTabBar::tab {{ background: {c['panel']}; color: {c['text']}; padding: 6px 14px; border: 1px solid {c['border']};
        border-bottom: none; border-top-left-radius: 6px; border-top-right-radius: 6px; margin-right: 2px; }}
    QTabBar::tab:selected {{ background: {c['bg']}; border-top: 2px solid {c['accent']}; }}
    #DocTabs > QTabBar {{ background: {c['chrome']}; }}
    #DocTabs > QTabBar::tab {{ background: transparent; border: none; border-radius: 6px; padding: 5px 10px;
        margin: 4px 2px 4px 4px; min-width: 60px; max-width: 220px; color: {c['text']}; }}
    #DocTabs > QTabBar::tab:hover {{ background: {c['rail_hover']}; }}
    #DocTabs > QTabBar::tab:selected {{ background: {c['card']}; border: none; }}
    #DocTabs > QTabBar::tab:first {{ font-weight: 600; }}
    #TabClose {{ border: none; border-radius: 4px; background: transparent; }}
    #TabClose:hover {{ background: {c['rail_hover']}; }}
    #TabCorner, #TabCorner QToolButton {{ background: {c['chrome']}; }}
    #TabCorner QToolButton {{ border: none; border-radius: 6px; padding: 4px; }}
    #TabCorner QToolButton:hover {{ background: {c['rail_hover']}; }}
    #TabCorner QToolButton::menu-indicator {{ image: none; }}
    #StartPage, #StartRail {{ background: {c['chrome']}; }}
    #StartPages {{ background: {c['card']}; border-top-left-radius: 10px; }}
    #StartContent {{ background: {c['card']}; }}
    #StartPages QScrollArea {{ background: {c['card']}; }}
    #RailButton {{ background: transparent; border: none; border-radius: 8px; padding: 4px; font-size: 8pt;
        color: {c['text']}; }}
    #RailButton:hover {{ background: {c['rail_hover']}; }}
    #RailButton:checked {{ background: {c['rail_hover']}; font-weight: 600; }}
    #StartTitle {{ font-size: 17pt; font-weight: 600; margin-bottom: 6px; }}
    #DropZone {{ border: 1.5px dashed {c['accent']}; border-radius: 10px; }}
    #DropZone[dragging="true"] {{ background: {c['selection']}; }}
    #DropTitle {{ font-size: 12pt; font-weight: 600; }}
    #LinkButton {{ background: transparent; border: none; color: {c['accent']}; padding: 2px 4px; }}
    #LinkButton:hover {{ text-decoration: underline; }}
    #RecentList {{ border: none; }}
    QLineEdit, QTextEdit, QPlainTextEdit, QSpinBox, QDoubleSpinBox, QComboBox, QFontComboBox, QListWidget, QTreeWidget,
    QTableView, QTableWidget {{ background: {c['input']}; border: 1px solid {c['border']}; border-radius: 4px;
        selection-background-color: {c['selection']}; selection-color: {c['text']}; }}
    QHeaderView::section {{ background: {c['panel']}; color: {c['text']}; border: none; border-right: 1px solid {c['border']};
        border-bottom: 1px solid {c['border']}; padding: 2px 4px; }}
    QTableView {{ gridline-color: {c['border']}; }}
    QStatusBar {{ background: {c['panel']}; border-top: 1px solid {c['border']}; }}
    QMenu {{ background: {c['panel']}; border: 1px solid {c['border']}; }}
    QMenu::item:selected {{ background: {c['selection']}; }}
    QMenuBar {{ background: {c['panel']}; }}
    QMenuBar::item:selected {{ background: {c['selection']}; }}
    #PdfFindBar {{ background: {c['panel']}; border-bottom: 1px solid {c['border']}; }}
    #PageArea {{ background: {c['page']}; }}
    QScrollArea {{ border: none; }}
    QSplitter::handle {{ background: {c['border']}; }}
    QProgressBar {{ border: 1px solid {c['border']}; border-radius: 4px; text-align: center; }}
    QProgressBar::chunk {{ background: {c['accent']}; }}
    """
    # MiniPresentation and MiniPDF use the same controls as MiniSpreadsheet
    shared = re.findall(r"^\s*#SheetRoot[^{}]*\{[^{}]*\}", css, re.M)
    return css + "\n".join(r.replace("#SheetRoot", root) for root in ("#SlidesRoot", "#PdfRoot") for r in shared)


def apply_theme(app: QApplication, name: str) -> None:
    c = PALETTES.get(name, PALETTES["light"])
    pal = QPalette()
    pal.setColor(QPalette.ColorRole.Window, QColor(c["bg"]))
    pal.setColor(QPalette.ColorRole.WindowText, QColor(c["text"]))
    pal.setColor(QPalette.ColorRole.Base, QColor(c["input"]))
    pal.setColor(QPalette.ColorRole.AlternateBase, QColor(c["panel"]))
    pal.setColor(QPalette.ColorRole.Text, QColor(c["text"]))
    pal.setColor(QPalette.ColorRole.Button, QColor(c["panel"]))
    pal.setColor(QPalette.ColorRole.ButtonText, QColor(c["text"]))
    pal.setColor(QPalette.ColorRole.Highlight, QColor(c["accent"]))
    pal.setColor(QPalette.ColorRole.HighlightedText, QColor("#FFFFFF"))
    pal.setColor(QPalette.ColorRole.PlaceholderText, QColor(c["muted"]))
    pal.setColor(QPalette.ColorRole.Link, QColor(c["accent"]))
    app.setProperty("mo_theme", name)  # first: widgets read it when the new style reaches them
    app.setPalette(pal)
    app.setStyleSheet(stylesheet(name))


def current_theme(app: QApplication | None = None) -> str:
    app = app or QApplication.instance()
    return (app.property("mo_theme") if app else None) or "light"
