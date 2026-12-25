# MiniOffice Personal 1.12.1

> **Experimental, educational, non-commercial project.** The software is provided as is, without warranty; you use it at your own risk, and
> the authors are not liable for any damages arising from it, including data loss. Read [DISCLAIMER.txt](DISCLAIMER.txt).
> Open source under the [GNU AGPLv3](LICENSE).

![MiniOffice start page with cards for a new document, spreadsheet, presentation and PDF](docs/images/minioffice-home.png)

A personal office suite that runs offline on 64-bit Windows 10/11.
Written in Python 3.11 + PySide6 (Qt) + SQLite. Bilingual interface: **Tiếng Việt (Vietnamese) / English**. Inspired by the compactness of
small office suites, but with its own interface, name and icons (it does not use the trademarks, logos or
assets of WPS, ONLYOFFICE or Microsoft).

Since version 1.2, the interface follows a "document tabs on top" style: the start page has a navigation bar on the left
(Home, Open, Templates, Settings, About), **Create new** cards and a drop zone for files; MiniWriter has a compact
toolbar, a style gallery, rulers, settings panels on both sides and a status bar with zoom.

Since version 1.4, MiniWriter has been rebuilt with a layout in the style of ONLYOFFICE Document Editor (only the interface is recreated, with Python + PySide6;
no ONLYOFFICE server, source code, logo or assets are used): a MiniOffice title bar, a lazily built ribbon with **11 tabs** (File, Home, Insert,
Draw, Layout, References, Collaboration, Protection, View, Plugins, AI Tools), a left sidebar with 5 panels, a context-sensitive properties
panel on the right, real paginated pages and a status bar with a zoom slider. Every command goes through `CommandManager` and has a clear
status, **Available / Prototype / Not started** — see [docs/WRITER_COMMANDS.md](docs/WRITER_COMMANDS.md) (the documents in `docs/` are mostly in Vietnamese).

Since version 1.10, the spreadsheet part is **MiniSpreadsheet**: a new Qt Widgets interface organized like ONLYOFFICE Spreadsheet Editor
(no ONLYOFFICE server, engine, source code, logo or assets are used): a title bar, a ribbon with **11 tabs** (File, Home, Insert, Layout,
Formula, Data, Collaboration, Protection, View, Plugins, AI Tools), a name box and formula bar, a left sidebar with 6 panels, an object-dependent
properties panel on the right, sheet tabs and a status bar. Status of each command: [docs/SPREADSHEET_COMMANDS.md](docs/SPREADSHEET_COMMANDS.md).

Since 1.11.0, **MiniSlides is MiniPresentation**: a ribbon with 13 tabs (File, Home, Insert, Draw, Design, Transitions, Animations, Slide Show, Collaboration,
Protection, View, Plugins, AI Tools). Status of each command: [docs/PRESENTATION_COMMANDS.md](docs/PRESENTATION_COMMANDS.md).

Since 1.12.0, **MiniPDF is a full PDF editor**: a ribbon with 13 tabs (File, Home, Create PDF, Edit, Convert, Page Layout, Comments, Forms,
Protect, Share, View, Plugins, AI Tools). Architecture, libraries, integration, test results and limitations: [docs/MINIPDF.md](docs/MINIPDF.md);
status of each command: [docs/PDF_COMMANDS.md](docs/PDF_COMMANDS.md).

| Module | What it can do |
|---|---|
| **MiniHub** | Start page: create-new cards (Document, Spreadsheet, Presentation, PDF), drop zone, recent documents (pin, remove, search), Open page (filter, search in a folder), 8 built-in templates (Vietnamese official letter, business letter, report, meeting minutes, CV, monthly budget, to-do list, presentation), About; document tabs on top, ☰ menu, light/dark theme |
| **MiniWriter** | DOCX, TXT, HTML (DOC, RTF via LibreOffice). Title bar (Save, Undo, Redo, Find, Print, document name, Editing/Viewing mode), lazily built 11-tab ribbon (plus the contextual Header & Footer tab while editing a header/footer), floating text boxes, text art and pictures that can be dragged/resized/rotated, cropping pictures right on the page, table column markers on the ruler, style gallery, horizontal ruler (drag page margins and paragraph indents) and vertical ruler, left sidebar (search, navigation, headings, comments, page thumbnails) and right panel (text, paragraph, table, picture, shape, page — switches with the cursor), paginated pages with gaps, gridlines, status bar (page, word count, language, view mode, 50–300% zoom slider). Freehand drawing (pen, pencil, highlighter, eraser, line, rectangle, circle, arrow — can be redrawn), document properties and a read-only flag saved to DOCX, picture rotate/flip, paragraph indents/spacing right on the ribbon, table tools (draw/erase tables, convert text ↔ table, insert spreadsheet, full context menu, split cells, vertical alignment, advanced settings), AI Tools (summarize, rewrite, translate, explain, generate text — sent only when you click): font, size, color, highlight, superscript/subscript, change case, format painter, lists, line spacing, paragraph shading, paragraph sorting, heading styles, tables, pictures, links, symbols, date and time, horizontal lines, figure/table captions, shapes, SmartArt, charts, text art (editable again), comments saved to DOCX, Word equations (OMML), fields (PAGE, DATE…), content controls (check box, list, date, text), text boxes, text from file, page size/margins/orientation/color, headers/footers, page numbers, automatic table of contents, word count, document comparison, lock editing, read mode, web layout, navigation pane, eye care, text clean-up tools, find/replace, printing, PDF export |
| **MiniSpreadsheet** | XLSX, XLSM, CSV (XLS, ODS via LibreOffice). 11-tab ribbon, 174 functions that can be calculated, named ranges, tables, filter and advanced filter, multi-column sort, conditional formatting, data validation, subtotal, consolidate, goal seek, scenarios, static pivot tables, 12 chart types, pictures, shapes, text boxes, equations, comments, protection, freeze and split panes, print preview, page breaks, PDF export, comparison of two spreadsheets, undo that also covers structural operations |
| **MiniPresentation** | PPTX (PPT, ODP via LibreOffice). 13-tab ribbon and 4 object-dependent tabs, text editing right on the slide, 142 shapes, tables, 15 chart types, SmartArt, text art, equations, freehand drawing, embedded video and audio, 12 themes, 10 slide transitions, 11 animations (entrance, emphasis, exit, motion path) saved in the proper PowerPoint format, sections, hidden slides, notes pages, slide show with Presenter View, rehearsal, custom slide shows, comments, comparison, object locking, password for editing, export to PDF/images/handouts |
| **MiniPDF** | View, search, copy text; edit original text and images, add text, images, links; insert, delete, rotate, crop, reorder, merge, split pages; page numbers, headers/footers, watermarks, backgrounds; highlights, notes, shapes, stamps; create and fill in forms; AES-256 passwords and permissions; permanent removal of sensitive content; digital signing with .p12/.pfx and signature verification; conversion to/from Word, Excel, PowerPoint, images, text, HTML; OCR when Tesseract is available; compression; undo for every change |
| **MiniAI** | Optional, **off by default**. OpenAI-compatible endpoint (OpenAI, LM Studio, Ollama…). Summarize, rewrite, explain, help with Excel formulas, analyze spreadsheets, generate slide content. Sends only when you click, and always asks for confirmation, showing the number of characters and the receiving server |

## 1. Running from source

Requires 64-bit Python 3.11 or later (tested with 3.11 and 3.13; 3.10 is not supported).

```bat
cd MiniOffice
py -3.11 -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

Open a file right at startup: `python app.py "D:\Documents\report.docx"`.

On Linux/macOS, replace `.venv\Scripts\activate` with `source .venv/bin/activate`.

### LibreOffice (optional)

Not required. If [LibreOffice](https://www.libreoffice.org/download/) is installed, MiniOffice finds it automatically
(registry, Program Files, PATH), or you can set the path to `soffice.exe` in **Settings → LibreOffice**.
It adds: opening/saving DOC, RTF, PPT, ODS; importing XLS with formatting kept; PDF export for spreadsheets and high-quality
PDF export for slides. LibreOffice runs hidden, with its own temporary profile and no network access.

## 1b. Language

**Settings → General → Ngôn ngữ / Language** lets you choose Tiếng Việt (Vietnamese) or English; MiniOffice asks to restart to apply the change.
You can force the language at launch with the environment variable `MINIOFFICE_LANG=en` (or `vi`).
The original strings are written in Vietnamese in the source code and go through the `tr()` function; the English translation is in
`minioffice/i18n/en.py`. `python tools/i18n_keys.py` lists untranslated strings, and `tests/test_i18n.py`
fails if any string is untranslated or has mismatched `{...}` fields.

## 2. Automated tests

```bat
pip install -r requirements-dev.txt
python tests\data\generate_test_data.py   :: regenerate the data set (already included in tests\data)
python -m pytest
```

503 tests: open → read → edit → save as a new file → reopen → compare → check for data loss for
DOCX (simple, tables, pictures, complex with header/footer, footnotes, hyperlinks), multi-sheet XLSX,
XLSX with formulas + charts + pictures, XLSM with VBA, multi-slide PPTX, PPTX with pictures, multi-page PDF,
DOC/RTF/XLS/PPT (when LibreOffice is available), CSV, TXT, corrupt/empty/disguised files, large files
(50,000-row XLSX, 3,000-paragraph DOCX, 300-page PDF), plus the interface (main window, tabs),
clicking **every button and every menu item** of the MiniWriter ribbon, starting the application in both languages, simulating a switch to English in Settings and then typing
in Writer/Sheet/Slides, opening and saving each template, zoom, rulers and the settings panels; for the 1.4 interface: switching through all 11 tabs (lazy building,
constant height), collapsing the ribbon, opening/closing each left/right panel, repagination on resize, the zoom slider, gridlines,
every "Not started" command showing an explanation and leaving the document unchanged, document properties and the read-only flag saved to and reopened from DOCX, freehand drawings inserted and
reopened, picture rotation, replying to/deleting comments, AI Tools never sending on their own, English labels of the 11 tabs; the 1.5 table tools: clearing the Heading style,
converting text ↔ table, inserting a spreadsheet, drawing/erasing tables, selecting/inserting/deleting/merging/splitting cells, vertical alignment, advanced settings saved to and reopened from DOCX, table captions;
the 1.6 object insertion: drawing all 142 shapes, 37 SmartArt layouts and 15 chart types (including unusual data), the shape library and "Recently used", the SmartArt/chart menus,
importing figures from CSV, pictures in SmartArt saved to/reopened from DOCX, the picture context menu (rotate, crop, crop to ratio/oval, actual size,
replace picture, save as picture, align, caption), picture alternative text and links saved to/reopened from DOCX; the 1.7 page features: editing headers/footers right
on the page and the contextual tab, different first page/different odd and even pages saved to/reopened from DOCX, floating text boxes (type, drag, resize, rotate, delete, undo), floating
text art, layer order/copy/paste, picture in line with text ↔ floating object, picture resize handles, cropping pictures on the page, Fill/Fit, floating objects
saved to/reopened from DOCX and present in the PDF, table column markers on the ruler, table move/resize handles.
For MiniSpreadsheet 1.10 (`tests/test_spreadsheet_ui.py`, `tests/test_spreadsheet_features.py`): real mouse and keyboard input on the 11 tabs, range selection,
cell editing, the formula bar, sheet tabs, the context menu, column dragging, light/dark switching; 222 formulas whose results are checked against LibreOffice.
For MiniPDF 1.12 (`tests/test_pdf_ui.py`, `tests/test_pdf_features.py`): each command group through the real interface, saving and reopening to check, pages rotated 0/90/180/270.
`pytest -m "not slow"` skips the large-file tests.

## 3. Building the EXE and the installer (on Windows)

Requires **64-bit Python 3.11** (3.12 and 3.13 also work). **Python 3.10 does not work**: pymupdf 2.2,
pillow 13 and platformdirs 4.15 have no builds for 3.10, so `pip install` stops midway and the build
lacks PySide6 (error "No module named 'PySide6'").

The simplest way is to open a **normal** PowerShell window (not "Run as administrator"):

```bat
cd C:\path\to\MiniOffice
build\build_windows.bat --installer      :: -> dist\MiniOffice-Setup.exe
```

The `.bat` file finds Python 3.11/3.12/3.13 through the `py` command, creates a separate `.venv` environment, installs all the libraries
into it and then builds, so it does not touch any other Python on the machine. The manual equivalent is:

```bat
py -3.11 -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements-dev.txt
.venv\Scripts\python.exe build\build_exe.py --installer
```

`build_exe.py` first checks the Python version and each library; if anything is missing, it stops immediately and prints the exact command
to run. Other options: `--backend nuitka` (requires a C compiler), `--clean`, `--no-smoke`.
PowerShell may show PyInstaller log lines in red ("NativeCommandError"): that is only log output on stderr,
not an error.

- Inno Setup 6: https://jrsoftware.org/isdl.php (script: `installer\MiniOffice.iss`).
- The build script test-runs the build once (starts it, then exits) and reports its size.
- The installer: installs for the current user (no admin rights needed; installing for everyone can be selected),
  Start Menu shortcut, Desktop shortcut (optional), uninstaller, no Python needed, no
  internet needed. Uninstalling keeps the user data in `%LOCALAPPDATA%\MiniOffice`.
- If LibreOffice is not present, the last page of the installer explains what it adds and where to download it (it does not open the web by itself).

## 4. Data and security

Data folder: `%LOCALAPPDATA%\MiniOffice\MiniOffice\` (change it with the environment variable `MINIOFFICE_HOME`).

| File | Contents |
|---|---|
| `config.json` | Settings (does not contain the API key) |
| `secrets.bin` | API key, encrypted with Windows DPAPI (only your Windows account can decrypt it) |
| `minioffice.db` | SQLite: document history, list of backups |
| `backups\` | Automatic backups made before a document is overwritten (10 backups per document are kept by default) |
| `logs\` | Logs; the API key and the Authorization header are masked |

- No document data is sent out. The software has no telemetry and does not check for updates.
  The only network connection is MiniAI, and only when you turn it on, click send and confirm.
- Macros are never executed. XLSM files keep `vbaProject.bin` intact when saved again as XLSM.
- No plugins are downloaded and no URLs are opened automatically: every link asks first.
- Safe file writing: data is written to a temporary file in the same folder, which then atomically replaces the target; the old file is backed up first.
- Untrusted files: the format is checked by content (the extension is not trusted), zip-bomb protection,
  size limits, device paths (`\\.\`, `CON`, `NUL`…) are refused, clear error messages for corrupt files.

## 5. Compatibility limitations (honestly)

MiniOffice is **not** 100% compatible with Microsoft Office. Every time you open or save, it tells you
which parts can be edited, which parts are kept but cannot be edited, and which parts are converted or
lost (menu **Tools → Document compatibility information**). Before saving to a format that loses data, it warns you.

- **Writer — 1.4 interface**: the *Not started* commands (Track changes/Accept/Reject, text wrapping around shapes
  (square/tight/through/top and bottom — floating objects can only be placed In front of text or Behind text), merge shapes, edit points, new footnotes/endnotes, citations, bibliography, cross-references, index, setting a password, viewing multiple
  pages side by side, spell checking, enabling/disabling and configuring plugins) have buttons on the ribbon but only show an explanation. Drawing takes place in a drawing
  panel and is then inserted as a picture (drawing directly on the page is not available yet). The minimize/maximize/close buttons belong to the Windows window frame.
- **Writer — 1.7 floating objects**: text boxes are saved as real Word text boxes (font, size, bold/italic/underline, color, alignment for each run of text); text art,
  shapes, SmartArt and charts are saved as floating pictures (only MiniOffice can edit their content again). A cropped picture is saved as a new picture: after closing and reopening
  the file, the cropped part cannot be recovered. Word text boxes/floating shapes not created by MiniOffice are still placeholders (kept intact when saving).
- **Writer — 1.8 tables & text boxes**:
  - The minimum row height is displayed as extra space below the text. The DOCX file receives the real row height.
  - Formulas in tables are static results, not self-updating fields.
  - MiniOffice table styles are written as direct shading, borders and text formatting, not as Word table styles. The style name is not
    remembered after the file is reopened.
  - Not started: vertical text direction in cells, text wrapping around shapes, linked text boxes, object grouping.
  - Text outline and text shadow in text boxes are displayed only by MiniOffice; Word shows plain text.
- **Writer — 1.9 columns, line numbers, hyphenation, picture formatting**:
  - Text in columns is displayed with a borderless table (text flows and balances itself between the cells, one row per page). It is saved to DOCX as
    a continuous section with `w:cols`, as in Word; column sections created by Word are read back as columns. Columns with manual Word column breaks are
    rebalanced MiniOffice's way. Tables/floating objects inside a column area are not supported yet (columns accept only paragraphs).
  - Hyphenation uses the Pyphen dictionaries (included in the installed version). Break positions may differ slightly from Word. Automatic hyphens are not written into the text of
    the file; the file only receives the `w:autoHyphenation` flag so that Word hyphenates by itself. Vietnamese is not hyphenated.
  - Picture effects are "baked" into the picture when saving (Word shows the picture correctly, but they are not Word picture effects, so they cannot be
    adjusted in Word). Reset Picture restores the original picture within the session; after the file is reopened, the formatted picture is the new original.
  - Not started: Picture Layout (picture → SmartArt). The Picture Styles gallery was removed in 1.9.1.
- **Writer (DOCX)**: headers/footers with pictures/tables, styles, numbering, sections, footnotes, fields, SmartArt,
  charts, equations, text boxes, comments… are kept intact when saving back to DOCX, but cannot be edited in
  MiniWriter (they are displayed as placeholders). Tracked changes are kept as they are and cannot be reviewed.
  Saving as TXT/HTML loses formatting (with a warning). DOC/RTF require LibreOffice.
- **MiniSpreadsheet**: formulas are always kept (never replaced by values). Functions that cannot be calculated yet are still kept and show the value
  saved by Excel; `Table1[Column]` references, dynamic array formulas and range intersection with a space are not calculated yet. Shapes, text boxes and equations inserted by MiniSpreadsheet
  are saved as pictures (only MiniOffice can edit their content again). Shapes/text boxes drawn in Excel, sparklines and slicers may be lost when saving
  (with a warning when opening). Excel PivotTables are kept intact but cannot be edited; MiniSpreadsheet's "Pivot table" is a static table.
  *Prototype* commands (orange dot on the icon) and *Not started* commands (dimmed icon, gray circle) all state their limits when you hover over
  or click them. Spreadsheets with more than 300,000 cells: structural operations (inserting/deleting rows and columns, sorting) cannot be undone. XLS without LibreOffice:
  only values are read (error cells are left blank); ODS and saving XLS require LibreOffice. XLSM: macros never run; saving as XLSX drops the macros (with a warning).
- **Slides**: the display in MiniOffice is approximate (MiniOffice draws it itself); the saved file keeps
  slide masters, themes, animations, transitions, charts, SmartArt and media intact. Charts/SmartArt/media appear
  as placeholders on the canvas. PDF export is most accurate with LibreOffice. PPT requires LibreOffice.
- **PDF**: text is edited by line or paragraph, and the other lines do not reflow; conversion to Word/Excel/PowerPoint cannot keep every layout;
  certificates on USB tokens cannot be used yet. Full list: [docs/MINIPDF.md](docs/MINIPDF.md), section 7.
- **AI**: quality depends on the model you choose; you bear the API costs yourself.

## 6. Source code structure

```
MiniOffice/
  app.py                    entry point
  minioffice/
    app.py                  QApplication setup
    core/                   paths, config, logger, database (SQLite), file_manager (safe saving)
    services/               backup, recent files, file search
    office_compatibility/   format_detector, document_importer, document_exporter,
                            conversion_manager (LibreOffice), compatibility_checker, loss_warning
    modules/                writer, sheet, slides, pdf, ai (lazily loaded when needed)
      writer/
        widget.py           WriterTab: the editing controller (Editor Controller)
        commands/           Command, Status, CommandManager (button → command → controller → document model)
        ribbon/             one RibbonTab class per tab (file_tab.py … ai_tab.py) + ribbon_bar.py
        header/             MiniOffice title bar
        sidebar/            left sidebar (search, navigation, headings, comments, pages)
        chrome.py           right properties panel, rulers, style gallery
        drawing.py          freehand drawing panel (Draw tab)
        docx_reader/writer  DOCX reading/writing (python-docx + lxml)
      sheet/                (MiniSpreadsheet)
        widget.py           SheetTab: assembles the interface parts and connects them to the controllers
        model.py            QAbstractTableModel on top of openpyxl; history.py: undo
        commands/           command catalog (catalog.py) and SheetCommands
        controllers/        one controller per group of tasks (cells, formatting, formulas, data, insert, print page, protection...)
        ribbon/             one module per tab (file_tab.py … ai_tab.py), menus.py, ribbon_bar.py
        header/ formula_bar/ sidebar/ statusbar/   interface areas
        workspace/          grid (QTableView + delegate), row/column headers, sheet tabs, context menu, floating object layer
        dialogs/            dialogs; resources/icons.py: self-drawn icons
        formula.py, functions.py, numfmt.py, condfmt.py, filters.py, printing.py   calculation, formatting, filter and print engines
      pdf/                  (MiniPDF)
        widget.py           PdfTab: assembles the interface areas
        commands/ controllers/ ribbon/ header/ navigation/ properties/ workspace/ statusbar/ dialogs/
        pdf_io, content, textedit, pages, annots, forms, security, signatures, ocr, convert_in, convert_out   PDF engine
    ui/                     main_window, dashboard, theme, document_tab, dialogs
  assets/icons/             icons (drawn by tools/make_icon.py)
  tests/                    pytest + tests/data (real test data)
  build/build_exe.py        EXE build
  installer/MiniOffice.iss  Inno Setup installer
  docs/HUONG_DAN_SU_DUNG.md user guide (in Vietnamese)
  docs/WRITER_COMMANDS.md   status table of all MiniWriter commands (python tools/command_report.py docs/WRITER_COMMANDS.md)
  docs/SPREADSHEET_COMMANDS.md  status of all MiniSpreadsheet commands (python tools/command_report.py --sheet docs/SPREADSHEET_COMMANDS.md)
  docs/MINIPDF.md           MiniPDF technical report
  docs/PDF_COMMANDS.md      status of all MiniPDF commands (python tools/command_report.py --pdf docs/PDF_COMMANDS.md)
```

## 7. License and disclaimer

Copyright (C) 2026 The MiniOffice authors.

MiniOffice is free software under the **GNU Affero General Public License version 3** (AGPL-3.0-only); the full text is in [LICENSE](LICENSE).
You may use, change and share it. When you redistribute it, or let others use a modified version over a network, you must provide the source code under the same
license. The documents you create with MiniOffice are yours.

This is an experimental project; its authors have no commercial purpose and are not liable for your use of it: see [DISCLAIMER.txt](DISCLAIMER.txt).
This statement only describes the authors' own purpose and adds no condition to the AGPLv3.

Bundled libraries and the license of each one: [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md). The two libraries that determined the choice of
the AGPLv3 are PyMuPDF (AGPL-3.0) and Qt Charts (GPL-3.0).

**When you give the EXE or the installer to others:** build it with `build/build_exe.py` (it copies the license files into the build), put the source repository
address in `SOURCE_URL` in `minioffice/__init__.py`, and publish the exact source code of that version.

MiniOffice is not affiliated with Microsoft, ONLYOFFICE, WPS Office, Nitro, Adobe or The Document Foundation.
