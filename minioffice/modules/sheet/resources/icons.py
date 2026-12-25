"""MiniSpreadsheet icons: original line art on a 24x24 grid, written as short path strings.

An icon is a list of layers separated by ``|``. A layer may start with a style prefix:

``a:`` accent-coloured line, ``f:`` filled with the text colour, ``A:`` filled with the accent colour,
``s:`` soft accent fill, ``t:x y size flags text`` text (flags: b bold, i italic, u underline, s strike, a accent, - none).

Layer commands: ``M``/``L`` (points), ``C``/``Q`` (curves), ``Z`` close, ``R x y w h r`` rounded rectangle,
``O cx cy rx ry`` ellipse, ``D cx cy r start sweep`` arc. Icons are drawn when painted, so they follow the theme.
"""
from __future__ import annotations

from functools import lru_cache

from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QIcon, QIconEngine, QPainter, QPainterPath, QPen, QPixmap
from PySide6.QtWidgets import QApplication

GRID = "R 3.5 4.5 17 15 1.5"
SHEET = "M 6 3.5 L 14.5 3.5 L 18.5 7.5 L 18.5 20.5 L 6 20.5 Z|M 14.5 3.5 L 14.5 7.5 L 18.5 7.5"
FX = "t:12 12 15 i ƒx"

ICONS: dict[str, str] = {
    # file
    "new": SHEET + "|a:M 12.2 10.5 L 12.2 17|a:M 9 13.8 L 15.5 13.8",
    "open": "M 3.5 18.5 L 3.5 6 L 9.5 6 L 11.5 8.5 L 19 8.5 L 19 11|a:M 3.5 18.5 L 6.5 11 L 21.5 11 L 18.5 18.5 Z",
    "recent": "O 12 12 8.5 8.5|a:M 12 7 L 12 12 L 15.5 14",
    "save": "M 4 4 L 17 4 L 20 7 L 20 20 L 4 20 Z|M 8 4 L 8 9 L 15.5 9 L 15.5 4|a:R 7.5 13 9 7 0.5",
    "saveas": "M 12 20 L 4 20 L 4 4 L 17 4 L 20 7 L 20 11|M 8 4 L 8 9 L 15.5 9 L 15.5 4|a:M 13 20.5 L 14 17 L 19.5 11.5 L 22 14 L 16.5 19.5 Z",
    "download": "a:M 12 3.5 L 12 15|a:M 7.5 11 L 12 15.5 L 16.5 11|M 4 17 L 4 20.5 L 20 20.5 L 20 17",
    "print": "M 7 9 L 7 3.5 L 17 3.5 L 17 9|M 7 17 L 3.5 17 L 3.5 9 L 20.5 9 L 20.5 17 L 17 17|a:R 7 14 10 6.5 0.5",
    "preview": SHEET.replace("L 18.5 20.5", "L 18.5 11") .replace("L 6 20.5 Z", "M 11 20.5 L 6 20.5 L 6 3.5") + "|a:O 15 15.5 3.6 3.6|a:M 17.7 18.2 L 20.8 21.3",
    "pdf": SHEET + "|t:12.2 14.6 6.5 ba PDF",
    "props": SHEET + "|a:M 12.2 12 L 12.2 17|A:O 12.2 9.6 0.7 0.7",
    "settings": "O 12 12 3 3|M 12 3.5 L 12 6 M 12 18 L 12 20.5 M 3.5 12 L 6 12 M 18 12 L 20.5 12 M 6 6 L 7.8 7.8 M 16.2 16.2 L 18 18 M 18 6 L 16.2 7.8 M 7.8 16.2 L 6 18|O 12 12 6 6",
    "close": "M 6 6 L 18 18 M 18 6 L 6 18",
    "undo": "M 8.5 5 L 4 9.5 L 8.5 14|M 4 9.5 L 14.5 9.5 C 22 9.5 22 19.5 14.5 19.5 L 9 19.5",
    "redo": "M 15.5 5 L 20 9.5 L 15.5 14|M 20 9.5 L 9.5 9.5 C 2 9.5 2 19.5 9.5 19.5 L 15 19.5",
    # clipboard
    "paste": "M 8 5 L 5 5 L 5 20.5 L 10 20.5|M 16 5 L 19 5 L 19 8.5|R 8.5 3.5 7 3.5 1|a:R 11 10 9.5 11 1",
    "pastespecial": "M 8 5 L 5 5 L 5 20.5 L 10 20.5|M 16 5 L 19 5 L 19 8.5|R 8.5 3.5 7 3.5 1|a:M 16 9.5 L 17.6 13.4 L 21.5 15 L 17.6 16.6 L 16 20.5 L 14.4 16.6 L 10.5 15 L 14.4 13.4 Z",
    "cut": "O 7 17.5 2.7 2.7|O 17 17.5 2.7 2.7|M 8.5 15.2 L 16.5 3.5 M 15.5 15.2 L 7.5 3.5",
    "copy": "M 8 16 L 4 16 L 4 4 L 15 4 L 15 7.5|a:R 8.5 8 11.5 12.5 1",
    "painter": "R 4 3.5 13 5.5 1|M 17 6 L 20 6 L 20 12 L 11 12 L 11 14.5|a:R 9.3 14.5 3.5 6.5 1",
    "clearfmt": "M 5 5 L 16 5 M 10.5 5 L 8 17|a:M 14 14 L 20.5 20.5 M 20.5 14 L 14 20.5",
    # font
    "fontup": "t:9 13 16 b A|a:M 16 9 L 18.7 5.5 L 21.4 9",
    "fontdown": "t:9 13.5 13 b A|a:M 16 6 L 18.7 9.5 L 21.4 6",
    "bold": "t:12 12 17 b B", "italic": "t:12 12 17 i I", "underline": "t:12 11.5 16 u U",
    "underline2": "t:12 10 14 - U|M 6.5 18 L 17.5 18 M 6.5 20.5 L 17.5 20.5", "strike": "t:12 12 16 s S",
    "fontcolor": "t:12 9.5 14 b A|A:R 5 17.5 14 3.5 0.5",
    "fillcolor": "M 11 4 L 18 11 L 11.5 17.5 L 4.5 10.5 Z M 4.8 10.8 L 17.5 11|M 20 13.5 C 18 17 19 18 20 18 C 21 18 22 17 20 13.5|A:R 5 19.3 12 2.4 0.5",
    "border_all": "R 4 4 16 16 0|M 12 4 L 12 20 M 4 12 L 20 12",
    "border_out": "a:R 4 4 16 16 0|M 12 8 L 12 8.6 M 12 11.7 L 12 12.3 M 12 15.4 L 12 16 M 8 12 L 8.6 12 M 15.4 12 L 16 12",
    "border_style": "M 4 6 L 20 6|M 4 11 L 8 11 M 10 11 L 14 11 M 16 11 L 20 11|a:M 4 16 L 20 16 M 4 19 L 20 19",
    # alignment
    "left": "M 4 5 L 20 5 M 4 10 L 14 10 M 4 15 L 20 15 M 4 20 L 14 20",
    "center": "M 4 5 L 20 5 M 7 10 L 17 10 M 4 15 L 20 15 M 7 20 L 17 20",
    "right": "M 4 5 L 20 5 M 10 10 L 20 10 M 4 15 L 20 15 M 10 20 L 20 20",
    "justify": "M 4 5 L 20 5 M 4 10 L 20 10 M 4 15 L 20 15 M 4 20 L 20 20",
    "top": "M 4 4 L 20 4|a:M 12 20 L 12 8 M 8.5 11.5 L 12 8 L 15.5 11.5",
    "middle": "M 4 12 L 20 12|a:M 12 3 L 12 8.5 M 9.5 6.5 L 12 9 L 14.5 6.5 M 12 21 L 12 15.5 M 9.5 17.5 L 12 15 L 14.5 17.5",
    "bottom": "M 4 20 L 20 20|a:M 12 4 L 12 16 M 8.5 12.5 L 12 16 L 15.5 12.5",
    "wrap": "M 4 5 L 20 5 M 4 19 L 9 19|a:M 4 12 L 17 12 C 21.5 12 21.5 19 17 19 L 13 19 M 15.5 16.5 L 13 19 L 15.5 21.5",
    "merge": "R 3.5 5 17 14 0|M 12 5 L 12 8 M 12 16 L 12 19|a:M 6 12 L 10.5 12 M 8.5 10 L 10.5 12 L 8.5 14 M 18 12 L 13.5 12 M 15.5 10 L 13.5 12 L 15.5 14",
    "mergecenter": "R 3.5 5 17 14 0|t:12 12 10 ba A|M 6 12 L 7.5 12 M 16.5 12 L 18 12",
    "orient": "M 4 20 L 20 20|a:M 6 17 L 17 6 M 12.5 5.5 L 17.5 5.5 L 17.5 10.5",
    "indentmore": "M 4 5 L 20 5 M 11 10 L 20 10 M 11 15 L 20 15 M 4 20 L 20 20|a:M 4 9.5 L 7.5 12.5 L 4 15.5",
    "indentless": "M 4 5 L 20 5 M 11 10 L 20 10 M 11 15 L 20 15 M 4 20 L 20 20|a:M 7.5 9.5 L 4 12.5 L 7.5 15.5",
    # number
    "general": "t:12 12 10 b 123", "number": "t:12 12 9 b 1.00", "currency": "O 12 12 8.5 8.5|t:12 12 11 ba ₫",
    "accounting": "R 3.5 6 17 12 1|O 12 12 2.8 2.8|a:M 6.5 9 L 6.5 15 M 17.5 9 L 17.5 15",
    "percent": "O 7.5 7.5 2.8 2.8|O 16.5 16.5 2.8 2.8|a:M 18 5 L 6 19",
    "date": "R 4 5.5 16 15 1.5|M 4 10 L 20 10 M 8 3.5 L 8 7 M 16 3.5 L 16 7|A:R 7 12.5 3 3 0.5",
    "time": "O 12 12 8.5 8.5|a:M 12 7 L 12 12 L 15.5 14", "fraction": "t:12 12 12 b ½", "scientific": "t:12 12 10 b 10ⁿ",
    "text": "t:12 12 12 b Abc", "decmore": "t:12 8 8 b .0→|t:12 16.5 8 ba .00", "decless": "t:12 8 8 b .00→|t:12 16.5 8 ba .0",
    # cells
    "insert": GRID + "|M 3.5 12 L 20.5 12 M 9.5 4.5 L 9.5 19.5|A:R 14 13.5 9 9 4.5|t:18.5 17.8 10 bw +",
    "delete": GRID + "|M 3.5 12 L 20.5 12 M 9.5 4.5 L 9.5 19.5|A:R 14 13.5 9 9 4.5|t:18.5 17.8 10 bw −",
    "format": GRID + "|M 3.5 9.5 L 20.5 9.5 M 9.5 4.5 L 9.5 19.5|a:M 13 18 L 13.8 15.3 L 19 10 L 21 12 L 15.8 17.3 Z",
    "rowheight": "M 4 4 L 20 4 M 4 20 L 20 20|a:M 12 6.5 L 12 17.5 M 9.5 9 L 12 6.5 L 14.5 9 M 9.5 15 L 12 17.5 L 14.5 15",
    "colwidth": "M 4 4 L 4 20 M 20 4 L 20 20|a:M 6.5 12 L 17.5 12 M 9 9.5 L 6.5 12 L 9 14.5 M 15 9.5 L 17.5 12 L 15 14.5",
    "hide": "M 3 12 C 7 5.5 17 5.5 21 12 C 17 18.5 7 18.5 3 12 Z|O 12 12 2.8 2.8|a:M 4.5 20 L 19.5 4",
    "show": "M 3 12 C 7 5.5 17 5.5 21 12 C 17 18.5 7 18.5 3 12 Z|a:O 12 12 2.8 2.8",
    # editing
    "sum": "M 17.5 7 L 17.5 4 L 6 4 L 12.5 12 L 6 20 L 17.5 20 L 17.5 17",
    "fill": "R 4 3.5 16 6 0.5|a:M 12 11.5 L 12 20 M 8 16 L 12 20 L 16 16",
    "clear": "M 9 19.5 L 4 14.5 L 14 4.5 L 20.5 11 L 12 19.5 Z M 8.5 10 L 15 16.5|a:M 9 20 L 20.5 20",
    "sortaz": "t:6.8 7.5 9 b A|t:6.8 17.5 9 ba Z|M 16.5 4 L 16.5 20 M 13 16.5 L 16.5 20 L 20 16.5",
    "sortza": "t:6.8 7.5 9 ba Z|t:6.8 17.5 9 b A|M 16.5 4 L 16.5 20 M 13 16.5 L 16.5 20 L 20 16.5",
    "customsort": "M 4 6 L 12 6 M 4 11 L 10 11 M 4 16 L 8 16|a:M 17 4 L 17 20 M 13.5 7.5 L 17 4 L 20.5 7.5 M 13.5 16.5 L 17 20 L 20.5 16.5",
    "find": "O 10.5 10.5 6 6|a:M 15 15 L 20.5 20.5",
    "replace": "a:M 4 9 L 4 6 L 18 6 M 15 3 L 18 6 L 15 9|M 20 15 L 20 18 L 6 18 M 9 15 L 6 18 L 9 21",
    "selectall": "R 4 4 16 16 1|s:R 7 7 10 10 0|a:R 7 7 10 10 0",
    "goto": "M 4 12 L 15 12 M 11 8 L 15 12 L 11 16|a:M 19 4 L 19 20",
    "selectspecial": "R 4 4 6 6 0.5|a:R 14 4 6 6 0.5|a:R 4 14 6 6 0.5|R 14 14 6 6 0.5|A:R 15.5 5.5 3 3 0|A:R 5.5 15.5 3 3 0",
    # styles
    "condfmt": GRID + "|M 3.5 9.5 L 20.5 9.5 M 3.5 14.5 L 20.5 14.5|A:R 5 5.7 11 2.6 0|A:R 5 10.7 6 2.6 0|A:R 5 15.7 13 2.6 0",
    "table": GRID + "|s:R 3.5 4.5 17 5 0|a:M 3.5 9.5 L 20.5 9.5|M 3.5 14.5 L 20.5 14.5 M 9.2 9.5 L 9.2 19.5 M 14.8 9.5 L 14.8 19.5",
    "cellstyle": "R 3.5 4.5 7.5 6.5 1|s:R 13 4.5 7.5 6.5 1|a:R 13 4.5 7.5 6.5 1|s:R 3.5 13 7.5 6.5 1|a:R 3.5 13 7.5 6.5 1|R 13 13 7.5 6.5 1",
    "tablestyle": GRID + "|A:R 3.5 4.5 17 4 0|s:R 3.5 11.5 17 3.5 0|M 9.2 9 L 9.2 19.5 M 14.8 9 L 14.8 19.5",
    # insert
    "pivot": GRID + "|s:R 3.5 4.5 17 4.5 0|s:R 3.5 9 5 10.5 0|M 3.5 9 L 20.5 9 M 8.5 4.5 L 8.5 19.5|a:M 11 16.5 L 17.5 16.5 L 17.5 11.5 M 15.5 13 L 17.5 11 L 19.5 13",
    "pivotrec": GRID + "|M 3.5 9 L 20.5 9 M 8.5 4.5 L 8.5 19.5|A:M 14.5 10 L 15.8 13 L 19 13.2 L 16.5 15.3 L 17.3 18.4 L 14.5 16.7 L 11.7 18.4 L 12.5 15.3 L 10 13.2 L 13.2 13 Z",
    "image": "R 3.5 5 17 14 1.5|a:M 5 17 L 10 11.5 L 13 14.5 L 15 12.5 L 19.5 17|A:O 15.5 9 1.3 1.3",
    "shapes": "R 3.5 10 9.5 9.5 0.5|a:O 15.5 8.5 5 5", "icons": "M 12 4 L 14.5 9.3 L 20.3 10 L 16 14 L 17.1 19.8 L 12 17 L 6.9 19.8 L 8 14 L 3.7 10 L 9.5 9.3 Z",
    "textbox": "R 3.5 5 17 14 0.5|a:M 8 9 L 16 9 M 12 9 L 12 16",
    "c_column": "M 4 4 L 4 20 L 20.5 20|A:R 6.5 12 3 7 0|s:R 11 7 3 12 0|a:R 11 7 3 12 0|A:R 15.5 10 3 9 0",
    "c_bar": "M 4 4 L 4 20 L 20.5 20|A:R 5 6 9 3 0|a:R 5 10.5 13 3 0|A:R 5 15 6 3 0",
    "c_line": "M 4 4 L 4 20 L 20.5 20|a:M 6 16 L 10 11 L 14 14 L 19.5 7",
    "c_pie": "O 12 12 8 8|M 12 12 L 12 4 M 12 12 L 19 16|s:M 12 12 L 12 4 C 17 4 20.5 8.5 20 13 L 19 16 Z",
    "c_doughnut": "O 12 12 8.3 8.3|a:O 12 12 3.8 3.8|M 12 3.7 L 12 8.2 M 15.4 13.8 L 19.3 16",
    "c_area": "M 4 4 L 4 20 L 20.5 20|s:M 5 19 L 5 15 L 10 9 L 14 13 L 20 7 L 20 19 Z|a:M 5 15 L 10 9 L 14 13 L 20 7",
    "c_scatter": "M 4 4 L 4 20 L 20.5 20|A:O 8 15.5 1.4 1.4|A:O 11 10 1.4 1.4|A:O 14.5 13 1.4 1.4|A:O 18 7 1.4 1.4",
    "c_combo": "M 4 4 L 4 20 L 20.5 20|s:R 6.5 13 3 6 0|s:R 11 10 3 9 0|s:R 15.5 14 3 5 0|a:M 6 10 L 12.5 6 L 19 10",
    "chartdesign": "M 4 4 L 4 20 L 13 20|R 6.5 12 3 8 0|a:M 14 20.5 L 15 17 L 20 12 L 22 14 L 17 19 Z|M 11 10 L 14 10",
    "chartformat": "R 3.5 4.5 17 15 1|A:R 7 11 2.5 5.5 0|A:R 11 8 2.5 8.5 0|a:M 16 8 L 18 8 M 16 12 L 18 12",
    "link": "M 10 14 L 14 10|a:M 11 7.5 L 13.5 5 C 17 1.8 22.2 7 19 10.5 L 16.5 13|a:M 13 16.5 L 10.5 19 C 7 22.2 1.8 17 5 13.5 L 7.5 11",
    "linkext": "M 11 5 L 5 5 L 5 19.5 L 19 19.5 L 19 13|a:M 11 13 L 20 4 M 14 4 L 20 4 L 20 10",
    "equation": "t:12 12 13 bi π", "symbol": "t:12 12 16 b Ω", "comment": "M 4 5 L 20 5 L 20 16 L 11.5 16 L 7.5 20 L 7.5 16 L 4 16 Z|a:M 7.5 9 L 16.5 9 M 7.5 12 L 13 12",
    "newsheet": "M 4 3.5 L 20 3.5 M 6 3.5 L 7.5 15 L 12 15|a:M 17 12 L 17 21 M 12.5 16.5 L 21.5 16.5",
    # layout
    "margins": "R 4.5 3.5 15 17 0.5|a:M 8 3.5 L 8 20.5 M 16 3.5 L 16 20.5 M 4.5 7 L 19.5 7 M 4.5 17 L 19.5 17",
    "orientation": "R 4 4 9 13 0.5|a:R 9 11 12 9 0.5", "pagesize": SHEET + "|a:M 8.5 17 L 16 17 M 8.5 17 L 8.5 11",
    "printarea": GRID + "|s:R 7 8 10 8 0|a:R 7 8 10 8 0", "printtitles": SHEET + "|s:R 6 9.5 12.5 3 0|a:M 6 9.5 L 18.5 9.5 M 6 12.5 L 18.5 12.5",
    "pagebreak": "M 6 9 L 6 3.5 L 18 3.5 L 18 9 M 6 15 L 6 20.5 L 18 20.5 L 18 15|a:M 3 12 L 6 12 M 8.5 12 L 11 12 M 13.5 12 L 16 12 M 18.5 12 L 21 12",
    "fitwidth": "R 4 5 16 14 0.5|a:M 7 12 L 17 12 M 9 10 L 7 12 L 9 14 M 15 10 L 17 12 L 15 14",
    "fitheight": "R 4 5 16 14 0.5|a:M 12 7.5 L 12 16.5 M 10 9.5 L 12 7.5 L 14 9.5 M 10 14.5 L 12 16.5 L 14 14.5",
    "scale": "R 4 4 16 16 0.5|a:M 8 16 L 16 8 M 11.5 8 L 16 8 L 16 12.5 M 8 11.5 L 8 16 L 12.5 16",
    "grid": GRID + "|M 3.5 9.5 L 20.5 9.5 M 3.5 14.5 L 20.5 14.5 M 9.2 4.5 L 9.2 19.5 M 14.8 4.5 L 14.8 19.5",
    "headings": GRID + "|s:R 3.5 4.5 17 5 0|s:R 3.5 4.5 5.5 15 0|t:14.8 7 5 ba A|t:6.2 14.5 5 ba 1|M 3.5 9.5 L 20.5 9.5 M 9 4.5 L 9 19.5",
    "forward": "R 9 9 11 11 0.5|A:R 4 4 11 11 0.5", "backward": "A:R 4 4 11 11 0.5|s:R 9 9 11 11 0.5|R 9 9 11 11 0.5",
    "alignobj": "M 4 3.5 L 4 20.5|a:R 6.5 6 13 4.5 0.5|R 6.5 13.5 8 4.5 0.5",
    "group": "R 6 6 7 7 0|R 11 11 7 7 0|a:R 3 3 2.5 2.5 0|a:R 18.5 3 2.5 2.5 0|a:R 3 18.5 2.5 2.5 0|a:R 18.5 18.5 2.5 2.5 0",
    "ungroup": "R 3.5 3.5 8 8 0|a:R 12.5 12.5 8 8 0", "rotate": "a:D 12 13 7 60 -300|a:M 12 6 L 16.5 6 M 13.5 2.8 L 16.8 6 L 13.5 9.2",
    # formula
    "fx": FX, "f_fin": "O 12 12 8.5 8.5|t:12 12 11 ba $", "f_logic": "t:12 12 10 b ?:", "f_text": "t:12 12 14 b A|a:M 5 20 L 19 20",
    "f_date": "R 4 5.5 16 15 1.5|M 4 10 L 20 10 M 8 3.5 L 8 7 M 16 3.5 L 16 7", "f_look": "R 4 4 11 13 0.5|M 4 8.5 L 15 8.5|a:O 15 15 3.5 3.5|a:M 17.5 17.5 L 21 21",
    "f_math": "t:12 12 14 b √x", "f_stat": "M 4 20 L 20 20|a:M 4 18 C 9 18 9 5 12 5 C 15 5 15 18 20 18", "f_eng": "t:12 12 10 b 0x",
    "f_info": "O 12 12 8.5 8.5|a:M 12 11 L 12 16.5|A:O 12 7.8 0.8 0.8", "f_db": "O 12 6 7.5 2.7|M 4.5 6 L 4.5 18 C 4.5 21.5 19.5 21.5 19.5 18 L 19.5 6|a:M 4.5 12 C 4.5 15.5 19.5 15.5 19.5 12",
    "names": "M 4 7 L 13 7 L 20 12 L 13 17 L 4 17 Z|A:O 8 12 1.3 1.3", "definename": "M 4 7 L 11 7 L 16.5 11|M 4 7 L 4 17 L 10 17|a:M 16.5 13 L 16.5 21 M 12.5 17 L 20.5 17",
    "useinformula": "t:8.5 12 13 i ƒx|a:M 15 7 L 21 7 M 15 12 L 21 12 M 15 17 L 21 17", "namesel": GRID + "|s:R 3.5 4.5 17 5 0|a:M 3.5 9.5 L 20.5 9.5|M 9.2 4.5 L 9.2 19.5",
    "precedents": "R 13.5 13 7 6 0.5|O 5 5 1.5 1.5|a:M 6.5 6.5 L 14 13 M 10 13 L 14 13 L 14 9", "dependents": "R 3.5 5 7 6 0.5|a:M 10.5 11 L 19 18.5 M 15 18.5 L 19 18.5 L 19 14.5",
    "removearrows": "M 4 5 L 13 14 M 9 14 L 13 14 L 13 10|a:M 15 15 L 20.5 20.5 M 20.5 15 L 15 20.5", "showformulas": "R 3.5 5 17 14 1|t:12 12 9 ba =ƒx",
    "errorcheck": "M 12 4 L 21 19.5 L 3 19.5 Z|a:M 12 10 L 12 14.5|A:O 12 17 0.8 0.8", "evaluate": "t:9 9 12 i ƒx|a:M 11 17 L 14 20 L 20.5 13",
    "calc": "R 5 3.5 14 17 1.5|a:R 8 6.5 8 3.5 0|A:O 9 13.5 0.9 0.9|A:O 12 13.5 0.9 0.9|A:O 15 13.5 0.9 0.9|A:O 9 17 0.9 0.9|A:O 12 17 0.9 0.9|A:O 15 17 0.9 0.9",
    "calcsheet": GRID + "|M 3.5 9.5 L 20.5 9.5|t:12 14.7 8 ba =", "auto": "a:D 12 12 7.5 50 280|a:M 17 3.5 L 17.3 7.3 L 13.5 7.6|t:12 12.4 8 b A",
    "manual": "O 12 12 8.5 8.5|t:12 12 10 b M", "args": "t:8 9 11 i ƒ|a:M 13 6 L 20.5 6 M 13 10.5 L 20.5 10.5 M 5 16 L 20.5 16 M 5 20 L 15 20",
    "builder": "t:7 8 9 i ƒx|a:R 12.5 4 8 6 1|a:R 4 14 8 6 1|M 16.5 10 L 16.5 17 L 12 17",
    # data
    "csv": SHEET + "|t:12.2 14.6 6.5 ba CSV", "txt": SHEET + "|t:12.2 14.6 6.5 ba TXT", "importfile": SHEET + "|a:M 12.2 9.5 L 12.2 17 M 9.2 14 L 12.2 17 L 15.2 14",
    "refresh": "a:D 12 12 7.5 50 280|a:M 17 3 L 17.3 7.3 L 13 7.6", "filter": "M 4 5 L 20 5 L 14 12.5 L 14 19.5 L 10 17 L 10 12.5 Z",
    "clearfilter": "M 4 5 L 20 5 L 14 12.5 L 14 14 M 10 17 L 10 12.5 L 4 5|a:M 14.5 15.5 L 20.5 21 M 20.5 15.5 L 14.5 21",
    "reapply": "M 3.5 5 L 16.5 5 L 11.5 11.5 L 11.5 17.5 L 8.5 15.5 L 8.5 11.5 Z|a:D 17.5 16 3.6 60 290|a:M 19.8 11.6 L 20 13.6 L 18 14",
    "advfilter": "M 3.5 5 L 16.5 5 L 11.5 11.5 L 11.5 17.5 L 8.5 15.5 L 8.5 11.5 Z|a:M 15 14 L 21 14 M 15 17.5 L 21 17.5 M 15 21 L 21 21",
    "splitcols": "M 12 3.5 L 12 20.5|a:M 3.5 8 L 9 8 M 3.5 12 L 9 12 M 3.5 16 L 9 16 M 15 8 L 20.5 8 M 15 12 L 20.5 12 M 15 16 L 20.5 16",
    "dedupe": "R 3.5 4 9 4 0.5|s:R 3.5 10 9 4 0.5|R 3.5 16 9 4 0.5|a:M 15 9.5 L 20.5 15 M 20.5 9.5 L 15 15",
    "validation": "R 3.5 5 17 6 1|a:M 8 17.5 L 11 20.5 L 17 14", "flash": GRID + "|a:M 13 6 L 9 13 L 13 13 L 11 19 L 17 11 L 13 11 L 15 6 Z",
    "consolidate": "R 3.5 4 6 5 0.5|R 3.5 15 6 5 0.5|a:R 14.5 9.5 6 5 0.5|M 9.5 6.5 L 12 6.5 L 12 17.5 L 9.5 17.5 M 12 12 L 14.5 12",
    "outline": "M 10 5 L 20 5 M 10 10 L 20 10 M 10 15 L 20 15 M 10 20 L 20 20|a:M 7.5 5 L 5 5 L 5 20 L 7.5 20",
    "unoutline": "M 10 5 L 20 5 M 10 10 L 20 10 M 10 15 L 20 15 M 10 20 L 20 20|a:M 3 10 L 7 15 M 7 10 L 3 15",
    "subtotal": "M 9 5 L 20 5 M 9 9.5 L 20 9.5 M 9 14 L 20 14|a:M 9 19.5 L 20 19.5|t:4.8 12 9 ba Σ",
    "detailmore": "R 4 4 16 16 1|a:M 12 8 L 12 16 M 8 12 L 16 12", "detailless": "R 4 4 16 16 1|a:M 8 12 L 16 12",
    "whatif": "t:12 11 15 b ?|a:M 4 20 L 20 20", "goalseek": "O 12 12 8.5 8.5|O 12 12 4.8 4.8|A:O 12 12 1.5 1.5",
    "scenario": "R 4 7 11 13 0.5|M 7 7 L 7 4 L 20 4 L 20 17 L 15 17|a:M 6.5 11 L 12.5 11 M 6.5 14 L 12.5 14 M 6.5 17 L 10 17",
    # collaboration
    "cadd": "M 4 5 L 20 5 L 20 11|M 11.5 16 L 7.5 20 L 7.5 16 L 4 16 L 4 5|a:M 17 13 L 17 21 M 13 17 L 21 17",
    "cedit": "M 4 5 L 20 5 L 20 9|M 11 16 L 7.5 20 L 7.5 16 L 4 16 L 4 5|a:M 13 20 L 13.8 17 L 19 11.8 L 21.2 14 L 16 19.2 Z",
    "cdelete": "M 4 5 L 20 5 L 20 11|M 11.5 16 L 7.5 20 L 7.5 16 L 4 16 L 4 5|a:M 14 14 L 20.5 20.5 M 20.5 14 L 14 20.5",
    "creply": "M 4 5 L 20 5 L 20 16 L 11.5 16 L 7.5 20 L 7.5 16 L 4 16 Z|a:M 16 13 C 16 10 14 9.5 9 9.5 M 11.5 7 L 9 9.5 L 11.5 12",
    "cshow": "M 4 5 L 20 5 L 20 16 L 11.5 16 L 7.5 20 L 7.5 16 L 4 16 Z|a:O 12 10.5 2 2",
    "chide": "M 4 5 L 20 5 L 20 16 L 11.5 16 L 7.5 20 L 7.5 16 L 4 16 Z|a:M 3 20 L 20 2.5",
    "track": "M 5 4 L 19 4 M 5 8 L 19 8 M 5 12 L 11 12|a:M 11 20.5 L 12 17 L 18 11 L 20.5 13.5 L 14.5 19.5 Z",
    "accept": "M 5 4 L 19 4 M 5 8 L 19 8 M 5 12 L 10 12|a:M 10 17 L 13.5 20.5 L 21 12.5",
    "reject": "M 5 4 L 19 4 M 5 8 L 19 8 M 5 12 L 10 12|a:M 13 13.5 L 20 20.5 M 20 13.5 L 13 20.5",
    "history": "D 12 12 8 200 -330|M 4 5.5 L 4.5 9.7 L 8.7 9.2|a:M 12 8 L 12 12.5 L 15 14.5",
    "compare": "R 3.5 4.5 7 15 0.5|a:R 13.5 4.5 7 15 0.5|M 5.5 9 L 8.5 9 M 5.5 12 L 8.5 12|a:M 15.5 9 L 18.5 9 M 15.5 15 L 18.5 15",
    # protection
    "lock": "a:R 5 11 14 9.5 1.5|M 8 11 L 8 8 C 8 2.5 16 2.5 16 8 L 16 11|A:O 12 15.7 1.4 1.4",
    "unlock": "a:R 5 11 14 9.5 1.5|M 8 11 L 8 7.5 C 8 2.5 15.5 2.5 16 7|A:O 12 15.7 1.4 1.4",
    "protectsheet": "M 11 19.5 L 3.5 19.5 L 3.5 4.5 L 20.5 4.5 L 20.5 9.5 M 3.5 9.5 L 11 9.5 M 9 4.5 L 9 19.5|a:R 13 15 8.5 6 1|a:M 14.8 15 L 14.8 13.5 C 14.8 10.5 19.7 10.5 19.7 13.5 L 19.7 15",
    "protectbook": "M 11 20 L 4 20 L 4 4 L 18 4 L 18 9.5 M 7.5 4 L 7.5 20|a:R 13 15 8.5 6 1|a:M 14.8 15 L 14.8 13.5 C 14.8 10.5 19.7 10.5 19.7 13.5 L 19.7 15",
    "password": "O 7.5 12 4 4|a:M 11.5 12 L 21 12 L 21 16 M 17 12 L 17 15", "ranges": GRID + "|s:R 7 8 7 6 0|a:R 7 8 7 6 0|a:M 14 20.5 L 14.8 17.6 L 19.5 13 L 21.3 15 L 16.6 19.6 Z",
    "hideformula": "t:12 12 14 i ƒx|a:M 4 20 L 20 4",
    # view
    "normal": GRID + "|M 3.5 9.5 L 20.5 9.5 M 9 4.5 L 9 19.5", "pagelayout": "R 5.5 3.5 13 17 0.5|a:R 8 7.5 8 9 0|a:M 8 12 L 16 12 M 12 7.5 L 12 16.5",
    "breakpreview": GRID + "|a:M 12 4.5 L 12 7 M 12 9 L 12 12 M 12 14 L 12 16.5 M 3.5 12 L 6 12 M 8 12 L 10 12 M 14 12 L 16 12 M 18 12 L 20.5 12",
    "formulabar": "R 3.5 8 17 8 1|t:8 12 7 ia ƒx|M 12 12 L 18 12", "navpane": "R 3.5 4.5 17 15 1|s:R 3.5 4.5 6 15 0|a:M 9.5 4.5 L 9.5 19.5",
    "ruler": "R 2.5 8 19 8 0.5|a:M 6 8 L 6 11 M 9 8 L 9 12.5 M 12 8 L 12 11 M 15 8 L 15 12.5 M 18 8 L 18 11",
    "zoom": "O 10.5 10.5 6.5 6.5|M 15.3 15.3 L 20.5 20.5", "zoom100": "t:12 12 9 b 100", "zoomin": "O 10.5 10.5 6.5 6.5|M 15.3 15.3 L 20.5 20.5|a:M 10.5 7.5 L 10.5 13.5 M 7.5 10.5 L 13.5 10.5",
    "zoomout": "O 10.5 10.5 6.5 6.5|M 15.3 15.3 L 20.5 20.5|a:M 7.5 10.5 L 13.5 10.5", "zoomsel": "O 10.5 10.5 6.5 6.5|M 15.3 15.3 L 20.5 20.5|a:R 7.5 8.5 6 4 0",
    "slider": "M 3 12 L 21 12|A:O 14 12 3 3", "newwindow": "R 3.5 7 12 12 1|a:M 9 4.5 L 20.5 4.5 L 20.5 15",
    "freeze": GRID + "|s:R 3.5 4.5 17 5 0|s:R 3.5 4.5 5.5 15 0|a:M 3.5 9.5 L 20.5 9.5 M 9 4.5 L 9 19.5", "freezerow": GRID + "|s:R 3.5 4.5 17 5 0|a:M 3.5 9.5 L 20.5 9.5",
    "freezecol": GRID + "|s:R 3.5 4.5 5.5 15 0|a:M 9 4.5 L 9 19.5", "split": GRID + "|a:M 3.5 11 L 20.5 11 M 3.5 13 L 20.5 13",
    "winhide": "R 3.5 5 17 14 1|M 3.5 9 L 20.5 9|a:M 8 14 L 16 14", "winshow": "R 3.5 5 17 14 1|M 3.5 9 L 20.5 9|a:M 8 14 L 16 14 M 12 10.7 L 12 17.3",
    "switch": "R 3.5 8.5 11 11 1|a:M 9 5 L 20 5 L 20 15.5 M 17.5 13 L 20 15.5 L 22.3 13", "customview": "R 3.5 4.5 17 15 1|a:M 12 7.5 L 13.3 10.5 L 16.5 10.8 L 14 13 L 14.8 16.2 L 12 14.5 L 9.2 16.2 L 10 13 L 7.5 10.8 L 10.7 10.5 Z",
    "fullscreen": "M 4 9 L 4 4 L 9 4 M 15 4 L 20 4 L 20 9 M 20 15 L 20 20 L 15 20 M 9 20 L 4 20 L 4 15",
    # plugins / AI
    "plugin": "M 4 9 L 8.5 9 C 6.5 4 13.5 4 11.5 9 L 16 9 L 16 12.5 C 21 10.5 21 17.5 16 15.5 L 16 20 L 4 20 Z", "installed": "M 4 8 L 12 4 L 20 8 L 20 17 L 12 21 L 4 17 Z M 4 8 L 12 12 L 20 8 M 12 12 L 12 21",
    "store": "M 5 9 L 19 9 L 20 20 L 4 20 Z M 8.5 9 C 8.5 2.5 15.5 2.5 15.5 9|a:M 12 11.5 L 12 17 M 9.5 14.7 L 12 17.2 L 14.5 14.7", "enable": "R 3 7.5 18 9 4.5|A:O 16.5 12 3 3",
    "disable": "R 3 7.5 18 9 4.5|O 7.5 12 3 3", "trash": "M 4 6.5 L 20 6.5 M 9 6.5 L 9 4 L 15 4 L 15 6.5 M 6 6.5 L 7 20.5 L 17 20.5 L 18 6.5|a:M 10 10.5 L 10 16.5 M 14 10.5 L 14 16.5",
    "ai": "a:M 11 4 L 13 10 L 19 12 L 13 14 L 11 20 L 9 14 L 3 12 L 9 10 Z|A:M 19 3 L 19.8 5.2 L 22 6 L 19.8 6.8 L 19 9 L 18.2 6.8 L 16 6 L 18.2 5.2 Z",
    "ai_formula": "t:9 13 13 i ƒx|A:M 18.5 3 L 19.6 6 L 22.5 7 L 19.6 8 L 18.5 11 L 17.4 8 L 14.5 7 L 17.4 6 Z",
    "ai_explain": "M 4 5 L 14 5 M 20 11 L 20 16 L 11.5 16 L 7.5 20 L 7.5 16 L 4 16 L 4 5|t:10 10.7 8 b ?|A:M 18.5 2 L 19.5 4.7 L 22 5.7 L 19.5 6.7 L 18.5 9.4 L 17.5 6.7 L 15 5.7 L 17.5 4.7 Z",
    "ai_analyze": "M 4 5 L 4 20 L 20.5 20|a:M 6.5 16 L 10 12 L 13.5 14.5 L 18.5 11|A:M 17 2 L 18 4.7 L 20.5 5.7 L 18 6.7 L 17 9.4 L 16 6.7 L 13.5 5.7 L 16 4.7 Z",
    "ai_chart": "M 4 5 L 4 20 L 20.5 20|R 6.5 13 3 7 0|R 11.5 10 3 10 0|A:M 18.5 2 L 19.5 4.7 L 22 5.7 L 19.5 6.7 L 18.5 9.4 L 17.5 6.7 L 15 5.7 L 17.5 4.7 Z",
    "ai_sum": "M 4 6 L 13 6 M 4 11 L 14 11 M 4 16 L 20 16 M 4 20.5 L 14 20.5|A:M 18.5 2 L 19.5 4.7 L 22 5.7 L 19.5 6.7 L 18.5 9.4 L 17.5 6.7 L 15 5.7 L 17.5 4.7 Z",
    "ai_clean": "M 14 5 L 9 13 M 5 13 L 15 13 L 16.5 20.5 L 4 20.5 Z M 8 16.5 L 8 20.5 M 12 16.5 L 12 20.5|A:M 18.5 2 L 19.5 4.7 L 22 5.7 L 19.5 6.7 L 18.5 9.4 L 17.5 6.7 L 15 5.7 L 17.5 4.7 Z",
    "ai_translate": "t:7.5 9 11 b A|t:16 16.5 10 ba Ă|M 12 20 L 6 20 M 8 18 L 6 20 L 8 22", "ai_table": "M 12 4.5 L 3.5 4.5 L 3.5 19.5 L 20.5 19.5 L 20.5 11 M 3.5 9.5 L 13 9.5 M 3.5 14.5 L 20.5 14.5 M 9.2 4.5 L 9.2 19.5|A:M 18.5 2 L 19.5 4.7 L 22 5.7 L 19.5 6.7 L 18.5 9.4 L 17.5 6.7 L 15 5.7 L 17.5 4.7 Z",
    "ai_anomaly": "M 4 5 L 4 20 L 20.5 20|O 8 15 1 1|O 11 14 1 1|O 14 15.5 1 1|O 18 14 1 1|a:O 14 7 3 3|A:O 14 7 1.2 1.2",
    # side bar, header, arrows
    "nav": "M 9 6 L 20 6 M 9 12 L 20 12 M 9 18 L 20 18|A:O 5 6 1.3 1.3|A:O 5 12 1.3 1.3|A:O 5 18 1.3 1.3", "sheets": "R 3.5 3.5 14 11 1|a:M 7 17.5 L 20.5 17.5 L 20.5 7",
    "structure": "R 9 3.5 6 4.5 0.5|a:R 3.5 16 6 4.5 0.5|a:R 14.5 16 6 4.5 0.5|M 12 8 L 12 12 M 6.5 16 L 6.5 12 L 17.5 12 L 17.5 16",
    "cell": GRID + "|a:R 8 8.5 8 7 0", "check": "M 5 12.5 L 10 17.5 L 19.5 6.5", "up": "M 6 15 L 12 9 L 18 15", "down": "M 6 9 L 12 15 L 18 9",
    "prev": "M 14.5 6 L 8.5 12 L 14.5 18", "next": "M 9.5 6 L 15.5 12 L 9.5 18", "plus": "M 12 5 L 12 19 M 5 12 L 19 12", "minus": "M 5 12 L 19 12",
    "sun": "O 12 12 4 4|M 12 3 L 12 5 M 12 19 L 12 21 M 3 12 L 5 12 M 19 12 L 21 12 M 5.6 5.6 L 7 7 M 17 17 L 18.4 18.4 M 18.4 5.6 L 17 7 M 7 17 L 5.6 18.4",
    "options": "M 4 7 L 20 7 M 4 12 L 20 12 M 4 17 L 20 17|A:O 9 7 2 2|A:O 15 12 2 2|A:O 7 17 2 2",
    # pictures for Insert > Icons
    "p_star": "s:M 12 3.5 L 14.6 9.2 L 20.8 10 L 16.2 14.2 L 17.4 20.4 L 12 17.3 L 6.6 20.4 L 7.8 14.2 L 3.2 10 L 9.4 9.2 Z|a:M 12 3.5 L 14.6 9.2 L 20.8 10 L 16.2 14.2 L 17.4 20.4 L 12 17.3 L 6.6 20.4 L 7.8 14.2 L 3.2 10 L 9.4 9.2 Z",
    "p_heart": "A:M 12 20 C 1 12 4 4.5 8.5 4.5 C 11 4.5 12 7 12 7 C 12 7 13 4.5 15.5 4.5 C 20 4.5 23 12 12 20 Z", "p_ok": "A:O 12 12 9 9|w:M 7.5 12.5 L 10.7 15.7 L 16.5 9",
    "p_no": "A:O 12 12 9 9|w:M 8.5 8.5 L 15.5 15.5 M 15.5 8.5 L 8.5 15.5", "p_warn": "A:M 12 3 L 22 20.5 L 2 20.5 Z|w:M 12 9.5 L 12 14.5 M 12 17.4 L 12 17.5", "p_user": "A:O 12 8 4 4|A:M 4 20.5 C 4 11.5 20 11.5 20 20.5 Z",
    "p_home": "A:M 3 12 L 12 4 L 21 12 L 18.5 12 L 18.5 20 L 5.5 20 L 5.5 12 Z|w:M 12 20 L 12 15.5", "p_flag": "a:M 6 3 L 6 21|A:M 6 4 L 19 4 L 15.5 8.5 L 19 13 L 6 13 Z",
    "p_phone": "a:R 7 3 10 18 2|a:M 10.5 18 L 13.5 18", "p_mail": "a:R 3 5.5 18 13 1.5|a:M 3.5 7 L 12 13 L 20.5 7", "p_cart": "a:M 2.5 4.5 L 5.5 4.5 L 8 15 L 18 15 L 20.5 7.5 L 6.3 7.5|A:O 9.5 18.8 1.6 1.6|A:O 16.5 18.8 1.6 1.6",
    "p_cal": "a:R 4 5.5 16 15 1.5|a:M 4 10 L 20 10 M 8 3.5 L 8 7 M 16 3.5 L 16 7", "p_up": "A:M 12 3.5 L 20 12 L 15 12 L 15 20.5 L 9 20.5 L 9 12 L 4 12 Z", "p_down": "A:M 12 20.5 L 20 12 L 15 12 L 15 3.5 L 9 3.5 L 9 12 L 4 12 Z",
    "p_right": "A:M 20.5 12 L 12 20 L 12 15 L 3.5 15 L 3.5 9 L 12 9 L 12 4 Z", "p_money": "A:O 12 12 9 9|t:12 12 12 bw ₫", "p_chart": "A:R 4 13 4 7 0.5|A:R 10 8 4 12 0.5|A:R 16 4 4 16 0.5",
    "p_idea": "a:D 12 10 6 -60 300|a:M 9 15.2 L 9 17.5 L 15 17.5 L 15 15.2 M 10 20.5 L 14 20.5",
}
PICTURE_ICONS = tuple(k for k in ICONS if k.startswith("p_"))
_ARGS = {"M": 2, "L": 2, "C": 6, "Q": 4, "Z": 0, "R": 5, "O": 4, "D": 5}


@lru_cache(maxsize=None)
def _layers(name: str) -> tuple:
    """Parsed layers: (style, QPainterPath) or ("t", x, y, size, flags, text)."""
    out = []
    for layer in ICONS[name].split("|"):
        style, body = (layer[0], layer[2:]) if layer[1] == ":" else ("", layer)
        if style == "t":
            x, y, size, flags, text = body.split(" ", 4)
            out.append(("t", float(x), float(y), float(size), flags, text))
            continue
        path = QPainterPath()
        tok = body.split()
        i = 0
        while i < len(tok):
            op = tok[i]
            n = _ARGS[op]
            v = [float(x) for x in tok[i + 1:i + 1 + n]]
            i += 1 + n
            if op == "M":
                path.moveTo(*v)
            elif op == "L":
                path.lineTo(*v)
            elif op == "C":
                path.cubicTo(*v)
            elif op == "Q":
                path.quadTo(*v)
            elif op == "Z":
                path.closeSubpath()
            elif op == "R":
                path.addRoundedRect(QRectF(*v[:4]), v[4], v[4])
            elif op == "O":
                path.addEllipse(QPointF(v[0], v[1]), v[2], v[3])
            else:
                r = QRectF(v[0] - v[2], v[1] - v[2], 2 * v[2], 2 * v[2])
                path.arcMoveTo(r, v[3])
                path.arcTo(r, v[3], v[4])
        out.append((style, path))
    return tuple(out)


def _palette() -> tuple[QColor, QColor, QColor]:
    app = QApplication.instance()
    if app is None:
        return QColor("#1F2937"), QColor("#2F6FED"), QColor("#FFFFFF")
    p = app.palette()
    return p.windowText().color(), p.highlight().color(), p.window().color()


class _Engine(QIconEngine):
    """Draws an icon, and the status dot of prototype / not implemented commands, in the current theme."""

    def __init__(self, name: str, color: str, status: str, accent: str) -> None:
        super().__init__()
        self.name, self.color, self.status, self.accent = name, color, status, accent

    def paint(self, p: QPainter, rect, mode, _state) -> None:
        text, accent, back = _palette()
        if self.color:
            text = accent = QColor(self.color)
        elif self.accent:
            accent = QColor(self.accent)
        p.save()
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        p.setRenderHint(QPainter.RenderHint.TextAntialiasing)
        if mode == QIcon.Mode.Disabled or self.status == "not_implemented":
            p.setOpacity(p.opacity() * (0.35 if mode == QIcon.Mode.Disabled else 0.5))
        side = min(rect.width(), rect.height())
        p.translate(rect.x() + (rect.width() - side) / 2, rect.y() + (rect.height() - side) / 2)
        p.scale(side / 24, side / 24)
        width = 1.5 if side >= 20 else 1.7
        for layer in _layers(self.name):
            if layer[0] == "t":
                _s, x, y, size, flags, s = layer
                f = QFont("Arial")
                f.setPixelSize(max(1, round(size * 1.15)))
                f.setBold("b" in flags)
                f.setItalic("i" in flags)
                f.setUnderline("u" in flags)
                f.setStrikeOut("s" in flags)
                p.setFont(f)
                p.setPen(back if "w" in flags else (accent if "a" in flags else text))
                p.drawText(QRectF(x - 20, y - 20, 40, 40), Qt.AlignmentFlag.AlignCenter, s)
                continue
            style, path = layer
            if style in ("f", "A", "s"):
                c = QColor(text if style == "f" else accent)
                if style == "s":
                    c.setAlphaF(0.28)
                p.fillPath(path, c)
                continue
            pen = QPen(accent if style == "a" else (QColor("#FFFFFF") if style == "w" else text), width)
            pen.setCapStyle(Qt.PenCapStyle.RoundCap)
            pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
            p.strokePath(path, pen)
        if self.status == "prototype":
            p.setPen(QPen(back, 1.2))
            p.setBrush(QColor("#E69500"))
            p.drawEllipse(QPointF(20.2, 20.2), 3.4, 3.4)
        elif self.status == "not_implemented":
            p.setOpacity(1.0)
            p.setPen(QPen(QColor("#9AA3AF"), 1.5))
            p.setBrush(back)
            p.drawEllipse(QPointF(20.2, 20.2), 3.1, 3.1)
        p.restore()

    def pixmap(self, size, mode, state) -> QPixmap:
        pix = QPixmap(size)
        pix.fill(Qt.GlobalColor.transparent)
        p = QPainter(pix)
        self.paint(p, pix.rect(), mode, state)
        p.end()
        return pix

    def clone(self) -> "QIconEngine":
        return _Engine(self.name, self.color, self.status, self.accent)


@lru_cache(maxsize=None)
def icon(name: str, color: str = "", status: str = "", accent: str = "") -> QIcon:
    """Icon by name; unknown names raise KeyError so that a typo cannot ship a blank button.

    *accent* recolours only the accent parts (the font/fill colour buttons show the last colour used)."""
    ICONS[name]  # noqa: B018 - validate the name now
    return QIcon(_Engine(name, color, status, accent))
