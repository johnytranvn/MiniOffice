"""Icons of MiniPresentation: the set shared with MiniSpreadsheet plus the ones only slides need (original artwork)."""
from __future__ import annotations

from typing import Iterator

from PySide6.QtCore import QPointF, QRectF
from PySide6.QtGui import QFont, QPainterPath, QTransform

from minioffice.modules.sheet.resources.icons import ICONS, PICTURE_ICONS, _layers, icon

SLIDE = "R 3.5 5.5 17 12.5 1"
_STAR = "M 12 5 L 13.8 9.8 L 19 10 L 15 13.2 L 16.4 18.2 L 12 15.3 L 7.6 18.2 L 9 13.2 L 5 10 L 10.2 9.8 Z"
_BOX = "R 4 4 16 16 1"

ICONS.update({
    # slides
    "p_slide": SLIDE, "p_newslide": "M 13 17 L 3.5 17 L 3.5 5 L 20.5 5 L 20.5 11|a:M 18 14 L 18 21 M 14.5 17.5 L 21.5 17.5|M 7 9 L 13 9",
    "p_dupslide": "R 3.5 4 13 9.5 1|a:R 7.5 9.5 13 9.5 1", "p_delslide": "M 13 17 L 3.5 17 L 3.5 5 L 20.5 5 L 20.5 11|a:M 15.5 15 L 21 20.5 M 21 15 L 15.5 20.5",
    "p_reset": SLIDE + "|a:M 8.5 12 C 8.5 8 15.5 8 15.5 12 C 15.5 15 11 15.5 9.8 13.6 M 8 9.8 L 8.4 12.4 L 11 12", "p_layout": SLIDE + "|a:R 6 8 12 2.5 0|a:R 6 12.5 5.2 3.2 0|a:R 12.8 12.5 5.2 3.2 0",
    "p_section": "a:M 3.5 5 L 20.5 5|R 3.5 8.5 7.5 5 0.6|R 13 8.5 7.5 5 0.6|R 3.5 16 7.5 4.5 0.6|R 13 16 7.5 4.5 0.6", "p_reuse": "R 9 3.5 11.5 8.5 1|a:R 3.5 12 11.5 8.5 1|M 17.5 14.5 L 17.5 17.5 M 15.8 16 L 17.5 17.8 L 19.2 16",
    "p_rename": "M 13 5.5 L 18 10.5 L 9 19.5 L 4 20 L 4.5 15 Z|a:M 13 20 L 20.5 20", "p_hideslide": SLIDE + "|a:M 4 4 L 20 20", "p_moveup": "M 4 20 L 20 20|a:M 12 17 L 12 5 M 7.5 9.5 L 12 5 L 16.5 9.5",
    "p_movedown": "M 4 4 L 20 4|a:M 12 7 L 12 19 M 7.5 14.5 L 12 19 L 16.5 14.5",
    # text
    "p_highlight": "M 8.5 13 L 15.5 5 L 19 8.2 L 12 16 L 8 16.3 Z|A:R 4 18 16 3 0.5", "p_case": "t:8 12 13 b A|t:16.5 13 12 - a", "p_bullets": "M 9 6 L 20 6 M 9 12 L 20 12 M 9 18 L 20 18|A:O 5 6 1.4 1.4 O 5 12 1.4 1.4 O 5 18 1.4 1.4",
    "p_numbers": "M 9.5 6 L 20 6 M 9.5 12 L 20 12 M 9.5 18 L 20 18|t:5 6 6 ba 1|t:5 12 6 ba 2|t:5 18 6 ba 3",
    "p_linespace": "M 11 5 L 20 5 M 11 10 L 20 10 M 11 15 L 20 15 M 11 20 L 20 20|a:M 6 4.5 L 6 20 M 3.5 7 L 6 4.5 L 8.5 7 M 3.5 17.5 L 6 20 L 8.5 17.5",
    "p_paraspace": "M 4 4.5 L 20 4.5 M 4 7.5 L 20 7.5 M 4 16.5 L 20 16.5 M 4 19.5 L 20 19.5|a:M 12 9.3 L 12 14.7 M 10 11 L 12 9.3 L 14 11 M 10 13 L 12 14.7 L 14 13",
    "p_direction": "t:7.5 12 13 b A|a:M 16.5 4.5 L 16.5 18.5 M 13.5 15.5 L 16.5 18.8 L 19.5 15.5", "p_super": "t:9.5 13.5 13 - x|t:17.5 7.5 7 ba 2", "p_sub": "t:9.5 11 13 - x|t:17.5 17.5 7 ba 2",
    "p_anchor": _BOX + "|a:M 8 12 L 16 12|M 12 6 L 12 9.5 M 12 18 L 12 14.5", "p_wordart": "t:12 11.5 17 bia A|M 5 20.5 C 9 18.5 15 22 19 19.5",
    # arrange
    "p_front": "M 14 8 L 14 4 L 4 4 L 4 14 L 8 14|s:R 9 9 11 11 0.6|a:R 9 9 11 11 0.6", "p_back_o": "s:M 14 9 L 14 4 L 4 4 L 4 14 L 9 14 L 9 9 Z|a:M 9 14 L 4 14 L 4 4 L 14 4 L 14 9|R 9 9 11 11 0.6",
    "p_align_l": "M 4 3.5 L 4 20.5|a:R 6.5 6 13 4 0.4|a:R 6.5 14 8 4 0.4", "p_align_c": "M 12 3.5 L 12 6 M 12 10 L 12 14 M 12 18 L 12 20.5|a:R 5.5 6 13 4 0.4|a:R 8 14 8 4 0.4",
    "p_align_r": "M 20 3.5 L 20 20.5|a:R 4.5 6 13 4 0.4|a:R 9.5 14 8 4 0.4", "p_align_t": "M 3.5 4 L 20.5 4|a:R 6 6.5 4 13 0.4|a:R 14 6.5 4 8 0.4",
    "p_align_m": "M 3.5 12 L 6 12 M 10 12 L 14 12 M 18 12 L 20.5 12|a:R 6 5.5 4 13 0.4|a:R 14 8 4 8 0.4", "p_align_b": "M 3.5 20 L 20.5 20|a:R 6 4.5 4 13 0.4|a:R 14 9.5 4 8 0.4",
    "p_dist_h": "M 3.5 4 L 3.5 20 M 20.5 4 L 20.5 20|a:R 6.5 7 4 10 0.4|a:R 13.5 7 4 10 0.4", "p_dist_v": "M 4 3.5 L 20 3.5 M 4 20.5 L 20 20.5|a:R 7 6.5 10 4 0.4|a:R 7 13.5 10 4 0.4",
    "p_flip_h": "M 12 3.5 L 12 20.5|s:M 10 7 L 10 17 L 3.5 17 Z|M 10 7 L 10 17 L 3.5 17 Z|a:M 14 7 L 14 17 L 20.5 17 Z", "p_flip_v": "M 3.5 12 L 20.5 12|s:M 7 10 L 17 10 L 17 3.5 Z|M 7 10 L 17 10 L 17 3.5 Z|a:M 7 14 L 17 14 L 17 20.5 Z",
    "p_selpane": "R 3.5 4 17 16 1|M 11 4 L 11 20|a:M 13.5 8 L 18 8 M 13.5 12 L 18 12 M 13.5 16 L 18 16", "p_arrange": "R 3.5 3.5 7 7 0.6|a:R 13.5 13.5 7 7 0.6|M 13.5 7 L 18 7 L 18 11|M 10.5 17 L 6 17 L 6 13",
    "p_selobj": "M 5 4 L 5 17 L 8.4 13.8 L 10.8 19.4 L 13 18.4 L 10.6 13 L 15.2 12.6 Z|a:R 14 4 6 6 0.6",
    # insert, media
    "p_smartart": "s:R 9 3.5 6 4.5 0.6|a:R 9 3.5 6 4.5 0.6|R 3 15.5 5 4.5 0.6|R 9.5 15.5 5 4.5 0.6|R 16 15.5 5 4.5 0.6|M 12 8 L 12 15.5 M 5.5 15.5 L 5.5 12 L 18.5 12 L 18.5 15.5",
    "p_headfoot": "R 5 3.5 14 17 1|a:M 7.5 6.5 L 16.5 6.5 M 7.5 17.5 L 16.5 17.5", "p_slidenum": SLIDE + "|t:16.5 14.5 7 ba 3", "p_date": "R 4 5 16 15 1.5|a:M 4 9.5 L 20 9.5|M 8 3 L 8 6.5 M 16 3 L 16 6.5|A:R 7.5 12 3 3 0.3",
    "p_sound": "s:M 4 9.5 L 8 9.5 L 13 5 L 13 19 L 8 14.5 L 4 14.5 Z|M 4 9.5 L 8 9.5 L 13 5 L 13 19 L 8 14.5 L 4 14.5 Z|a:M 16 9 C 17.8 10.8 17.8 13.2 16 15 M 18.5 6.5 C 21.7 9.7 21.7 14.3 18.5 17.5",
    "p_film": "R 3.5 5 17 14 1.5|a:M 10 8.8 L 15.5 12 L 10 15.2 Z|M 6 5 L 6 19 M 18 5 L 18 19", "p_record": "O 12 12 8 8|A:O 12 12 3.6 3.6", "p_mic": "R 9 3.5 6 10.5 3|a:M 6 11 C 6 18.5 18 18.5 18 11 M 12 17 L 12 20.5 M 9 20.5 L 15 20.5",
    "p_url": "R 3.5 4 11 10 1|M 4 12 L 7.5 8.5 L 11 12|a:O 16 16 5 5|a:M 11 16 L 21 16 M 16 11 C 13.5 14 13.5 18 16 21 C 18.5 18 18.5 14 16 11", "p_embed": "M 13 20.5 L 5 20.5 L 5 3.5 L 13 3.5 L 17 7.5 L 17 10|a:R 12 13 9 8 0.8|a:M 14.5 17 L 18.5 17 M 16.5 15 L 16.5 19",
    "p_crop": "M 7 3 L 7 17 L 21 17|a:M 3 7 L 17 7 L 17 21", "p_replaceimg": "R 3.5 4 13 11 1|M 4 13 L 8 9 L 12 13|a:M 11 20.5 L 19.5 20.5 M 17 18 L 19.8 20.5 L 17 23", "p_drawtable": "R 3.5 4 14 14 0.6|M 3.5 9 L 17.5 9 M 10.5 4 L 10.5 18|a:M 13 21 L 14 17.5 L 19.5 12 L 22 14.5 L 16.5 20 Z",
    # draw
    "p_cursor": "s:M 6 3.5 L 6 18 L 10 14.4 L 12.6 20.4 L 15 19.4 L 12.4 13.5 L 17.6 13 Z|M 6 3.5 L 6 18 L 10 14.4 L 12.6 20.4 L 15 19.4 L 12.4 13.5 L 17.6 13 Z", "p_laser": "A:O 7 17 3 3|a:M 10 14 L 20 4 M 7 11 L 7 9 M 13 17 L 15 17 M 3.5 13.5 L 2.5 12.5",
    "p_pen": "M 4 20 L 5.5 15 L 16 4.5 L 19.5 8 L 9 18.5 Z M 14 6.5 L 17.5 10|A:M 4 20 L 5 16.8 L 7.2 19 Z", "p_pencil": "M 4 20 L 5 15.5 L 15.5 5 L 19 8.5 L 8.5 19 Z|a:M 6 17 L 16.5 6.5", "p_marker": "s:M 7 15 L 14.5 4.5 L 19.5 8 L 12 18.5 Z|M 7 15 L 14.5 4.5 L 19.5 8 L 12 18.5 Z L 7 18 Z|a:M 3.5 21 L 16 21",
    "p_eraser": "s:M 4 15 L 13 6 L 19 12 L 11 20 L 8.5 20 Z|M 4 15 L 13 6 L 19 12 L 11 20 L 8.5 20 Z|a:M 9 10.5 L 14.8 16.3 M 11 20 L 20 20", "p_line": "a:M 4.5 19.5 L 19.5 4.5", "p_arrow": "a:M 4.5 19.5 L 19 5 M 12 5 L 19 5 L 19 12",
    "p_rect": "a:R 3.5 6 17 12 0", "p_round": "a:R 3.5 6 17 12 4", "p_ellipse": "a:O 12 12 8.5 6.5", "p_triangle": "a:M 12 4.5 L 20.5 19 L 3.5 19 Z", "p_freeform": "a:M 4 16 C 5 4 10 6 11 11 C 12 16 16 18 20 7",
    "p_width": "M 4 6 L 20 6|f:R 4 10 16 2.4 0|A:R 4 16 16 4 0", "p_dash": "M 4 7 L 20 7|a:M 4 12 L 7 12 M 10 12 L 13 12 M 16 12 L 19 12|M 4 17 L 5 17 M 8 17 L 9 17 M 12 17 L 13 17 M 16 17 L 17 17 M 20 17 L 20.6 17",
    "p_alpha": _BOX + "|s:R 4 4 8 8 0|s:R 12 12 8 8 0", "p_effects": "s:R 8 8 12 12 2|a:R 4 4 12 12 2", "p_strokecolor": "M 5.5 15 L 15.5 4.5 L 19 8 L 9 17.5 L 5 18.5 Z|A:R 4 20 16 2.6 0.5",
    # design
    "p_theme": SLIDE + "|A:R 6 8 4 4 0|s:R 11 8 4 4 0|a:M 6 15 L 18 15", "p_colors": "a:O 12 12 8.5 8.5|A:O 8.5 9.5 1.6 1.6 O 14 7.8 1.6 1.6|O 16.6 13 1.6 1.6|O 9 15 1.6 1.6", "p_fonts": "t:8.5 11.5 16 b A|t:17 13.5 13 a a",
    "p_themenew": SLIDE + "|a:M 12 8.5 L 12 15 M 8.8 11.8 L 15.2 11.8", "p_themesave": SLIDE + "|a:M 12 8 L 12 14.5 M 9.5 12.3 L 12 14.8 L 14.5 12.3", "p_themeopen": SLIDE + "|a:M 12 15 L 12 8.7 M 9.5 11 L 12 8.5 L 14.5 11",
    "p_back": "s:R 3.5 5.5 17 12.5 1|" + SLIDE + "|a:M 3.5 15 L 13 5.5 M 8 18 L 20.5 5.5 M 15 18 L 20.5 12.5", "p_size43": "a:R 5 5 14 11 0.6|t:12 20 6 b 4:3", "p_size169": "a:R 3 6 18 10 0.6|t:12 20 6 b 16:9",
    "p_sizecustom": "R 5 7 14 10 0.6|a:M 5 4 L 19 4 M 5 2.8 L 5 5.2 M 19 2.8 L 19 5.2 M 21.5 7 L 21.5 17", "p_portrait": "a:R 7 3.5 10 17 1", "p_landscape": "a:R 3.5 7 17 10 1", "p_magic": "M 4 20 L 14 10|a:M 16 3 L 17 6 L 20 7 L 17 8 L 16 11 L 15 8 L 12 7 L 15 6 Z",
    # transitions and animations
    "p_t_none": SLIDE + "|M 8 8 L 16 15.5 M 16 8 L 8 15.5", "p_t_fade": SLIDE + "|s:R 3.5 5.5 8.5 12.5 0|A:R 3.5 5.5 3.5 12.5 0", "p_t_push": "R 3 6 8 12 0.6|a:R 13 6 8 12 0.6|a:M 19 12 L 15 12 M 16.8 10 L 14.8 12 L 16.8 14",
    "p_t_wipe": SLIDE + "|s:R 12 5.5 8.5 12.5 0|a:M 12 4 L 12 19.5", "p_t_split": SLIDE + "|a:M 10 12 L 6 12 M 7.8 10.2 L 6 12 L 7.8 13.8 M 14 12 L 18 12 M 16.2 10.2 L 18 12 L 16.2 13.8|M 12 5.5 L 12 18",
    "p_t_reveal": SLIDE + "|s:M 3.5 18 L 12 5.5 L 20.5 5.5 L 20.5 18 Z", "p_t_bars": SLIDE + "|A:R 5 5.5 1.5 12.5 0|A:R 8.5 5.5 2.5 12.5 0|A:R 13 5.5 1.2 12.5 0|A:R 16.5 5.5 2 12.5 0", "p_t_shape": SLIDE + "|a:O 12 11.8 4.2 4.2",
    "p_t_uncover": SLIDE + "|s:M 9 5.5 L 20.5 5.5 L 20.5 18 L 9 18 Z|a:M 14 12 L 18 12 M 16 10 L 18 12 L 16 14", "p_t_cover": SLIDE + "|A:R 3.5 5.5 9 12.5 0", "p_t_flash": "a:M 13 3 L 6 13 L 11 13 L 9.5 21 L 18 10 L 12.5 10 Z",
    "p_applyall": "R 3.5 4 8 6 0.6|R 12.5 4 8 6 0.6|a:R 3.5 14 8 6 0.6|a:R 12.5 14 8 6 0.6", "p_play": "s:M 7 4.5 L 19 12 L 7 19.5 Z|a:M 7 4.5 L 19 12 L 7 19.5 Z", "p_duration": "O 12 13 7.5 7.5|a:M 12 8.5 L 12 13 L 15 13|M 10 3 L 14 3",
    "p_a_none": "M 5 5 L 19 19|" + _STAR, "p_a": "s:" + _STAR + "|a:" + _STAR, "p_addanim": "s:" + _STAR + "|a:" + _STAR + "|M 19.5 15.5 L 19.5 21.5 M 16.5 18.5 L 22.5 18.5", "p_animpane": "R 3.5 4 17 16 1|a:M 7 8 L 12 8 M 10 12 L 16 12 M 13 16 L 18 16",
    "p_trigger": "a:M 12.5 3 L 6 13 L 11 13 L 10 21 L 17.5 10.5 L 12.5 10.5 Z", "p_path": "M 4.5 18 C 8 4 14 22 19 7|A:O 4.5 18 1.8 1.8|a:M 15.5 8.5 L 19.3 6 L 20.5 10.2",
    # show
    "p_fromstart": "R 3 5 18 12 1|a:M 10 8 L 15 11 L 10 14 Z|M 12 17 L 12 21 M 8 21 L 16 21", "p_fromhere": "R 3 5 18 12 1|a:M 7.5 8 L 7.5 14|a:M 11 8 L 16 11 L 11 14 Z|M 12 17 L 12 21 M 8 21 L 16 21", "p_customshow": "R 3 4 12 8 1|R 6 8.5 12 8 1|a:R 9 13 12 8 1",
    "p_presenter": "R 3 4 12 9 1|a:M 17 5 L 21 5 M 17 8 L 21 8 M 17 11 L 21 11|O 9 17 2 2|M 4.5 22 C 4.5 19 13.5 19 13.5 22", "p_rehearse": "O 12 13 7.5 7.5|a:M 12 9 L 12 13 L 15 15|M 10 3 L 14 3 M 18.5 6 L 20 7.5",
    "p_pause": "A:R 6.5 5 4 14 0.8|A:R 13.5 5 4 14 0.8", "p_stop": "A:R 6 6 12 12 1", "p_prev": "a:M 16 5 L 7.5 12 L 16 19 Z|M 5.5 5 L 5.5 19", "p_next": "a:M 8 5 L 16.5 12 L 8 19 Z|M 18.5 5 L 18.5 19", "p_black": "R 3.5 5 17 13 1|f:R 5 6.5 14 10 0", "p_white": "R 3.5 5 17 13 1",
    "p_grid": "R 4 4 7 7 0.6|a:R 13 4 7 7 0.6|R 4 13 7 7 0.6|R 13 13 7 7 0.6", "p_goto": SLIDE + "|t:12 12 9 ba #", "p_loop": "a:M 5 13 C 5 6 14 5 17 8.5 M 17.5 4.5 L 17.5 9 L 13 9|M 19 11 C 19 18 10 19 7 15.5 M 6.5 19.5 L 6.5 15 L 11 15",
    # views
    "p_v_normal": "R 3.5 5 17 14 1|M 8.5 5 L 8.5 19|a:R 11 8 7 6 0.4", "p_v_notes": "R 6 3.5 12 17 1|a:R 8.5 6 7 5 0.3|M 8.5 14 L 15.5 14 M 8.5 17 L 13 17", "p_v_reading": "M 12 6.5 C 9 4.5 6 4.5 3.5 5.5 L 3.5 18.5 C 6 17.5 9 17.5 12 19.5 C 15 17.5 18 17.5 20.5 18.5 L 20.5 5.5 C 18 4.5 15 4.5 12 6.5 Z|a:M 12 6.5 L 12 19.5",
    "p_notes": "R 4 4 16 16 1|a:M 7.5 14 L 16.5 14 M 7.5 17 L 13 17|M 4 11 L 20 11", "p_guides": SLIDE + "|a:M 12 3.5 L 12 7 M 12 9 L 12 12 M 12 14 L 12 17 M 12 19 L 12 20.5 M 2 11.7 L 5 11.7 M 7 11.7 L 10 11.7 M 14 11.7 L 17 11.7 M 19 11.7 L 22 11.7",
    "p_snap": "M 5 4 L 5 11 C 5 20.5 19 20.5 19 11 L 19 4 L 15 4 L 15 11 C 15 15.5 9 15.5 9 11 L 9 4 Z|a:M 5 8 L 9 8 M 15 8 L 19 8", "p_fit": SLIDE + "|a:M 7 11 L 7 8.5 L 9.5 8.5 M 14.5 8.5 L 17 8.5 L 17 11 M 17 12.8 L 17 15.3 L 14.5 15.3 M 9.5 15.3 L 7 15.3 L 7 12.8",
    "p_color": "A:O 9 9.5 4.5 4.5|s:O 15 9.5 4.5 4.5|O 12 15 4.5 4.5", "p_gray": "O 12 12 8 8|s:M 12 4 C 22.5 4 22.5 20 12 20 Z", "p_bw": "O 12 12 8 8|f:M 12 4 C 22.5 4 22.5 20 12 20 Z", "p_arrangewin": "R 3.5 4 8 16 0.8|a:R 13.5 4 7 7 0.8|a:R 13.5 13 7 7 0.8",
    "p_security": "M 12 3.5 L 19 6 L 19 12 C 19 17 15 19.5 12 21 C 9 19.5 5 17 5 12 L 5 6 Z|a:M 8.5 12 L 11 14.5 L 15.5 9.5", "p_final": "M 6 3.5 L 14.5 3.5 L 18.5 7.5 L 18.5 20.5 L 6 20.5 Z|a:M 9 13.5 L 11.5 16 L 16 10.5", "p_restrict": SLIDE + "|A:R 9 11 6 4.5 0.5|a:M 10 11 C 10 7.5 14 7.5 14 11",
    # AI
    "p_ai_outline": "M 9 6 L 20 6 M 11 12 L 20 12 M 11 18 L 20 18|a:M 5 3.5 L 5.9 5.6 L 8 6.5 L 5.9 7.4 L 5 9.5 L 4.1 7.4 L 2 6.5 L 4.1 5.6 Z", "p_ai_notes": "R 4 4 16 16 1|M 7.5 15 L 16.5 15 M 7.5 18 L 12 18|a:M 12 5.5 L 13 8 L 15.5 9 L 13 10 L 12 12.5 L 11 10 L 8.5 9 L 11 8 Z",
    "p_ai_image": "R 3.5 5 17 14 1|M 4 17 L 9 12 L 13 16|a:M 16 7 L 16.9 9.1 L 19 10 L 16.9 10.9 L 16 13 L 15.1 10.9 L 13 10 L 15.1 9.1 Z", "p_ai_slide": SLIDE + "|a:M 12 7.5 L 13.2 10.6 L 16.3 11.8 L 13.2 13 L 12 16.1 L 10.8 13 L 7.7 11.8 L 10.8 10.6 Z",
    "p_more": "f:O 6 12 1.6 1.6 O 12 12 1.6 1.6 O 18 12 1.6 1.6",
})
SHAPE_ICONS = PICTURE_ICONS   # what Insert > Icons offers


def outlines(name: str) -> Iterator[tuple[QPainterPath, str]]:
    """The layers of an icon as paths on a 24 x 24 grid, with "line", "white", "fill" or "soft"."""
    for layer in _layers(name):
        if layer[0] == "t":
            _s, x, y, size, flags, text = layer
            f = QFont("Arial")
            f.setPixelSize(100)
            f.setBold("b" in flags)
            p = QPainterPath()
            p.addText(QPointF(0, 0), f, text)
            r: QRectF = p.boundingRect()
            k = size / 100 * 1.15
            yield QTransform().translate(x, y).scale(k, k).translate(-r.center().x(), -r.center().y()).map(p), "fill"
        else:
            style, path = layer
            yield path, {"f": "fill", "A": "fill", "s": "soft", "w": "white"}.get(style, "line")


__all__ = ["ICONS", "SHAPE_ICONS", "icon", "outlines"]
