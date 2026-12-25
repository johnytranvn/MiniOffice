"""Offline layout suggestions: rules that place the objects of a slide in tidy ways."""
from __future__ import annotations

import math
from typing import Any

from minioffice.i18n import tr
from minioffice.modules.slides import objects
from minioffice.modules.slides.oox import local
from minioffice.modules.slides.render import Frame, placeholder, shape_id


def parts(slide: Any, renderer: Any, own: Any) -> tuple[Any | None, list[Any]]:
    """(title, the other objects a person would arrange)."""
    title, rest = None, []
    for e in objects.objects(slide):
        ph = placeholder(e)
        kind = ph.get("type", "obj") if ph is not None else ""
        if kind in ("title", "ctrTitle") and title is None:
            title = e
        elif kind not in ("dt", "ftr", "sldNum") and not objects.is_hidden(e) and local(e) != "cxnSp":
            rest.append(e)
    return title, rest


def _fit(e: Any, box: Frame, now: Frame) -> Frame:
    """Pictures keep their proportions, everything else fills the box."""
    if objects.kind_of(objects.core(e)) in ("picture", "video", "audio", "smartart", "group", "object") and now.w and now.h:
        k = min(box.w / now.w, box.h / now.h)
        w, h = now.w * k, now.h * k
        return Frame(box.x + (box.w - w) / 2, box.y + (box.h - h) / 2, w, h, now.rot, now.flip_h, now.flip_v)
    return Frame(box.x, box.y, box.w, box.h, now.rot, now.flip_h, now.flip_v)


def _cells(x: float, y: float, w: float, h: float, n: int, cols: int, gap: float) -> list[Frame]:
    rows = math.ceil(n / cols)
    cw, ch = (w - gap * (cols - 1)) / cols, (h - gap * (rows - 1)) / rows
    out = []
    for i in range(n):
        r, c = divmod(i, cols)
        left = n - r * cols
        shift = (w - (left * cw + (left - 1) * gap)) / 2 if left < cols else 0
        out.append(Frame(x + shift + c * (cw + gap), y + r * (ch + gap), cw, ch))
    return out


def suggest(slide: Any, renderer: Any, own: Any, size: tuple[float, float]) -> list[tuple[str, dict[str, Frame]]]:
    """[(name, {object id: frame})]"""
    w, h = size
    title, rest = parts(slide, renderer, own)
    m, gap = w * 0.06, w * 0.025
    now = {shape_id(e): renderer.frame(e, own) for e in ([title] if title is not None else []) + rest}
    out: list[tuple[str, dict[str, Frame]]] = []

    def add(name: str, t: Frame, boxes: list[Frame]) -> None:
        d = {shape_id(e): _fit(e, b, now[shape_id(e)]) for e, b in zip(rest, boxes)}
        if title is not None:
            d[shape_id(title)] = t
        if d:
            out.append((name, d))

    top = Frame(m, h * 0.06, w - 2 * m, h * 0.14)
    y, bh = (h * 0.24, h * 0.66) if title is not None else (h * 0.08, h * 0.82)
    n = len(rest)
    if n == 0:
        if title is not None:
            add(tr("Tiêu đề ở giữa"), Frame(m, h * 0.36, w - 2 * m, h * 0.28), [])
            add(tr("Tiêu đề phía trên"), top, [])
            add(tr("Tiêu đề phía dưới"), Frame(m, h * 0.68, w - 2 * m, h * 0.2), [])
        return out
    add(tr("Các cột đều nhau") if n > 1 else tr("Một khối lớn"), top, _cells(m, y, w - 2 * m, bh, n, min(n, 4), gap))
    side = Frame(m, h * 0.12, w * 0.28, h * 0.76)
    if title is not None:
        x = m + side.w + gap * 1.5
        add(tr("Tiêu đề bên trái"), side, _cells(x, h * 0.1, w - m - x, h * 0.8, n, max(1, math.ceil(n / 2)) if n > 2 else 1, gap))
        add(tr("Tiêu đề phía dưới"), Frame(m, h * 0.8, w - 2 * m, h * 0.13), _cells(m, h * 0.07, w - 2 * m, h * 0.69, n, min(n, 3), gap))
    if n > 1:
        big = (w - 2 * m - gap) * 0.6
        add(tr("Khối chính bên trái"), top, [Frame(m, y, big, bh), *_cells(m + big + gap, y, w - 2 * m - gap - big, bh, n - 1, 1, gap)])
        small = w - 2 * m - gap - big
        add(tr("Khối chính bên phải"), top, [Frame(m + small + gap, y, big, bh), *_cells(m, y, small, bh, n - 1, 1, gap)])
        add(tr("Xếp thành hàng"), top, _cells(m, y, w - 2 * m, bh, n, 1, gap * 0.7))
    if n > 2:
        add(tr("Lưới"), top, _cells(m, y, w - 2 * m, bh, n, math.ceil(math.sqrt(n)), gap))
    return out
