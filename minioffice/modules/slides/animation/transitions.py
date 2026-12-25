"""Slide transitions: reading and writing <p:transition>, and drawing them between two pictures."""
from __future__ import annotations

import io
import math
import random
import struct
import wave
from dataclasses import dataclass
from typing import Any

from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from PySide6.QtCore import QPointF, QRectF, Qt
from PySide6.QtGui import QColor, QPainter, QPainterPath, QPixmap

from minioffice.i18n import tr
from minioffice.modules.slides.oox import child, local, tag, xml

_SIDES = {"l": tr("Từ phải sang"), "r": tr("Từ trái sang"), "u": tr("Từ dưới lên"), "d": tr("Từ trên xuống")}
_CORNERS = {"lu": tr("Từ góc dưới phải"), "ru": tr("Từ góc dưới trái"), "ld": tr("Từ góc trên phải"), "rd": tr("Từ góc trên trái")}

# key: (name, effect options, normal duration in seconds)
TRANSITIONS: dict[str, tuple[str, dict[str, str], float]] = {
    "none": (tr("Không có"), {}, 0.0),
    "fade": (tr("Mờ dần"), {"smooth": tr("Mượt"), "black": tr("Qua màu đen")}, 0.7),
    "push": (tr("Đẩy"), {"u": _SIDES["u"], "l": _SIDES["l"], "r": _SIDES["r"], "d": _SIDES["d"]}, 1.0),
    "wipe": (tr("Quét"), dict(_SIDES), 1.0),
    "split": (tr("Tách"), {"vert_out": tr("Dọc, mở ra"), "vert_in": tr("Dọc, khép vào"), "horz_out": tr("Ngang, mở ra"), "horz_in": tr("Ngang, khép vào")}, 1.2),
    "reveal": (tr("Hé lộ"), {"r": tr("Mượt, từ trái"), "l": tr("Mượt, từ phải"), "r_black": tr("Qua đen, từ trái"), "l_black": tr("Qua đen, từ phải")}, 2.0),
    "bars": (tr("Thanh ngẫu nhiên"), {"vert": tr("Dọc"), "horz": tr("Ngang")}, 1.0),
    "shape": (tr("Hình khối"), {"circle": tr("Hình tròn"), "diamond": tr("Hình thoi"), "plus": tr("Dấu cộng"), "in": tr("Hộp thu vào"), "out": tr("Hộp mở ra")}, 1.2),
    "uncover": (tr("Lật mở"), {**_SIDES, **_CORNERS}, 1.0),
    "cover": (tr("Che phủ"), {**_SIDES, **_CORNERS}, 1.0),
    "flash": (tr("Chớp sáng"), {}, 0.7),
}
SOUNDS = {"click": tr("Tiếng tách"), "chime": tr("Tiếng chuông"), "whoosh": tr("Tiếng lướt")}


@dataclass
class Transition:
    kind: str = "none"
    option: str = ""
    duration: float = 0.7
    on_click: bool = True
    after: float | None = None      # seconds
    sound: str = ""                 # name shown in the file
    sound_rid: str = ""
    raw: Any = None                 # a kind MiniPresentation does not know: kept, played as a fade

    def label(self) -> str:
        return TRANSITIONS[self.kind][0] if self.kind in TRANSITIONS else tr("Kiểu khác")


def _node(slide: Any) -> Any | None:
    for c in slide._element:
        if local(c) == "transition" or (local(c) == "AlternateContent" and next(c.iter(tag("p:transition")), None) is not None):
            return c
    return None


def read(slide: Any) -> Transition:
    node = _node(slide)
    if node is None:
        return Transition()
    el = node if local(node) == "transition" else next(node.iter(tag("p:transition")))
    dur = el.get(tag("p14:dur"))
    t = Transition("none", "", int(dur) / 1000 if dur else {"slow": 1.5, "med": 0.75}.get(el.get("spd", "fast"), 0.5), el.get("advClick", "1") not in ("0", "false"),
                   int(el.get("advTm")) / 1000 if el.get("advTm") else None)
    snd = next(el.iter(tag("p:snd")), None)
    if snd is not None:
        t.sound, t.sound_rid = snd.get("name", "") or tr("Âm thanh"), snd.get(tag("r:embed"), "")
    e = next((c for c in el if local(c) not in ("sndAc", "extLst", "")), None)
    if e is None:
        return t
    k, d = local(e), e.get("dir", "")
    if k == "fade":
        t.kind, t.option = "fade", "black" if e.get("thruBlk") in ("1", "true") else "smooth"
    elif k in ("push", "wipe"):
        t.kind, t.option = k, d or "l"
    elif k == "split":
        t.kind, t.option = "split", f"{e.get('orient', 'horz')}_{d or 'out'}"
    elif k == "reveal":
        t.kind, t.option = "reveal", (d or "l") + ("_black" if e.get("thruBlk") in ("1", "true") else "")
    elif k == "randomBar":
        t.kind, t.option = "bars", d or "horz"
    elif k in ("circle", "diamond", "plus"):
        t.kind, t.option = "shape", k
    elif k == "zoom":
        t.kind, t.option = "shape", d or "out"
    elif k in ("pull", "cover"):
        t.kind, t.option = "uncover" if k == "pull" else "cover", d or "l"
    elif k == "flash":
        t.kind = "flash"
    else:
        t.kind, t.raw = "other", node
    return t


def write(slide: Any, t: Transition) -> None:
    root = slide._element
    old = _node(slide)
    if t.kind == "other" and t.raw is not None:
        for el in t.raw.iter(tag("p:transition")):
            _attrs(el, t)
        return
    if old is not None:
        root.remove(old)
    if t.kind == "none" and t.on_click and t.after is None and not t.sound_rid:
        return
    d = t.option or next(iter(TRANSITIONS[t.kind][1]), "")
    inner = {
        "none": "", "fade": '<p:fade thruBlk="1"/>' if d == "black" else "<p:fade/>", "push": f'<p:push dir="{d}"/>', "wipe": f'<p:wipe dir="{d}"/>',
        "bars": f'<p:randomBar dir="{d}"/>', "uncover": f'<p:pull dir="{d}"/>', "cover": f'<p:cover dir="{d}"/>', "flash": "<p14:flash/>",
    }.get(t.kind)
    if t.kind == "split":
        a, _s, b = d.partition("_")
        inner = f'<p:split orient="{a}" dir="{b}"/>'
    elif t.kind == "reveal":
        inner = f'<p14:reveal{" thruBlk=" + chr(34) + "1" + chr(34) if d.endswith("_black") else ""} dir="{d[0]}"/>'
    elif t.kind == "shape":
        inner = f'<p:zoom dir="{d}"/>' if d in ("in", "out") else f"<p:{d}/>"
    snd = f'<p:sndAc><p:stSnd><p:snd r:embed="{t.sound_rid}" name="{t.sound}"/></p:stSnd></p:sndAc>' if t.sound_rid else ""
    if t.kind == "none":
        node = xml(f"<p:transition>{snd}</p:transition>")
    else:
        plain = "<p:fade/>" if "p14:" in inner else inner
        node = xml(f'<mc:AlternateContent><mc:Choice Requires="p14"><p:transition p14:dur="1">{inner}{snd}</p:transition></mc:Choice>'
                   f'<mc:Fallback><p:transition>{plain}{snd}</p:transition></mc:Fallback></mc:AlternateContent>')
    for el in [node] if local(node) == "transition" else node.iter(tag("p:transition")):
        _attrs(el, t)
    at = child(root, "timing", "extLst")
    if at is not None:
        at.addprevious(node)
    else:
        root.append(node)


def _attrs(el: Any, t: Transition) -> None:
    if el.get(tag("p14:dur")) is not None:
        el.set(tag("p14:dur"), str(round(t.duration * 1000)))
    el.set("spd", "slow" if t.duration >= 1.2 else ("med" if t.duration >= 0.6 else "fast"))
    if t.on_click:
        el.attrib.pop("advClick", None)
    else:
        el.set("advClick", "0")
    if t.after is None:
        el.attrib.pop("advTm", None)
    else:
        el.set("advTm", str(round(t.after * 1000)))


# ------------------------------------------------------------------- sound
def add_sound(slide: Any, name: str, blob: bytes) -> str:
    """Embed a WAV file; returns the relationship id."""
    rtype = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio"
    part = next((p for p in slide.part.package.iter_parts() if p.content_type in ("audio/wav", "audio/x-wav") and p.blob == blob), None)
    if part is None:
        part = Part(PackURI(str(slide.part.package.next_partname("/ppt/media/audio%d.wav"))), "audio/wav", slide.part.package, blob)
    return slide.part.relate_to(part, rtype)


def builtin_sound(key: str) -> bytes:
    """Short sounds made on the spot, so nothing has to be shipped or licensed."""
    rate, length = 22050, {"click": 0.05, "chime": 0.9, "whoosh": 0.5}[key]
    rnd, low, out = random.Random(7), 0.0, []
    for i in range(int(rate * length)):
        t = i / rate
        if key == "chime":
            v = sum(math.sin(2 * math.pi * f * t) * a for f, a in ((880, 0.5), (1320, 0.3), (1760, 0.15))) * math.exp(-4 * t)
        elif key == "click":
            v = math.sin(2 * math.pi * 1800 * t) * math.exp(-90 * t)
        else:
            low += (rnd.uniform(-1, 1) - low) * (0.05 + 0.25 * math.sin(math.pi * t / length))
            v = low * math.sin(math.pi * t / length)
        out.append(struct.pack("<h", int(max(-1, min(1, v)) * 20000)))
    buf = io.BytesIO()
    with wave.open(buf, "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(rate)
        w.writeframes(b"".join(out))
    return buf.getvalue()


# ----------------------------------------------------------------- drawing
_DIR = {"l": (-1, 0), "r": (1, 0), "u": (0, -1), "d": (0, 1), "lu": (-1, -1), "ru": (1, -1), "ld": (-1, 1), "rd": (1, 1)}


def ease(t: float) -> float:
    return t * t * (3 - 2 * t)


def paint(p: QPainter, r: QRectF, old: QPixmap | None, new: QPixmap, tr_: Transition, t: float) -> None:
    """One frame of the transition at progress 0..1."""
    t = max(0.0, min(1.0, t))
    src = lambda pm: QRectF(pm.rect())  # noqa: E731
    k, o = tr_.kind, tr_.option

    def pic(pm: QPixmap | None, at: QRectF, alpha: float = 1.0) -> None:
        if pm is None:
            p.fillRect(at, QColor(0, 0, 0, round(255 * alpha)))
        else:
            p.setOpacity(alpha)
            p.drawPixmap(at, pm, src(pm))
            p.setOpacity(1.0)

    p.save()
    p.setClipRect(r)
    if t >= 1 or k == "none":
        pic(new, r)
    elif k in ("fade", "other") and o != "black":
        pic(old, r)
        pic(new, r, t)
    elif k == "fade" or (k == "reveal" and o.endswith("black")):
        p.fillRect(r, Qt.GlobalColor.black)
        pic(old if t < 0.5 else new, r, abs(1 - 2 * t))
    elif k == "flash":
        pic(old if t < 0.35 else new, r)
        a = t / 0.35 if t < 0.35 else 1 - (t - 0.35) / 0.65
        p.fillRect(r, QColor(255, 255, 255, round(255 * max(0.0, min(1.0, a)))))
    elif k in ("push", "cover", "uncover"):
        dx, dy = _DIR.get(o or "l", (-1, 0))
        e = ease(t)
        move, rest = QPointF(dx * r.width(), dy * r.height()), 1 - e
        if k == "push":
            pic(old, r.translated(move * e))
            pic(new, r.translated(move * -rest))
        elif k == "cover":
            pic(old, r)
            pic(new, r.translated(move * -rest))
        else:
            pic(new, r)
            pic(old, r.translated(move * e))
    elif k == "reveal":
        d = 1 if o.startswith("r") else -1
        pic(old, r.translated(d * r.width() * 0.08 * t, 0), 1.0)
        pic(new, r.translated(-d * r.width() * 0.08 * (1 - t), 0), ease(t))
    else:
        pic(old, r)
        p.setClipPath(clip(r, k, o, t), Qt.ClipOperation.IntersectClip)
        pic(new, r)
    p.restore()


def clip(r: QRectF, kind: str, option: str, t: float) -> QPainterPath:
    """The part of the rectangle that is already uncovered (shared with the animations)."""
    path = QPainterPath()
    x, y, w, h, c = r.x(), r.y(), r.width(), r.height(), r.center()
    if kind == "wipe":
        path.addRect({"r": QRectF(x, y, w * t, h), "l": QRectF(x + w * (1 - t), y, w * t, h), "d": QRectF(x, y, w, h * t),
                      "u": QRectF(x, y + h * (1 - t), w, h * t)}.get(option, QRectF(x, y, w * t, h)))
    elif kind == "split":
        a, _s, b = option.partition("_")
        if b == "in":
            path.addRect(r)
            hole = QPainterPath()
            hole.addRect(QRectF(c.x() - w * (1 - t) / 2, y, w * (1 - t), h) if a == "vert" else QRectF(x, c.y() - h * (1 - t) / 2, w, h * (1 - t)))
            return path.subtracted(hole)
        path.addRect(QRectF(c.x() - w * t / 2, y, w * t, h) if a == "vert" else QRectF(x, c.y() - h * t / 2, w, h * t))
    elif kind == "bars":
        n, rnd = 60, random.Random(11)
        order = list(range(n))
        rnd.shuffle(order)
        for i in order[:round(n * t)]:
            path.addRect(QRectF(x + w * i / n, y, w / n + 0.6, h) if option != "horz" else QRectF(x, y + h * i / n, w, h / n + 0.6))
    elif kind == "shape":
        if option == "circle":
            path.addEllipse(c, math.hypot(w, h) / 2 * t, math.hypot(w, h) / 2 * t)
        elif option == "diamond":
            path.moveTo(c.x(), c.y() - h * t)
            for q in ((c.x() + w * t, c.y()), (c.x(), c.y() + h * t), (c.x() - w * t, c.y())):
                path.lineTo(*q)
            path.closeSubpath()
        elif option == "plus":
            path.addRect(QRectF(c.x() - w * t / 2, y, w * t, h))
            other = QPainterPath()
            other.addRect(QRectF(x, c.y() - h * t / 2, w, h * t))
            path = path.united(other)
        elif option == "in":
            path.addRect(r)
            hole = QPainterPath()
            hole.addRect(QRectF(c.x() - w * (1 - t) / 2, c.y() - h * (1 - t) / 2, w * (1 - t), h * (1 - t)))
            path = path.subtracted(hole)
        else:
            path.addRect(QRectF(c.x() - w * t / 2, c.y() - h * t / 2, w * t, h * t))
    else:
        path.addRect(r)
    return path
