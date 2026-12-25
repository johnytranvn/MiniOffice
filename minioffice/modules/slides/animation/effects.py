"""Animation effects of a slide: a plain list in the program, a <p:timing> tree in the file.

Effects MiniPresentation does not know keep their XML and are written back unchanged; they are played as a fade.
"""
from __future__ import annotations

import copy
from dataclasses import dataclass, field, replace
from typing import Any

from minioffice.i18n import tr
from minioffice.modules.slides.oox import child, local, tag, xml

_FROM = {"b": tr("Từ dưới"), "t": tr("Từ trên"), "l": tr("Từ trái"), "r": tr("Từ phải")}
_SUBTYPE = {"b": 4, "t": 1, "l": 8, "r": 2}
_SPLIT = {"vert_in": 21, "horz_in": 26, "vert_out": 37, "horz_out": 42}

# key: (name, class, effect options, normal duration, preset number)
EFFECTS: dict[str, tuple[str, str, dict[str, str], float, int]] = {
    "appear": (tr("Xuất hiện"), "entr", {}, 0.01, 1),
    "fade": (tr("Mờ dần"), "entr", {}, 0.5, 10),
    "fly": (tr("Bay vào"), "entr", dict(_FROM), 0.5, 2),
    "float": (tr("Nổi lên"), "entr", {"up": tr("Nổi lên"), "down": tr("Hạ xuống")}, 1.0, 42),
    "split": (tr("Tách"), "entr", {"vert_in": tr("Dọc, khép vào"), "vert_out": tr("Dọc, mở ra"), "horz_in": tr("Ngang, khép vào"), "horz_out": tr("Ngang, mở ra")}, 0.5, 16),
    "wipe": (tr("Quét"), "entr", dict(_FROM), 0.5, 22),
    "zoom": (tr("Phóng to"), "entr", {}, 0.5, 53),
    "bounce": (tr("Nảy"), "entr", {}, 2.0, 26),
    "spin": (tr("Xoay tròn"), "emph", {"360": tr("Một vòng"), "-360": tr("Một vòng, ngược chiều"), "180": tr("Nửa vòng"), "90": tr("Phần tư vòng"), "720": tr("Hai vòng")}, 2.0, 8),
    "grow": (tr("Phóng to/thu nhỏ"), "emph", {"150": tr("Lớn hơn (150%)"), "400": tr("Rất lớn (400%)"), "50": tr("Nhỏ hơn (50%)"), "25": tr("Rất nhỏ (25%)")}, 2.0, 6),
    "path": (tr("Đường chuyển động"), "path", {"down": tr("Xuống"), "up": tr("Lên"), "left": tr("Sang trái"), "right": tr("Sang phải"), "circle": tr("Vòng tròn"),
                                               "wave": tr("Hình sóng")}, 2.0, 42),
}
EXITS = ("appear", "fade", "fly", "float", "split", "wipe", "zoom", "bounce")
PATHS = {"down": "M 0 0 L 0 0.25 E", "up": "M 0 0 L 0 -0.25 E", "left": "M 0 0 L -0.25 0 E", "right": "M 0 0 L 0.25 0 E",
         "circle": "M 0 0 C 0.069 0 0.125 0.056 0.125 0.125 C 0.125 0.194 0.069 0.25 0 0.25 C -0.069 0.25 -0.125 0.194 -0.125 0.125 C -0.125 0.056 -0.069 0 0 0 Z",
         "wave": "M 0 0 C 0.04 -0.1 0.08 -0.1 0.125 0 C 0.17 0.1 0.21 0.1 0.25 0 E"}
_PATH_ID = {"down": 42, "up": 64, "left": 35, "right": 63, "circle": 1, "wave": 40}
STARTS = {"click": tr("Khi nhấp chuột"), "with": tr("Cùng lúc với hiệu ứng trước"), "after": tr("Sau hiệu ứng trước")}


@dataclass
class Effect:
    sid: str
    kind: str = "appear"
    cls: str = "entr"                # entr, emph, exit, path
    start: str = "click"             # click, with, after
    duration: float = 0.5
    delay: float = 0.0
    option: str = ""
    para: int | None = None          # paragraph of the text, None = the whole object
    trigger: str = ""                # id of the object whose click starts it
    path: str = ""                   # motion path in fractions of the slide
    repeat: float = 1.0
    raw: Any = field(default=None, repr=False, compare=False)

    def label(self) -> str:
        if self.kind in EFFECTS:
            name = EFFECTS[self.kind][0]
        else:
            name = tr("Hiệu ứng khác")
        return name + (" (" + tr("thoát") + ")" if self.cls == "exit" else "")

    def copy(self, **kw: Any) -> "Effect":
        return replace(self, **kw)


def make(sid: str, kind: str, exit_: bool = False, **kw: Any) -> Effect:
    _n, cls, options, dur, _id = EFFECTS[kind]
    e = Effect(sid, kind, "exit" if exit_ else cls, duration=dur, option=next(iter(options), ""), **kw)
    if kind == "path":
        e.path = PATHS[e.option]
    return e


# ----------------------------------------------------------------- reading
def _timing(slide: Any) -> Any | None:
    return child(slide._element, "timing")


def _delay(ctn: Any) -> float:
    lst = child(ctn, "stCondLst")
    c = child(lst, "cond") if lst is not None else None
    v = c.get("delay", "0") if c is not None else "0"
    return int(v) / 1000 if v.lstrip("-").isdigit() else 0.0


def read(slide: Any) -> list[Effect]:
    t = _timing(slide)
    if t is None:
        return []
    out: list[Effect] = []
    for seq in t.iter(tag("p:seq")):
        ctn = child(seq, "cTn")
        trigger = ""
        if ctn is not None and ctn.get("nodeType") == "interactiveSeq":
            c = child(ctn, "stCondLst")
            tgt = next(c.iter(tag("p:spTgt")), None) if c is not None else None
            trigger = tgt.get("spid", "") if tgt is not None else ""
        for node in seq.iter(tag("p:cTn")):
            if node.get("presetClass") is None:
                continue
            e = _effect(node)
            if e is not None:
                e.trigger = trigger
                out.append(e)
    return out


def _effect(ctn: Any) -> Effect | None:
    tgt = next(ctn.iter(tag("p:spTgt")), None)
    if tgt is None:
        return None
    pid, cls, sub = int(ctn.get("presetID", 0)), ctn.get("presetClass"), int(ctn.get("presetSubtype", 0))
    rng = next(tgt.iter(tag("p:pRg")), None)
    durs = [int(c.get("dur")) for c in ctn.iter(tag("p:cTn")) if (c.get("dur") or "").isdigit() and int(c.get("dur")) > 1]
    e = Effect(tgt.get("spid", ""), "other", cls, {"clickEffect": "click", "withEffect": "with", "afterEffect": "after"}.get(ctn.get("nodeType"), "click"),
               max(durs, default=10) / 1000, _delay(ctn), "", int(rng.get("st")) if rng is not None else None, raw=copy.deepcopy(ctn.getparent()))
    if (ctn.get("repeatCount") or "").isdigit():
        e.repeat = int(ctn.get("repeatCount")) / 1000
    if cls in ("entr", "exit"):
        k = {1: "appear", 10: "fade", 2: "fly", 42: "float", 47: "float", 16: "split", 22: "wipe", 53: "zoom", 23: "zoom", 26: "bounce"}.get(pid)
        if k is None:
            return e
        e.kind = k
        if k in ("fly", "wipe"):
            e.option = next((o for o, v in _SUBTYPE.items() if v == sub), "")
            if not e.option:
                e.kind = "other"
        elif k == "float":
            e.option = "up" if pid == 42 else "down"
        elif k == "split":
            e.option = next((o for o, v in _SPLIT.items() if v == sub), "vert_in")
        elif k == "bounce":
            e.duration = round(e.duration / 0.91, 2)       # the longest part of the effect lasts 91 % of it
    elif cls == "emph":
        if pid == 8:
            rot = next(ctn.iter(tag("p:animRot")), None)
            e.kind, e.option = "spin", str(round(int(rot.get("by", 21600000)) / 60000)) if rot is not None else "360"
        elif pid == 6:
            by = next(ctn.iter(tag("p:by")), None)
            e.kind, e.option = "grow", str(round(int(by.get("x", 150000)) / 1000)) if by is not None else "150"
    elif cls == "path":
        m = next(ctn.iter(tag("p:animMotion")), None)
        if m is not None:
            e.kind, e.path = "path", m.get("path", "")
            e.option = next((k for k, v in PATHS.items() if v.split()[:6] == e.path.split()[:6] and len(v.split()) == len(e.path.split())), "custom")
    return e


# ----------------------------------------------------------------- writing
class _Ids:
    def __init__(self) -> None:
        self.n = 0

    def __call__(self) -> int:
        self.n += 1
        return self.n


def _tgt(e: Effect) -> str:
    inner = f'<p:txEl><p:pRg st="{e.para}" end="{e.para}"/></p:txEl>' if e.para is not None else ""
    return f'<p:tgtEl><p:spTgt spid="{e.sid}">{inner}</p:spTgt></p:tgtEl>'


def _bhvr(e: Effect, ids: _Ids, dur: float, attrs: tuple[str, ...] = (), delay: float | None = None, extra: str = "", add: str = "") -> str:
    names = "<p:attrNameLst>" + "".join(f"<p:attrName>{a}</p:attrName>" for a in attrs) + "</p:attrNameLst>" if attrs else ""
    cond = f'<p:stCondLst><p:cond delay="{round(delay * 1000)}"/></p:stCondLst>' if delay is not None else ""
    return f'<p:cBhvr{add}><p:cTn id="{ids()}" dur="{max(1, round(dur * 1000))}"{extra}>{cond}</p:cTn>{_tgt(e)}{names}</p:cBhvr>'


def _anim(e: Effect, ids: _Ids, attr: str, a: str, b: str, dur: float, delay: float | None = None, fmla: str = "") -> str:
    f = f' fmla="{fmla}"' if fmla else ""
    return (f'<p:anim calcmode="lin" valueType="num">{_bhvr(e, ids, dur, (attr,), delay, " fill=" + chr(34) + "hold" + chr(34), " additive=" + chr(34) + "base" + chr(34))}'
            f'<p:tavLst><p:tav tm="0"{f}><p:val><p:strVal val="{a}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="{b}"/></p:val></p:tav></p:tavLst></p:anim>')


def _show(e: Effect, ids: _Ids, visible: bool, delay: float) -> str:
    fill = ' fill="hold"'
    return (f'<p:set>{_bhvr(e, ids, 0.001, ("style.visibility",), delay, fill)}<p:to><p:strVal val="{"visible" if visible else "hidden"}"/></p:to></p:set>')


def _filter(e: Effect, ids: _Ids, name: str, dur: float | None = None, delay: float | None = None) -> str:
    return f'<p:animEffect transition="{"out" if e.cls == "exit" else "in"}" filter="{name}">{_bhvr(e, ids, dur or e.duration, (), delay)}</p:animEffect>'


def _behaviours(e: Effect, ids: _Ids) -> tuple[str, int, int]:
    """(XML of the behaviours, preset number, preset subtype)."""
    out, d, k = e.cls == "exit", e.duration, e.kind
    pid, sub, body = EFFECTS[k][4], 0, ""
    a_b = lambda attr, off, base: _anim(e, ids, attr, *((base, off) if out else (off, base)), d)  # noqa: E731
    if k == "fade":
        body = _filter(e, ids, "fade")
    elif k == "fly":
        sub = _SUBTYPE[e.option]
        body = a_b("ppt_x", {"l": "0-#ppt_w/2", "r": "1+#ppt_w/2"}.get(e.option, "#ppt_x"), "#ppt_x") + \
            a_b("ppt_y", {"t": "0-#ppt_h/2", "b": "1+#ppt_h/2"}.get(e.option, "#ppt_y"), "#ppt_y")
    elif k == "float":
        pid = 42 if e.option == "up" else 47
        body = _filter(e, ids, "fade") + a_b("ppt_x", "#ppt_x", "#ppt_x") + a_b("ppt_y", "#ppt_y+.1" if e.option == "up" else "#ppt_y-.1", "#ppt_y")
    elif k == "split":
        sub = _SPLIT[e.option]
        body = _filter(e, ids, {"vert_in": "barn(inVertical)", "vert_out": "barn(outVertical)", "horz_in": "barn(inHorizontal)", "horz_out": "barn(outHorizontal)"}[e.option])
    elif k == "wipe":
        sub = _SUBTYPE[e.option]
        body = _filter(e, ids, f"wipe({ {'b': 'down', 't': 'up', 'l': 'left', 'r': 'right'}[e.option] })")
    elif k == "zoom":
        sub = 32 if out else 16
        body = a_b("ppt_w", "0", "#ppt_w" if not out else "ppt_w") + a_b("ppt_h", "0", "#ppt_h" if not out else "ppt_h") + _filter(e, ids, "fade")
    elif k == "bounce":
        # falls from above and bounces with less and less height
        body = _filter(e, ids, "wipe(down)", d * 0.29, 0.0) + _anim(e, ids, "ppt_x", *(("#ppt_x", "#ppt_x+0.25") if out else ("#ppt_x-0.25", "#ppt_x")), d * 0.91, 0.0)
        at = 0.0
        for share, height in ((0.332, 0.5), (0.332, 1 / 3), (0.166, 1 / 9), (0.082, 1 / 27)):
            body += _anim(e, ids, "ppt_y", f"#ppt_y-sin(pi*$)*{height:.4f}", "#ppt_y", d * share, at * d, f"#ppt_y-sin(pi*$)*{height:.4f}")
            at += share
    elif k == "spin":
        body = f'<p:animRot by="{round(float(e.option) * 60000)}">{_bhvr(e, ids, d, ("r",), None, " fill=" + chr(34) + "hold" + chr(34))}</p:animRot>'
    elif k == "grow":
        s = round(float(e.option) * 1000)
        body = f'<p:animScale>{_bhvr(e, ids, d, (), None, " fill=" + chr(34) + "hold" + chr(34))}<p:by x="{s}" y="{s}"/></p:animScale>'
    elif k == "path":
        pid = _PATH_ID.get(e.option, 0)
        body = (f'<p:animMotion origin="layout" path="{e.path or PATHS["down"]}" pathEditMode="relative" ptsTypes="">'
                f'{_bhvr(e, ids, d, ("ppt_x", "ppt_y"), None, " fill=" + chr(34) + "hold" + chr(34))}</p:animMotion>')
    if e.cls == "entr":
        body = _show(e, ids, True, 0.0) + body
    elif out:
        body += _show(e, ids, False, max(0.0, d - 0.001))
    return body, pid, sub


def _node(e: Effect, ids: _Ids) -> str:
    node = {"click": "clickEffect", "with": "withEffect", "after": "afterEffect"}[e.start]
    if e.kind == "other" and e.raw is not None:
        from lxml import etree

        raw = copy.deepcopy(e.raw)
        for c in raw.iter(tag("p:cTn")):
            c.set("id", str(ids()))
        c = child(raw, "cTn")
        c.set("nodeType", node)
        cond = child(child(c, "stCondLst"), "cond") if child(c, "stCondLst") is not None else None
        if cond is not None:
            cond.set("delay", str(round(e.delay * 1000)))
        return etree.tostring(raw, encoding="unicode")
    n = ids()
    body, pid, sub = _behaviours(e, ids)
    rep = f' repeatCount="{round(e.repeat * 1000)}"' if e.repeat > 1 else ""
    acc = ' accel="50000" decel="50000"' if e.kind == "path" else ""
    return (f'<p:par><p:cTn id="{n}" presetID="{pid}" presetClass="{e.cls}" presetSubtype="{sub}"{acc}{rep} fill="hold" grpId="0" nodeType="{node}">'
            f'<p:stCondLst><p:cond delay="{round(e.delay * 1000)}"/></p:stCondLst><p:childTnLst>{body}</p:childTnLst></p:cTn></p:par>')


def groups(effects: list[Effect]) -> list[list[list[Effect]]]:
    """Clicks -> steps that follow each other -> effects that run together."""
    out: list[list[list[Effect]]] = []
    for e in effects:
        if e.start == "click" or not out:
            out.append([[e]])
        elif e.start == "after":
            out[-1].append([e])
        else:
            out[-1][-1].append(e)
    return out


def _sequence(effects: list[Effect], ids: _Ids, main: bool, seq_id: int) -> str:
    clicks = []
    for i, click in enumerate(groups(effects)):
        steps, at = [], 0.0
        auto = main and i == 0 and click[0][0].start != "click"
        n = ids()
        for step in click:
            m = ids()
            steps.append(f'<p:par><p:cTn id="{m}" fill="hold"><p:stCondLst><p:cond delay="{round(at * 1000)}"/></p:stCondLst><p:childTnLst>'
                         + "".join(_node(e, ids) for e in step) + "</p:childTnLst></p:cTn></p:par>")
            at += max(e.delay + e.duration * max(1, e.repeat) for e in step)
        begin = f'<p:cond evt="onBegin" delay="0"><p:tn val="{seq_id}"/></p:cond>' if auto else ""
        first = "indefinite" if main else "0"
        clicks.append(f'<p:par><p:cTn id="{n}" fill="hold"><p:stCondLst><p:cond delay="{first}"/>{begin}</p:stCondLst><p:childTnLst>{"".join(steps)}</p:childTnLst></p:cTn></p:par>')
    return "".join(clicks)


def write(slide: Any, effects: list[Effect]) -> None:
    root, old = slide._element, _timing(slide)
    media = _media_nodes(old)
    if old is not None:
        root.remove(old)
    if not effects and not media:
        return
    ids = _Ids()
    top = ids()
    seqs = ""
    main = [e for e in effects if not e.trigger]
    if main:
        n = ids()
        seqs += (f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="{n}" dur="indefinite" nodeType="mainSeq"><p:childTnLst>{_sequence(main, ids, True, n)}</p:childTnLst></p:cTn>'
                 '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
                 '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>')
    for trig in dict.fromkeys(e.trigger for e in effects if e.trigger):
        n = ids()
        cond = f'<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="{trig}"/></p:tgtEl></p:cond>'
        inner = _sequence([e for e in effects if e.trigger == trig], ids, False, n)
        seqs += (f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="{n}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">'
                 f'<p:stCondLst>{cond}</p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst>{inner}</p:childTnLst></p:cTn>'
                 f'<p:nextCondLst>{cond}</p:nextCondLst></p:seq>')
    builds, seen = "", set()
    paras = {e.sid for e in effects if e.para is not None}
    for e in effects:
        if e.sid not in seen and _is_sp(slide, e.sid):
            seen.add(e.sid)
            builds += f'<p:bldP spid="{e.sid}" grpId="0"' + (' build="p"/>' if e.sid in paras else ' animBg="1"/>')
    new = xml(f'<p:timing><p:tnLst><p:par><p:cTn id="{top}" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>{seqs}</p:childTnLst></p:cTn></p:par></p:tnLst>'
              + (f"<p:bldLst>{builds}</p:bldLst>" if builds else "") + "</p:timing>")
    holder = child(child(child(new, "tnLst")[0], "cTn"), "childTnLst")
    for m in media:
        for c in m.iter(tag("p:cTn")):
            c.set("id", str(ids()))
        holder.append(m)
    ext = child(root, "extLst")
    if ext is not None:
        ext.addprevious(new)
    else:
        root.append(new)


def _media_nodes(timing: Any | None) -> list[Any]:
    """<p:video>/<p:audio> nodes tell PowerPoint how media is played: kept."""
    return [copy.deepcopy(n) for n in timing.iter(tag("p:video"), tag("p:audio"))] if timing is not None else []


def _is_sp(slide: Any, sid: str) -> bool:
    return any(local(s) == "sp" and any(c.get("id") == sid for c in s.iter(tag("p:cNvPr"))) for s in slide._element.cSld.spTree)


def prune(slide: Any) -> None:
    """Forget effects of objects that no longer exist."""
    effects = read(slide)
    if not effects:
        return
    have = {c.get("id") for c in slide._element.cSld.spTree.iter(tag("p:cNvPr"))}
    keep = [e for e in effects if e.sid in have and (not e.trigger or e.trigger in have)]
    if len(keep) != len(effects):
        write(slide, keep)
