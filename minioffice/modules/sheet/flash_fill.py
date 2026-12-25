"""Flash fill (prototype): find a simple rule that turns the neighbouring cells into the typed examples."""
from __future__ import annotations

import re
from typing import Callable

Rule = Callable[[list[str]], str]
_WORD = re.compile(r"[^\W_]+", re.UNICODE)


def _pieces(text: str) -> list[tuple[str, Callable[[str], str]]]:
    """Every simple part of one source text, with the function that takes the same part of another text."""
    out: list[tuple[str, Callable[[str], str]]] = [(text, lambda s: s)]
    for sep in (" ", ",", ";", "@", ".", "-", "/", "_", "|", ":"):
        parts = [p.strip() for p in text.split(sep)]
        if len(parts) < 2:
            continue
        for i, p in enumerate(parts):
            for k in {i, i - len(parts)}:
                out.append((p, lambda s, k=k, sep=sep: (q[k] if -len(q) <= k < len(q) else "") if (q := [x.strip() for x in s.split(sep)]) else ""))
        out.append((sep.join(parts[1:]).strip(), lambda s, sep=sep: sep.join(s.split(sep)[1:]).strip()))
        out.append((sep.join(parts[:-1]).strip(), lambda s, sep=sep: sep.join(s.split(sep)[:-1]).strip()))
    words = _WORD.findall(text)
    if words:
        out.append(("".join(w[0] for w in words), lambda s: "".join(w[0] for w in _WORD.findall(s))))
        out.append((words[0][0], lambda s: (_WORD.findall(s) or [" "])[0][0].strip()))
        out.append((words[-1][0], lambda s: (_WORD.findall(s) or [" "])[-1][0].strip()))
    digits = "".join(re.findall(r"\d", text))
    if digits and digits != text:
        out.append((digits, lambda s: "".join(re.findall(r"\d", s))))
    for n in range(1, min(8, len(text))):
        out.append((text[:n], lambda s, n=n: s[:n]))
        out.append((text[-n:], lambda s, n=n: s[-n:]))
    result = []
    for value, fn in out:
        if not value:
            continue
        for case in (str, str.upper, str.lower, str.title):
            result.append((case(value), lambda s, fn=fn, case=case: case(fn(s))))
    return result


def _search(sources: list[str], target: str, depth: int = 0) -> list[list]:
    """Ways to build *target* as a sequence of source parts and short fixed texts."""
    if target == "":
        return [[]]
    if depth > 5:
        return []
    found = []
    seen = set()
    options = [(v, i, fn) for i, s in enumerate(sources) if s for v, fn in _pieces(s) if target.startswith(v)]
    options.sort(key=lambda o: -len(o[0]))
    for v, i, fn in options[:14]:
        if (v, i, len(found)) in seen:
            continue
        for rest in _search(sources, target[len(v):], depth + 1)[:6]:
            found.append([(i, fn), *rest])
        if len(found) > 60:
            return found
    m = re.match(r"[\W_]+", target)
    if m:
        for rest in _search(sources, target[m.end():], depth + 1)[:6]:
            found.append([m.group(0), *rest])
    return found


def infer(examples: list[tuple[list[str], str]]) -> Rule | None:
    """A rule that reproduces every example, or None. Rules that only return a constant are refused."""
    if not examples:
        return None

    def make(plan: list) -> Rule:
        return lambda src: "".join(p if isinstance(p, str) else p[1](src[p[0]]) for p in plan)

    sources, target = examples[0]
    for plan in _search(sources, target):
        if all(isinstance(p, str) for p in plan):
            continue
        rule = make(plan)
        try:
            if all(rule(s) == t for s, t in examples):
                return rule
        except (IndexError, TypeError):
            continue
    return None
