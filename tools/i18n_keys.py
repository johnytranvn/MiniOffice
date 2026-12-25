"""List every string passed to tr() in the source (used by tests/test_i18n.py and translators).

    python tools/i18n_keys.py            # print keys missing from minioffice/i18n/en.py
    python tools/i18n_keys.py --all      # print every key
"""
from __future__ import annotations

import ast
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def collect_keys(root: Path = ROOT / "minioffice") -> dict[str, list[str]]:
    keys: dict[str, list[str]] = {}
    for path in sorted(root.rglob("*.py")):
        if "i18n" in path.parts:
            continue
        tree = ast.parse(path.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == "tr" and node.args:
                arg = node.args[0]
                if isinstance(arg, ast.Constant) and isinstance(arg.value, str):
                    keys.setdefault(arg.value, []).append(f"{path.relative_to(ROOT)}:{node.lineno}")
    return keys


def main() -> None:
    sys.path.insert(0, str(ROOT))
    from minioffice.i18n.en import EN

    keys = collect_keys()
    show_all = "--all" in sys.argv
    for k, where in keys.items():
        if show_all or k not in EN:
            print(repr(k), "#", where[0])


if __name__ == "__main__":
    main()
