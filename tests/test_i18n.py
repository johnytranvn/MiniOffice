"""Bilingual interface: every Vietnamese string in the code has an English translation."""
from __future__ import annotations

import re
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

from i18n_keys import collect_keys  # noqa: E402

from minioffice import i18n  # noqa: E402
from minioffice.i18n.en import EN  # noqa: E402

FIELD = re.compile(r"\{[^{}]*\}")


def test_every_key_translated():
    keys = collect_keys()
    assert len(keys) > 700
    missing = {k: v[0] for k, v in keys.items() if k not in EN}
    assert not missing, f"untranslated: {missing}"


def test_fields_match():
    for vi, en in EN.items():
        assert sorted(FIELD.findall(vi)) == sorted(FIELD.findall(en)), vi


def test_no_vietnamese_left_in_english():
    viet = re.compile(r"[ăâđêôơưĂÂĐÊÔƠƯàảãáạằẳẵắặầẩẫấậèẻẽéẹềểễếệìỉĩíịòỏõóọồổỗốộờởỡớợùủũúụừửữứựỳỷỹýỵ]")
    allowed = {"Ngôn ngữ / Language:", "Ngôn ngữ mới sẽ được áp dụng"}
    bad = [en for vi, en in EN.items() if viet.search(en) and not any(en.startswith(a) for a in allowed)]
    assert not bad, bad


def test_tr_switches_language():
    try:
        i18n.set_language("en")
        assert i18n.tr("Lưu") == "Save"
        assert i18n.tr("Trang {n}/{total}", n=2, total=5) == "Page 2/5"
        assert i18n.tr("chuỗi chưa dịch") == "chuỗi chưa dịch"  # falls back to the source
        i18n.set_language("vi")
        assert i18n.tr("Lưu") == "Lưu"
        assert i18n.tr("Trang {n}/{total}", n=2, total=5) == "Trang 2/5"
    finally:
        i18n.set_language("vi")


def test_unknown_language_falls_back():
    i18n.set_language("xx")
    assert i18n.language() == "vi"


@pytest.mark.parametrize("lang", ["en", "vi"])
def test_app_starts_in_language(lang, tmp_path):
    """Start the whole UI in a fresh process (module-level strings are translated at import)."""
    import os
    import subprocess

    code = (
        "import sys;from PySide6.QtWidgets import QApplication;a=QApplication([]);"
        "from minioffice.ui.main_window import MainWindow;from minioffice.modules.writer.widget import WriterTab;"
        "w=MainWindow();t=WriterTab();w._add_tab(t);"
        "print('|'.join([w.menuBar().actions()[0].text(), t.ribbon.tabs.tabText(1), t.ribbon.tabs.tabText(4),"
        " w.tabs.tabText(1)]))"
    )
    env = dict(os.environ, MINIOFFICE_LANG=lang, MINIOFFICE_HOME=str(tmp_path), QT_QPA_PLATFORM="offscreen")
    out = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, encoding="utf-8",
                         errors="replace", timeout=120, cwd=str(ROOT), env=env)
    assert out.returncode == 0, out.stderr
    line = out.stdout.strip().splitlines()[-1]
    if lang == "en":
        assert line.startswith("&File|Home|Layout|Document"), line
    else:
        assert line.startswith("&Tệp|Trang đầu|Bố cục|Văn bản"), line
