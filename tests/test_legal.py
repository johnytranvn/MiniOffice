"""License, disclaimer and third-party notices ship with the program and show in About."""
from __future__ import annotations

import importlib.util
import re
from pathlib import Path

from minioffice import APP_VERSION

ROOT = Path(__file__).resolve().parents[1]


def _build_module():
    spec = importlib.util.spec_from_file_location("build_exe", ROOT / "build" / "build_exe.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def test_license_files():
    lic = (ROOT / "LICENSE").read_text(encoding="utf-8")
    assert "GNU AFFERO GENERAL PUBLIC LICENSE" in lic and "Disclaimer of Warranty" in lic and "END OF TERMS" in lic
    # Inno Setup reads the text as UTF-8 only when it starts with a byte order mark
    assert (ROOT / "DISCLAIMER.txt").read_bytes().startswith(b"\xef\xbb\xbf")


def test_every_requirement_is_listed():
    notices = (ROOT / "THIRD_PARTY_NOTICES.md").read_text(encoding="utf-8").lower()
    for line in (ROOT / "requirements.txt").read_text(encoding="utf-8").splitlines():
        m = re.match(r"([\w.-]+)==", line)
        if m:
            assert m.group(1).lower() in notices, m.group(1)


def test_versions_agree():
    assert f"Personal {APP_VERSION}" in (ROOT / "README.md").read_text(encoding="utf-8").splitlines()[0]
    assert f'"{APP_VERSION}"' in (ROOT / "installer" / "MiniOffice.iss").read_text(encoding="utf-8")
    assert f"{APP_VERSION}.0" in (ROOT / "build" / "build_exe.py").read_text(encoding="utf-8")


def test_build_copies_licenses(tmp_path):
    _build_module().copy_licenses(tmp_path)
    for name in ("LICENSE", "DISCLAIMER.txt", "THIRD_PARTY_NOTICES.md"):
        assert (tmp_path / name).is_file()
    dirs = {re.sub(r"[-_.]+", "-", d.name.rsplit("-", 1)[0]).lower() for d in (tmp_path / "licenses").iterdir()}
    assert {"pymupdf", "python-docx", "pyhanko", "pillow", "lxml", "cryptography"} <= dirs


def test_about_shows_license(qapp):
    from minioffice.ui.main_window import MainWindow

    w = MainWindow()
    try:
        w.dashboard.rail_buttons["about"].click()
        text = w.dashboard.about_text.text()
        assert "AGPLv3" in text and "KHÔNG BẢO HÀNH" in text
    finally:
        w.close()
