"""LibreOffice headless detection and conversion (optional dependency)."""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import uuid
from pathlib import Path

from minioffice.core.config import load_config
from minioffice.core.logger import get_logger
from minioffice.core.paths import temp_dir

from minioffice.i18n import tr

log = get_logger("conversion")

LIBREOFFICE_DOWNLOAD_URL = "https://www.libreoffice.org/download/download-libreoffice/"

# LibreOffice export filters for each target extension
FILTERS = {
    "docx": "docx:MS Word 2007 XML",
    "doc": "doc:MS Word 97",
    "rtf": "rtf:Rich Text Format",
    "odt": "odt",
    "xlsx": "xlsx:Calc MS Excel 2007 XML",
    "xls": "xls:MS Excel 97",
    "ods": "ods:calc8",
    "pptx": "pptx:Impress MS PowerPoint 2007 XML",
    "ppt": "ppt:MS PowerPoint 97",
    "odp": "odp:impress8",
    "pdf": "pdf",
}


class ConversionError(Exception):
    pass


_cached: Path | None | bool = False  # False = not yet searched


def _windows_candidates() -> list[Path]:
    out: list[Path] = []
    for env in ("PROGRAMFILES", "PROGRAMFILES(X86)", "PROGRAMW6432"):
        base = os.environ.get(env)
        if base:
            out.append(Path(base) / "LibreOffice" / "program" / "soffice.exe")
    try:
        import winreg  # type: ignore[import-not-found]

        for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                with winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\soffice.exe") as k:
                    val, _ = winreg.QueryValueEx(k, "")
                    out.insert(0, Path(val))
            except OSError:
                continue
    except ImportError:
        pass
    return out


def find_libreoffice(refresh: bool = False) -> Path | None:
    """Return the path of soffice if LibreOffice is installed, else None."""
    global _cached
    if _cached is not False and not refresh:
        return _cached  # type: ignore[return-value]
    found: Path | None = None
    configured = load_config().libreoffice_path.strip()
    candidates: list[Path] = []
    if configured:
        candidates.append(Path(configured))
    if sys.platform == "win32":
        candidates += _windows_candidates()
    elif sys.platform == "darwin":
        candidates.append(Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"))
    for name in ("soffice", "libreoffice"):
        w = shutil.which(name)
        if w:
            candidates.append(Path(w))
    for c in candidates:
        if c.is_file():
            found = c
            break
    _cached = found
    log.info("LibreOffice: %s", found or "not found")
    return found


def libreoffice_available() -> bool:
    return find_libreoffice() is not None


def convert(src: Path, target_ext: str, out_dir: Path | None = None, timeout: int = 180) -> Path:
    """Convert *src* to *target_ext* with LibreOffice headless. Returns the output path.

    Uses an isolated, throw-away LibreOffice profile so the user's settings and
    macros are never involved; conversion always works on the given file only.
    """
    soffice = find_libreoffice()
    if soffice is None:
        raise ConversionError(
            tr('Cần LibreOffice để xử lý định dạng này. Hãy cài LibreOffice (miễn phí) rồi thử lại: ')
            + LIBREOFFICE_DOWNLOAD_URL
        )
    target_ext = target_ext.lower().lstrip(".")
    flt = FILTERS.get(target_ext, target_ext)
    out_dir = out_dir or Path(tempfile.mkdtemp(prefix="conv_", dir=temp_dir()))
    out_dir.mkdir(parents=True, exist_ok=True)
    profile = Path(tempfile.mkdtemp(prefix="lo_profile_", dir=temp_dir()))
    # LibreOffice cannot convert to the same extension in the same folder; use a copy with a safe name.
    work_src = out_dir / f"src_{uuid.uuid4().hex[:8]}{src.suffix.lower()}"
    shutil.copy2(src, work_src)
    cmd = [
        str(soffice), f"-env:UserInstallation={profile.as_uri()}", "--headless", "--invisible",
        "--nologo", "--norestore", "--nolockcheck", "--convert-to", flt, "--outdir", str(out_dir), str(work_src),
    ]
    log.info("Converting %s -> %s", src.name, target_ext)
    creationflags = 0x08000000 if sys.platform == "win32" else 0  # CREATE_NO_WINDOW
    try:
        proc = subprocess.run(cmd, capture_output=True, timeout=timeout, creationflags=creationflags, check=False)
    except subprocess.TimeoutExpired as exc:
        raise ConversionError(tr('LibreOffice chuyển đổi quá thời gian cho phép')) from exc
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    out = work_src.with_suffix("." + target_ext)
    try:
        work_src.unlink()
    except OSError:
        pass
    if not out.exists() or out.stat().st_size == 0:
        err = proc.stderr.decode("utf-8", "replace")[-500:]
        raise ConversionError(tr('LibreOffice không chuyển đổi được file. {err}', err=err).strip())
    final = out_dir / (src.stem + "." + target_ext)
    if final.exists():
        final.unlink()
    out.rename(final)
    return final
