"""Build the MiniOffice desktop executable.

Usage (run on Windows 10/11 64-bit, inside the project virtualenv):

    python build/build_exe.py                 # PyInstaller one-folder build (default, ~5 min)
    python build/build_exe.py --backend nuitka # Nuitka standalone build (C compiler needed, ~20-40 min)
    python build/build_exe.py --installer      # also run Inno Setup (ISCC.exe) -> dist/MiniOffice-Setup.exe

Output:
    dist/MiniOffice/MiniOffice.exe    (folder that the installer packs)
    dist/MiniOffice-Setup.exe         (with --installer)

The build never downloads anything at run time: every library is bundled, and the
resulting program needs neither Python nor an internet connection.
"""
from __future__ import annotations

import argparse
import os
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path

# Windows consoles often use cp1252/cp437, which cannot show Vietnamese. Prefer UTF-8 and
# never let a message crash the build: unknown characters become "?" instead of an error.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8" if os.environ.get("PYTHONUTF8") == "1" else _stream.encoding,
                            errors="replace")
    except (AttributeError, ValueError, LookupError):
        pass

ROOT = Path(__file__).resolve().parents[1]
DIST = ROOT / "dist"
WORK = ROOT / "build" / "_work"
APP_NAME = "MiniOffice"
ICON_ICO = ROOT / "assets" / "icons" / "minioffice.ico"

# Qt parts MiniOffice never uses. Dropping them keeps the install small.
QT_EXCLUDES = [
    "PySide6.QtWebEngineCore", "PySide6.QtWebEngineWidgets", "PySide6.QtWebEngineQuick",
    "PySide6.QtWebChannel", "PySide6.QtWebSockets", "PySide6.QtWebView",
    "PySide6.QtQml", "PySide6.QtQuick", "PySide6.QtQuick3D", "PySide6.QtQuickWidgets",
    "PySide6.QtQuickControls2", "PySide6.Qt3DCore", "PySide6.Qt3DRender", "PySide6.Qt3DInput",
    "PySide6.Qt3DLogic", "PySide6.Qt3DAnimation", "PySide6.Qt3DExtras",
    "PySide6.QtMultimediaWidgets", "PySide6.QtSpatialAudio",
    "PySide6.QtBluetooth", "PySide6.QtNfc", "PySide6.QtPositioning", "PySide6.QtLocation",
    "PySide6.QtSensors", "PySide6.QtSerialPort", "PySide6.QtSerialBus", "PySide6.QtRemoteObjects",
    "PySide6.QtScxml", "PySide6.QtStateMachine", "PySide6.QtTextToSpeech", "PySide6.QtHttpServer",
    "PySide6.QtDataVisualization", "PySide6.QtGraphs", "PySide6.QtDesigner", "PySide6.QtHelp",
    "PySide6.QtUiTools", "PySide6.QtTest", "PySide6.QtSql", "PySide6.QtPdf", "PySide6.QtPdfWidgets",
    "PySide6.QtOpenGL", "PySide6.QtOpenGLWidgets", "PySide6.QtNetworkAuth", "PySide6.QtConcurrent",
    "PySide6.QtCanvasPainter",
]
# pymupdf.layout is an optional ONNX/numpy layout analyser (~50 MB + numpy) that MiniPDF never calls.
PY_EXCLUDES = ["tkinter", "unittest", "pydoc_data", "test", "pytest", "IPython", "matplotlib",
               "numpy", "pandas", "yaml", "onnxruntime", "pymupdf.layout", "fitz_old"]


# import name -> pip name; everything the frozen program needs at run time
RUNTIME_DEPS = {
    "PySide6.QtWidgets": "PySide6-Essentials", "PySide6.QtCharts": "PySide6-Addons",
    "PySide6.QtPrintSupport": "PySide6-Essentials", "docx": "python-docx", "openpyxl": "openpyxl",
    "python_calamine": "python-calamine", "pptx": "python-pptx", "pymupdf": "pymupdf", "pypdf": "pypdf",
    "pyhanko.sign.signers": "pyhanko", "pyhanko_certvalidator": "pyhanko-certvalidator", "cryptography": "cryptography",
    "platformdirs": "platformdirs", "lxml": "lxml", "PIL": "pillow", "pyphen": "pyphen",
}
MIN_PYTHON = (3, 11)


def preflight(backend: str) -> None:
    """Stop early, with the exact fix, when the build Python cannot produce a working program.

    PyInstaller silently builds a broken program when a library is missing from the Python
    it runs in, so every runtime dependency is imported here first.
    """
    py = sys.executable
    fix = (f'    "{py}" -m pip install -r "{ROOT / "requirements-dev.txt"}"\n'
           "  hoặc chạy build\\build_windows.bat (tự tạo môi trường .venv Python 3.11 và cài đủ thư viện)")
    if sys.version_info[:2] < MIN_PYTHON:
        sys.exit(
            f"LỖI: đang dùng Python {sys.version.split()[0]} ({py}).\n"
            f"MiniOffice cần Python {MIN_PYTHON[0]}.{MIN_PYTHON[1]} trở lên 64-bit: các thư viện "
            "pymupdf 2.2, pillow 13, platformdirs 4.15 không có bản cho Python 3.10, nên pip install "
            "dừng giữa chừng và PySide6 không được cài.\n"
            "Cách sửa: cài Python 3.11 từ https://www.python.org/downloads/windows/ rồi chạy build\\build_windows.bat")
    if sys.maxsize <= 2**32:
        sys.exit(f"LỖI: {py} là Python 32-bit. Hãy dùng Python 64-bit.")
    import importlib

    missing = []
    for mod, pip_name in RUNTIME_DEPS.items():
        try:
            importlib.import_module(mod)
        except Exception as exc:  # noqa: BLE001 - any import failure means a broken build
            missing.append(f"  - {mod} (gói pip: {pip_name}): {exc}")
    tool = "PyInstaller" if backend == "pyinstaller" else "nuitka"
    try:
        importlib.import_module(tool)
    except ImportError:
        missing.append(f"  - {tool} (gói pip: {tool.lower()})")
    if missing:
        sys.exit(
            f"LỖI: Python dùng để build ({py}) thiếu thư viện:\n" + "\n".join(missing)
            + f"\nCài vào ĐÚNG Python này rồi build lại:\n{fix}")
    print(f"Kiểm tra môi trường: OK (Python {sys.version.split()[0]}, {py})")


def check_bundle(app_dir: Path) -> None:
    """Make sure the libraries really ended up in the bundle (cheap, before starting it)."""
    if not (app_dir / "_internal").exists():  # Nuitka layout: modules sit next to the exe
        return
    internal = app_dir / "_internal"
    need = ["PySide6", "pymupdf", "lxml", "docx", "pptx", "PIL"]  # folders with DLLs or data files
    absent = [n for n in need if not (internal / n).exists()]
    if absent:
        sys.exit(f"LỖI: bản build thiếu {', '.join(absent)} trong {internal}. Xem lại cảnh báo ERROR ở trên.")


def run(cmd: list[str], **kw) -> None:
    print(">", " ".join(str(c) for c in cmd), flush=True)
    subprocess.run(cmd, check=True, **kw)


def ensure_icon() -> None:
    if ICON_ICO.exists():
        return
    run([sys.executable, str(ROOT / "tools" / "make_icon.py")])


def build_pyinstaller(clean: bool) -> Path:
    try:
        import PyInstaller  # noqa: F401
    except ImportError:
        sys.exit("PyInstaller is missing: pip install -r requirements-dev.txt")
    sep = os.pathsep
    cmd = [
        sys.executable, "-m", "PyInstaller", str(ROOT / "app.py"),
        "--name", APP_NAME, "--onedir", "--windowed", "--noconfirm",
        "--distpath", str(DIST), "--workpath", str(WORK / "pyinstaller"), "--specpath", str(WORK),
        "--add-data", f"{ROOT / 'assets'}{sep}assets",
        "--collect-submodules", "minioffice",
        "--collect-data", "docx", "--collect-data", "pptx", "--collect-data", "pyphen",
        "--collect-submodules", "pyhanko.sign", "--collect-submodules", "pyhanko.pdf_utils", "--collect-submodules", "asn1crypto", "--copy-metadata", "pyhanko",
        "--hidden-import", "PySide6.QtCharts", "--hidden-import", "PySide6.QtPrintSupport",
    ]
    if ICON_ICO.exists():
        cmd += ["--icon", str(ICON_ICO)]
    for m in QT_EXCLUDES + PY_EXCLUDES:
        cmd += ["--exclude-module", m]
    if clean:
        cmd.append("--clean")
    run(cmd, cwd=ROOT)
    app_dir = DIST / APP_NAME
    prune(app_dir)
    return app_dir


def prune(app_dir: Path) -> None:
    """Remove bundled files that are data-only leftovers of excluded optional features."""
    internal = app_dir / "_internal"
    for rel in ("pymupdf/layout", "pymupdf/mupdf-devel"):
        target = internal / rel
        if target.exists():
            shutil.rmtree(target)


def runtime_distributions() -> list:
    """Every installed package that requirements.txt pulls in, directly or not."""
    from importlib.metadata import PackageNotFoundError, distribution

    from packaging.requirements import Requirement

    lines = (ROOT / "requirements.txt").read_text(encoding="utf-8").splitlines()
    todo = [Requirement(s) for s in (ln.split("#")[0].strip() for ln in lines) if s]
    found: dict[str, object] = {}
    while todo:
        req = todo.pop()
        key = re.sub(r"[-_.]+", "-", req.name).lower()
        if key in found or (req.marker and not req.marker.evaluate({"extra": ""})):
            continue
        try:
            found[key] = dist = distribution(req.name)
        except PackageNotFoundError:
            continue
        todo += [Requirement(s) for s in dist.requires or []]
    return [found[k] for k in sorted(found)]


def copy_licenses(app_dir: Path) -> None:
    """Put MiniOffice's license and the license text of every bundled library next to the program."""
    for name in ("LICENSE", "DISCLAIMER.txt", "THIRD_PARTY_NOTICES.md"):
        shutil.copy2(ROOT / name, app_dir / name)
    out = app_dir / "licenses"
    if out.exists():
        shutil.rmtree(out)
    shutil.copytree(ROOT / "licenses", out / "_common")
    from importlib.metadata import PackageNotFoundError, distribution

    dists = runtime_distributions()
    for name in ("pyinstaller", "setuptools"):   # the bootloader and what PyInstaller adds
        try:
            dists.append(distribution(name))
        except PackageNotFoundError:
            pass
    names = re.compile(r"(licen[sc]e|copying|notice|authors)", re.I)
    bare = []
    for dist in dists:
        label = f"{dist.metadata['Name']}-{dist.version}"
        files = [f for f in dist.files or [] if f.parts[0].endswith(".dist-info") and (names.search("/".join(f.parts[1:])) or f.parts[1] == "sboms")]
        for f in files:
            src = Path(dist.locate_file(f))
            if src.is_file():
                target = out / label / "_".join(p for p in f.parts[1:] if p != "licenses")
                target.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(src, target)
        if not (out / label).exists():
            bare.append(label)
    print(f"Licenses: {len([d for d in out.iterdir() if d.is_dir()]) - 1} packages copied to {out}")
    if bare:
        print("  No license file inside these packages (see THIRD_PARTY_NOTICES.md and licenses/_common): " + ", ".join(bare))


def build_nuitka() -> Path:
    try:
        import nuitka  # noqa: F401
    except ImportError:
        sys.exit("Nuitka is missing: pip install nuitka")
    out = DIST / "nuitka"
    cmd = [
        sys.executable, "-m", "nuitka", str(ROOT / "app.py"),
        "--standalone", "--assume-yes-for-downloads",
        "--enable-plugin=pyside6", "--include-qt-plugins=platforms,styles,imageformats,printsupport",
        f"--output-dir={out}", f"--output-filename={APP_NAME}.exe" if os.name == "nt" else f"--output-filename={APP_NAME}",
        "--include-package=minioffice", "--include-package=pyhanko.sign", "--include-package=pyhanko.pdf_utils", "--include-package-data=docx", "--include-package-data=pptx",
        "--include-package-data=pyphen",
        f"--include-data-dir={ROOT / 'assets'}=assets",
        "--nofollow-import-to=" + ",".join(["tkinter", "unittest", "pytest", "numpy", "IPython", "pymupdf.layout", "yaml"]),
        f"--company-name={APP_NAME}", f"--product-name={APP_NAME} Personal", "--file-version=1.12.1.0",
        "--product-version=1.12.1.0",
    ]
    if os.name == "nt":
        cmd.append("--windows-console-mode=disable")
        if ICON_ICO.exists():
            cmd.append(f"--windows-icon-from-ico={ICON_ICO}")
    run(cmd, cwd=ROOT)
    src = out / "app.dist"
    target = DIST / APP_NAME
    if target.exists():
        shutil.rmtree(target)
    shutil.move(str(src), str(target))
    return target


def find_iscc() -> Path | None:
    for cand in (
        shutil.which("ISCC"),
        r"C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
        r"C:\Program Files\Inno Setup 6\ISCC.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"),
    ):
        if cand and Path(cand).is_file():
            return Path(cand)
    return None


def build_installer() -> Path:
    iscc = find_iscc()
    if iscc is None:
        sys.exit("Inno Setup 6 (ISCC.exe) not found. Install it from https://jrsoftware.org/isdl.php and run again.")
    run([str(iscc), str(ROOT / "installer" / "MiniOffice.iss")], cwd=ROOT / "installer")
    return DIST / "MiniOffice-Setup.exe"


def folder_size(path: Path) -> int:
    return sum(f.stat().st_size for f in path.rglob("*") if f.is_file() and not f.is_symlink())


def smoke_test(app_dir: Path) -> None:
    exe = app_dir / (APP_NAME + (".exe" if os.name == "nt" else ""))
    if not exe.exists():
        sys.exit(f"Build finished but {exe} is missing")
    env = dict(os.environ, MINIOFFICE_BENCH="exit")
    env.setdefault("MINIOFFICE_HOME", str(WORK / "smoke_home"))
    if os.name != "nt":
        env.setdefault("QT_QPA_PLATFORM", "offscreen")
    t = time.perf_counter()
    res = subprocess.run([str(exe)], env=env, capture_output=True, text=True, encoding="utf-8",
                         errors="replace", timeout=120)
    print(f"Smoke test exit={res.returncode} in {time.perf_counter() - t:.1f}s")
    print((res.stdout + res.stderr).strip()[-800:])
    if res.returncode != 0:
        sys.exit("The built program did not start correctly")


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--backend", choices=["pyinstaller", "nuitka"], default="pyinstaller")
    ap.add_argument("--installer", action="store_true", help="run Inno Setup after the build (Windows)")
    ap.add_argument("--clean", action="store_true", help="discard PyInstaller caches")
    ap.add_argument("--no-smoke", action="store_true", help="skip starting the built program once")
    args = ap.parse_args()

    preflight(args.backend)
    ensure_icon()
    t = time.perf_counter()
    app_dir = build_pyinstaller(args.clean) if args.backend == "pyinstaller" else build_nuitka()
    print(f"Built {app_dir} in {time.perf_counter() - t:.0f}s, size {folder_size(app_dir) / 1e6:.1f} MB")
    check_bundle(app_dir)
    copy_licenses(app_dir)
    if not args.no_smoke:
        smoke_test(app_dir)
    if args.installer:
        setup = build_installer()
        print(f"Installer: {setup} ({setup.stat().st_size / 1e6:.1f} MB)")


if __name__ == "__main__":
    main()
