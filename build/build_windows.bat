@echo off
rem MiniOffice - one-step Windows build.
rem Creates .venv with Python 3.11 (or 3.12/3.13), installs every library into it,
rem then runs build\build_exe.py inside that environment.
rem Usage:  build\build_windows.bat              -> dist\MiniOffice\MiniOffice.exe
rem         build\build_windows.bat --installer  -> also dist\MiniOffice-Setup.exe
rem Run from a normal (non-administrator) terminal.
setlocal
cd /d "%~dp0.."
rem Show Vietnamese messages correctly and keep Python from failing on cp1252 consoles.
chcp 65001 >nul
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"

set "PYVER="
for %%V in (3.11 3.12 3.13) do (
  if not defined PYVER (
    py -%%V-64 -c "import sys" >nul 2>&1 && set "PYVER=%%V"
  )
)
if not defined PYVER (
  echo [LOI] Khong tim thay Python 3.11/3.12/3.13 64-bit qua lenh "py".
  echo Tai Python 3.11 tai https://www.python.org/downloads/windows/ ^(chon "Windows installer 64-bit"^),
  echo khi cai nho tick "py launcher", roi chay lai file nay.
  exit /b 1
)
echo Dung Python %PYVER%

if exist ".venv\Scripts\python.exe" (
  .venv\Scripts\python.exe -c "import sys; sys.exit(0 if sys.version_info >= (3, 11) else 1)" || (
    echo .venv cu dung Python qua cu, tao lai...
    rmdir /s /q .venv
  )
)
if not exist ".venv\Scripts\python.exe" (
  py -%PYVER%-64 -m venv .venv || exit /b 1
)

".venv\Scripts\python.exe" -m pip install --upgrade pip || exit /b 1
".venv\Scripts\python.exe" -m pip install -r requirements-dev.txt || (
  echo [LOI] Cai thu vien that bai. Kiem tra ket noi mang roi chay lai.
  exit /b 1
)
".venv\Scripts\python.exe" build\build_exe.py --clean %*
exit /b %ERRORLEVEL%
