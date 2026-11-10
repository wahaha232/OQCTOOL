@echo off
REM ============================================================
REM  Build portable (no-install) package for OQC Tool.
REM  Output: dist\<portable folder>\  (exe + config + logs)
REM  Usage : double-click, or run make_portable.bat
REM
REM  NOTE (2026/09/23): This file is intentionally ASCII-only.
REM  cmd.exe reads .bat bytes with the OEM codepage active at
REM  launch (cp950 on zh-TW), so CJK literals in a UTF-8 .bat
REM  become garbage, "mkdir """ fails silently, and an OLD exe
REM  could be left in the portable folder while reporting success.
REM  All CJK/non-ASCII paths now live in tools\make_portable.py.
REM ============================================================
setlocal
cd /d "%~dp0"

echo [1/4] Checking python and PyInstaller...
where python >nul 2>nul
if errorlevel 1 (
    echo [FAIL] python not found. Install Python 3.10+ then run:
    echo        python -m pip install -r requirements.txt
    pause
    exit /b 1
)
python -c "import PyInstaller, PySide6, openpyxl" >nul 2>nul
if errorlevel 1 (
    echo [FAIL] Missing packages. Run: python -m pip install -r requirements.txt
    pause
    exit /b 1
)

echo [2/4] Building single-file exe (takes 1-3 minutes)...
python -X utf8 tools\make_portable.py --build
if errorlevel 1 (
    echo [FAIL] PyInstaller build failed. See messages above.
    pause
    exit /b 1
)

echo [3/4] Assembling portable folder...
python -X utf8 tools\make_portable.py
if errorlevel 1 (
    echo [FAIL] Could not assemble the portable folder.
    pause
    exit /b 1
)

echo [4/4] Verifying that the packaged exe contains the latest fixes...
python -X utf8 tools\make_portable.py --verify
if errorlevel 1 (
    echo.
    echo [FAIL] Verification did not pass - the exe may be stale.
    pause
    exit /b 1
)

echo.
echo Done. Portable folder is ready under dist\.
echo Copy the whole portable folder to a USB stick or another PC,
echo then double-click the exe. On first launch choose
echo "Import from Excel" (or create an empty database) in [Settings].
pause
endlocal
