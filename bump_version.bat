@echo off
REM ============================================================
REM  Bump the app version and record a changelog entry.
REM  Usage:
REM     bump_version.bat patch  "note about this release"
REM     bump_version.bat minor  "new feature"
REM     bump_version.bat major  "breaking change"
REM     bump_version.bat check
REM
REM  NOTE: This file is intentionally ASCII-only. cmd.exe reads
REM  .bat bytes with the OEM codepage active at launch (cp950 on
REM  zh-TW), so CJK literals in a UTF-8 .bat become garbage.
REM  The real logic lives in tools\bump_version.py.
REM ============================================================
setlocal
cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
    echo [FAIL] python not found. Install Python 3.10+ first.
    pause
    exit /b 1
)

if "%~1"=="" (
    python -X utf8 tools\bump_version.py --show
    echo.
    echo Usage: bump_version.bat patch^|minor^|major "release note"
    echo        bump_version.bat check
    pause
    endlocal
    exit /b 0
)

if /i "%~1"=="check" (
    python -X utf8 tools\bump_version.py --check
    if errorlevel 1 (
        echo.
        echo [FAIL] Version and CHANGELOG are not in sync.
        pause
        exit /b 1
    )
    echo.
    echo Version is consistent.
    pause
    endlocal
    exit /b 0
)

if /i "%~1"=="patch" goto do_bump
if /i "%~1"=="minor" goto do_bump
if /i "%~1"=="major" goto do_bump

echo [FAIL] Unknown option: %~1   (use patch / minor / major / check)
pause
exit /b 1

:do_bump
set LEVEL=%~1
shift
set NOTE=%~1
if "%NOTE%"=="" (
    echo [FAIL] Missing release note. Example:
    echo        bump_version.bat %LEVEL% "fix statistics card text"
    pause
    exit /b 1
)

if /i "%LEVEL%"=="patch" (
    python -X utf8 tools\bump_version.py --patch --note "%NOTE%"
) else if /i "%LEVEL%"=="minor" (
    python -X utf8 tools\bump_version.py --minor --note "%NOTE%"
) else (
    python -X utf8 tools\bump_version.py --major --note "%NOTE%"
)
if errorlevel 1 (
    echo [FAIL] Could not bump the version.
    pause
    exit /b 1
)

echo.
echo Now rebuild so the exe carries the new number:
echo     make_portable.bat
pause
endlocal
