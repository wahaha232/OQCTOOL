@echo off
chcp 65001 >nul
setlocal enabledelayedexpansion

REM ===========================================================================
REM  手機熱點 <-> Win11 筆電 連線修復（一鍵、自動提權）
REM  用法：
REM    fix_hotspot.bat                          診斷（不需管理員）
REM    fix_hotspot.bat -Fix                     診斷 + 修復（自動請求管理員）
REM    fix_hotspot.bat -Fix -Psk 你的密碼         修復並直接連線
REM    fix_hotspot.bat -WordReport              診斷並輸出 Word 報告
REM    fix_hotspot.bat -WordReport -OpenWord    診斷、輸出並開啟 Word 報告
REM ===========================================================================

set "SCRIPT=%~dp0fix_hotspot.ps1"
if not exist "%SCRIPT%" (
    echo [X] 找不到 %SCRIPT%
    pause
    exit /b 1
)

REM 將所有參數原樣收集（供提權時轉傳）
set "ARGS="
:parse
if "%~1"=="" goto parsed
set "ARGS=!ARGS! '%~1'"
shift
goto parse
:parsed

REM 檢查是否含 -Fix（需要管理員）
set "NEEDS_ADMIN="
for %%A in (%*) do (
    if /I "%%~A"=="-Fix" set "NEEDS_ADMIN=1"
)

if defined NEEDS_ADMIN (
    net session >nul 2>&1
    if errorlevel 1 (
        echo [*] 需要系統管理員權限，正在請求提權...
        powershell -NoProfile -ExecutionPolicy Bypass -Command ^
            "Start-Process -FilePath 'powershell.exe' -Verb RunAs -ArgumentList '-NoProfile','-ExecutionPolicy','Bypass','-NoExit','-File','%SCRIPT%',!ARGS!"
        exit /b
    )
)

powershell -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" %*
echo.
pause
