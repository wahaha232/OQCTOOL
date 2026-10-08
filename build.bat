@echo off
REM ============================================================
REM  OQC 紀錄表登打小幫手 - 打包成可執行檔 (Phase 10)
REM ============================================================
cd /d "%~dp0"

REM 若尚未建立 .venv 且套件未裝則建立/安裝；已有全域套件也可直接跳過
if not exist ".venv" (
    where python >nul 2>nul
    if errorlevel 1 (
        echo 找不到 python(或 .venv)。請先安裝 Python 3.10+ 後再執行。
        pause
        exit /b 1
    )
    python -c "import PySide6, openpyxl, PyInstaller" >nul 2>nul
    if errorlevel 1 (
        echo 建立虛擬環境並安裝相依套件...
        python -m venv .venv
        call .venv\Scripts\activate.bat
        python -m pip install -U pip
        python -m pip install -r requirements.txt
    )
)

echo 打包中(需 1-3 分鐘，單一執行檔)...
python -m PyInstaller --noconfirm --clean ^
  --name "OQC紀錄表登打小幫手" ^
  --windowed ^
  --onefile ^
  --distpath dist ^
  main.py

echo.
echo 完成! 執行檔位置: dist\OQC紀錄表登打小幫手.exe
echo 初次執行請於［設定］自選 OQC 紀錄表 Excel 檔即可。
pause

