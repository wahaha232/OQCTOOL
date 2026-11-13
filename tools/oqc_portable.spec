# -*- mode: python ; coding: utf-8 -*-
"""OQC 可攜版 PyInstaller spec — 由 tools/make_portable.py --build 呼叫。

瘦身(2026/11)：
原本直接用全域 Python 打包，其他專案裝的 numpy / lxml 也被 openpyxl 的
「選用 import」一起帶進來；PySide6 外掛又連帶拉進 QtQuick/Qml(虛擬鍵盤)、
QtPdf(PDF 圖片外掛)、QtNetwork(TLS 外掛) 與 20MB 的軟體 OpenGL。
本程式只用 QtCore / QtGui / QtWidgets + openpyxl，因此：
  1. 打包改用專案內乾淨的 .venv(make_portable.py 會自動選用)。
  2. 在此排除用不到的模組、Qt DLL、外掛與翻譯檔。

Pillow(2026/11 v1.8.0 起排除)：
  以前程式會「存回」使用者的 Excel，openpyxl 需要 Pillow 才能保留檔案內的圖片，
  所以不能排除。改用內建資料庫後，程式只會「讀取」舊 Excel(匯入)與「產生新的」
  匯出檔(不含圖片)，不再存回任何既有 Excel。已用正式 Excel 的複本實測：
  有／無 Pillow 時匯入筆數、逐筆核對、匯出筆數完全相同且無警告，因此整個排除。
"""
import os

ROOT = os.path.abspath(os.path.join(SPECPATH, ".."))

EXCLUDE_MODULES = [
    "numpy", "lxml", "tkinter",
    "PIL",                                   # 不再存回 Excel，不需要 Pillow
    "PySide6.QtNetwork", "PySide6.QtQml", "PySide6.QtQuick",
    "PySide6.QtPdf", "PySide6.QtOpenGL",
    # PySide6.QtSvg 自 v1.10.0 起保留：Fluent 圖示以 QSvgRenderer 繪製(不需 qsvg 外掛)
]

# 以 PySide6\ 之後的相對路徑(小寫)前綴比對；命中即不打包。
EXCLUDE_QT_PREFIXES = (
    "opengl32sw.dll",
    "qt6quick", "qt6qml", "qt6pdf", "qt6network", "qt6opengl",
    "qt6virtualkeyboard",                  # qt6svg 保留(v1.10.0 Fluent 圖示需要)
    "plugins\\platforminputcontexts\\",    # 虛擬鍵盤 → 拉進 Quick/Qml
    "plugins\\tls\\",                      # TLS → 拉進 Network
    "plugins\\networkinformation\\",
    "plugins\\generic\\",                  # 觸控輸入
    "plugins\\iconengines\\",              # SVG 圖示
    "plugins\\platforms\\qdirect2d", "plugins\\platforms\\qminimal",
    "plugins\\platforms\\qoffscreen",
    "plugins\\imageformats\\qpdf", "plugins\\imageformats\\qsvg",
    "plugins\\imageformats\\qtiff", "plugins\\imageformats\\qwebp",
    "plugins\\imageformats\\qtga", "plugins\\imageformats\\qicns",
    "plugins\\imageformats\\qwbmp",
)
KEEP_TRANSLATIONS = ("qtbase_zh_tw.qm", "qt_zh_tw.qm")


def _keep(entry) -> bool:
    name = entry[0].replace("/", "\\").lower()
    if not name.startswith("pyside6\\"):
        return True
    rel = name[len("pyside6\\"):]
    if rel.startswith("translations\\"):
        return rel[len("translations\\"):] in KEEP_TRANSLATIONS
    return not rel.startswith(EXCLUDE_QT_PREFIXES)


a = Analysis(
    [os.path.join(ROOT, "main.py")],
    pathex=[ROOT],
    binaries=[],
    datas=[],
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=EXCLUDE_MODULES,
    noarchive=False,
    optimize=0,
)
a.binaries = [e for e in a.binaries if _keep(e)]
a.datas = [e for e in a.datas if _keep(e)]

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="OQC紀錄表登打小幫手",
    icon=os.path.join(ROOT, "assets", "app.ico"),   # Fluent 圖示(MIT)，tools/make_app_icon.py 產生
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
