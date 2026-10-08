# OQC 紀錄表登打小幫手 — 完整技術盤點報告

> **報告性質**：客觀技術資料整理（技術盤點 inventory），供後續「商品化／接案平台可行性評估」使用。
> **分析基準**：本報告內容以 `D:\Visual Studio Code\PROJECT\OQCTOOL\` 專案「目前原始碼實際狀態」為唯一依據。
> **分析日期**：2026/09/23
> **重要聲明**：本次任務僅做分析，**未修改任何一行原始程式、未修改任何 Excel、未更新任何套件、未執行重構**。
> 本報告**不包含**售價、商業模式、客戶建議、接案平台建議等商業結論。

---

## 目錄

1. [專案基本資訊](#1-專案基本資訊)
2. [專案檔案結構](#2-專案檔案結構)
3. [實際功能清單](#3-實際功能清單)
4. [使用者實際操作流程](#4-使用者實際操作流程)
5. [UI 功能分析](#5-ui-功能分析)
6. [Excel 資料結構](#6-excel-資料結構)
7. [程式架構](#7-程式架構)
8. [Class / Function 分析](#8-class--function-分析)
9. [新增／修改／刪除（CRUD）流程](#9-新增修改刪除crud流程)
10. [客製化難度分析](#10-客製化難度分析)
11. [硬編碼與環境依賴](#11-硬編碼與環境依賴)
12. [錯誤處理](#12-錯誤處理)
13. [資料安全與資料遺失風險](#13-資料安全與資料遺失風險)
14. [第三方套件與 License](#14-第三方套件與-license)
15. [部署與交付分析](#15-部署與交付分析)
16. [目前限制](#16-目前限制)
17. [未使用／舊版／測試程式](#17-未使用舊版測試程式)
18. [技術債](#18-技術債)
19. [商品化相關客觀資料](#19-商品化相關客觀資料)
20. [敏感資訊檢查](#20-敏感資訊檢查)
21. [Executive Summary](#executive-summary)

---

## 1. 專案基本資訊

| 項目 | 內容 | 依據 |
| ---- | ---- | ---- |
| 專案名稱 | `OQC 紀錄表登打小幫手`（程式內 `app.setApplicationName("OQC紀錄表登打小幫手")`、視窗標題 `OQC 紀錄表登打小幫手 v1.0.0`〔2026/10 起帶版號〕、exe 名稱 `OQC紀錄表登打小幫手`） | `main.py:22-27`、`src/version.py`、`src/ui/main_window.py:44`、`src/ui/app_state.py:13`、`OQC紀錄表登打小幫手.spec:25` |
| 主要程式語言 | Python 3（單一語言，無其他語言混用；`.bat`／`.ps1` 僅為建置輔助） | 全專案檔案型態 |
| 程式語言版本 | **未以設定檔鎖定**。`requirements.txt` 未寫 Python 版本；`build.bat` 檢查訊息寫「請先安裝 Python 3.10+」；程式碼使用 `str \| None`、`list[str]`、`dict[str, str]` 等 PEP 604／PEP 585 語法並搭配 `from __future__ import annotations`。本機實測直譯器為 **Python 3.12.10**（`__pycache__` 之 bytecode 檔名皆為 `cpython-312`）。**精確最低支援版本 [無法確認]**（程式碼未強制檢查） | `requirements.txt`、`build.bat:11`、`src/**/__pycache__/*.cpython-312.pyc` |
| UI Framework | **PySide6**（Qt for Python, Qt 6）。所有 UI 皆為 Qt Widgets（`QWidget` / `QMainWindow` / `QDialog` / `QTableWidget`），**未使用 QML/QtQuick** | `requirements.txt:2`、全部 `src/ui/*.py` |
| Runtime | Qt Widgets 桌面應用程式（GUI event loop，`QApplication.exec()`）。無 Web、無服務化元件 | `main.py:23,47` |
| 作業系統需求 | **Windows**。多處使用 Windows 專屬呼叫：`os.startfile()`（`settings_page.py:301,311`）。`make_portable.bat` 以 `cmd.exe` 執行。README 明載「目標電腦需為 64 位元 Windows」。程式碼中另有一處非 Windows 分支 `subprocess.Popen(["open", ...])`（macOS 語意），但未見 macOS 專用建置或測試流程，**macOS 實際可執行性 [無法確認]** | `src/ui/settings_page.py:300-303,311`、`README.md:201` |
| Excel library | **openpyxl**（`openpyxl.load_workbook(..., data_only=False)`、`openpyxl.Workbook()`、`openpyxl.utils.get_column_letter`） | `requirements.txt:3`、`src/services/excel_service.py:21,98,568`、`src/ui/records_page.py:246` |
| 其他主要第三方套件 | 執行期僅 PySide6 + openpyxl 兩個。建置期另需 **PyInstaller**（`requirements.txt` 標註「打包用 (Phase 10)」）。標準庫使用：`json`、`os`、`sys`、`logging`、`shutil`、`datetime`、`dataclasses`、`collections`、`subprocess`、`typing` | `requirements.txt`、各檔 import 掃描結果 |
| 程式啟動方式 | 原始碼：`python main.py`（`main.py` 內 `sys.path.insert` 後才 import `src.*`，因此必須以專案根目錄為工作目錄或直接執行該檔）。打包後：雙擊 exe | `main.py:11,14-47`、`README.md:47-50` |
| 是否需要 Python | 原始碼執行 **需要 Python 3**。使用打包後的 exe **不需要** Python（README 明載「不必安裝 Python 或任何套件」） | `README.md:201` |
| 是否可以打包成 EXE | **可以，且專案已具備完整打包設定與實際產物**。`build.bat` 使用 `PyInstaller --onefile --windowed`；`OQC紀錄表登打小幫手.spec` 存在（`console=False`, `upx=True`）；`dist\` 下已有實體 `OQC紀錄表登打小幫手.exe`（約 70,167,711 bytes ≈ 66.9 MB）與可攜版資料夾 `dist\OQC攜帶版\`。另有 `make_portable.bat` + `tools\make_portable.py` 一鍵產生免安裝版。**（本次依指示未實際執行打包）** | `build.bat:26-31`、`*.spec`、`dist\` 實體檔案 |
| 是否需要網路 | **不需要**。全專案未見任何 HTTP／socket／requests／urllib 網路呼叫（唯一 `subprocess` 用途為開啟本機檔案／資料夾） | 全專案 import 掃描 |
| 是否需要伺服器 | **不需要**。無 server／service／API 端點程式碼 | 全專案掃描 |
| 是否需要資料庫 | **不需要**。無任何 DB 連線（無 sqlite3／pymysql／psycopg2／SQLAlchemy 等）；唯一資料來源為 Excel 檔，設定為 `config/settings.json` | `src/services/excel_service.py:4`（檔頭註解明示） |

**補充（版本鎖定狀態）**

| 套件 | requirements.txt 宣告 | 本機實際安裝 |
| ---- | ---- | ---- |
| PySide6 | `>=6.6`（下限，無上限） | 6.11.2 |
| openpyxl | `>=3.1` | 3.1.5 |
| pyinstaller | `>=6.0` | 6.22.2 |

→ 版本為**下限式寬鬆宣告**，未鎖定精確版本，因此不同時間／機器安裝可能取得不同版本。是否因此產生行為差異 **[無法確認]**（未做跨版本驗證）。

---

## 2. 專案檔案結構

以下為**排除** `__pycache__`、`build/`、`dist/`、`.venv/`、`node_modules` 後的主要結構。
標記說明：`[USED]` 目前啟動流程確實使用；`[UNUSED]` 未被目前啟動流程使用；`[UNKNOWN]` 無法確認。

```
OQCTOOL/                                    [專案根]
├─ main.py                                  [USED]  程式進入點(run())
├─ requirements.txt                         [USED]  依賴宣告
├─ README.md                                [USED]  文件(人工參考，非執行期)
├─ build.bat                                [USED]  建置腳本(PyInstaller --onefile)
├─ make_portable.bat                        [USED]  免安裝版一鍵腳本(ASCII-only)
├─ OQC紀錄表登打小幫手.spec                   [USED]  PyInstaller spec(console=False)
├─ .gitignore                               [USED]  版控忽略設定
├─ config/
│  └─ settings.json                         [USED]  使用者偏好(含 Excel 路徑)
├─ logs/
│  └─ app_YYYYMMDD.log                      [USED]  執行期自動產生
├─ src/
│  ├─ __init__.py                           [USED]  (空)
│  ├─ models/
│  │  ├─ __init__.py                        [USED]  (空)
│  │  └─ oqc_record.py                      [USED]  資料模型 OQCRecord(dataclass)
│  ├─ services/
│  │  ├─ __init__.py                        [USED]  (空)
│  │  ├─ excel_service.py                   [USED]  唯一 Excel 讀寫介面(最大模組 25.1 KB)
│  │  ├─ backup_service.py                  [USED]  每次寫入前整檔備份
│  │  ├─ company_detector.py                [USED]  出通單號→公司別判別(規則集中處)
│  │  ├─ validation_service.py              [USED]  存檔前驗證
│  │  └─ statistics_service.py              [USED]  統計計算
│  ├─ version.py                            [USED]  版本號唯一來源(__version__/BUILD_DATE/CHANGELOG)
│  ├─ ui/
│  │  ├─ __init__.py                        [USED]  (空)
│  │  ├─ app_state.py                       [USED]  頁面清單常數 PAGES/APP_TITLE
│  │  ├─ app_context.py                     [USED]  跨頁共享狀態與 Excel 讀取入口
│  │  ├─ main_window.py                     [USED]  主視窗(側欄+QStackedWidget+系統匣)
│  │  ├─ home_page.py                       [USED]  首頁(最大 UI 檔 39.3 KB，53 個 def)
│  │  ├─ entry_page.py                      [USED]  快速登打
│  │  ├─ records_page.py                    [USED]  紀錄管理(搜尋/排序/編輯/刪除/匯出)
│  │  ├─ record_edit_dialog.py              [USED]  編輯既有紀錄 Dialog
│  │  ├─ statistics_page.py                 [USED]  統計分析
│  │  ├─ settings_page.py                   [USED]  設定
│  │  ├─ theme.py                           [USED]  Light/Dark QSS 與色票
│  │  └─ widgets/
│  │     ├─ __init__.py                     [USED]  轉出共用元件
│  │     ├─ number_box.py                   [USED]  數量/箱數輸入框(自訂元件)
│  │     ├─ safe_date_edit.py               [USED]  年份防呆日期輸入框(自訂元件)
│  │     └─ table_style.py                  [USED]  表格樣式統一(對齊/字體/tooltip)
│  └─ utils/
│     ├─ __init__.py                        [USED]  (空)
│     ├─ helpers.py                         [USED]  共用純函式(報告類型轉換/日期/K-KK 格式)
│     ├─ logger.py                          [USED]  每日 log 檔
│     └─ settings_manager.py                [USED]  settings.json 讀寫
├─ tests/                                   [UNUSED] 全部未被主程式引用(見 §17)
│  ├─ test_company_detector.py                      單元測試
│  ├─ test_excel_service_integration.py              整合測試
│  ├─ gui_smoke_check.py                            離屏煙霧測試
│  ├─ home_date_filter_check.py                     首頁日期功能
│  ├─ quantity_box_check.py / quantity_k_display_check.py
│  ├─ widgets_number_box_check.py
│  ├─ auto_refresh_columns_check.py / settings_auto_columns_e2e.py
│  ├─ date_year_guard_check.py / date_year_e2e_check.py / date_year_sync_check.py
│  ├─ ui_p0_check.py / ui_p1_check.py / ui_p2_check.py
│  ├─ paste_entry_check.py / entry_number_input_check.py
│  ├─ live_add_roundtrip.py / live_auto_column_check.py
│  ├─ live_quantity_column_check.py / live_final_state_check.py
│  ├─ _layout_shot_check.py / _verify_build_contains.py / _verify_runtime_date_guard.py
│  ├─ _state.json                                   測試暫存輸出
│  └─ __init__.py                                    (空)
└─ tools/                                   [部分 USED / 部分 UNUSED]
   ├─ make_portable.py                      [USED]   由 make_portable.bat 呼叫
   ├─ convert_report_to_word.ps1            [UNUSED] 與本專案(OQC 工具)功能無關
   ├─ fix_hotspot.bat                       [UNUSED] 與本專案功能無關
   ├─ fix_hotspot.ps1                       [UNUSED] 與本專案功能無關
   ├─ README_hotspot.md                     [UNUSED] 與本專案功能無關
   ├─ _build_analysis_package.py            [無關]   分析套件用臨時腳本(非產品程式)
   ├─ _scan_for_analysis.py                 [無關]   同上
   └─ _verify_analysis_package.py           [無關]   同上
```

**注意（與本專案定位不符的殘留檔案）**：`tools\` 目錄下存在 4 個與 OQC 工具**完全無關**的檔案（`fix_hotspot.bat`／`fix_hotspot.ps1`／`README_hotspot.md`／`convert_report_to_word.ps1`，合計約 80 KB），內容為 Windows 無線熱點(SSID)連線修復與報告轉 Word 腳本，`README.md` 中仍有對應說明段落。這些檔案**未被主程式引用**，屬專案內的無關殘留。

**其他專案目錄（依指示不詳列，僅說明其意義）**
- `build\`：PyInstaller 中介產物（含 `build\OQC紀錄表登打小幫手\`），**非執行期必需**。
- `dist\`：打包產物，含 `OQC紀錄表登打小幫手.exe`、免安裝版資料夾 `OQC攜帶版\`（含 `config\settings.json`、`logs\`）、以及 `dist\config\`、`dist\logs\`。
- `%PORTABLE%`：一個名稱為 `%PORTABLE%` 的字面資料夾（疑似 shell 變數展開失敗所產生的空目錄），本體無內容。**是否為誤建 [無法確認]**。

---


## 3. 實際功能清單

狀態僅使用 `[已完成]`／`[部分完成]`／`[存在但未確認啟用]`／`[未發現]`。

| 功能 | 狀態 | 主要檔案 | 說明 |
| ---- | ---- | ---- | ---- |
| 程式啟動 | [已完成] | `main.py` | `QApplication` → `SettingsManager` → `AppContext` → `apply_theme` → `MainWindow`；已設定 Excel 則自動 `reload()`，否則切至［設定］頁並以 `QMessageBox` 提示 |
| 首頁統計儀表板 | [已完成] | `src/ui/home_page.py` | 6 張卡片：區間總筆數／區間出口／區間國內／區間公司數／區間數量合計／區間箱數合計 |
| 首頁日期區間查詢 | [已完成] | `src/ui/home_page.py`、`src/utils/helpers.py` | 結束日 `QDateEdit` + 範圍（當日／近 7 天／近 30 天／全部）；「全部」時日期欄自動停用 |
| 首頁快捷篩選 | [已完成] | `src/ui/home_page.py` | 今天／近 7 天／近 30 天／本月 4 個按鈕 |
| 首頁重新讀檔（刷新） | [已完成] | `src/ui/home_page.py` `refresh_today()` / `refresh_latest()` | 「↻ 刷新(F5)」＝重讀 Excel + 切到今日；「最近日期」＝重讀並跳到資料中最新日期 |
| 首頁區間列表 | [已完成] | `src/ui/home_page.py` `_fill_table()` | 8 欄表格，每頁 30 筆分頁（>30 筆才顯示分頁列） |
| 首頁列表搜尋 | [已完成] | `src/ui/home_page.py` `_apply_search()` | 對 客戶/公司/出通單號/出口國內/報告類型/日期 做不分大小寫子字串比對，220ms debounce；**僅影響列表，不影響統計卡片** |
| 首頁列表排序 | [已完成] | `src/ui/home_page.py` `on_sort_changed()` / `_sort_key()` | 點表頭排序，日期/數量/箱數以數值排序，公司/單號/客戶以文字排序，可切換升降冪 |
| 首頁自動刷新 | [已完成] | `src/ui/home_page.py` `_setup_auto_refresh()`、`src/ui/settings_page.py` | 由設定頁決定啟用與間隔（5–3600 秒，預設 60）；失敗只在狀態列提示、不跳視窗、不重設使用者選的區間 |
| OQC 登打（快速登打） | [已完成] | `src/ui/entry_page.py` | 單筆表單：日期／客戶名稱／出通單號／公司別(自動)／出口國內／報告類型／數量／箱數 |
| 出通單號 → 公司自動判別 | [已完成] | `src/services/company_detector.py`、`src/ui/entry_page.py:192-221` | 輸入即時判別；已知前綴時公司欄唯讀；無英文前綴時預設「健略」但可改；未知前綴顯示紅色警告 |
| 新增（Create） | [已完成] | `src/ui/entry_page.py` `save_record()` | 驗證 → 選用性自動補欄 → 備份 → 寫入新列 → 重新讀取 → 清空表單 |
| 修改（Update） | [已完成] | `src/ui/record_edit_dialog.py` `_validate_and_accept()` | 由紀錄管理開啟 Dialog，載入原值；儲存時驗證、重複單號確認、公司別變更確認、備份、寫回原列 |
| 刪除（Delete） | [已完成] | `src/ui/records_page.py` `delete_selected()`、`src/services/excel_service.py` `soft_delete_record()` | **軟刪除**：在「刪除註記」欄寫入 `DEL:yyyy/mm/dd`，原資料列完整保留；`read_all()` 讀取時自動跳過 |
| 硬刪除（清空整列） | [存在但未確認啟用] | `src/services/excel_service.py` `delete_record()` | 方法存在（把 9 個已知欄位清為 `None`），但在整個 `src/` 與 `main.py` 中**找不到任何呼叫點**；UI 目前一律走軟刪除 |
| 查詢 | [已完成] | `src/services/excel_service.py` `find_by_document()`、`records_in_date_window()`、`latest_record_date()`、`earliest_record_date()`、`date_range()` | 提供多種查詢方法 |
| 搜尋 | [已完成] | `src/ui/records_page.py` `_filtered_records()`、`src/ui/home_page.py` `_apply_search()` | 兩頁各有獨立搜尋框 |
| 篩選 | [已完成] | `src/ui/records_page.py` `company_filter`＋`apply_filter()` | 紀錄管理有「公司」下拉（全部／力禾／力垣／健略／交邦／日電貿／通盛）＋文字搜尋組合篩選；首頁為日期區間篩選 |
| 統計 | [已完成] | `src/services/statistics_service.py`、`src/ui/statistics_page.py` | 今日紀錄／本月紀錄／本月出口／本月國內／本月數量合計／本月箱數合計；公司別統計／客戶統計(前 12)／出口件數(全部)／國內件數(全部)／**本月出口箱數／本月國內箱數**／紙本＋電子（件數＝筆數、箱數＝欄位加總，兩者獨立卡片；箱數卡主數字為本月、附註露出全部） |
| Excel 讀取 | [已完成] | `src/services/excel_service.py` `load()` / `read_all()` | 讀取整個工作表、自動找表頭列、自動對應欄位、空白月/日向上沿用 |
| Excel 寫入（新增列） | [已完成] | `src/services/excel_service.py` `add_record()` / `_write_record_at()` | 找下一空白列 → 寫值 → 複製前一列格式 → 存檔 |
| Excel 更新（改既有列） | [已完成] | `src/services/excel_service.py` `update_record()` | 依 `excel_row` 就地改寫 → 複製同列格式 → 存檔 |
| Excel 刪除 | [已完成] | `src/services/excel_service.py` `soft_delete_record()` | 軟刪除標記（見上） |
| Excel 匯出 | [已完成] | `src/ui/records_page.py` `export_excel()` | 將**目前篩選後**的紀錄另存新 `.xlsx`（`openpyxl.Workbook`，單一工作表名「匯出」，表頭沿用畫面 9 欄） |
| Excel 自動補欄（數量／箱數） | [已完成] | `src/services/excel_service.py` `ensure_optional_columns()` / `ensure_optional_columns_in_file()` | 缺欄時在「刪除註記」左側插入兩欄並比照左鄰欄樣式；設定頁可一鍵執行 |
| Excel 表頭列自動偵測 | [已完成] | `src/services/excel_service.py` `_find_header_row()` | 掃前 12 列、前 15 欄，需同時命中「月份或日期」＋「客戶」＋「公司」＋「出通單號」才視為表頭列，否則回第 1 列 |
| Excel 欄位自動對應 | [已完成] | `src/services/excel_service.py` `_locate_columns()` + `FIELD_HEADER_CANDIDATES` | 依表頭文字（支援多個候選名稱與 `startswith` 前綴比對）對應欄號，不硬編 A~G |
| Excel 列格式複製 | [已完成] | `src/services/excel_service.py` `_copy_row_format()` | 複製 Font／Fill／Border／Alignment／NumberFormat，避免新增列樣式與既有列不一致 |
| 備份（自動） | [已完成] | `src/services/backup_service.py` | 每次新增／修改／軟刪除前，將整份 Excel 複製到 `backup\`，檔名含到毫秒的時間戳 |
| 還原（Restore） | [未發現] | — | 程式碼中**沒有**任何「從備份還原」的 UI 或程式邏輯；備份僅供使用者手動在檔案總管回復。設定頁僅以文字說明備份位置 |
| 設定（Excel 路徑／工作表） | [已完成] | `src/ui/settings_page.py` | 「選擇 Excel」開檔對話框、「開啟 Excel」、「開啟資料夾」、「重新讀取 Sheet」下拉 |
| 版本標示（2026/10 新增） | [已完成] | `src/version.py`、`main.py`、`src/ui/main_window.py`、`src/ui/settings_page.py` | 版號單一來源；標題列／側欄（品牌下方）／狀態列右側（永久 widget）／［設定］頁「軟體版本」四處顯示；`CHANGELOG` 同步記錄，`bump_version.bat` 進版 |
| 設定（主題） | [已完成] | `src/ui/settings_page.py`、`src/ui/theme.py` | Light／Dark 下拉 + 側欄兩個主題按鈕；存入 settings.json |
| 設定（備份保留數） | [部分完成] | `src/utils/settings_manager.py:32` `keep_backups`、`src/ui/settings_page.py:189` | `settings.json` 有 `keep_backups` 鍵；但設定頁的 `apply_settings()` 會將 `backup_dir` 固定寫為空字串，且**未提供 `keep_backups` 的 UI 輸入元件**；實際寫入時 `ExcelService` 一律以 `keep=KEEP_BACKUPS_FOREVER(0)` 呼叫，即**永不刪除備份**。此設定鍵目前對寫入行為**無實質作用** |
| 設定（自動刷新開關／間隔） | [已完成] | `src/ui/settings_page.py:77-95,187-204` | 勾選框 + 秒數 `QSpinBox`(5–3600) |
| 設定（自動補欄開關） | [已完成] | `src/ui/settings_page.py:97-113,239-276` | 勾選框「寫入時自動補上「數量」「箱數」欄」＋「立即為目前 Excel 補上數量／箱數欄」按鈕＋欄位狀態文字 |
| 錯誤提示 | [已完成] | 各頁 `QMessageBox` + `src/utils/logger.py` | 讀取失敗／寫入失敗／鎖定／驗證失敗等皆有中文提示；錯誤同時寫入 `logs\app_YYYYMMDD.log` |
| 資料驗證 | [已完成] | `src/services/validation_service.py` `validate_for_save()` | 客戶名稱必填、日期必填、出口國內必選且值域檢查、出通單號必填並自動轉大寫、報告類型值域檢查、公司判別規則、重複單號警告 |
| 日期處理 | [已完成] | `src/utils/helpers.py`、`src/ui/widgets/safe_date_edit.py` | 支援 `datetime`/`date`/Excel 序列數/多種字串格式解析；空白日期於記憶體中向前沿用；合理性區間檢查（往前 1095 天、往後 7 天） |
| 數量計算 | [已完成] | `src/utils/helpers.py` `to_int_number()`、`format_qty()`；`src/services/statistics_service.py` | 數量/箱數整數化（容忍 `1,200`、`1200 箱`、`12.0`、全形空白）；顯示層 K／KK 縮寫；統計以原始整數加總 |
| 檢驗結果 | [未發現] | — | 程式碼中**沒有**任何檢驗項目／判定(合格/不合格)／不良數／允收水準等欄位或邏輯。此工具僅記錄「登打紀錄」 |
| 報表（輸出） | [部分完成] | `src/ui/records_page.py` `export_excel()` | 僅有「匯出篩選後資料為另一份 Excel」；**無**列印、PDF、Word 或格式報表輸出。`tools\convert_report_to_word.ps1` 屬無關殘留檔案，未被引用 |
| 系統匣（最小化） | [已完成] | `src/ui/main_window.py` | 最小化縮到系統匣、雙擊還原、可還原回最大化狀態；圖示以程式繪製(無外部素材) |
| 多語系 | [未發現] | — | 全介面文字為繁體中文硬編碼，無 i18n／gettext／Qt 翻譯檔 |
| 使用者帳號／權限 | [未發現] | — | 無登入、無帳號、無角色權限概念 |
| 資料庫／雲端同步 | [未發現] | — | 無 DB、無 HTTP、無雲端 API |
| 多人協作 | [未發現] | — | 無鎖定機制（僅偵測檔案是否被其他程式佔用）、無衝突處理 |

---


## 4. 使用者實際操作流程

以下流程依實際程式碼還原（非依文件描述）。

### 4.1 程式啟動

```
使用者執行 main.py 或雙擊 exe
          ↓
run()：QApplication 建立、setApplicationName("OQC登打小幫手")
          ↓
SettingsManager()：讀取 config/settings.json（不存在或格式錯誤 → 用 DEFAULTS，不中斷）
          ↓
AppContext(settings)：取得 excel_file / sheet_name
          ↓
apply_theme(app, theme=="dark")：套用 Light 或 Dark QSS
          ↓
MainWindow(context)：建立 5 個頁面
   HomePage / EntryPage / RecordsPage / StatisticsPage / SettingsPage
          ↓
【判斷】context.excel_path 且檔案存在？
   ├─ 是 → context.reload()（讀取 Excel → current_records）
   └─ 否 → window.switch_page(4) 直接跳到［設定］頁
          ↓
window.refresh_all_pages()：逐頁呼叫 refresh_data()（每頁各自 try/except 吞例外）
          ↓
window.show()
          ↓
【若未設定 Excel】QMessageBox.information("歡迎", "請先於［設定］選擇 OQC 紀錄表 Excel 檔案…")
          ↓
app.exec()（進入事件迴圈）
```

### 4.2 使用者看到的主要畫面

- 左側固定寬 184px 的深色側邊欄：品牌字「OQC／登打小幫手」＋ 5 個導覽按鈕（🏠首頁／✏️快速登打／📋紀錄管理／📊統計分析／⚙️設定）＋ 底部「淺色」「深色」主題按鈕。
- 右側為 `QStackedWidget`，預設顯示 index 0 = **首頁**（若未設定 Excel 則顯示 index 4 = 設定）。
- 視窗預設 1120×720，最小 900×600。
- 主視窗內有 `QStatusBar`（`show_error_if_any()` 顯示 `context.last_error`，6000ms）。

### 4.3 如何新增一筆紀錄（快速登打）

```
切到［快速登打］頁
   ↓
日期：SafeDateEdit，預設今日（滾輪/PageUp 已停用；可選範圍 = 今日往前 1095 天 ~ 往後 7 天）
客戶名稱：可編輯 ComboBox + QCompleter（MatchContains 模糊比對既有客戶；可直接貼上）
   ↓
輸入出通單號 → textChanged → _on_doc_changed()
   - 自動即時轉大寫（保留游標位置）
   - 呼叫 company_detector.analyze()
       ├─ status="known"      → 公司欄顯示結果並設為 ReadOnly
       │                         （綠字「✓ 自動判別：SCO → 力禾（不可修改）」）
       ├─ status="no_prefix"  → 公司欄預填「健略」但可編輯
       │                         （提示「如有其他公司請直接修改本欄後儲存」）
       ├─ status="unknown"    → 公司欄清空、紅字警告
       │                         「⚠ 未知公司代碼：XXX；無法判別公司。請退回修改。」
       └─ status="empty"      → 「請先輸入出通單號。」
   ↓
出口／國內：兩個 QRadioButton（必選其一）
報告類型（非必填）：QCheckBox「紙本」＋「電子」（可都不勾；勾兩個 → 存成「紙本＋電子」）
數量／箱數（非必填）：NumberBox，右側即時顯示 K/KK 對照（如輸入 2000 → 「= 2K」）
登錄時間（唯讀）：按下「儲存紀錄」的當下自動寫入（僅顯示；使用者不需輸入）
   ↓
按「儲存紀錄」（或 Ctrl+S）→ save_record()
   ↓
【屏障 1】未設定 Excel → 警告「請先到［設定］選擇 OQC 紀錄表 Excel 檔案」，中止
【屏障 2】出通單號空白 → 警告「請輸入出通單號」，中止
【屏障 3】日期不在合理區間 → 警告「日期可能填錯」，列出合理範圍，中止
【屏障 4】未知公司代碼 → 警告「禁止儲存」，中止
【屏障 5】無英文前綴且公司不在清單內 → 警告並列出可選公司，中止
   ↓
再次讀取既有單號清單（all_document_numbers）
   ↓
ValidationService.validate_for_save(is_new=True, ...)
   - 錯誤（客戶空白／日期空／出口國內未選／單號空／報告類型非法／公司無法判別）→ 警告，中止
   - 警告（重複單號）→ QMessageBox.question「仍要新增嗎？」，選 No 則中止
   ↓
【若設定 auto_add_columns=True】service.ensure_optional_columns()
   - 缺「數量」「箱數」欄 → 在「刪除註記」左側插入欄位並補表頭（失敗只記 log，不阻擋儲存）
   ↓
ExcelService.add_record(record)
   - ensure_writable()（檢查檔案存在 + 是否被鎖定）
   - BackupService.create_backup()（整檔複製到 backup\）
   - 登錄時間：record 未帶值時自動補上 datetime.now()（＝按下儲存的當下）
   - _next_write_row()（從底部往上找最後一筆有資料的列，+1）
   - _write_record_at()（寫入各欄 + 複製前一列格式 + 日期欄強制套用 yyyy/mm/dd）
   - _store()（workbook.save()；PermissionError → ExcelLockedError）
   ↓
context.reload()（重新讀取 Excel 更新記憶體紀錄）
   ↓
QMessageBox 完成：顯示單號、公司、數量(K/KK)、箱數
   ↓
clear_form() 清空表單，準備下一筆
```


### 4.4 如何修改

```
切到［紀錄管理］頁（refresh_data() 會直接重新讀 Excel，覆寫 current_records）
   ↓
在表格中點選一列（單列選取）
   ↓
按「修改/查看」→ edit_selected()
   - 由 Qt.UserRole 取回該列對應的 OQCRecord（避免排序後索引錯位）
   ↓
RecordEditDialog 開啟（440×400）
   - _load() 載入原值；日期用 show_date_faithfully() 忠實顯示（異常年份不被夾住）
   - 若原值年份異常 → 紅色 HINT「⚠ 此列日期 … 年份可能登打錯誤」
   - 公司別欄顯示 Excel 原值（唯讀，不重算）
   ↓
使用者修改欄位；改到出通單號時 _on_doc() 即時提示
   - 若判別出的公司與原公司不同 → 橘字「⚠ 公司別將由「X」變更為「Y」」
   - 未知代碼 → 紅字警告
   ↓
按「儲存」→ _validate_and_accept()
   ↓
【檢查 1】日期合理性 → 異常時 QMessageBox.question 要求確認
【檢查 2】重讀 Excel 取得「其他列」單號清單（排除本列 excel_row）
【檢查 3】validate_for_save(is_new=False, ...)
          編輯既有列時，無英文前綴的公司沿用原值（不強制重列）
【檢查 4】重複單號 → 詢問是否仍要儲存
【檢查 5】公司別變更 → QMessageBox.question「公司別將由 X 變更為 Y，是否套用？」選 No 則中止
   ↓
【若 auto_add_columns=True】ensure_optional_columns()
   ↓
ExcelService.update_record(excel_row, record)
   - ensure_writable() → create_backup()
   - _write_record_at(row=excel_row, copy_from=excel_row) → _store()
   ↓
context.reload() → QMessageBox「✓ 紀錄已更新」→ dialog.accept()
   ↓
回到 RecordsPage → refresh_data() 重新讀取並重繪
```

### 4.5 如何刪除

```
［紀錄管理］選取一列
   ↓
按「刪除」→ delete_selected()
   - 檢查 rec.excel_row 是否存在（None → 警告「此列缺少 Excel 列資訊，無法定位刪除」）
   ↓
QMessageBox.question 確認
   （訊息中明示「僅在『刪除註記』欄標記刪除，原資料仍完整保留、可回溯」）
   ↓（選 Yes）
ExcelService.soft_delete_record(excel_row)
   - ensure_writable() → create_backup()
   - _ensure_delete_marker_col()：若無「刪除註記」欄，則在 header 最右側新增該欄
   - 在該列寫入 "DEL:yyyy/mm/dd"
   - _store()
   ↓
context.reload() → refresh_data()
   → QMessageBox「✓ 已刪除並記入備份註記（原資料已保留）」
```

> 之後 `read_all()` 讀到該列時，會檢查「刪除註記」欄是否以 `DEL:` 開頭，是則 **skip**，因此該列不再出現在任何頁面或統計中，但 Excel 中的原始資料與格式完全保留。

### 4.6 如何查詢

| 查詢方式 | 位置 | 程式 |
| ---- | ---- | ---- |
| 日期區間（結束日＋往前天數） | 首頁 | `home_page._on_date_changed()` / `_on_range_changed()` → `helpers.date_window()` → `helpers.filter_by_date_window()` |
| 快捷區間（今天／近 7 天／近 30 天／本月） | 首頁 | `home_page.apply_quick_filter()` |
| 關鍵字搜尋 | 首頁（列表）、紀錄管理 | `home_page._apply_search()`、`records_page._filtered_records()` |
| 公司別下拉篩選 | 紀錄管理 | `records_page.company_filter` + `apply_filter()` |
| 跳到最新資料日期 | 首頁「最近日期」 | `home_page.refresh_latest()` → `_latest_date_of()` |
| 依單號查單筆 | （程式層） | `ExcelService.find_by_document()`；UI 未提供直接入口，但可透過搜尋框達成 |

> 注意：查詢全程在**記憶體中**對 `context.current_records` 做篩選，不重新讀檔（除「刷新」「最近日期」「紀錄管理重新讀取」外）。

### 4.7 如何查看統計

- **首頁**：依目前選定的日期區間即時計算 6 張卡片；卡片下方另有「區間紀錄」表格（含搜尋／排序／分頁）。
- **統計分析頁**：以**全部紀錄**為基準，顯示 今日紀錄／本月紀錄／本月出口／本月國內／本月數量合計／本月箱數合計 ＋ 公司別統計表 ＋ 客戶統計表(前 12) ＋ 出口件數(全部)／國內件數(全部)／本月出口箱數／本月國內箱數／紙本＋電子。

> **2026/10 新增**：出口／國內各自拆成「**件數**」與「**箱數**」兩張獨立卡片。
> 「件數」＝登打筆數（`shipment_stats()` 計數）；「箱數」＝Excel 箱數欄位加總（`box_count_by_shipment()`）。
> 兩者語意不同（1 筆紀錄可能有 5 箱），併在一張卡片會讓使用者誤判出貨規模。
> 原先的「紙本(全部)」「電子(全部)」兩張卡片移除，「紙本＋電子」保留。
>
> **時間基準**：第三列的箱數卡**主數字為「本月」**（`this_month_box_export()` /
> `this_month_box_domestic()`），與第一列的「本月出口／本月國內」**件數**同一基準，
> 避免兩列時間範圍不一致造成誤讀；累計值則放在卡片**附註列**（「全部 N」）與 tooltip，
> 不需要另外切換頁面即可對照。
- 若存在「日期年份異常」的紀錄，統計分析頁會出現提示列（`date_hint`）說明有 N 筆不會列入今日／本月統計。

### 4.8 Excel 何時被讀取

| 時機 | 觸發程式 |
| ---- | ---- |
| 程式啟動（已設定 Excel 時） | `main.py` → `context.reload()` |
| 首頁「↻ 刷新(F5)」／「R」鍵／「最近日期」 | `home_page.refresh_today()` / `refresh_latest()` → `_read_all()` |
| 首頁自動刷新計時器到時 | `home_page._on_auto_tick()` → `_silent_reload()` → `context.reload()` |
| 首頁切換日期或範圍 | **不讀檔**，僅用 `context.current_records` 重算 |
| 紀錄管理「重新讀取(F5)」、進入頁面 | `records_page.refresh_data()` → `svc.read_all()` |
| 快速登打儲存前（取得既有單號做重複檢查） | `entry_page.save_record()` → `svc.all_document_numbers()` |
| 編輯 Dialog 儲存前（取得其他列單號） | `record_edit_dialog._validate_and_accept()` → `svc.read_all()` |
| 設定頁「選擇 Excel」「套用並存檔」「重新讀取 Sheet」「立即補欄」 | `settings_page` 各方法 → `context.reload()` |
| 每次寫入成功後 | 呼叫端主動 `context.reload()` |

> **注意**：`ExcelService.load()` 每次呼叫都會重新 `openpyxl.load_workbook()` 讀入整份檔案。`refresh_all_pages()` 會讓 5 個頁面各自 `refresh_data()`，其中 `RecordsPage.refresh_data()` 與 `HomePage` 皆可能重新讀檔 → **單次刷新可能造成多次完整讀檔**。

### 4.9 Excel 何時被寫入

| 時機 | 寫入方法 |
| ---- | ---- |
| 快速登打按「儲存紀錄」 | `add_record()` → `workbook.save()` |
| 編輯 Dialog 按「儲存」 | `update_record()` → `workbook.save()` |
| 紀錄管理按「刪除」並確認 | `soft_delete_record()` → `workbook.save()` |
| 設定頁「立即為目前 Excel 補上數量／箱數欄」 | `ensure_optional_columns_in_file()` → `workbook.save()` |
| 快速登打／編輯儲存前，若勾選自動補欄且 Excel 缺欄 | `ensure_optional_columns()`（本身不存檔，由後續的 add/update 一併存檔） |
| 紀錄管理「匯出 Excel」 | 另存**新檔**（不改原始 Excel） |

> 上述**前四種**寫入動作之前，皆會先執行 `BackupService.create_backup()` 複製整份 Excel 到 `backup\`。

---

## 5. UI 功能分析

### 5.1 Window / Page

| 元件 | 類型 | 功能 | 對應程式 | 使用者操作方式 |
| ---- | ---- | ---- | ---- | ---- |
| MainWindow | `QMainWindow` | 主視窗容器；側欄導覽 + `QStackedWidget` 5 頁切換；系統匣 | `src/ui/main_window.py` | 點側欄按鈕切頁；最小化縮至系統匣；雙擊匣圖示還原 |
| HomePage | `QWidget` | 首頁：日期區間控制列、6 張統計卡、區間紀錄表、分頁列 | `src/ui/home_page.py` | 選日期/範圍或按快捷鈕；搜尋；點表頭排序；翻頁 |
| EntryPage | `QWidget` | 快速登打表單 | `src/ui/entry_page.py` | 依序填欄位後按「儲存紀錄」（Ctrl+S）或「清空」 |
| RecordsPage | `QWidget` | 紀錄管理：搜尋列、9 欄表格、4 個動作按鈕 | `src/ui/records_page.py` | 搜尋／選公司／選取列／修改／刪除／匯出／重新讀取 |
| StatisticsPage | `QWidget` | 統計分析：11 張卡片 + 2 張統計表 + 日期異常提示 | `src/ui/statistics_page.py` | 切頁即自動計算，無需操作 |
| SettingsPage | `QWidget` | 設定：Excel、工作表、備份說明、主題、自動刷新、自動補欄 | `src/ui/settings_page.py` | 選擇檔案／下拉切換／勾選／按「套用並存檔」 |
| RecordEditDialog | `QDialog` | 編輯既有紀錄的模態視窗 | `src/ui/record_edit_dialog.py` | 修改欄位後按「儲存」或「Cancel」 |


### 5.2 Button

| 按鈕 | 頁面 | 功能 | 程式 |
| ---- | ---- | ---- | ---- |
| Nav ×5（🏠首頁／✏️快速登打／📋紀錄管理／📊統計分析／⚙️設定） | 側欄 | 切換 `stack` 頁面；`setCheckable(True)` 顯示 active 狀態 | `main_window.py:74-82` |
| 淺色 / 深色 | 側欄底部 | 切換主題（`setEnabled(not active)` 標示目前主題） | `main_window.py:88-95,203-217` |
| &今天 | 首頁 | 結束日設今日、範圍切「當日」、重新統計（不重讀檔） | `home_page.goto_today()` |
| ↻ 刷新(&F5) | 首頁 | 重讀 Excel + 結束日設今日 + 範圍切當日 | `home_page.refresh_today()`（亦綁 F5 與 R 鍵） |
| 最近日期 | 首頁 | 重讀 Excel 並跳到資料中最新日期 | `home_page.refresh_latest()` |
| 今天 / 近 7 天 / 近 30 天 / 本月 | 首頁 | 快捷區間 | `home_page.apply_quick_filter()` |
| ‹ 上一頁 / 下一頁 › | 首頁 | 分頁（>30 筆才顯示） | `home_page.goto_page()` |
| 儲存紀錄（Primary）/ 清空 | 快速登打 | 儲存 / 重置表單 | `entry_page.save_record()` / `clear_form()` |
| 重新讀取(F5) | 紀錄管理 | 重讀 Excel 並重繪 | `records_page.refresh_data()` |
| 修改/查看 | 紀錄管理 | 開啟 `RecordEditDialog` | `records_page.edit_selected()` |
| 刪除 | 紀錄管理 | 軟刪除（含確認對話框） | `records_page.delete_selected()` |
| 匯出 Excel | 紀錄管理 | 將目前篩選結果另存新檔 | `records_page.export_excel()` |
| 選擇 Excel / 開啟 Excel / 開啟資料夾 / 重新讀取 Sheet | 設定 | 檔案操作 | `settings_page.choose_excel()` / `open_excel()` / `open_folder()` / `load_sheets()` |
| 立即為目前 Excel 補上數量／箱數欄 | 設定 | 立即補欄（先備份） | `settings_page.add_optional_columns()` |
| 套用並存檔（Primary） | 設定 | 儲存設定並重新讀取 Excel | `settings_page.apply_settings()` |
| 儲存 / Cancel | 編輯 Dialog | 驗證後寫回 / 放棄 | `record_edit_dialog._validate_and_accept()` |
| SpinButton（↑↓ 小按鈕，成對 ×2 處） | 快速登打、編輯 Dialog | 數量／箱數加減 1；`setAutoRepeat(True)` 長按連發 | `src/ui/widgets/number_box.py:69-78` |

### 5.3 Input

| 元件 | 類型 | 用途 | 頁面 | 備註 |
| ---- | ---- | ---- | ---- | ---- |
| `SafeDateEdit` | `QDateEdit` 子類 | 日期輸入 | 首頁(結束日)、快速登打、編輯 Dialog | 停用滾輪與 PageUp/PageDown 改值；預設套用合理日期範圍 |
| `NumberBox` | `QWidget`（內含 `QLineEdit` + 2×`QToolButton`） | 數量／箱數輸入 | 快速登打、編輯 Dialog | 介面刻意與 `QSpinBox` 相容（`value()`/`setValue()`/`text()`/`clear()`/`maximum()`）；驗證器只允許 `^[0-9]{0,12}$`；空值顯示 placeholder「未填」；超過上限即時截為上限 |
| `QLineEdit`（客戶名稱於 ComboBox 內） | 可編輯 `QComboBox` | 客戶名稱輸入 + 模糊自動補全 | 快速登打 | `QCompleter` 設 `CaseInsensitive` + `MatchContains`；`setInsertPolicy(NoInsert)`；重建清單時以 `setEditText()` 保留使用者已輸入/貼上的文字 |
| `QLineEdit`（出通單號） | `QLineEdit` | 出通單號輸入 | 快速登打 | `textChanged` 即時轉大寫並保留游標 |
| `QLineEdit`（公司別） | `QLineEdit` `setReadOnly` | 顯示自動判別結果 | 快速登打、編輯 Dialog | 已知前綴時唯讀；無英文前綴時可編輯 |
| `QLineEdit`（搜尋框） | `QLineEdit` | 關鍵字搜尋 | 首頁、紀錄管理 | 首頁有 `setClearButtonEnabled(True)` 與 220ms debounce |
| `QLineEdit`（Excel 路徑） | `QLineEdit` `setReadOnly` | 顯示目前 Excel 路徑 | 設定 | 僅供顯示，不可直接編輯 |
| `QSpinBox`（自動刷新間隔） | `QSpinBox` | 秒數 5–3600，後綴「 秒」 | 設定 | 未勾選自動刷新時 `setEnabled(False)` |

### 5.4 ComboBox

| 元件 | 用途 | 頁面 |
| ---- | ---- | ---- |
| `range_combo` | 查詢範圍：當日／近 7 天／近 30 天／全部（`currentData()` 存天數） | 首頁 |
| `company_filter` | 公司別篩選（全部／力禾／力垣／健略／交邦／日電貿／通盛，來自 `FILTER_KEYS` 硬編清單） | 紀錄管理 |
| `customer_combo` | 可編輯客戶下拉 + 自動補全 | 快速登打 |
| `sheet_combo` | 工作表選擇（由 Excel 實際 sheet 名稱填入） | 設定 |
| `theme_combo` | 主題：淺色 (Light)／深色 (Dark)（`currentData()` 存 "light"/"dark"） | 設定 |

### 5.5 Table

| 表格 | 欄位 | 頁面 | 特性 |
| ---- | ---- | ---- | ---- |
| 首頁區間列表 | 日期、客戶、公司、出通單號、出口/國內、報告類型、數量（K）、箱數、登錄時間（9 欄） | 首頁 | 固定表頭、單列選取、hover、行高 26、出通單號用 Consolas 等寬字、日期/出口國內置中、數量/箱數右對齊、日期/客戶/單號/數量/箱數有 tooltip、可分頁；**版面：控制列 1 列 + 統計卡 2 列緊湊橫式，列表約佔頁面高度 70%** |
| 紀錄管理表格 | 月份、日期、客戶名稱、公司、出通單號、出口/國內、報告類型、數量（K）、箱數、登錄時間（10 欄） | 紀錄管理 | 同上規則，另啟用 `setSortingEnabled(True)`（Qt 內建排序）；空白欄位統一顯示「—」 |
| 公司別統計表 | 公司、筆數 | 統計分析 | 2 欄，筆數右對齊，自動欄寬（最小 80/60） |
| 客戶統計表 | 客戶名稱、件數 | 統計分析 | 同規則，取前 12 名 |

表格共用邏輯集中於 `src/ui/widgets/table_style.py`（`make_item()` / `setup_table()` / `fill_row()` / `autosize()`）。

### 5.6 Dialog

| Dialog | 用途 | 檔案 |
| ---- | ---- | ---- |
| `RecordEditDialog` | 編輯既有紀錄（日期／客戶名稱／數量／箱數／出通單號／公司別／出口國內／報告類型） | `src/ui/record_edit_dialog.py` |
| `QFileDialog.getOpenFileName` | 選擇 OQC Excel（過濾 `*.xlsx *.xlsm`） | `settings_page.choose_excel()` |
| `QFileDialog.getSaveFileName` | 匯出紀錄（預設檔名 `OQC匯出_篩選.xlsx`） | `records_page.export_excel()` |

### 5.7 Menu

**程式碼中未發現** `QMenu` 或 `QMenuBar` 的實際使用（`main_window.py:16` 有 `from PySide6.QtWidgets import QMenu`，但該 import 未被使用，屬未使用 import）。系統匣部分：`QSystemTrayIcon` 有被建立並 `show()`，但未見 `setContextMenu()` 呼叫，因此**托盤圖示沒有右鍵選單**。

### 5.8 Search / Filter / Statistics 元件

| 類別 | 元件 | 說明 |
| ---- | ---- | ---- |
| Search | 首頁 `search_edit`、紀錄管理 `search_edit` | 皆為單行文字框，即時過濾 |
| Filter | 首頁 `date_edit` + `range_combo` + 4 個快捷鈕；紀錄管理 `company_filter` | 見上表 |
| Statistics | 首頁 6 卡片＋統計分析 11 卡片＋2 統計表 | 卡片值使用 `QLabel#CardValue` / `QLabel#CardValueHi`；數量卡片以 `helpers.format_qty()` 顯示 K/KK，完整數字在 tooltip 與 `CardSub` 附註。首頁卡片為緊湊橫式（`QFrame#Card QLabel#CardValue*` 縮小字級），統計分析頁維持大字級 |

### 5.9 MessageBox

| 類型 | 使用情境 | 代表位置 |
| ---- | ---- | ---- |
| `QMessageBox.information` | 完成通知、無資料、尚未選擇、操作提示 | `entry_page`、`records_page`、`settings_page`、`main.py` |
| `QMessageBox.warning` | 驗證失敗、讀取失敗、Excel 被鎖定、路徑問題 | 全部頁面 |
| `QMessageBox.critical` | 儲存／更新／刪除／匯出時的未預期例外 | `entry_page:353`、`record_edit_dialog:259`、`records_page:245` |
| `QMessageBox.question` | 重複單號確認、公司別變更確認、刪除確認、異常日期確認 | `entry_page:331`、`record_edit_dialog:207,233,241`、`records_page:225` |

### 5.10 鍵盤快捷鍵

| 快捷鍵 | 位置 | 動作 |
| ---- | ---- | ---- |
| `F5` / `R` | 首頁 | 刷新（重讀 Excel + 切今日） |
| `Ctrl+F` | 首頁 | 聚焦搜尋框並全選 |
| `Esc` | 首頁 | 清空搜尋框（無內容時不動作） |
| `Ctrl+S` | 快速登打 | 儲存紀錄 |
| `↑` / `↓` | NumberBox 取得焦點時 | 數量／箱數 +1 / -1 |
| `Tab` | 全表單 | 移動焦點（`SafeDateEdit` 設 `StrongFocus`；`NumberBox` 容器設 `NoFocus` 讓焦點落到內部輸入框） |

### 5.11 其他 UI 行為

- **主題**：Light／Dark 兩套完整 QSS（`src/ui/theme.py`，含 `COMMON_QSS` + `_build_light()` + `_build_dark()`），另有 `LIGHT_PALETTE` / `DARK_PALETTE` dict 供程式端取色。
- **字型**：QSS 設定 `QWidget { font-family: "Segoe UI", "Microsoft JhengHei", sans-serif; }`；出通單號欄位額外使用 `Consolas` 等寬字型（`table_style.make_item(mono=True)`）。
- **系統匣**：圖示以 `QPainter` 程式繪製 64×64 圓角藍底「OQC」字樣，**不依賴外部圖示檔**（專案內無 `.ico`/`.png` 資源）。
- **狀態列**：首頁自有三行狀態資訊（`update_lbl` 最後更新、`auto_lbl` 自動刷新狀態、`status_lbl` 查詢範圍與筆數）；主視窗另有 `QStatusBar` 顯示 `context.last_error`。

#### 跨日自動換日（2026/10 新增）

程式設計為可長時間開著（OQC 現場常態為「下班不關機」），因此有三層獨立的跨日守門，避免使用者隔天看到前一天的日期或資料：

| 層級 | 實作 | 觸發方式 | 行為 |
| ---- | ---- | -------- | ---- |
| 主視窗 | `MainWindow._setup_day_guard()` / `check_day_rollover()` | `QTimer` 每 60 秒（`DAY_GUARD_MS`） | 比對 `_day_marker`（`datetime.date`）；跨日時 `context.reload()` + `refresh_all_pages()` 並在 `QStatusBar` 提示 |
| 首頁 | `HomePage._check_day_rollover()` | 自動刷新 tick（`_on_auto_tick`）與 `showEvent`（切回首頁） | 比對 `_today_marker`（`datetime.date`）；**僅當 `_end_date == 舊的 _today_marker`** 時才把結束日換成新今天 |
| 快速登打 | `EntryPage._check_day_rollover()` | 30 秒 `_day_timer`（`DAY_CHECK_MS`）+ `showEvent` + `focusInEvent` | 比對 `_today_marker`（此頁為 `QDate`，因控件是 `QDateEdit`）；僅當日期欄仍等於舊的 `_today_marker` 時才更新 |

三層共用同一個狀態名稱 `_today_marker`。**共同的設計原則是不覆蓋使用者主動選定的歷史日期**：首頁／快速登打只在「欄位仍停留在上一次的系統日期」時才跟隨換日；主視窗只重新載入資料，不搬動任何查詢區間。

> 型別差異（刻意的）：首頁與主視窗用標準庫 `datetime.date`，快速登打頁用 PySide6 `QDate`，因為該頁的 `SafeDateEdit` 以 `QDate` 為介面。兩者不會互相比較，故無轉換問題。

---


## 6. Excel 資料結構

### 6.1 Excel 檔案基本資訊

| 項目 | 內容 | 依據 |
| ---- | ---- | ---- |
| Excel 檔案名稱 | **不固定**（由使用者在［設定］選擇）。程式碼中**沒有寫死檔名**。程式在 `settings.json` 的 `excel_file` 記錄完整路徑 | `src/ui/settings_page.py:153-165`、`config/settings.json` |
| 檔案格式 | `.xlsx` 或 `.xlsm`（`QFileDialog` 過濾器 `Excel 檔案 (*.xlsx *.xlsm)`；`openpyxl` 兩者皆可讀）。`.xlsm` 的巨集在 `workbook.save()` 後是否保留 **未在程式中做特別處理**（`keep_vba` 參數未被使用）→ **[無法確認]** | `src/ui/settings_page.py:160`、`src/services/excel_service.py:98` |
| Excel 路徑來源 | 1) `config/settings.json` 的 `excel_file`；2) 使用者在設定頁以檔案對話框選擇後呼叫 `AppContext.configure()` 寫入。另有 `SettingsManager.suggest_excel_path()` 會掃描「目前工作目錄、家目錄 Desktop/Downloads/Documents、`C:\OQC`、`C:\`」尋找檔名含 `oqc` 且為 `.xlsx/.xlsm`，或檔名以 `OQC紀錄表` 開頭的檔案，僅供對話框起始目錄參考 | `src/utils/settings_manager.py:86-111`、`src/ui/app_context.py:21-27` |
| Sheet 名稱 | **不寫死**（設定值 `sheet_name` 預設為 `"NEW"`）。載入時：若 `sheet_name` 不存在於 workbook 中，**自動改用第一個工作表**並把實際名稱回寫設定檔 | `src/utils/settings_manager.py:30`、`src/services/excel_service.py:99-102`、`src/ui/app_context.py:47-50` |
| 表頭列位置 | **不寫死**。`_find_header_row()` 掃描第 1~12 列、每列前 15 欄，需同一列同時出現「月份」或「日期」＋「客戶」＋「公司」＋「出通單號」字樣才判定為表頭列；若都找不到則 fallback 為第 1 列 | `src/services/excel_service.py:113-124` |
| 欄位順序 | **不依賴固定順序**。以表頭文字對應欄號（`column_map`），程式碼中明言「不硬編欄位 A~G」 | `src/services/excel_service.py:7,126-148` |
| 是否可以增加欄位 | **是**。程式本身會自動補「數量」「箱數」兩欄（插在「刪除註記」左側）；使用者若手動在表頭加上這兩個名稱（或其候選名稱）程式也會自動對應。新增不屬於已知欄位的自訂欄位時，程式**不會寫入該欄**，也不會破壞它 | `src/services/excel_service.py:345-401` |
| 是否依賴固定 Sheet 名稱 | **否**（會 fallback 到第一個 sheet） | `excel_service.py:99-102` |
| 是否依賴固定 Header 名稱 | **是（部分依賴）**。`FIELD_HEADER_CANDIDATES` 是硬編的表頭候選字串表，程式以 `val == cand or val.startswith(cand)` 比對。若客戶的 Excel 表頭用完全不同的字（例如「客戶廠商」而非「客戶名稱」），該欄位就會對應不到 | `excel_service.py:32-43` |

### 6.2 欄位對應候選表（`FIELD_HEADER_CANDIDATES`，程式碼實際內容）

| 內部欄位名 | 程式接受的表頭候選字串 |
| ---- | ---- |
| `month` | `月份` |
| `date` | `日期` |
| `customer` | `客戶名稱`、`客戶` |
| `company` | `公司` |
| `document_number` | `出通單號`、`出貨單號`、`單號` |
| `shipment_type` | `出口/國內`、`出口／國內`、`出口或國內` |
| `report_type` | `報告類型(1紙本/2電子)`、`報告類型` |
| `quantity` | `數量` |
| `box_count` | `箱數`、`箱量`、`總箱數` |
| `deleted` | `刪除註記` |

比對方式：對每個欄位掃描所有欄，取**第一個**命中候選（完全相同或 `startswith` 前綴）。因此若表頭寫「報告類型(2電子)」也會命中。空欄位（值為 `None` 或空字串）會被跳過。

### 6.3 Excel 欄位清單（原始必要欄位）

| Excel 欄位（表頭） | 用途 | 資料型態 | 是否固定 | 程式使用位置 |
| -------- | -- | ---- | ---- | ------ |
| 月份 | 該筆紀錄的月份數字 | 整數（程式寫入 `int`；讀取時 `int(str(v).strip())`） | 候選名稱固定為「月份」；**欄位位置不固定** | 寫：`_write_record_at`（`cmap["month"]`）；讀：`read_all`（`c_month`） |
| 日期 | 登打日期 | `datetime`（寫入時強制 `_pure_date()` 去時分秒，`number_format="yyyy/mm/dd"`）；讀取時支援 `datetime`/`date`/Excel 序列數/字串多格式 | 候選「日期」 | 寫：`_write_record_at`；讀：`read_all` |
| 客戶名稱 | 客戶名稱 | 字串（`str(...).strip()`） | 候選「客戶名稱」「客戶」 | 寫/讀同上；`all_customers()`、搜尋、統計 |
| 公司 | 公司別（由出通單號判別，不由使用者直接輸入） | 字串（力禾／力垣／交邦／日電貿／通盛／健略 或既有歷史值） | 候選「公司」 | 寫/讀同上；`company_stats()`、公司篩選 |
| 出通單號 | 單據編號（唯一識別，程式會轉大寫） | 字串 | 候選「出通單號」「出貨單號」「單號」 | 寫/讀；重複檢查、搜尋、`find_by_document()` |
| 出口/國內 | 出貨型態 | 字串（僅允許「出口」或「國內」） | 候選三種寫法 | 寫/讀；`shipment_stats()` |
| 報告類型(1紙本/2電子) | 報告類型 | **Excel 存代碼**：`1`＝紙本、`2`＝電子、`1+2`＝紙本＋電子；UI 存中文字 | 候選「報告類型(1紙本/2電子)」「報告類型」 | `helpers.report_text_to_value()` / `report_value_to_text()`；`report_stats()` |

> **重要細節**：欄位候選名稱與欄位位置**彼此獨立**——位置可任意，但表頭「文字」必須落在候選清單內。

### 6.4 程式新增的欄位（非原始 Excel 必要欄位）

| Excel 欄位 | 用途 | 資料型態 | 是否固定 | 程式使用位置 |
| -------- | -- | ---- | ---- | ------ |
| 數量 | 本筆數量（選用） | 整數；`0` 一律寫為 `None`（空白＝未填） | **可選**。舊檔無此欄仍可正常使用（程式會跳過不寫） | 寫：`_write_record_at`（僅當 `cmap.get("quantity")`）；讀：`read_all` → `helpers.to_int_number()`；`StatisticsService.total_quantity()` |
| 箱數 | 本筆箱數（選用） | 整數；同上 `0`→`None` | 可選（候選名稱含「箱量」「總箱數」） | 同上，`total_box_count()` |
| 刪除註記 | 軟刪除標記 | 字串 `DEL:yyyy/mm/dd`（空＝未刪除） | **可選**。缺欄時程式會在表頭最右側自動新增此欄 | 寫：`soft_delete_record()` / `_ensure_delete_marker_col()`；讀：`read_all`（以 `startswith("DEL:")` 判斷跳過該列） |

> `AUTO_ADDABLE_COLUMNS = [("數量", 12), ("箱數", 12)]` → 程式只會自動補「數量」與「箱數」兩欄，且插在「刪除註記」之前。


### 6.5 新增資料如何寫入 Excel

1. `ensure_writable()`：檢查檔案存在 + `is_file_locked()`（以 `open(path,"r+b")` 嘗試開啟，`OSError` 即視為被鎖定）。
2. `BackupService.create_backup()`：`shutil.copy2` 整份檔案到 `backup\<stem>_<YYYYmmdd_HHMMSS_mmm><ext>`；檔名撞名時自動加 `_2`、`_3`…。
3. `_next_write_row()`：從 `ws.max_row` 往上找第一個在「出通單號／客戶名稱／日期」任欄有非空值的列，回傳該列 +1。若整表只有表頭則回傳 `header_row + 1`。
4. `_write_record_at(record, row, copy_from=prev_row)`：逐欄寫值 —— 單號、客戶、公司、出口國內、報告類型（轉 `1`/`2`/`1+2`）、數量、箱數、日期、月份。**只寫有對應到的欄位**，未對應到的欄位完全不動。
5. `_copy_row_format(prev_row, row)`：複製前一列的 Font/Fill/Border/Alignment/NumberFormat（逐欄，只複製 `has_style` 為真的來源格）。
6. 最後再次將日期欄位設為 `_pure_date()` 並強制 `number_format = "yyyy/mm/dd"`。
7. `_store()`：`workbook.save(self.file_path)`；`PermissionError` → 轉為 `ExcelLockedError`。

### 6.6 修改資料如何更新 Excel

流程與新增相同，差異：
- `update_record(excel_row, record)` 直接寫入 `excel_row`（由 `read_all()` 讀取時記錄在 `OQCRecord.excel_row`）。
- `_copy_row_format(copy_from=excel_row, dst_row=excel_row)` → 因來源列＝目的列，函式內有 `src_row == dst_row` 即 `return` 的保護，**因此修改既有列時不會複製格式**（保留原格式）。
- 寫入同樣只涵蓋「有對應到」的欄位；`c` 為 `None` 時 `if cmap.get(...)` 為假，該欄完全不動。

### 6.7 刪除資料如何處理 Excel

- UI 一律走 **軟刪除** `soft_delete_record(excel_row)`：
  1. `ensure_writable()` → `create_backup()`
  2. `_ensure_delete_marker_col()`：若 `column_map` 無 `deleted`，在 `ws.max_column + 1` 寫入表頭「刪除註記」（**不移動任何既有欄位**）
  3. 在 `(excel_row, deleted_col)` 寫入 `f"DEL:{datetime.now():%Y/%m/%d}"`
  4. `_store()`
- 讀取時 `read_all()`：`mark_raw is not None and str(mark_raw).strip().startswith("DEL:")` → `continue`（跳過該列，不進入 `records`）。
- 資料列本身**完全未清空**，格式亦保留；可用 Excel 手動刪掉註記即「復原」該筆。
- `delete_record()`（硬刪除，把 9 個欄位設為 `None`）**存在但 UI 未呼叫**。

### 6.8 查詢如何從 Excel 取得資料

所有查詢最終都透過 `read_all()` 取得完整 `list[OQCRecord]` 後在記憶體中過濾：

| 查詢方法 | 實作 |
| ---- | ---- |
| `read_all()` | 逐列掃描；跳過「刪除註記」以 `DEL:` 開頭者；跳過「日期／客戶／公司／單號／出口國內」**全為空**的列；空白月/日於記憶體中向前沿用 |
| `read_recent(n)` | `read_all()[-n:]` |
| `latest_record_date()` / `earliest_record_date()` | 對 `read_all()` 取 `max`/`min` |
| `records_in_date_window(end, days)` | 委派 `helpers.filter_by_date_window()` |
| `all_document_numbers()` / `all_customers()` | 對 `read_all()` 取欄位值（客戶去重保序） |
| `find_by_document(doc)` | 對 `read_all()` 逐筆比對大寫去空白後的單號 |
| 首頁日期區間 | `helpers.filter_by_date_window(recs, end, days)` |
| 首頁搜尋 / 紀錄管理搜尋 | 對 6 個文字欄位串接後做 `lower()` 子字串比對 |

> **空白日期向前沿用（沿用規則）**：`read_all()` 中維護 `last_month` / `last_date`，當某列月份或日期為空時，採用「最近一個有效值」。此沿用**只在記憶體中生效，不會寫回 Excel**。若某列日期有值但月份為空，且 `last_month == 0`，則以該日期的月份作為 `eff_month`。

### 6.9 統計如何計算

全部由 `StatisticsService`（建構時傳入 `list[OQCRecord]` 與 `today`）即時計算，**不讀取 Excel**：

| 統計 | 計算方式 |
| ---- | ---- |
| 今日紀錄 | `r.date` 非空且 `r.date.date() == today` 的筆數 |
| 本月紀錄 | `(r.date.year, r.date.month) == (today.year, today.month)` 的筆數 |
| 本月出口 / 本月國內 | 上述條件 + `r.shipment_type == "出口"` / `"國內"` |
| 總數量 / 本月數量 | `sum(int(r.quantity or 0))`（可選 `(year, month)` 過濾） |
| 總箱數 / 本月箱數 | `sum(int(r.box_count or 0))` |
| 公司別統計 | `Counter(r.company)`，排除空值，依筆數降冪（同筆數依名稱升冪） |
| 客戶統計 | `Counter(r.customer)`，排除空值，降冪，取前 N（統計頁預設 12、服務預設 15） |
| 出口/國內統計 | `Counter(r.shipment_type)` → `{"出口": n, "國內": n}`（各自排除空值） |
| 報告類型統計 | `Counter(r.report_type)`，並將「紙本＋電子」與「紙本+電子」（全形/半形加號）合併計數 |
| 首頁區間卡片 | 在 `HomePage._render()` 內直接計算（**未**使用 `StatisticsService`）：總筆數、出口數、國內數、相異公司數、數量合計、箱數合計 |

> 統計一律以 `record.date` 為準（讀取時已做空白日期沿用）；若 `date` 為 `None`，該筆**不計入任何以日期為條件的統計**，但**會計入**公司別/客戶/出口國內/報告類型等不依賴日期的統計。

### 6.10 Excel 檔案不存在時怎麼處理

| 情境 | 實際處理 |
| ---- | ---- |
| 啟動時 `excel_file` 為空 | 切到［設定］頁並彈出 `QMessageBox.information("歡迎", …)` |
| 啟動時路徑有值但檔案不存在 | `main.py:34` 判斷 `os.path.exists` 為假 → 走 `switch_page(4)` 分支；**不會**顯示錯誤訊息（因 `context.excel_path` 仍有值，故不觸發那個 `information`） |
| `AppContext.reload()` 找不到檔案 | `context.last_error = f"讀取 Excel 失敗：{exc}"`，回傳 `False`（不拋例外） |
| `ExcelService.load()` 找不到檔案 | `raise FileNotFoundError(f"找不到 Excel 檔：{self.file_path}")` |
| `ensure_writable()` 找不到檔案 | `raise ExcelLockedError("找不到 Excel 檔：…。請在［設定］選擇正確的 Excel 檔案。")` |
| 首頁 `_read_all()` 找不到檔案 | 狀態列「找不到 Excel 檔」+ `QMessageBox.warning` |
| `ensure_optional_columns_in_file()` 找不到檔案 | `raise FileNotFoundError`；設定頁捕捉後 `QMessageBox.warning("找不到檔案", …)` |

### 6.11 Excel 被其他程式開啟時怎麼處理

| 機制 | 實作 |
| ---- | ---- |
| 鎖定偵測 | `is_file_locked(path)`：以 `open(path, "r+b")` 嘗試開啟，`OSError` → 視為鎖定 |
| 寫入前檢查 | `ensure_writable()`：鎖定則 `raise ExcelLockedError("無法寫入 Excel：… 可能正在 Microsoft Excel 中開啟。\n請關閉 Excel 後再重新儲存。")` |
| 存檔時才發現被鎖 | `_store()` 捕捉 `PermissionError` → 轉 `ExcelLockedError`（含同樣中文訊息） |
| UI 處理 | 快速登打／編輯 Dialog／紀錄管理皆 `except ExcelLockedError` → `QMessageBox.warning`，並保持使用者輸入不清空 |
| 讀取時被鎖 | 讀取本身不需獨佔鎖，通常可成功（`load_workbook` 以讀取模式開啟） |
| 自動刷新被鎖 | `_silent_reload()` → `context.last_error` 非空 → 只在首頁狀態列低調提示一次（`_auto_warned` 防重複），不跳視窗 |

### 6.12 Excel 格式錯誤時怎麼處理

| 情境 | 實際處理 |
| ---- | ---- |
| 不是有效的 xlsx（openpyxl 無法開啟） | `load()` 會拋出 openpyxl 的例外 → `AppContext.reload()` 捕捉為 `last_error`；各頁 `except Exception` → `QMessageBox.warning/critical` 顯示原始例外文字 |
| 找不到表頭列 | `_find_header_row()` 回傳 1（fallback），`_locate_columns()` 可能找不到任何欄位 → `column_map` 為空 dict |
| `column_map` 為空時的後果 | `read_all()` 中所有 `c_*` 皆為 `None` → 每列 `cells` 全為 `None` → 所有列都被當成空白列跳過 → 回傳空 list（**不會拋錯，但畫面顯示 0 筆**）。`_write_record_at()` 的每個 `if cmap.get(...)` 皆為假 → **實際上不會寫入任何值**，但 `_store()` 仍會執行（存回一份內容不變的檔案），`add_record()` 仍回傳列號 |
| 月份欄非數字 | `int(str(...).strip())` 失敗 → `month_int = 0`（靜默忽略） |
| 日期欄無法解析 | `helpers.excel_date_to_datetime()` 回 `None` → 沿用前一筆日期 |
| 數量／箱數非數字 | `helpers.to_int_number()` 回 `0` |
| 報告類型無法辨識 | `report_value_to_text()` 以 `REPORT_VALUE_TO_TEXT.get(v, str(excel_value))` 回傳原值字串 |
| 匯出時磁碟／權限錯誤 | `records_page.export_excel()` `except Exception` → `QMessageBox.critical("匯出失敗", str(exc))` |

> **注意**：若 `column_map` 只有部分欄位對應成功（例如客戶名稱欄對應不到但我數字欄對應到），程式**不會報錯**，只會漏寫／漏讀那些欄位。此為靜默失敗（silent failure）風險。

---


## 7. 程式架構

### 7.1 實際分層

```
┌─────────────────────────────────────────────────────────────┐
│  UI 層 (src/ui/)                                            │
│  main_window.py  ── 側欄 + QStackedWidget + 系統匣           │
│  home_page / entry_page / records_page /                     │
│  statistics_page / settings_page / record_edit_dialog        │
│  theme.py (QSS)                                              │
│  widgets/  number_box / safe_date_edit / table_style         │
└──────────────────────────┬──────────────────────────────────┘
                           │ 直接 import 並呼叫（無 interface / 無 DI 容器）
┌──────────────────────────▼──────────────────────────────────┐
│  State / Context 層                                         │
│  app_context.py  AppContext：excel_path / sheet_name /       │
│                  current_records / last_error / make_service │
│  app_state.py    PAGES / APP_TITLE 常數                      │
└──────────────────────────┬──────────────────────────────────┘
                           │
┌──────────────────────────▼──────────────────────────────────┐
│  Business Logic 層 (src/services/)                          │
│  validation_service.py   驗證規則(存檔前)                    │
│  company_detector.py     單號→公司判別規則(集中)             │
│  statistics_service.py   統計計算(純記憶體)                  │
└──────────────────────────┬──────────────────────────────────┘
                           │
┌──────────────────────────▼──────────────────────────────────┐
│  Data Processing 層                                         │
│  excel_service.py    唯一 Excel 讀寫介面                     │
│                       表頭偵測/欄位對應/讀寫/補欄/軟刪除     │
│  backup_service.py   寫入前整檔備份                          │
│  models/oqc_record.py  資料容器(dataclass)                   │
└──────────────────────────┬──────────────────────────────────┘
                           │
┌──────────────────────────▼──────────────────────────────────┐
│  Persistence                                                │
│  Excel 檔 (openpyxl)   ← 唯一正式資料來源                    │
│  config/settings.json  ← UI 偏好 / 檔案路徑 (非業務資料)     │
│  logs/app_YYYYMMDD.log ← 執行記錄                            │
└─────────────────────────────────────────────────────────────┘
```

### 7.2 主要模組表

| 模組 | 主要功能 | 被誰使用 | 依賴 |
| ---- | ---- | ---- | ---- |
| `main.py` | 進入點：建立 App / Settings / Context / Theme / MainWindow | OS 直接執行 | PySide6, `src.ui.*`, `src.utils.*` |
| `src/ui/app_context.py` | 跨頁共享狀態；`reload()` 讀 Excel；`make_service()` 產出 `ExcelService` | `main.py`、全部 UI 頁 | `src.services.excel_service`、`src.utils.settings_manager` |
| `src/ui/app_state.py` | `PAGES`（5 頁之中文名+圖示）、`APP_TITLE` | `main_window.py` | 無 |
| `src/ui/main_window.py` | 主視窗、導覽、主題切換、系統匣、`refresh_all_pages()` | `main.py` | 全部頁面、`theme`、`app_state` |
| `src/ui/home_page.py` | 首頁：日期區間統計、6 卡片、區間列表(搜尋/排序/分頁)、自動刷新 | `main_window.py` | `excel_service`（例外型別）、`theme`、`app_context`、`widgets`、`helpers`、`logger` |
| `src/ui/entry_page.py` | 快速登打：表單、即時公司判別、存檔 | `main_window.py` | `models`、`company_detector`、`validation_service`、`excel_service`、`widgets`、`helpers`、`logger` |
| `src/ui/records_page.py` | 紀錄管理：表格、搜尋、公司篩選、編輯、刪除、匯出 | `main_window.py` | `company_detector`（import 但**未實際使用**）、`excel_service`、`models`、`widgets`、`helpers`、`logger`、`record_edit_dialog`（延遲 import） |
| `src/ui/record_edit_dialog.py` | 編輯既有紀錄 + 驗證 + 公司變更確認 | `records_page.py` | `models`、`company_detector`、`validation_service`、`excel_service`、`widgets`、`helpers` |
| `src/ui/statistics_page.py` | 統計分析頁 | `main_window.py` | `statistics_service`、`app_context`、`widgets`、`helpers` |
| `src/ui/settings_page.py` | 設定頁（Excel/Sheet/主題/自動刷新/自動補欄） | `main_window.py` | `excel_service`、`home_page`（取常數 `DEFAULT_AUTO_REFRESH_SECS`/`MIN_AUTO_REFRESH_SECS`）、`logger` |
| `src/ui/theme.py` | Light/Dark QSS 與色票 | `main.py`、`main_window.py`、`home_page.py` | 無 |
| `src/ui/widgets/number_box.py` | 整數輸入框（QSpinBox 相容介面） | `entry_page`、`record_edit_dialog` | `helpers` |
| `src/ui/widgets/safe_date_edit.py` | 日期輸入框（年份防呆） | `entry_page`、`record_edit_dialog` | `helpers` |
| `src/ui/widgets/table_style.py` | 表格對齊/字體/tooltip 統一 | `home_page`、`records_page`、`statistics_page` | PySide6 |
| `src/services/excel_service.py` | **唯一** Excel 讀寫介面 | UI 各頁、`app_context` | `openpyxl`、`models`、`backup_service`、`helpers`、`logger` |
| `src/services/backup_service.py` | 寫入前整檔備份 | `excel_service` | `logger` |
| `src/services/company_detector.py` | 單號→公司判別（規則集中） | `entry_page`、`validation_service`、`record_edit_dialog`、`records_page`（import 未用） | 無（純函式 + 常數） |
| `src/services/validation_service.py` | 存檔前驗證 | `entry_page`、`record_edit_dialog` | `models`、`company_detector`、`helpers` |
| `src/services/statistics_service.py` | 統計計算 | `statistics_page` | `models`（僅型別） |
| `src/models/oqc_record.py` | 資料容器 `OQCRecord` | 全部服務與 UI | 無（標準庫） |
| `src/utils/helpers.py` | 日期/數量/報告類型轉換純函式 | 全部模組 | 無（標準庫） |
| `src/utils/settings_manager.py` | settings.json 讀寫、`suggest_excel_path()` | `main.py`、`app_context`、`ui/*` | 標準庫 |
| `src/utils/logger.py` | 每日 log 檔 | `excel_service`、`backup_service`、各 UI 頁 | `logging` |

### 7.3 資料流（單向為主）

```
【寫入流】
使用者輸入 → UI 收集 → OQCRecord
   → ValidationService.validate_for_save()      （規則檢查）
   → ExcelService.ensure_writable()             （存在 + 鎖定檢查）
   → BackupService.create_backup()              （整檔備份）
   → ExcelService._write_record_at() + _store() （openpyxl 寫檔）
   → AppContext.reload()                        （重讀 = 更新記憶體）
   → 各頁 refresh_all_pages()                   （重繪）

【讀取流】
Excel 檔 → ExcelService.load() / read_all()
   → list[OQCRecord] → AppContext.current_records
   → UI 頁 refresh_data()（首頁再依日期區間 filter；統計頁交 StatisticsService 計算）
```


### 7.4 架構觀察（客觀現象）

| 現象 | 說明 |
| ---- | ---- |
| UI 直接依賴具體服務類別 | UI 直接 `import ExcelService` 並自行 `new`/`load()`/`close()`（例如 `records_page.refresh_data()`、`entry_page.save_record()`），**未經過介面抽象或依賴注入** |
| 服務層被 UI 呼叫的粒度很細 | UI 需自行協調「load → ensure_optional_columns → add_record → close」等多個步驟（`entry_page:341-346`、`record_edit_dialog:248-254`） |
| 業務規則有集中 | 公司判別規則集中在 `company_detector.COMPANY_RULES`（單一 dict）；報告類型轉換集中在 `helpers.REPORT_TYPE_MAP`；Excel 欄位名稱集中在 `excel_service.FIELD_HEADER_CANDIDATES` |
| 但有部分 UI 常數硬編在 UI 檔 | `records_page.FILTER_KEYS`（公司清單）與 `company_detector.ALL_COMPANIES` 內容重複，**兩處需同步維護** |
| 統計邏輯有兩套 | `StatisticsService`（統計頁）與 `HomePage._render()` 內自行加總（首頁），同一種「數量合計」有兩份實作 |
| `AppContext.current_records` 是共享可變狀態 | `records_page.refresh_data()`、`home_page._read_all()` 都會直接指派 `ctx.current_records` |
| 循環相依風險已避開 | `settings_page` 從 `home_page` 只 import 兩個常數；`records_page` 在函式內延遲 import `record_edit_dialog`，避開模組層循環 |

### 7.5 模組間引用關係（實際 import 掃描結果）

```
main.py
 ├─ PySide6.QtWidgets
 ├─ src.ui.app_context   ── src.services.excel_service ── src.services.backup_service ── src.utils.logger
 │                       │                            └─ src.models.oqc_record
 │                       │                            └─ src.utils.helpers
 │                       └─ src.utils.settings_manager
 ├─ src.ui.theme
 ├─ src.ui.main_window   ── src.ui.app_context, src.ui.theme, src.ui.app_state
 │                       └─ (函式內) home_page / entry_page / records_page /
 │                                   statistics_page / settings_page
 ├─ src.utils.settings_manager
 └─ src.utils.logger

src.ui.entry_page         ── models, company_detector, validation_service,
                             excel_service, app_context, widgets, helpers, logger
src.ui.record_edit_dialog ── models, company_detector, validation_service,
                             excel_service, app_context, widgets, helpers
src.ui.records_page       ── company_detector(未用), excel_service, models,
                             app_context, widgets, helpers, logger
                             ＋(函式內) src.ui.record_edit_dialog
src.ui.statistics_page    ── statistics_service, app_context, widgets, helpers
src.ui.settings_page      ── excel_service, logger ＋ src.ui.home_page(僅常數)
src.services.validation_service ── models, company_detector, helpers
src.services.statistics_service ── models
src.services.company_detector    ── (無內部依賴)
src.services.backup_service      ── logger
```

**未被任何 `src/` 模組引用的檔案**：[無]（`src/` 下每個 .py 都被引用，除空 `__init__.py`）。

---

## 8. Class / Function 分析

### 8.1 主要 Class 清單

| Class | 檔案 | 類型 | 職責 |
| ---- | ---- | ---- | ---- |
| `OQCRecord` | `src/models/oqc_record.py:24` | `@dataclass` | 資料容器（9 業務欄位 + 2 內部欄位） |
| `ExcelService` | `src/services/excel_service.py:57` | 一般類別 | 唯一 Excel 讀寫介面 |
| `ExcelLockedError` | `src/services/excel_service.py:53` | `Exception` 子類 | 檔案鎖定／找不到檔案的錯誤型別 |
| `BackupService` | `src/services/backup_service.py:23` | 一般類別 | 整檔備份與保留策略 |
| `CompanyDetectionResult` | `src/services/company_detector.py:37` | `__slots__` 類別 | 封裝單次公司判別結果 |
| `ValidationError` | `src/services/validation_service.py:21` | `Exception` 子類 | 驗證失敗例外（**程式中未被 raise／catch**，屬宣告性存在） |
| `ValidationResult` | `src/services/validation_service.py:25` | 一般類別 | 驗證結果容器（errors / warnings / company / company_status） |
| `StatisticsService` | `src/services/statistics_service.py:23` | 一般類別 | 統計計算（純記憶體） |
| `SettingsManager` | `src/utils/settings_manager.py:40` | 一般類別 | settings.json 讀寫與型別容錯取值 |
| `AppContext` | `src/ui/app_context.py:13` | 一般類別 | 跨頁共享狀態 |
| `MainWindow` | `src/ui/main_window.py:31` | `QMainWindow` | 主視窗 |
| `HomePage` | `src/ui/home_page.py:99` | `QWidget` | 首頁 |
| `EntryPage` | `src/ui/entry_page.py:29` | `QWidget` | 快速登打 |
| `RecordsPage` | `src/ui/records_page.py:79` | `QWidget` | 紀錄管理 |
| `RecordEditDialog` | `src/ui/record_edit_dialog.py:26` | `QDialog` | 編輯對話框 |
| `StatisticsPage` | `src/ui/statistics_page.py:48` | `QWidget` | 統計分析 |
| `SettingsPage` | `src/ui/settings_page.py:22` | `QWidget` | 設定 |
| `NumberBox` | `src/ui/widgets/number_box.py:30` | `QWidget` | 整數輸入框 |
| `SafeDateEdit` | `src/ui/widgets/safe_date_edit.py:33` | `QDateEdit` | 日期輸入框 |

> **命名注意**：「`ValidationService`」在程式碼中**並非類別**，而是模組層函式 `validate_for_save()`；模組檔名為 `validation_service.py`，專案註解中亦以「ValidationService」稱呼該模組。此為命名與實作形式不一致的現象。


### 8.2 `ExcelService`

- **檔案**：`src/services/excel_service.py`
- **功能**：唯一 Excel 讀寫介面。載入 workbook、偵測表頭列、以表頭文字對應欄位、讀取全部紀錄、新增／更新／軟刪除列、自動補欄、格式複製、存檔。
- **被誰呼叫**：`AppContext.make_service()`（由 `HomePage`、`EntryPage`、`RecordsPage`、`RecordEditDialog`、`SettingsPage` 使用）
- **主要輸入**：`file_path`、`sheet_name`、`OQCRecord`、`excel_row`
- **主要輸出**：`list[OQCRecord]`、寫入列號、新增欄位名稱清單、`date`
- **重要依賴**：`openpyxl`、`BackupService`、`helpers`、`logger`、`OQCRecord`

**關鍵方法**

| 方法 | 功能 |
| ---- | ---- |
| `is_file_locked(path)`（staticmethod） | 以 `open(path,"r+b")` 測鎖定 |
| `ensure_writable()` | 檔案不存在或被鎖定時拋 `ExcelLockedError` |
| `load(sheet_name=None)` | `load_workbook` + 決定 sheet + `_find_header_row()` + `_locate_columns()` |
| `sheet_names()` | 回傳所有工作表名稱 |
| `_find_header_row()` | 前 12 列 × 前 15 欄找表頭列；找不到回 1 |
| `_locate_columns()` | 依 `FIELD_HEADER_CANDIDATES` 建立 `column_map` |
| `read_all()` | 讀全部列 → `OQCRecord` list（跳過 DEL: 列與全空列；空白月/日向前沿用） |
| `read_recent(n=10)` | 最後 n 筆 |
| `latest_record_date()` / `earliest_record_date()` / `date_range()` | 日期範圍查詢 |
| `records_in_date_window(end, days=7)` | 日期區間紀錄（唯讀） |
| `all_document_numbers()` / `all_customers()` | 單號／客戶清單 |
| `find_by_document(doc)` | 依單號找單筆 |
| `_insert_column_before(col)` | 在指定欄前插入一欄並修正 `column_map` |
| `_style_header_like(col)` | 表頭樣式比照左鄰欄 |
| `missing_columns()` | 回傳尚未對應的可自動補欄位表頭 |
| `_field_of_header(header)`（staticmethod） | 表頭 → 內部欄位名 |
| `_refresh_column_map_from_sheet()` | 重新 `_locate_columns()` |
| `ensure_optional_columns()` | 確保「數量」「箱數」欄存在（記憶體中補，不存檔） |
| `ensure_optional_columns_in_file(backup=True)` | 讀檔→補欄→存檔（供設定頁一鍵補欄） |
| `_next_write_row()` | 找下一個可寫入列 |
| `add_record(record)` | 檢查→備份→寫新列→存檔 |
| `update_record(excel_row, record)` | 檢查→備份→改既有列→存檔 |
| `_deleted_col()` / `_ensure_delete_marker_col()` | 取得／建立「刪除註記」欄 |
| `soft_delete_record(excel_row)` | 檢查→備份→寫 `DEL:日期`→存檔 |
| `delete_record(excel_row)` | 檢查→備份→清空 9 欄→存檔（**UI 未呼叫**） |
| `_pure_date(value)`（staticmethod） | 標準化為不含時分秒的日期 |
| `_write_record_at(record, row, copy_from)` | 逐欄寫值 + 格式複製 + 日期格式強制 |
| `_copy_row_format(src_row, dst_row)` | 複製 Font/Fill/Border/Alignment/NumberFormat |
| `_store()` | `workbook.save()`；`PermissionError` → `ExcelLockedError` |
| `close()` | 關閉 workbook（吞例外） |

### 8.3 `BackupService`

- **檔案**：`src/services/backup_service.py`
- **功能**：寫入主 Excel 前，整檔複製一份到 `backup\`；`keep=0`（預設）＝永不刪除
- **被誰呼叫**：`ExcelService.add_record()` / `update_record()` / `soft_delete_record()` / `delete_record()` / `ensure_optional_columns_in_file()`
- **主要輸入**：`source_path`、`backup_dir`（預設同層 `backup\`）、`keep`
- **主要輸出**：備份檔完整路徑（失敗回 `None`）
- **重要依賴**：`shutil`、`logger`
- 備份檔名：`{stem}_{YYYYmmdd_HHMMSS_mmm}{ext}`；撞名自動加 `_2`/`_3`…
- `_prune_old_backups()` 只在 `keep > 0` 時執行（但專案內呼叫一律傳 `KEEP_BACKUPS_FOREVER = 0`）→ **實務上備份永不刪除**

### 8.4 `company_detector`（模組層函式）

- **檔案**：`src/services/company_detector.py`
- **功能**：依出通單號英文前綴判別公司別。規則集中在 `COMPANY_RULES` dict
- **被誰呼叫**：`EntryPage._on_doc_changed()` / `save_record()`、`validation_service.validate_for_save()`、`RecordEditDialog._on_doc()`
- **主要輸入**：`document_number: str | None`
- **主要輸出**：`CompanyDetectionResult`（`prefix`、`company`、`status` ∈ `known`/`no_prefix`/`unknown`/`empty`）
- **重要依賴**：無

| 函式 | 功能 |
| ---- | ---- |
| `analyze(document_number)` | 主要判別邏輯：`strip` → `upper` → 取開頭連續 A-Z 為前綴候選 → 取前 3 碼比對 `COMPANY_RULES` |
| `is_known_prefix(document_number)` | 是否可判別為已知公司（含無前綴-健略） |
| `get_detect_company(document_number)` | 回傳公司名；無法判別回 `None` |

**規則表（硬編）**：`SCO→力禾`、`LIP→力垣`、`KOH→交邦`、`NDB→日電貿`、`TON→通盛`；無英文前綴 → `健略`（`COMPANY_FALLBACK`）；未知前綴 → `None`（status `unknown`）。
`ALL_COMPANIES = sorted(set(COMPANY_RULES.values()) | {COMPANY_FALLBACK})`。

### 8.5 `validate_for_save()`（模組 `validation_service`）

- **檔案**：`src/services/validation_service.py:42`
- **功能**：存檔前驗證；一次蒐集所有錯誤與警告
- **被誰呼叫**：`EntryPage.save_record()`、`RecordEditDialog._validate_and_accept()`
- **主要輸入**：`record: OQCRecord`、`is_new: bool`、`existing_document_numbers: list[str]`、`existing_company_override: str`、`allow_unknown_company: bool`
- **主要輸出**：`ValidationResult`（`errors`、`warnings`、`company`、`company_status`）
- **重要依賴**：`company_detector`、`helpers`

**驗證規則（實際程式碼）**

| 檢查 | 結果 |
| ---- | ---- |
| `customer` 空白 | error「請輸入客戶名稱」 |
| `date` 為 `None` | error「請選擇有效日期」 |
| `shipment_type` 空白 | error「請選擇出口／國內」 |
| `shipment_type` 非 SHIPMENT_TYPES | error「出口／國內只能為 出口或國內」 |
| `document_number` 空白 | error「請輸入出通單號」；非空則**就地轉大寫** |
| `report_type` 非空且不在允許值 | error「報告類型只能為 紙本／電子」 |
| 公司判別 = `unknown` 且非「編輯+allow_unknown」 | error「未知公司代碼 XXX，無法判別公司，請退回修改」 |
| 公司判別 = `known` | 一律以判別結果覆寫 `record.company` |
| 公司判別 = `no_prefix` 且 `is_new` | 公司須在 `ALL_COMPANIES` 內，否則 error |
| 公司判別 = `no_prefix` 且非 `is_new` | 保留原公司值 |
| 重複單號 | **warning**（不阻擋）「出通單號 X 已存在 Excel 中，請確認是否重複登打」 |

### 8.6 `StatisticsService`

- **檔案**：`src/services/statistics_service.py`
- **功能**：統計計算（純記憶體，不讀 Excel）
- **被誰呼叫**：`StatisticsPage.refresh_data()`
- **主要輸入**：`records: Iterable[OQCRecord]`、`today: date`
- **主要輸出**：整數、`list[tuple[str, int]]`、`dict[str, int]`
- **重要依賴**：`OQCRecord`（僅型別註記）、`collections.Counter`

方法：`today_records()`、`month_key(r)`、`this_month_records()`、`this_month_export()`、`this_month_domestic()`、`company_stats()`、`company_stats_for(month_year)`、`customer_stats(top=15)`、`shipment_stats()`、`report_stats()`、`total_quantity(month_year)`、`total_box_count(month_year)`、`this_month_quantity()`、`this_month_box_count()`、**`box_count_by_shipment(month_year=None)`**（2026/10 新增：依出口／國內加總**箱數**，可限定某月）、**`this_month_box_export()`**、**`this_month_box_domestic()`**（本月出口／國內箱數）、**`quantity_by_shipment()`**（對稱 API：依出口／國內加總**數量**）；私有輔助 `_month_filtered(month_year)`；模組函式 `_sorted_desc(counter)`。

> **語意分界（重要）**：`shipment_stats()` 回傳的是**筆數**（＝件數，1 筆計 1），
> `box_count_by_shipment()` 回傳的是**箱數欄位加總**。兩者刻意分成不同方法，
> 因為同一批貨的「件數」與「箱數」數字不會相等（1 筆可能等於 5 箱）。
> 「全部」與「本月」共用 `_month_filtered()` 內的同一段篩選，
> 避免兩條路徑各寫一份加總邏輯而日後改一邊忘一邊。


### 8.7 `SettingsManager` 與 `helpers`

**`SettingsManager`**（`src/utils/settings_manager.py`）
- 功能：`config/settings.json` 讀寫；型別容錯取值；建議 Excel 路徑
- 被誰呼叫：`main.py`、`AppContext`、`SettingsPage`、`HomePage`
- 方法：`load()`、`save()`、`get(key, default)`、`get_int(key, default)`、`get_bool(key, default)`、`set(key, value)`、`suggest_excel_path()`（staticmethod）
- 模組函式：`runtime_base_dir()`（frozen 時回 exe 所在目錄，否則回專案根）、`default_config_path()`
- `DEFAULTS`：`excel_file=""`、`sheet_name="NEW"`、`backup_dir=""`、`keep_backups=30`、`theme="light"`、`auto_refresh_enabled=False`、`auto_refresh_secs=60`、`auto_add_columns=True`
- `load()` 對 `json.JSONDecodeError` 與 `OSError` **靜默忽略**（保留 DEFAULTS）
- **注意**：`save()` 未做例外處理 —— 若 `config\` 無法寫入（權限／唯讀媒體），`save()` 會拋出未捕捉例外

**`helpers`**（`src/utils/helpers.py`）— 純函式模組

| 函式／常數 | 功能 |
| ---- | ---- |
| `REPORT_TYPE_MAP` / `REPORT_VALUE_TO_TEXT` | 報告類型 UI 文字 ↔ Excel 代碼（`紙本`↔`1`、`電子`↔`2`、`紙本(+／＋)電子`↔`1+2`） |
| `SHIPMENT_TYPES` | `["出口", "國內"]` |
| `clean_text(value, upper=False)` | 去首尾空白；可轉大寫 |
| `to_int_number(value, default=0)` | 容錯轉整數（處理 `1,200`、`1200 箱`、`12.0`、全形逗號） |
| `format_qty(value, blank_zero=False)` | 顯示層 K／KK 縮寫（`2000`→`2K`、`3000000`→`3KK`、`250`→`250`） |
| `report_text_to_value(text)` / `report_value_to_text(v)` | 報告類型雙向轉換 |
| `excel_date_to_datetime(value)` | 支援 `datetime`/`date`/Excel 序列數/字串 |
| `_timedelta_days(days)` | 內部 helper |
| `parse_date_string(text)` | 支援 `2026/09/08`、`2026-09-08`、`2026/9/8`、`20260908` 等 |
| `date_window(anchor, days=7)` | 由結束日往前推的區間 |
| `record_date(record)` | 取純日期（容錯 OQCRecord / date / datetime / QDate） |
| `filter_by_date_window(records, end_date, days)` | 篩選日期落在區間的紀錄 |
| `date_to_month_int(value)` | 由日期取月份數字 |
| `PAST_DAYS_LIMIT=1095` / `FUTURE_DAYS_LIMIT=7` | 日期合理性區間常數 |
| `plausible_date_window(today=None)` | 回傳 `(today-1095, today+7)` |
| `is_plausible_date(value, today=None)` | 日期是否合理（`None` 視為合理） |
| `find_out_of_window_dates(records, today=None)` | 挑出年份異常紀錄並回傳 `(records, sorted_dates)` |

### 8.8 UI 主要函式（依功能分組）

**`HomePage`（53 個 def，最大 UI 模組）**

| 功能群 | 方法 |
| ---- | ---- |
| 建構 | `__init__()`、`_build()`、`_make_date_bar()`、`_make_cards()` |
| 快捷鍵 | `_install_shortcuts()`、`_install_search_debounce()`、`_focus_search()`、`_clear_search()`、`_on_search_debounce()` |
| 自動刷新 | `_setup_auto_refresh()`、`apply_auto_refresh_settings()`、`_auto_refresh_secs()`、`_on_auto_tick()`、`_silent_reload()`、`_auto_failed()`、`_sync_auto_label()` |
| 跨日換日 | `_check_day_rollover()`、`showEvent()`（搭配 `_today_marker` 狀態） |
| 日期 | `_to_date()`、`_current_end_date()`、`_current_days()`、`_sync_date_edit()`、`_sync_range_edit()`、`_on_date_changed()`、`_on_range_changed()`、`apply_quick_filter()`、`_sync_date_enabled()` |
| 搜尋/排序/分頁 | `_on_search_changed()`、`_search_text()`、`_apply_search()`、`_sort_key()`、`_apply_sort()`、`on_sort_changed()`、`goto_page()`、`_total_pages()`、`_refresh_count_label()`、`pager_shown()`、`_update_pager()` |
| 讀取 | `_read_all()`、`_latest_date_of()`、`_store_refresh_time()`、`refresh_today()`、`refresh_latest()`、`goto_today()`、`refresh_data()` |
| 顯示 | `_render()`、`_out_of_window_hint()`、`_refresh_view()`、`_set_card_sub()`、`_fill_table()`、`_set_status()`、`_sync_update_label()` |
| 模組函式 | `_num_text(value)`、`_qty_text(value)` |

**`EntryPage`**：`_build()`、`_field_label()`、`_install_shortcuts()`、`_available_customers()`、`_update_customer_suggestions()`、`_on_doc_changed()`、`_set_company_state()`、`clear_form()`、`refresh_data()`、`_collect_record()`、`save_record()`、`_ensure_quantity_columns()`（staticmethod）、`_num_summary()`（staticmethod）、`_on_qty_changed()`；**跨日／登錄時間**：`_setup_day_rollover()`、`_check_day_rollover()`、`_sync_created_at_label()`、`showEvent()`、`focusInEvent()`

**`RecordsPage`**：`_build()`、`refresh_data()`、`_filtered_records()`、`apply_filter()`、`_selected_record()`、`edit_selected()`、`delete_selected()`、`export_excel()`；模組函式 `_dash(value)`、`_date_cell(record)`、`_date_tip(record)`

**`RecordEditDialog`**：`_build()`、`_load()`、`_on_qty_changed()`、`_on_date_changed()`、`_sync_date_hint()`、`_on_doc()`、`_collect()`、`_validate_and_accept()`

**`StatisticsPage`**：`_build()`、`_set_date_hint()`、`_fill()`（staticmethod）、`refresh_data()`、`_set_card_sub()`；模組函式 `_card(title, grid, col, highlight)`

**`SettingsPage`**：`_build()`、`refresh_data()`、`_load_auto_refresh_fields()`、`choose_excel()`、`load_sheets()`、`apply_settings()`、`_notify_auto_refresh()`、`refresh_column_status()`、`ensure_optional_columns()`、`add_optional_columns()`、`_theme_changed()`、`reload_all()`、`_notify_refresh()`、`open_excel()`、`open_folder()`

**`MainWindow`**：`__init__()`、`_build_tray_icon()`（staticmethod）、`_on_tray_activated()`、`_restore_from_tray()`、`changeEvent()`、`switch_page()`、`set_dark()`、`_mark_active_theme()`、`refresh_all_pages()`、`show_error_if_any()`；**全域跨日**：`_setup_day_guard()`、`check_day_rollover()`

**`AppContext`**：`__init__()`、`configure()`、`set_theme()`、`make_service()`、`reload()`

### 8.9 模組層函式與異常類別（總表）

| 名稱 | 檔案 | 說明 |
| ---- | ---- | ---- |
| `run()` | `main.py:14` | 程式主流程，回傳 `app.exec()` 結果 |
| `apply_theme(app, dark)` | `src/ui/theme.py` | 設定 QSS |
| `palette(dark)` | `src/ui/theme.py` | 取色票 dict |
| `_build_light()` / `_build_dark()` | `src/ui/theme.py` | 產生 QSS 字串 |
| `get_logger(name, log_dir)` | `src/utils/logger.py` | 取得（並初始化）每日檔 logger |
| `default_log_dir()` | `src/utils/logger.py` | 決定 logs 目錄 |
| `runtime_base_dir()` / `default_config_path()` | `src/utils/settings_manager.py` | 執行基礎目錄與設定檔路徑 |
| `validate_for_save(...)` | `src/services/validation_service.py:42` | 存檔前驗證 |
| `analyze` / `is_known_prefix` / `get_detect_company` | `src/services/company_detector.py` | 公司判別 |
| `_sorted_desc(counter)` | `src/services/statistics_service.py:113` | 排序 helper |
| `KEEP_BACKUPS_FOREVER` | `src/services/backup_service.py:19` | 常數 = 0（永不刪除） |
| `FIELD_HEADER_CANDIDATES` / `FIELD_ORDER` / `AUTO_ADDABLE_COLUMNS` | `src/services/excel_service.py` | Excel 欄位對應設定 |
| `ExcelLockedError` | `src/services/excel_service.py:53` | 檔案鎖定／不存在例外（**實際被 UI 捕捉**） |
| `ValidationError` | `src/services/validation_service.py:21` | 驗證例外（**未被使用**） |

---


## 9. 新增／修改／刪除（CRUD）流程

### Create

```
UI 輸入（EntryPage：日期 / 客戶名稱 / 出通單號 / 出口國內 / 報告類型 / 數量 / 箱數）
   ↓  _collect_record()
資料處理：OQCRecord 建構（month 由 date 推得；company 初始為 ""）
   ↓
即時判別：cd.analyze(document_number) → known / no_prefix / unknown
   ↓  save_record() 前置屏障（Excel 已設定 / 單號非空 / 日期合理 / 非未知代碼 / 公司合法）
讀取既有單號：svc.load() → svc.all_document_numbers() → svc.close()
   ↓
驗證：vs.validate_for_save(rec, is_new=True, existing_document_numbers=existing)
   - has_error → QMessageBox.warning(「無法儲存」, error_text) → return
   - warnings（重複單號）→ QMessageBox.question「仍要新增嗎？」→ No 則 return
   ↓
選用補欄：if settings.auto_add_columns → svc.ensure_optional_columns()
   ↓
Excel 寫入：svc = ctx.make_service()；svc.load()
             svc.add_record(rec)
               ├─ ensure_writable()（不存在/被鎖 → ExcelLockedError）
               ├─ BackupService(file_path, keep=0).create_backup()
               ├─ row = _next_write_row()
               ├─ _write_record_at(rec, row, copy_from=row-1)
               └─ _store()（workbook.save）
             svc.close()
   ↓  （except ExcelLockedError → warning；except Exception → critical）
記憶體同步：ctx.reload()
   ↓
完成提示：QMessageBox.information（單號 / 公司 / 數量 K-KK / 箱數）
   ↓
clear_form()
```

**注意**：此流程中 Excel 被打開 **2 次**（一次為讀單號，一次為寫入），每次 `load()` 都是完整 `load_workbook()`。

### Read

```
Excel 檔
   ↓  ExcelService.load()
   - load_workbook(path, data_only=False)
   - sheet = workbook[sheet_name]（不存在則 worksheets[0]）
   - header_row = _find_header_row()（前 12 列 × 前 15 欄）
   - _locate_columns() → column_map（依表頭文字）
   ↓  read_all()
   - 逐列：跳過「刪除註記」以 DEL: 開頭者
   - 跳過 date/customer/company/doc/ship 全為空的列
   - 解析日期（datetime/date/序列數/字串）
   - 解析月份（非數字 → 0）
   - 空白月/日向前沿用 last_month / last_date
   - 建構 OQCRecord(excel_row=r, legacy_company=company)
   - 報告類型：report_value_to_text()
   - 數量/箱數：to_int_number()
   ↓
list[OQCRecord]
   ↓
AppContext.current_records（共享狀態）
   ↓
UI 呈現：
   - HomePage._render()：依日期區間 filter → 統計卡片 + 表格（搜尋→排序→分頁）
   - RecordsPage.apply_filter()：公司篩選 + 關鍵字 → 表格
   - StatisticsPage.refresh_data()：StatisticsService 計算
```

### Update

```
UI：RecordsPage 選取一列 → _selected_record()（用 Qt.UserRole 回查 self._rows）
   ↓
開啟 RecordEditDialog(record, context)
   - _load()：日期 show_date_faithfully()、公司顯示 Excel 原值、數量/箱數/報告類型回填
   ↓
使用者修改 → _collect() 建構新 OQCRecord（保留 excel_row 與 legacy_company）
   ↓
_validate_and_accept()：
   1) is_plausible_date 檢查 → 異常時詢問確認
   2) svc.load() → read_all() → 取「其他列」單號（排除 excel_row）→ svc.close()
   3) vs.validate_for_save(newrec, is_new=False, existing_document_numbers=others)
   4) 重複單號 → 詢問
   5) 公司別與原值不同 → QMessageBox.question「公司別將由 X 變更為 Y，是否套用？」
   ↓
選用補欄：if settings.auto_add_columns → svc.ensure_optional_columns()
   ↓
Excel 寫入：svc.load() → svc.update_record(excel_row, newrec) → svc.close()
   - ensure_writable() → create_backup()
   - _write_record_at(row=excel_row, copy_from=excel_row) → _store()
   ↓
ctx.reload() → QMessageBox「✓ 紀錄已更新」→ self.accept()
   ↓
RecordsPage.refresh_data()（再次讀檔重繪）
```

> 歷史公司值**不重算**：`is_new=False` 時，若判別為 `no_prefix` 則沿用原值；若為 `known` 但與原值不同，則由使用者決定是否套用。

### Delete

```
UI：RecordsPage 選取一列 → 確認 excel_row 存在
   ↓
QMessageBox.question（訊息明示「僅在『刪除註記』欄標記刪除，原資料仍完整保留、可回溯」）
   ↓（Yes）
svc.load() → svc.soft_delete_record(rec.excel_row)
   - ensure_writable() → create_backup()
   - _ensure_delete_marker_col()（缺欄則在 max_column+1 補「刪除註記」表頭）
   - 該列 deleted 欄 = "DEL:yyyy/mm/dd"
   - _store()
→ svc.close()
   ↓
ctx.reload() → refresh_data() → QMessageBox「✓ 已刪除並記入備份註記（原資料已保留）」
```

> **無硬刪除路徑**（`delete_record()` 未被 UI 呼叫）。刪除為「可逆」操作：在 Excel 清除 `DEL:` 文字即恢復顯示。
> **無「還原」UI**：備份檔需由使用者在檔案總管手動複製回原位置。

### 其他 CRUD 相關路徑

| 路徑 | 寫 Excel | 備份 | 說明 |
| ---- | ---- | ---- | ---- |
| 設定頁一鍵補欄 | 是（`_store()`） | 是 | 僅在 `missing_columns()` 非空時才備份＋寫檔 |
| 儲存時自動補欄 | 否（本身不存檔） | 否 | 由後續 `add_record`/`update_record` 的備份與存檔涵蓋 |
| 匯出 Excel | 另存新檔 | 否 | 使用 `openpyxl.Workbook()`，與原檔無關 |

---


## 10. 客製化難度分析

> 說明：以下難度判斷基於「目前程式碼結構」，僅指出**需要修改的位置與範圍**，**不提供實作建議、不執行任何修改**。
> 難度定義：`[容易]`＝改常數或單一檔案少量行數；`[中等]`＝需改 2~4 個檔案且需理解既有資料流；`[困難]`＝需改動核心資料結構／多處邏輯且影響既有資料相容性。

### A. 客戶要增加一個欄位（例：批號）

**判斷：[中等]（僅需顯示/儲存、不參與統計與公司判別時）／[中等偏難]（需參與搜尋、統計、驗證時）**

| 需修改位置 | 內容 |
| ---- | ---- |
| `src/models/oqc_record.py` | 新增 `OQCRecord` 欄位（dataclass 欄位 + `to_excel_tuple()` 的 dict） |
| `src/services/excel_service.py` | ① `FIELD_HEADER_CANDIDATES` 新增 `"batch": ["批號"]`；② `FIELD_ORDER` 加入；③ `_write_record_at()` 新增一段寫入邏輯（**目前是逐欄 if 手寫，非迴圈**）；④ 若需自動補欄，加入 `AUTO_ADDABLE_COLUMNS` |
| `src/ui/entry_page.py` | 新增輸入元件 + `_collect_record()` 帶入值 |
| `src/ui/record_edit_dialog.py` | 新增輸入元件 + `_load()` 回填 + `_collect()` 帶出 |
| `src/ui/records_page.py` | `COLUMNS` 常數 + 欄位索引常數 + `apply_filter()` 的 `vals` 清單 + `MIN_WIDTHS` + 搜尋欄位字串 |
| `src/ui/home_page.py` | `HEADERS` + 欄位索引常數 + `_fill_table()` 的 `vals` + `MIN_WIDTHS` + 搜尋欄位字串 |
| `src/ui/records_page.py` `export_excel()` | 匯出時的 `ws.append([...])` 清單 |
| `src/services/validation_service.py` | 若欄位必填／有值域限制，需加檢查 |
| `src/services/statistics_service.py` | 若要統計，需加方法 |
| `src/ui/statistics_page.py` | 若要顯示統計，需加卡片 |

**是否需改核心程式**：需要（`excel_service._write_record_at()` 與 `read_all()` 是核心，且為**逐欄手寫**而非資料驅動）。
**是否存在大量硬編碼**：是。UI 表格欄位以「清單 + 數字索引常數」硬編；`excel_service` 的欄位寫入亦為逐欄 if。**同一欄位需在 4~8 個地方各補一次**。
**是否容易形成模板**：目前**不容易**。沒有欄位定義集中表（如 `[{key, 表頭, 型別, 必填}]`），新增欄位須人工同步多處。

### B. 客戶要修改 Excel 欄位名稱

**判斷：[容易]（若新名稱已在候選清單內）／[容易]（若為全新名稱，僅改一個 dict）**

| 情境 | 難度 | 修改位置 |
| ---- | ---- | ---- |
| 新名稱已在 `FIELD_HEADER_CANDIDATES` 候選中（如「客戶」↔「客戶名稱」、「單號」↔「出通單號」） | **[容易]** | **不需修改任何程式**，使用者直接改 Excel 表頭即可 |
| 名稱以候選字串**開頭**（如「報告類型(2電子)」、「數量(個)」） | **[容易]** | **不需修改程式**（`_locate_columns()` 用 `startswith` 比對） |
| 全新名稱（如「客戶廠商」「出貨編號」） | **[容易]** | 只需在 `src/services/excel_service.py` 的 `FIELD_HEADER_CANDIDATES` 對應候選清單中加一個字串。**單一檔案、單處修改** |
| 名稱衝突（多欄都以候選字串開頭） | [中等] | `_locate_columns()` 取**第一個**命中者；需調整 Excel 表頭或候選清單 |

**是否需改核心程式**：僅第 3 種情境需要，且僅改一個 dict。
**是否存在大量硬編碼**：此部分設計良善——欄位位置不寫死，名稱集中在單一 dict。
**是否容易形成模板**：**是**，這是最容易客製化的部分。

### C. 客戶提供完全不同的 Excel 表格

**判斷：[中等]（表頭文字可對應）／[困難]（表頭／結構差異過大）**

| 情境 | 難度 | 說明 |
| ---- | ---- | ---- |
| 表頭名稱不同、但語意相同（例如「出貨單號」取代「出通單號」） | **[容易～中等]** | 通常只需擴充 `FIELD_HEADER_CANDIDATES` |
| 表頭位置不在前 12 列 / 不在前 15 欄 | **[中等]** | `_find_header_row()` 的掃描範圍是硬編常數（`min(max_row,12)`、`min(max_column,15)`） |
| 沒有「月份」欄（只有「日期」） | **[容易]** | `read_all()` 已有 fallback：`if eff_date is not None and not month_int and last_month == 0: eff_month = eff_date.month` |
| 沒有「公司」欄 | **[中等]** | `company` 對應不到 → `read_all()` 讀入空字串、`_write_record_at()` 不寫入該欄；公司資訊形同消失，統計的「公司別統計」將為空 |
| 沒有「報告類型」欄 | **[容易]** | 該欄對應不到即整段邏輯自動跳過（`if c_rep:` / `if cmap.get(...)`） |
| 沒有「出口/國內」欄 | **[中等]** | `validation_service` 的「請選擇出口／國內」是**必填檢查**，會擋下所有存檔；需改驗證規則 |
| 表頭不在同一列（多列合併表頭） | **[困難]** | `_find_header_row()` 以「單列同時包含 4 個關鍵字」判斷，合併儲存格情境下可能判不出來 |
| 一張表有多個區塊／多個表頭 | **[困難]** | 目前邏輯假設「一個 sheet = 一張從表頭列開始的連續表格」 |
| 需要多個工作表分別對應不同格式 | **[困難]** | 目前一次僅操作**單一** worksheet |
| 欄位是公式（非值） | **[困難]** | `load_workbook(..., data_only=False)` 讀回的是**公式字串**而非計算結果，日期／數量判讀會失敗 |
| 有合併儲存格的資料列 | **[困難]** | `read_all()` 逐格取值，合併格的空白格會讀到 `None`，可能導致該列被視為空列 |

**是否需改核心程式**：多數情境需要改 `excel_service.py` 的 `_find_header_row()` / `_locate_columns()` / `read_all()`。
**是否存在大量硬編碼**：是（表頭列掃描範圍、關鍵欄位組合條件、必填欄位規則）。
**是否容易形成模板**：**目前不容易**。要支援「任意表格」，需將候選名稱、掃描範圍、必填規則等改為可由設定驅動——目前全部寫在程式碼中。

### D. 客戶要求增加下拉選單

**判斷：[容易～中等]**（依下拉的資料來源而定）

| 情境 | 難度 | 修改位置 |
| ---- | ---- | ---- |
| 新增一個固定選項的下拉（如「檢驗類別」：進料/製程/出貨） | **[容易]** | 在 UI 檔新增 `QComboBox` + `addItems([...])`；若需存 Excel，需同步 A 情境的欄位修改 |
| 將現有輸入改成下拉（如客戶名稱改為純下拉） | **[容易]** | `entry_page.py` 的 `customer_combo.setEditable(False)` 即可 |
| 下拉選項來自 Excel 另一張工作表 | **[中等]** | 需新增讀取其他 sheet 的邏輯（目前 `ExcelService` 一次只操作一個 sheet） |
| 下拉選項來自設定檔 | **[中等]** | `SettingsManager` 目前只支援扁平 key-value，可存 list，但需新增 UI 維護介面（目前**無**此類設定 UI） |
| 連動式下拉（選 A 後 B 的選項改變） | **[中等]** | 需新增 `currentIndexChanged` 串接邏輯 |

**是否需改核心程式**：通常不需（純 UI）。若下拉值需寫回 Excel，則回到 A 情境。
**是否存在大量硬編碼**：現有 4 個下拉（`range_combo`、`company_filter`、`theme_combo`、`sheet_combo`）皆為硬編清單；`company_filter` 的 `FILTER_KEYS` 與 `company_detector.ALL_COMPANIES` 重複。
**是否容易形成模板**：**是**，下拉本身容易；但「選項清單可設定化」目前不具備。


### E. 客戶要求增加檢驗項目

**判斷：[困難]**

- 現有程式**完全沒有「檢驗項目」概念**：`OQCRecord` 只有 9 個固定欄位，`FIELD_HEADER_CANDIDATES` 也只有這 9 個 + `deleted`。
- 檢驗項目通常是「一筆紀錄對多個檢驗項目」的**一對多關係**。目前資料模型是「一列 = 一筆紀錄」的**扁平結構**，不支援子表格／明細列。
- 可行度取決於客戶期待的呈現方式：
  - 若只是「把檢驗結果當成一個固定欄位（一個儲存格內放文字）」→ 可視為 A 情境的單欄新增，**[中等]**。
  - 若需要「多個檢驗項目 × 每項都有自己的值/判定」→ 需要全新的資料結構與 UI（明細表、子對話框、Excel 多列/多欄展開），**[困難]**。
- 相關需改動：`oqc_record.py`（結構）、`excel_service.py`（讀寫與列定位）、`validation_service.py`（驗證）、`statistics_service.py`（統計）、新增 UI。

**是否需改核心程式**：是（資料模型本身）。
**是否存在大量硬編碼**：是（欄位固定清單）。
**是否容易形成模板**：**不容易**。

### F. 客戶要求增加統計

**判斷：[容易]（既有欄位的重新組合）／[中等]（新欄位的統計、新的時間口徑）／[困難]（跨表統計）**

| 情境 | 難度 | 修改位置 |
| ---- | ---- | ---- |
| 用既有欄位做新統計（如「本月各公司出口數量」） | **[容易]** | `statistics_service.py` 新增方法；`statistics_page.py` 加卡片或表格 |
| 新增「依月份分組的趨勢統計」 | **[中等]** | 需新增 `group_by` 邏輯；`StatisticsService` 目前只有 `company_stats_for(month_year)` 這種單月過濾，沒有序列化月份統計 |
| 統計新增欄位（如批號統計） | **[中等]** | 需先完成 A 情境的欄位新增，再加統計 |
| 指定日期範圍統計（非固定「今日/本月」） | **[中等]** | `StatisticsService` 的「本月」定義來自建構子的 `today`；需改為可傳入區間 |
| 跨工作表／跨檔案統計 | **[困難]** | 目前一次只讀一個 sheet；`StatisticsService` 也只吃一份 records |

**是否需改核心程式**：通常不需改 `excel_service`；主要在 `statistics_service.py` 與 `statistics_page.py`。
**是否存在大量硬編碼**：統計項目（11 張卡片）全部在 `statistics_page._build()` 中以 `_card(...)` 逐一硬編，`self.cards` dict 的 key 也是硬編字串。
**是否容易形成模板**：**中等**。加「數值型統計」容易；加「新的時間口徑」或跨表統計較麻煩。

### G. 客戶要求增加搜尋條件

**判斷：[容易]**

| 情境 | 難度 | 修改位置 |
| ---- | ---- | ---- |
| 讓搜尋涵蓋新欄位 | **[容易]** | `records_page._filtered_records()` 的 `hay` 字串清單、`home_page._apply_search()` 的 `hay` 清單（各加一個欄位名）——**各 1 行** |
| 改成「指定欄位搜尋」（如下拉選欄位再搜） | **[容易～中等]** | `records_page.py` 的搜尋列新增一個「搜尋欄位」`QComboBox`，並改寫 `_filtered_records()` |
| 增加日期範圍搜尋（在紀錄管理頁） | **[中等]** | 目前紀錄管理只有「公司下拉 + 關鍵字」；日期範圍搜尋只在首頁。需新增日期控制項 |
| 增加多條件 AND/OR 組合 | **[中等]** | 需新增條件列 UI 與組合邏輯 |
| 搜尋需比對不在 `records` 中的 Excel 欄位 | **[中等]** | 需在 `read_all()` 一併讀入該欄位，或在 `ExcelService` 層做搜尋 |

**是否需改核心程式**：通常不需。
**是否存在大量硬編碼**：搜尋欄位清單為硬編字串拼接（各頁一份）。
**是否容易形成模板**：**是**。

### H. 客戶要求修改 UI 欄位

**判斷：[容易～中等]**

| 情境 | 難度 | 說明 |
| ---- | ---- | ---- |
| 改欄位顯示文字（Label / 表頭） | **[容易]** | UI 檔中的中文字串；表格表頭為 `COLUMNS`/`HEADERS` 常數 |
| 調整欄位順序 | **[中等]** | 需同步改「顯示清單」與「欄位索引常數」（`C_MONTH=0, C_DATE=1 …`／`COL_DATE, COL_CUSTOMER …`），順序一改所有索引都要跟著改 |
| 隱藏某欄 | **[中等]** | 同上索引連動 |
| 調整間距/寬度/對齊 | **[容易]** | `MIN_WIDTHS` dict、`setup_table(...)` 參數、QSS |
| 改整體配色/字型 | **[容易]** | `src/ui/theme.py` 的 `COMMON_QSS` / `_build_light()` / `_build_dark()` |
| 重新設計版面（如改成向導式、Tab 式） | **[困難]** | 需重寫 `_build()` 與版面管理 |

**是否需改核心程式**：否（除欄位順序變動需同步索引常數）。
**是否存在大量硬編碼**：是——表格欄位以「清單 + 獨立數字常數」定義（如 `C_MONTH, C_DATE, ... = 0, 1, ...` 與 `MIN_WIDTHS = {C_MONTH: 56, ...}`），目前**沒有**「欄位定義物件」抽象。
**是否容易形成模板**：**中等**。

### I. 客戶要求改成另一種紀錄表

**判斷：[困難]**

此情境等於「換一套業務語意」。目前程式中硬綁定在「OQC 出貨紀錄」的概念如下：

| 硬綁概念 | 位置 |
| ---- | ---- |
| 9 個固定欄位（月份/日期/客戶/公司/出通單號/出口國內/報告類型/數量/箱數） | `oqc_record.py`、`excel_service.FIELD_HEADER_CANDIDATES`、`FIELD_ORDER` |
| 公司判別規則（5 個英文前綴 → 5 家公司 + 健略 fallback） | `company_detector.COMPANY_RULES` |
| 出口/國內 只允許兩個值 | `helpers.SHIPMENT_TYPES`、`validation_service` |
| 報告類型只允許 紙本/電子/紙本+電子（Excel 存 1/2/1+2） | `helpers.REPORT_TYPE_MAP` |
| 公司清單（下拉與驗證用） | `company_detector.ALL_COMPANIES`、`records_page.FILTER_KEYS` |
| 畫面文字全部為 OQC 用語 | 全部 UI 檔 |

→ 若客戶的紀錄表**欄位語意相近**（例如「進料檢驗紀錄」但欄位仍是 日期/廠商/單號/數量），可視為 A+B 情境的組合，**[中等]**。
→ 若客戶的紀錄表語意**明顯不同**（例如訂單管理、資產盤點、派工單），現有程式的欄位與規則幾乎全部需要重新定義，**[困難]**。

**是否需改核心程式**：是（資料模型 + 驗證規則 + 判別規則）。
**是否存在大量硬編碼**：是。
**是否容易形成模板**：**目前不容易**。

### J. 客戶要求將資料輸出成另一種 Excel

**判斷：[容易～中等]**

| 情境 | 難度 | 說明 |
| ---- | ---- | ---- |
| 改變目前匯出檔的欄位/順序/名稱 | **[容易]** | `records_page.export_excel()` 中的 `ws.append(COLUMNS)` 與資料列清單（**單一函式內**） |
| 加上表頭樣式、標題列、頁首 | **[中等]** | 目前匯出**完全沒有格式**（無粗體、無框線、無欄寬）；需新增樣式程式碼 |
| 匯出成特定客戶範本（多區塊、合併儲存格、固定列印範圍） | **[中等～困難]** | 需改為「開啟範本檔 → 填值」模式；目前是「新建空白 workbook」 |
| 匯出含統計彙總頁 | **[中等]** | 需新增第二個 sheet 與統計邏輯 |
| 匯出成 CSV / PDF / Word | **[困難]** | 程式碼目前**完全沒有** CSV / PDF / Word 匯出實作（`openpyxl` 只產生 `.xlsx`） |
| 依既有的「客戶 Excel 範本」套版 | **[中等]** | 可用 openpyxl 載入範本後填值，但仍需處理表頭／欄位定位 |

**是否需改核心程式**：否（匯出邏輯獨立於 `export_excel()` 內，不改 Excel 讀寫核心）。
**是否存在大量硬編碼**：匯出的 9 欄清單硬編在 `export_excel()`（與畫面 `COLUMNS` 共用同一個常數，這是好的部分）。
**是否容易形成模板**：**中等**。


### 10.1 客製化難度總結表

| 情境 | 難度 | 需改核心程式 | 主要修改檔案數 | 有無集中客製點 |
| ---- | ---- | ---- | ---- | ---- |
| A. 增加一個欄位 | [中等] | 是 | 4~8 | 部分（欄位名集中，資料結構與 UI 分散） |
| B. 修改 Excel 欄位名稱 | [容易] | 多數免 | 0~1 | **有**（`FIELD_HEADER_CANDIDATES`） |
| C. 完全不同的 Excel 表格 | [中等]～[困難] | 是 | 1~3（但改動幅度大） | 部分 |
| D. 增加下拉選單 | [容易]～[中等] | 通常否 | 1~2 | 無（清單散在 UI） |
| E. 增加檢驗項目 | [困難]（多項目明細）／[中等]（單欄） | 是 | 3~6 | 無 |
| F. 增加統計 | [容易]～[困難] | 否～是 | 1~2 | 部分（`statistics_service`） |
| G. 增加搜尋條件 | [容易] | 否 | 1~2 | 部分（搜尋欄位清單散在兩頁） |
| H. 修改 UI 欄位 | [容易]～[中等] | 否 | 1~2 | 部分（表頭常數 vs 數字索引） |
| I. 改成另一種紀錄表 | [困難] | 是 | 6+ | 無（業務語意全綁定） |
| J. 輸出成另一種 Excel | [容易]～[中等] | 否 | 1 | **有**（`export_excel()` 單一函式） |

### 10.2 客製化的集中點（程式碼中已有的設計）

| 客製面向 | 集中位置 | 說明 |
| ---- | ---- | ---- |
| 公司判別規則 | `company_detector.COMPANY_RULES`（單一 dict）+ `COMPANY_FALLBACK` | 註解中明確說明「未來新增公司代碼時只需修改本檔」 |
| Excel 表頭對應名稱 | `excel_service.FIELD_HEADER_CANDIDATES`（單一 dict） | 支援多候選 + 前綴比對 |
| 報告類型對應 | `helpers.REPORT_TYPE_MAP`（單一 dict） | UI 文字 ↔ Excel 代碼 |
| 出口/國內值域 | `helpers.SHIPMENT_TYPES`（單一 list） | |
| 自動補欄清單 | `excel_service.AUTO_ADDABLE_COLUMNS`（單一 list） | 僅「數量」「箱數」 |
| 主題配色 | `theme.py` 的 `*_PALETTE` dict + QSS 字串 | |
| 首頁快捷區間 / 範圍選項 | `home_page.QUICK_FILTERS` / `RANGE_OPTIONS` | |
| 表格樣式 | `widgets/table_style.py`（單一模組） | |
| 匯出欄位 | `records_page.COLUMNS`（單一 list） | |

### 10.3 客製化時需同步修改多處的項目（分散點）

| 項目 | 分散位置 | 風險 |
| ---- | ---- | ---- |
| 新增／調整表格欄位 | `records_page.COLUMNS` + `C_*` 索引常數 + `MIN_WIDTHS` + `apply_filter()` 的 `vals`；`home_page.HEADERS` + `COL_*` + `MIN_WIDTHS` + `_fill_table()` 的 `vals`；`export_excel()` 的資料列 | 漏改一處即欄位錯位 |
| 公司清單 | `company_detector.ALL_COMPANIES`、`records_page.FILTER_KEYS` | 兩處需同步 |
| Excel 欄位寫入 | `FIELD_ORDER` + `_write_record_at()` 逐欄 if + `read_all()` 逐欄 if | 新增欄位需兩處各加一段 |
| 首頁常數 | `home_page.py` 的 `DEFAULT_AUTO_REFRESH_SECS` / `MIN_AUTO_REFRESH_SECS` 被 `settings_page.py` import | 跨檔常數相依 |
| 統計卡片 | `statistics_page._build()` + `self.cards` dict key + `refresh_data()` | 加卡片需改 3 處 |

---


## 11. 硬編碼與環境依賴

### 11.1 硬編碼清單

| 項目 | 發現位置 | 影響 | 嚴重程度 |
| ---- | ---- | ---- | ---- |
| 固定磁碟／路徑（掃描建議用） | `src/utils/settings_manager.py:96` → `"C:\\OQC", "C:\\"` | 只在「選擇 Excel」對話框的起始目錄建議中使用；檔案不存在時 `os.path.isdir` 過濾，不影響功能 | [低] |
| 固定使用者家目錄推導 | `src/utils/settings_manager.py:92` → `os.path.expanduser("~")` | 用於建議路徑（Desktop/Downloads/Documents）；非硬編使用者名稱，屬正常做法 | [低] |
| 固定 Excel 檔名搜尋關鍵字 | `src/utils/settings_manager.py:104-105` | 只影響建議清單，不影響實際運作（使用者仍可自選任何檔名） | [低] |
| 預設 Sheet 名稱 `"NEW"` | `src/utils/settings_manager.py:30`、`src/ui/app_context.py:17` | 為預設值；檔案無此 sheet 時自動 fallback 到第一個 sheet，**不影響相容性** | [低] |
| 固定 Excel 表頭名稱候選 | `src/services/excel_service.py:32-43`（`FIELD_HEADER_CANDIDATES`） | 客戶 Excel 表頭若不在候選清單內，該欄位對應不到 → **靜默漏寫／漏讀** | **[高]** |
| 表頭列掃描範圍寫死 | `src/services/excel_service.py:115,117`（`min(ws.max_row,12)`、`min(ws.max_column,15)`） | 表頭在第 13 列之後或第 16 欄之後 → 判不出表頭，fallback 為第 1 列 | [中] |
| 表頭列判定關鍵字組合寫死 | `src/services/excel_service.py:119-121`（需 月份/日期 + 客戶 + 公司 + 出通單號） | 缺任一關鍵欄位的表格會判不出表頭 | [中] |
| 固定公司判別規則（5 個前綴 + 健略） | `src/services/company_detector.py:22-31` | 客戶若使用其他公司代碼／無此分類 → 無法判別（`unknown` 會**擋下存檔**） | **[高]** |
| 前綴只取前 3 碼 | `src/services/company_detector.py:98`（`leading[:3]`） | 若客戶單號前綴長度規則不同（2 碼或 4 碼語意前綴）會誤判 | [中] |
| 固定公司清單（下拉與驗證） | `src/services/company_detector.py:34`（`ALL_COMPANIES`）、`src/ui/records_page.py:33`（`FILTER_KEYS`） | **兩處重複**，新增公司需同步；且下拉清單硬編 | **[高]**（維護風險） |
| 出口/國內 固定兩值 | `src/utils/helpers.py:26`（`SHIPMENT_TYPES`）、`src/services/validation_service.py:68` | 客戶若用「外銷/內銷」等用語 → 驗證失敗擋存檔 | **[高]** |
| 報告類型固定三值 | `src/utils/helpers.py:14-23`（`REPORT_TYPE_MAP`） | 客戶報告類型不同（如「無報告」） → 值域檢查擋下 | [中] |
| 固定 Excel 報告代碼（`1`/`2`/`1+2`） | `src/utils/helpers.py:14-18` | 需與既有 Excel 慣例一致；若客戶 Excel 用文字存 → 讀取時回傳原值字串，統計對不上 | [中] |
| 可自動補欄僅限「數量」「箱數」 | `src/services/excel_service.py:50`（`AUTO_ADDABLE_COLUMNS`） | 其他新欄位無法自動補 | [中] |
| 軟刪除標記字串 `DEL:` | `src/services/excel_service.py:166,472` | 若 Excel 既有資料的「刪除註記」欄意外以 `DEL:` 開頭，該列會被靜默跳過 | [中] |
| 欄位寫入順序硬編（`FIELD_ORDER`） | `src/services/excel_service.py:44-46` | 只用於 `delete_record()`（未被 UI 呼叫），目前**不影響現行寫入**（寫入是逐欄 if） | [低] |
| 固定 UI 尺寸 | `src/ui/main_window.py:25-28`（`SIDEBAR_WIDTH=184`、`DEFAULT_SIZE=(1120,720)`、`MIN_SIZE=(900,600)`）；`record_edit_dialog.py:35`；`number_box.py:65`；`home_page.py` 各 `setMinimumWidth(126/104)` | 小螢幕（如 1024×768）可能觸發最小尺寸限制；DPI 縮放 200% 時亦可能擁擠 | [中] |
| 固定字型 | `src/ui/theme.py`（`"Segoe UI", "Microsoft JhengHei", sans-serif`）、`src/ui/widgets/table_style.py:41`（`QFont("Consolas")`） | 目標電腦若無這些字型（非 Windows／精簡版）會 fallback，版面可能微幅變化 | [低] |
| 固定數量輸入上限 | `src/ui/entry_page.py`、`record_edit_dialog.py`（`NumberBox(99_999_999)`）；箱數 `NumberBox(999_999)` | 超過上限會被截斷為上限值（靜默）；數量上限 8 位數、箱數 6 位數 | [低] |
| 固定 NumberBox 正規表達式 | `src/ui/widgets/number_box.py:47`（`^[0-9]{0,12}$`） | 不允許小數或負數；符合數量/箱數語意 | [低] |
| 固定時間窗（日期合理性） | `src/utils/helpers.py:242-243`（`PAST_DAYS_LIMIT=1095`、`FUTURE_DAYS_LIMIT=7`） | 超過 3 年前的歷史資料無法用日期選擇器輸入（可用 `show_date_faithfully` 編輯既有值）；未來 7 天以上無法登打 | [中] |
| 首頁列表分頁常數 | `src/ui/home_page.py:60,63`（`PAGE_SIZE=30`、`PAGING_MIN_ROWS=31`）、`MAX_TABLE_ROWS=30` | 純顯示設定 | [低] |
| 首頁預設範圍 | `src/ui/home_page.py:55`（`DEFAULT_RANGE_START=1`，即「近 7 天」） | 啟動後首頁預設顯示近 7 天 | [低] |
| 自動刷新下限 | `src/ui/home_page.py:59`（`MIN_AUTO_REFRESH_SECS=5`）、`DEFAULT_AUTO_REFRESH_SECS=60` | 設定值 < 5 會被改為 60 | [低] |
| 日期顯示格式固定 | `safe_date_edit.py:45`（`"yyyy/MM/dd"`）、`excel_service.py:541`（`"yyyy/mm/dd"`）、`OQCRecord.display_date`（`"%Y/%m/%d"`） | 格式固定為 `yyyy/MM/dd`；客戶若需其他地區格式需改 | [低] |
| 匯出預設檔名／工作表名 | `src/ui/records_page.py:256,263`（`"OQC匯出_篩選.xlsx"`、`"匯出"`） | 僅為預設值，檔名使用者可更改；sheet 名固定 | [低] |
| 系統匣圖示顏色與文字 | `src/ui/main_window.py:148`（`QColor("#1E88E5")`）、繪製文字「OQC」 | 品牌顯示 | [低] |
| 提示訊息中的公司名稱 | `src/ui/entry_page.py:307-309`、`company_detector.py` 公司名 | 真實公司名稱寫在程式碼中（見 §20 敏感資訊） | [中] |
| 日期格式解析候選清單 | `src/utils/helpers.py`（`parse_date_string()` 的 `%Y-%m-%d`/`%Y-%m`/`%Y%m%d`/`%d-%m-%Y`） | 不支援如「民國年」等特殊格式 | [低] |
| 固定 Python 版本檢查 | `build.bat:11`（訊息寫「Python 3.10+」）、`requirements.txt`（未寫版本） | 實際最低版本未在程式碼強制檢查 | [低] |
| 固定套件版本（下限式） | `requirements.txt`（`PySide6>=6.6`、`openpyxl>=3.1`、`pyinstaller>=6.0`） | 未鎖定版本；不同環境可能取得不同版本 | [中] |
| Windows 專屬呼叫 | `src/ui/settings_page.py:301,311`（`os.startfile`） | 非 Windows 平台會 `AttributeError`（`open_folder()` 無對應捕捉） | [中] |
| CMD 編碼相依 | `make_portable.bat`（ASCII-only 註解）、`build.bat`（含中文字元訊息） | 註解中明確記錄：UTF-8 無 BOM 的 `.bat` 在 cp950 下中文會亂碼 | [低] |
| 系統匣可用性相依 | `src/ui/main_window.py`（`isSystemTrayAvailable()`） | 少數環境無系統匣時功能退化（已有檢查保護） | [低] |
| DPI 縮放相依 | `tests/ui_p2_check.py` 測試項目含 DPI 相關檢查 | 高 DPI 下版面表現需實機驗證 | [低] |

### 11.2 特定電腦環境依賴摘要

| 依賴 | 說明 | 嚴重程度 |
| ---- | ---- | ---- |
| Windows 作業系統 | `os.startfile()`、`.bat` 建置腳本、README 明載 | **[高]**（若未打算支援其他 OS，屬預期設計） |
| 64 位元 | README 明載；PyInstaller 打包產出為 64 位元 | [中] |
| 可寫入的 `config\` 目錄 | `SettingsManager.save()` 未做例外處理，唯讀環境會拋錯 | **[高]** |
| 可寫入的 Excel 所在目錄 + `backup\` 子目錄 | `BackupService.__init__` 執行 `os.makedirs(backup_dir, exist_ok=True)`；若無權限會拋 `OSError`（在建構子中，未捕捉） | **[高]** |
| 可寫入的 `logs\` 目錄 | `logger.default_log_dir()` + `os.makedirs()`（未包 try） | [中] |
| Excel 未被其他程式獨佔 | 有偵測與提示，屬預期行為 | [中] |
| 本機已安裝 Excel（非必需） | 程式本身**不需要** Excel／Office；`openpyxl` 為純 Python 實作。但「開啟 Excel」按鈕與使用者手動開啟備份檔時需要 | [低] |

### 11.3 不使用固定路徑的證據（正面）

- `ExcelService` **完全沒有**硬編 Excel 路徑 —— 一律由建構子傳入。
- 設定檔路徑由 `runtime_base_dir()` 動態決定（原始碼＝專案根、frozen＝exe 所在目錄），**支援可攜版（USB 隨身碟）**。
- 專案內**無**硬編磁碟機代號用於資料讀寫（僅 `suggest_excel_path()` 的建議清單含 `C:\`）。
- 專案內**無** API 端點、無伺服器位址、無網路硬編。

---


## 12. 錯誤處理

### 12.1 各情境的實際處理

| 情境 | 實際處理 | 位置 |
| ---- | ---- | ---- |
| Excel 不存在（啟動時） | 切到［設定］頁；若 `excel_path` 為空則彈「歡迎」提示 | `main.py:34-45` |
| Excel 不存在（讀取時） | `load()` raise `FileNotFoundError`；`AppContext.reload()` 捕捉為 `last_error`；首頁 `_read_all()` 捕捉 `FileNotFoundError` → 狀態列＋`QMessageBox.warning` | `excel_service.py:94`、`app_context.py:54`、`home_page.py:666-668` |
| Excel 不存在（寫入前） | `ensure_writable()` raise `ExcelLockedError("找不到 Excel 檔：…")` → UI `QMessageBox.warning("無法寫入 Excel", …)` | `excel_service.py:81-84`、`entry_page.py:347-350` |
| Excel 權限錯誤（無法開檔寫入） | `is_file_locked()` 對 `open(path,"r+b")` 的 `OSError` 一律回 `True` → 視為「被鎖定」並提示關閉 Excel。**無法區分「被鎖定」與「權限不足」**，提示訊息可能不精確 | `excel_service.py:70-78` |
| Excel 被其他程式開啟（寫入前偵測到） | raise `ExcelLockedError`（含中文說明「可能正在 Microsoft Excel 中開啟。請關閉 Excel 後再重新儲存。」） | `excel_service.py:85-88` |
| Excel 被鎖定（存檔時才發生） | `_store()` 捕捉 `PermissionError` → 轉 `ExcelLockedError`（同中文訊息） | `excel_service.py:566-572` |
| Excel 被鎖定（自動刷新） | 只在首頁狀態列低調提示一次（`_auto_warned` 防重複），不跳視窗、不中斷操作 | `home_page.py:403-426` |
| 資料格式錯誤（月份非數字） | `int()` 失敗 → `month_int = 0`（靜默），並走「向前沿用」邏輯 | `excel_service.py:196-201` |
| 資料格式錯誤（日期無法解析） | `excel_date_to_datetime()` / `parse_date_string()` 回 `None` → 沿用前一筆日期 | `excel_service.py:184-186` |
| 資料格式錯誤（數量/箱數非數字） | `helpers.to_int_number()` 回 `0`（靜默） | `excel_service.py:222-228` |
| 資料格式錯誤（報告類型無法辨識） | `report_value_to_text()` 以 `get(v, str(excel_value))` 回傳原值字串（不報錯） | `helpers.py:110-116` |
| 資料格式錯誤（找不到表頭） | `_find_header_row()` fallback 回 1；`_locate_columns()` 可能得到空 `column_map` → **無任何提示**，畫面顯示 0 筆 | `excel_service.py:113-124` |
| Excel 損壞／非有效 xlsx | openpyxl 拋出的例外被 `except Exception` 捕捉 → `QMessageBox.warning/critical` 顯示原始英文例外文字（**非**使用者友善中文） | 各頁 `except Exception` |
| 使用者輸入錯誤（必填空白） | `validate_for_save()` 收集成 `errors` → `QMessageBox.warning("無法儲存", error_text())`，「；」串接多個錯誤 | `validation_service.py:62-83`、`entry_page.py:327-329` |
| 使用者輸入錯誤（值域不合法） | 同上（出口國內、報告類型、公司清單） | `validation_service.py:66-83,110-114` |
| 使用者輸入錯誤（日期不合理） | 存檔前先擋：`QMessageBox.warning("日期可能填錯", …)` 並列出合理範圍 | `entry_page.py:266-278`；編輯時為 `question` 可選擇繼續（`record_edit_dialog.py:205-216`） |
| 使用者輸入錯誤（未知公司代碼） | 存檔前先擋：`QMessageBox.warning("無法儲存", "…為未知公司代碼，無法判別公司，禁止儲存。")` | `entry_page.py:279-283` |
| 空白資料（整列全空） | `read_all()` 靜默跳過（不算紀錄） | `excel_service.py:182-183` |
| 空白資料（欄位未填） | 數量/箱數 `0` 視為未填（寫入 `None`）；畫面顯示「—」或空白；報告類型可留空 | `excel_service.py:524-529`、`records_page._dash()` |
| 重複資料（出通單號） | **僅警告**，不阻擋。`QMessageBox.question("重複單號", "…已存在 Excel 中，請確認是否重複登打\n\n仍要新增嗎？")` | `validation_service.py:123-126`、`entry_page.py:330-336` |
| 程式例外（未預期） | 各頁 `except Exception` → `QMessageBox.critical` + `log.error()`；`MainWindow.refresh_all_pages()` 對每頁 `refresh_data()` 的例外**完全吞掉**（`except Exception: pass`） | `main_window.py:222-226` |
| 路徑不存在（開啟資料夾） | `open_folder()` 用 `os.path.dirname(...) or os.getcwd()`；`os.startfile()` 失敗 → `QMessageBox.warning("無法開啟資料夾", …)`。**`open_folder()` 無 `sys.platform` 判斷**（非 Windows 會 `AttributeError`，且該例外型別未被捕捉） | `settings_page.py:307-313` |
| 權限不足（寫設定檔） | **未處理** —— `SettingsManager.save()` 無 try/except，`OSError` 會直接往上拋 | `settings_manager.py:56-59` |
| 權限不足（寫 log 目錄） | **未處理** —— `logger.get_logger()` 中 `os.makedirs()` 無 try/except | `logger.py:34` |
| 權限不足（建立 backup 目錄） | **未處理** —— `BackupService.__init__` 中 `os.makedirs()` 無 try/except | `backup_service.py:30` |
| Excel 寫入無對應欄位 | **靜默失敗** —— 所有 `if cmap.get(...)` 為假，不寫入任何值，但仍 `_store()` 存檔並回報成功 | `excel_service.py:509-535` |
| 匯出失敗 | `export_excel()` `except Exception` → `QMessageBox.critical("匯出失敗", str(exc))` | `records_page.py:277-279` |

### 12.2 錯誤處理機制總覽

| 機制 | 實作 |
| ---- | ---- |
| 自訂例外 | `ExcelLockedError`（檔案鎖定／不存在，**實際被 UI 使用**）、`ValidationError`（**宣告存在但未被使用**） |
| 錯誤收集 | `ValidationResult`（`errors` + `warnings`，可一次呈現多個問題） |
| 使用者提示 | `QMessageBox` 的 information / warning / critical / question（全中文） |
| 記錄 | `logger.get_logger()` 寫入 `logs\app_YYYYMMDD.log`，格式 `時間 | 等級 | 模組 | 訊息`；logger 名稱含 `oqc`、`excel`、`backup`、`home`、`entry`、`records`、`settings` |
| 日誌等級 | 設定為 `DEBUG`（**所有等級都會寫入**），且 `propagate = False`（不往上傳 root logger） |
| 靜默吞例外（**設計選擇**） | `MainWindow.refresh_all_pages()` 逐頁 `try/except pass`；`ExcelService.close()` 吞例外；`_copy_row_format()` 與 `_style_header_like()` 失敗只記 warning；`SettingsManager.load()` 吞 `JSONDecodeError`/`OSError` |
| **未處理區（風險點）** | `SettingsManager.save()`、`logger.get_logger()` 的 `makedirs`、`BackupService.__init__` 的 `makedirs`、`settings_page.open_folder()` 的非 Windows 分支 |

### 12.3 錯誤處理的客觀觀察

- **正面**：Excel 鎖定、找不到檔案、驗證失敗、匯出失敗都有中文提示；每次寫入前都有備份；無密碼／憑證類欄位故無洩漏風險。
- **需注意**：
  1. 「找不到表頭欄位」與「Excel 寫入時無對應欄位」皆為**靜默失敗**，使用者看到的結果是「資料沒寫進去」或「畫面顯示 0 筆」，而程式回報成功。
  2. `is_file_locked()` 無法區分「檔案被鎖」與「無寫入權限」，錯誤訊息可能誤導。
  3. `refresh_all_pages()` 吞掉所有頁面例外，若某頁 `refresh_data()` 有 bug，使用者只會看到該頁空白，**沒有任何訊息**。
  4. 三個 `os.makedirs()` 呼叫（config／logs／backup）皆無例外保護，在唯讀環境或無權限目錄下會直接拋錯。
  5. openpyxl 的原始例外訊息（英文）會直接顯示給使用者。

---


## 13. 資料安全與資料遺失風險

> 本節僅做客觀技術分析，不誇大風險。

### 13.1 檢查項目

| 檢查項目 | 實際狀況 | 依據 |
| ---- | ---- | ---- |
| **是否有自動備份** | **是**。每次「新增／修改／軟刪除／硬刪除／一鍵補欄」前，`BackupService.create_backup()` 以 `shutil.copy2` 複製**整份 Excel** 到 `backup\`（與 Excel 同層）。檔名含到毫秒的時間戳，撞名自動加序號 | `backup_service.py:38-61`；`excel_service.py:426,438,475,487,386` |
| 備份保留策略 | 所有呼叫端一律傳 `KEEP_BACKUPS_FOREVER = 0` → `_prune_old_backups()` 直接 return → **備份永不自動刪除**（會持續累積佔用磁碟）。`settings.json` 的 `keep_backups=30` **目前對寫入行為無作用** | `backup_service.py:19,59-66`；`excel_service.py:25` |
| 備份失敗時的處理 | `create_backup()` 捕捉所有例外 → `log.error()` 並回 `None`。**呼叫端不檢查回傳值**，因此「備份失敗」時程式仍會繼續寫入 Excel | `backup_service.py:53-57`；`excel_service.py:426` |
| **是否會直接覆蓋 Excel** | **是**。`_store()` 執行 `self.workbook.save(self.file_path)`，**直接覆寫原檔**（openpyxl 的標準行為，非另存新檔後替換）。無「暫存檔 + 原子替換」機制 | `excel_service.py:566-568` |
| 修改資料是否可復原 | **是（透過備份）**。每次修改前的整檔備份存在 `backup\`；使用者需**手動**在檔案總管複製回原位置。程式**沒有**還原 UI | `backup_service.py`、`settings_page.py:63-67`（僅文字說明） |
| 刪除資料是否可復原 | **是（雙重）**。① 軟刪除只在「刪除註記」欄寫 `DEL:日期`，資料列與格式完整保留，清除該格即恢復；② 另有刪除前的整檔備份 | `excel_service.py:466-480`、`:166-169` |
| **是否有暫存** | **無暫存檔機制**。程式直接對原檔 `save()`。UI 層有「記憶體中的輸入值」在寫入失敗時不清空（提示「你的輸入不會被清除」），但**程式關閉即遺失** | `entry_page.py:353-356`、`record_edit_dialog.py:259-260` |
| **是否可能因程式中斷造成資料問題** | **有理論風險**。`workbook.save()` 若在寫入過程中中斷（斷電、強制關閉、磁碟滿），可能留下不完整或損毀的 .xlsx。因**無暫存檔＋原子替換**，此時原檔即為受損狀態。**惟每次寫入前已有整檔備份**，可手動復原 | `excel_service.py:566-568` |
| 是否可能因 Excel 被鎖定而失敗 | **是，但已處理**。寫入前 `ensure_writable()` 偵測；存檔時 `PermissionError` 轉 `ExcelLockedError`；兩種情況皆顯示中文提示且**不清空使用者輸入**，資料不會遺失（未寫入而已） | `excel_service.py:80-88,566-572` |
| 磁碟空間耗用風險 | 每次寫入都留一份完整備份且**永不刪除** → 長期使用會持續累積（單份 Excel 大小 × 寫入次數） | `backup_service.py:19` |
| 多使用者／多行程並行 | **無**檔案鎖定機制（無 lock file、無獨佔鎖）。若兩人同時開啟同一 Excel 並各自儲存，**後寫者覆蓋前寫者** | `excel_service.py`（僅偵測是否被其他程式佔用，不主動鎖） |
| 敏感資料保護 | 資料以**明文 Excel** 儲存，**無**加密、無密碼保護、無存取控制。誰能讀該檔案誰就能讀全部資料 | `excel_service.py`（純 openpyxl 讀寫） |
| 稽核軌跡 | `logs\app_YYYYMMDD.log` 會記錄新增／更新／軟刪除的列號與單號（`log.info("新增列 %d: %s (公司=%s)")` 等），可作為簡易操作記錄。**但 log 檔本身無保護、可被任意刪除** | `excel_service.py:432,441,479` |
| 資料驗證的完整性 | 有基本必填／值域驗證；但**無**交易（transaction）概念，若寫入部分欄位後失敗，無 rollback | `excel_service.py`（每次寫入為獨立 save） |

### 13.2 客觀風險總結

| 風險 | 等級 | 說明 |
| ---- | ---- | ---- |
| 儲存過程中斷導致原檔損毀 | 低～中 | 有備份可手動復原，但無原子寫入機制 |
| 誤刪資料 | **低** | 軟刪除設計良好，資料列完整保留；另有整檔備份 |
| 覆蓋他人修改（多使用者） | 中 | 無鎖定機制；單機單人使用時無此風險 |
| 備份佔用磁碟 | 低～中 | 永不刪除；長期使用會累積 |
| 備份失敗而靜默繼續寫入 | 中 | `create_backup()` 回傳值未被檢查 |
| 資料外洩（無加密） | 依使用情境而定 | 檔案為明文 Excel，無任何保護 |
| 無還原 UI | 低 | 使用者需手動複製備份檔回原位置 |

---


## 14. 第三方套件與 License

### 14.1 執行期依賴（`requirements.txt` 實際內容）

| 套件 | requirements.txt 版本宣告 | 本機實際版本 | 用途 | License |
| ---- | ---- | ---- | ---- | ---- |
| **PySide6** | `>=6.6` | 6.11.2 | Qt 6 的官方 Python 綁定（GUI 框架），提供 `QtWidgets`、`QtCore`、`QtGui` | **LGPL v3 / GPL v3 / 商業授權（三選一）** — **[需要進一步確認]**：本專案內**未附任何授權文件**。PySide6（Qt for Python）由 Qt 公司發行 |
| **openpyxl** | `>=3.1` | 3.1.5 | 讀寫 `.xlsx` / `.xlsm` | **MIT License** — **[需要進一步確認]**：本專案內未附授權文件，此為 openpyxl 專案公開聲明之授權 |
| **pyinstaller** | `>=6.0` | 6.22.2 | 打包成單一執行檔（建置期使用，`requirements.txt` 註明「打包用 (Phase 10)」） | **GPL with exception（PyInstaller 特例條款）** — **[需要進一步確認]**：本專案內未附授權文件 |

### 14.2 標準庫（無授權問題）

`os`、`sys`、`json`、`logging`、`shutil`、`datetime`、`dataclasses`、`collections`、`typing`、`subprocess`、`re`。

### 14.3 專案內既有的授權相關檔案

| 檔案 | 是否存在 |
| ---- | ---- |
| `LICENSE` | **不存在** |
| `LICENSE.txt` | **不存在** |
| `COPYING` | **不存在** |
| `NOTICE` | **不存在** |
| `THIRD_PARTY_LICENSES` | **不存在** |
| 任何 `*.lic` / `*.license` | **不存在** |
| 程式碼檔頭授權宣告 | **不存在**（所有 `.py` 檔頭為中文 docstring 說明功能，**無**任何版權／授權宣告） |

→ **本專案為無授權宣告狀態**（未標示自有程式的授權方式，亦未收錄第三方授權文件）。此為**客觀事實**，不作評價。

### 14.4 專案未使用的相關套件

專案內**未發現**以下常見套件：`numpy`、`pandas`、`matplotlib`、`requests`、`PyQt5`/`PyQt6`、`pyexcel`、`xlsxwriter`、`qdarkstyle`、`SQLAlchemy`（已掃描全部 import）。

### 14.5 注意事項（客觀資訊）

- **PySide6 的 LGPL v3 條款對「打包成 exe」有特定要求**（例如需讓使用者能以替換的方式重新連結函式庫、需提供授權聲明）。本專案使用 `PyInstaller --onefile` 打包成單一 exe，且**未附任何授權聲明文件**，亦**未提供 Qt 函式庫替換機制** —— 此為**客觀事實陳述**，具體法律合規性需由專業人員或後續評估方判斷，**本報告不作結論**。
- `PyInstaller` 的 bundling 授權已於 [需要進一步確認] 標記。
- `openpyxl` 為 MIT，通常無 bundling 障礙。
- 專案的 `requirements.txt` 使用 `>=` 下限式宣告，未鎖定版本，故無法確認「實際發行版本」的授權是否與現行版本一致。

---

## 15. 部署與交付分析

> 依指示**未實際執行打包**。以下為依現有程式碼與建置檔案的靜態分析。

### 15.1 使用者需要的環境

| 項目 | 交付「原始碼」時 | 交付「打包 exe」時 |
| ---- | ---- | ---- |
| 作業系統 | Windows（64 位元建議） | Windows（64 位元） |
| Python | **需要**（3.10+ 依 `build.bat` 訊息；實際最低版本未強制檢查） | **不需要** |
| 套件安裝 | 需要 `pip install -r requirements.txt`（PySide6 + openpyxl） | **不需要**（已 bundle） |
| 環境變數 | **不需要**（程式中未讀取任何環境變數） | **不需要** |
| 管理員權限 | 需要「可寫入安裝目錄」的權限（`config\`、`logs\` 需可寫）；一般使用者目錄下**不需**系統管理員權限 | 同上；放在使用者目錄或 USB 時不需管理員權限 |
| 網路 | **不需要** | **不需要** |
| Microsoft Office / Excel | **不需要**（openpyxl 為純 Python 實作）。僅「開啟 Excel」按鈕需要系統有預設 `.xlsx` 關聯程式 | 同左 |
| 特定 Excel 版本 | **不依賴**。只要檔案能被 openpyxl 解析（`.xlsx` / `.xlsm`）。`.xls`（舊格式）**不支援** | 同左 |
| 磁碟空間 | 約 211 MB（含 build／dist／備份）或原始碼部分約 1 MB | exe 約 **66.9 MB**（實測 `dist\OQC紀錄表登打小幫手.exe` = 70,167,711 bytes） |

### 15.2 打包能力（靜態分析）

| 項目 | 狀況 |
| ---- | ---- |
| PyInstaller 設定的存在 | `build.bat`（`--onefile --windowed --name "OQC紀錄表登打小幫手" --distpath dist main.py`）；`OQC紀錄表登打小幫手.spec`（`console=False`, `upx=True`） |
| 實際產物 | `dist\OQC紀錄表登打小幫手.exe`（約 66.9 MB）**已存在**；`dist\OQC攜帶版\`（免安裝資料夾，含 `config\settings.json` 與 `logs\`）**已存在** |
| 可攜版機制 | `SettingsManager.runtime_base_dir()` 偵測 `sys.frozen`：frozen 時回 **exe 所在目錄** → 因此 exe 讀取「自己同層」的 `config\settings.json`、寫 log 到同層 `logs\`。**可整包複製到 USB**（README 明載） |
| 一鍵可攜版工具 | `make_portable.bat`（ASCII-only，僅呼叫 Python 工具）→ `tools\make_portable.py`（`--build` / 無參數組裝 / `--verify`），含「驗證 exe 是否含最新修正」的檢查 |
| 資源檔 | 專案內**無**外部圖示／圖片／翻譯檔 → 打包**不需** `datas` 設定（`.spec` 的 `datas=[]` 即為正確） |
| 隱藏 import | `.spec` 的 `hiddenimports=[]` —— PySide6 與 openpyxl 皆由 PyInstaller 的自動 hook 處理，目前產物可正常運作 |
| 已知打包陷阱（專案已記錄） | `make_portable.bat` 註解記錄：`cmd.exe` 以 cp950 讀 `.bat`，UTF-8 中文路徑會亂碼、`mkdir` 失敗不中斷，曾造成「舊 exe 留在可攜版資料夾卻顯示完成」→ 因此將所有中文路徑集中到 `tools\make_portable.py` |
| `build.bat` 的編碼風險 | `build.bat` 內含中文 `echo` 訊息但**無中文路徑**，故實務上不觸發上述問題；仍屬編碼相依 |

### 15.3 交付前需注意的客觀事項

| 事項 | 說明 |
| ---- | ---- |
| `config/settings.json` 含個人路徑 | 目前檔案中的 `excel_file` 指向開發者本機路徑（見 §20）。交付前需清除或改為空字串（程式的 `DEFAULTS` 即為 `""`，可安全清除） |
| `dist\config\settings.json` 同樣含路徑 | 免安裝版資料夾內也有一份設定檔 |
| `logs\` 內含歷史執行記錄 | `dist\logs\` 與專案 `logs\` 下有 `app_20260910.log`、`app_20260921.log`、`app_20260922.log`、`app_20260923.log`（合計約 143 KB），內容含曾操作的 Excel 檔名與單號 |
| `tests/` 是否交付 | 全部測試為獨立腳本（未以 pytest 組織，**無** `pyproject.toml`／`pytest.ini`／`conftest.py`），依賴 `QT_QPA_PLATFORM` 環境變數與部分本機路徑。**主程式不引用 tests/** |
| `tools/` 中的無關檔案 | `fix_hotspot.bat`／`fix_hotspot.ps1`／`README_hotspot.md`／`convert_report_to_word.ps1` 與本工具無關，交付時可排除 |
| 首次使用流程 | README：第一次啟動到［設定］選擇 OQC 紀錄表 Excel 檔（含 NEW 工作表） |
| 反安裝 | **無**安裝程式、**無**反安裝程序；刪除資料夾即完成移除（但會遺留 `config\`、`logs\`、Excel 旁的 `backup\`） |
| 版本標示 | **有版本號**（2026/10 導入）。版號唯一來源為 `src/version.py`（`__version__` / `BUILD_DATE` / `CHANGELOG`），顯示於視窗標題列、左側側欄品牌下方、狀態列右側與［設定］頁「軟體版本」。`app.setApplicationVersion()` 已於 `main.py` 呼叫；改版以 `bump_version.bat`／`tools/bump_version.py` 進版，`tests/version_check.py` 與 `tools/make_portable.py --verify` 會擋下未進版 |

### 15.4 執行的便利性／摩擦點（客觀陳述）

| 項目 | 狀況 |
| ---- | ---- |
| exe 檔名 | 含中文（`OQC紀錄表登打小幫手.exe`）；在部分舊環境／非 UTF-8 工具鏈下可能不便處理 |
| exe 大小 | 約 66.9 MB（PySide6 全量 bundle 的必然結果） |
| 首次啟動時間 | `--onefile` 需解壓縮到臨時目錄，首次啟動較慢（**實際秒數未測量**） |
| 防毒軟體 | PyInstaller `--onefile` 產物常被部分防毒軟體誤判（**一般性風險陳述，本專案無實測資料**） |

---


## 16. 目前限制

> 以下限制**僅限程式碼可確認者**。

### 16.1 架構性限制

| 限制 | 程式碼依據 |
| ---- | ---- |
| **單機**（無網路功能） | 全專案無 HTTP／socket／requests／urllib |
| **無資料庫** | 無任何 DB 連線；唯一正式資料來源為 Excel（`excel_service.py:4` 檔頭註解明示） |
| **無伺服器／無雲端** | 無 server／API／雲端 SDK |
| **無多人協作** | 無帳號、無 session、無鎖定機制、無衝突解決；僅偵測「檔案是否被其他程式佔用」 |
| **無帳號／權限系統** | 無登入、無角色、無使用者概念 |
| **無 ERP／MES／QMS 串接** | 無任何外部系統介面 |
| **單一 Excel 檔案** | `AppContext` 只有一個 `excel_path`；`ExcelService` 一次操作一個 workbook、一個 worksheet |
| **單一工作表** | `ExcelService.worksheet` 為單一物件；`sheet_name` 一次只有一個值 |
| **資料以「一列 = 一筆紀錄」扁平結構儲存** | `OQCRecord` 為固定欄位的 dataclass；無明細／子表格概念 |
| **無交易（transaction）機制** | 每次寫入即 `workbook.save()`；無 rollback |
| **無暫存檔／原子寫入** | 直接覆寫原檔 |

### 16.2 功能面限制（程式碼可確認）

| 限制 | 說明 |
| ---- | ---- |
| **無檢驗項目／判定邏輯** | `OQCRecord` 無相關欄位；`FIELD_HEADER_CANDIDATES` 無相關表頭 |
| **無列印功能** | 全專案無列印相關 API 呼叫（無 `QPrinter`） |
| **無 PDF／Word／CSV 匯出** | 匯出僅有 `openpyxl.Workbook()` 產生 `.xlsx` |
| **無圖表（chart）** | 統計以卡片與表格呈現；無 `matplotlib` 或 Qt Charts |
| **無自訂報表** | 無報表設計／模板機制 |
| **無多語系** | 全介面中文硬編；無 i18n／`.ts` 翻譯檔 |
| **無「還原備份」UI** | 備份僅供手動復原 |
| **無硬刪除 UI** | `delete_record()` 存在但未接線 |
| **無「設定精靈」／首次啟動精靈** | 首次啟動僅引導至設定頁 |
| **無資料匯入** | 只能讀「已存在的 OQC 表格式 Excel」；無 CSV／其他來源匯入 |
| **無資料驗證的規則設定化** | 必填／值域規則寫在程式碼 |
| **無使用者可自訂欄位** | 欄位對應名稱寫在程式碼 |
| **`.xls`（Excel 97-2003）不支援** | `QFileDialog` 過濾器僅 `*.xlsx *.xlsm`；openpyxl 不支援 `.xls` |
| **`.xlsm` 巨集保留未確認** | `load_workbook` 未傳 `keep_vba=True` → [無法確認] 巨集是否在存檔後保留 |
| **公式欄位讀不到計算值** | `load_workbook(..., data_only=False)` 讀回公式字串而非結果 |
| **無法處理合併儲存格的表格** | 逐格取值；合併格空白處讀為 `None` |
| **無「上一頁/下一頁」以外的導覽** | 5 頁固定（`PAGES` 常數） |
| **無 UDF/外掛架構** | 無 plugin／hook 機制 |

### 16.3 效能面限制（程式碼可確認）

| 限制 | 依據 |
| ---- | ---- |
| 每次操作都完整讀取整份 Excel | `ExcelService.load()` 呼叫 `load_workbook()`（每次都是全檔解析） |
| 同一動作可能多次完整讀檔 | `EntryPage.save_record()` 讀 2 次（取單號 + 寫入）；`RecordEditDialog._validate_and_accept()` 讀 2 次；`MainWindow.refresh_all_pages()` 讓多頁各自讀檔 |
| 首頁統計每次重繪都重算全部 | `_render()` 每次重新 filter 與加總整個 `current_records` |
| 無索引／無快取 | 無任何查詢索引；搜尋為線性掃描 |
| 無大型資料量處理策略 | 統計與搜尋皆為 Python 迴圈；**實際效能上限未測量** |
| `read_all()` 內以 `ws.max_row + 1` 迭代 | 對「資料少但格式套用到很多列」的 Excel，會產生大量空列迭代（有全空列跳過機制，仍需掃描） |

### 16.4 UI/UX 面限制（程式碼可確認）

| 限制 | 依據 |
| ---- | ---- |
| 紀錄管理表格的排序使用 Qt 內建 `setSortingEnabled(True)` | 文字欄會以字串排序（例如日期欄在紀錄管理頁的排序是字串排序，非日期排序）；首頁則有自訂 `_sort_key()` 做數值排序 |
| 紀錄管理無分頁 | 一次載入全部符合條件的列 |
| 首頁列表分頁固定 30 筆 | `PAGE_SIZE = 30`（不可設定） |
| 首頁列表統計卡片不受搜尋／排序／分頁影響 | 設計上刻意如此（卡片以整個區間為準） |
| 系統匣圖示無右鍵選單 | 未呼叫 `setContextMenu()` |
| `QMenu`／`QMenuBar` 未使用 | 只有未使用的 import |
| 無欄寬記憶 | 每次 `autosize()` 重算，使用者手動調整的欄寬不會保留 |

---


## 17. 未使用／舊版／測試程式

### 17.1 分類結果

| 檔案／項目 | 分類 | 判定依據 |
| ---- | ---- | ---- |
| `tests/` 全部 24 個 `.py` | **[目前未使用]** | 主程式（`main.py` 與 `src/**`）**完全沒有** import `tests`（已掃描確認）。全部為獨立執行腳本 |
| `tests/_state.json` | **[目前未使用]** | 測試暫存輸出（822 bytes） |
| `tools/make_portable.py` | [目前使用] | 由 `make_portable.bat` 呼叫 |
| `tools/convert_report_to_word.ps1` | **[目前未使用]／[疑似無關殘留]** | 與 OQC 工具功能無關（報告轉 Word）；`src`／`main.py` 未引用 |
| `tools/fix_hotspot.bat` | **[目前未使用]／[疑似無關殘留]** | Windows 熱點修復；與本專案無關 |
| `tools/fix_hotspot.ps1` | **[目前未使用]／[疑似無關殘留]** | 同上（約 57 KB） |
| `tools/README_hotspot.md` | **[目前未使用]／[疑似無關殘留]** | 同上 |
| `tools/_build_analysis_package.py` / `_scan_for_analysis.py` / `_verify_analysis_package.py` | **[目前未使用]／[分析作業用臨時腳本]** | 為本次「產生分析套件」而新增的輔助腳本，非產品程式；`src` 未引用 |
| `tools/__pycache__/make_portable.cpython-312.pyc` | [目前未使用] | 快取檔 |
| `build/` | **[目前未使用]** | PyInstaller 中介產物，非執行期必需 |
| `dist/` | **[目前未使用（執行期）]／[交付產物]** | 打包輸出；程式執行時不讀取此目錄 |
| `%PORTABLE%` 目錄 | **[疑似誤建]** | 字面名稱的資料夾（疑似變數展開失敗），內容為空 |
| `src/services/excel_service.py` 的 `delete_record()` | **[存在但未被呼叫]** | 全專案搜尋無呼叫點 |
| `src/services/validation_service.py` 的 `ValidationError` | **[存在但未被使用]** | 無 raise、無 except |
| `src/ui/main_window.py:16` 的 `QMenu` import | **[未使用的 import]** | 已 import 但全檔未使用 |
| `src/ui/records_page.py:23` 的 `company_detector as cd` | **[未使用的 import]** | 已 import 但 `cd` 未被使用 |
| `src/ui/records_page.py:16` 的 `QApplication` import | **[未使用的 import]** | 已 import 但未使用 |
| `src/ui/records_page.py:15` 的 `OQCRecord` import | **[僅型別註記用途]** | 未直接用於實例化 |
| `src/services/statistics_service.py` 的 `company_stats_for(month_year)` | **[存在但未被呼叫]** | 註解寫「供後續 UI 使用」，統計頁僅用 `company_stats()` |
| `src/services/excel_service.py:580` 的 `# __APPEND__` 註解 | **[開發標記殘留]** | 檔案末尾的標記註解 |
| `config/settings.json` 的 `backup_dir` / `keep_backups` | **[存在但無實質作用]** | `backup_dir` 被 `apply_settings()` 固定寫為空；`keep_backups` 無 UI 且呼叫端固定傳 0 |
| `src/ui/widgets/__init__.py` 轉出的 `UNFILLED_TEXT` | **[未見外部使用]** | 有轉出但未被 import |
| `src/utils/settings_manager.py` 的 `suggest_excel_path()` | [目前使用] | 由 `SettingsPage.choose_excel()` 呼叫 |
| `src/ui/home_page.py` 的 `MAX_TABLE_ROWS = 30` | **[語意已過時]** | 分頁機制導入後僅用於狀態列文字，與實際分頁行為不一致 |

### 17.2 「舊版程式」判定

| 項目 | 判定 |
| ---- | ---- |
| 是否存在 `backup/`、`old/`、`old_version/`、`legacy/` 等舊版程式目錄 | **[程式碼中未發現]**（`backup/` 目錄僅存在於 Excel 旁邊，是**資料備份**，非程式舊版） |
| 是否存在 `*_old.py`、`*_bak.py`、`*.orig` | **未發現** |
| 是否存在同名不同版本的程式檔 | **未發現** |
| 是否有 git 版控歷史可查 | 專案有 `.gitignore`，但 `git status`／`git log` 在目前環境**無法取得輸出**（非 git 工作區或無 git 可用）→ **[無法確認]** |
| 是否有 `experimental`／`debug` 目錄 | **未發現** |
| `build.bat` 中提到的 `.venv` | 專案根目錄下**未發現** `.venv` 目錄（`build.bat` 會視需要建立） |

### 17.3 測試程式概況（客觀資料）

- 數量：`tests/` 下 **30 個 `.py`**（含 `__init__.py`）+ `_state.json`（2026/10 由 24 增至 30，新增 `login_time_check.py`、`main_window_day_guard_check.py`、`day_rollover_e2e_check.py`、`shipment_box_stats_check.py` 等跨日／登錄時間／統計語意驗證，以及 **`version_check.py`（版本號一致性／強制進版）**）
- 組織方式：**非** pytest 標準結構（無 `conftest.py`、`pyproject.toml`、`pytest.ini`）；多數為「帶 `if __name__ == "__main__"` 的自驗證腳本」，部分以 `assert` + 自製 PASS/FAIL 輸出
- 執行方式（README 記錄）：需設定 `QT_QPA_PLATFORM=offscreen`（或 `windows`）環境變數
- 依賴：部分測試需要「正式 Excel 的副本」或本機路徑（`live_*.py` 系列、`_verify_build_contains.py` 需指定 exe 路徑）
- 覆蓋面向：公司判別單元測試、ExcelService 整合測試、GUI 煙霧測試、日期年份防呆（含 e2e）、**跨日自動換日（三層守門 + 過夜端對端）**、**登錄時間自動記錄與顯示**、**版本號一致性（版號／CHANGELOG／UI 各處顯示同步，強制每次改版進版）**、數量 K/KK 顯示、自動刷新與自動補欄、UI P0/P1/P2 驗收（47/58/52 項）、**首頁版面占比與卡片高度**、打包內容驗證（含「exe 是否含 2026/10 修正」與版本號的過期偵測）
- **是否在 CI 自動執行**：**無** CI 設定檔（無 `.github/`、無 `azure-pipelines.yml` 等）；測試為手動執行

---


## 18. 技術債

> 分級：`[低]` 不影響功能；`[中]` 影響維護效率或特定情境的可靠性；`[高]` 可能造成資料錯誤或客製化障礙。

### 18.1 重複程式碼

| 項目 | 位置 | 等級 |
| ---- | ---- | ---- |
| 統計加總邏輯有兩套 | `StatisticsService.total_quantity()` vs `HomePage._render()` 內的 `sum(int(r.quantity or 0) ...)` | [中] |
| 搜尋邏輯有兩套 | `HomePage._apply_search()` vs `RecordsPage._filtered_records()`（相同的 6 欄位字串拼接，各自實作） | [中] |
| 公司清單重複 | `company_detector.ALL_COMPANIES` vs `records_page.FILTER_KEYS`（內容相同但**分別硬編**，且排序方式不同：前者 sorted、後者固定順序） | **[高]** |
| 表格欄位定義重複 | `HomePage.HEADERS`/`COL_*`/`MIN_WIDTHS` vs `RecordsPage.COLUMNS`/`C_*`/`MIN_WIDTHS`（兩份近乎重複的欄位定義，僅「月份」欄不同） | [中] |
| 數量／箱數格式化重複 | `home_page._num_text()`/`_qty_text()` vs `records_page` 內的 inline 表達式 vs `entry_page._num_summary()` | [低] |
| 「年份異常提示」邏輯重複三處 | `home_page._out_of_window_hint()`、`statistics_page._set_date_hint()`、`records_page._date_tip()`（文字各異但邏輯相同） | [低] |
| 日期合理性檢查重複 | `entry_page.save_record()`（warning）vs `record_edit_dialog._validate_and_accept()`（question）vs `records_page._date_cell()`（顯示 ⚠） | [低] |

### 18.2 過度耦合

| 項目 | 說明 | 等級 |
| ---- | ---- | ---- |
| UI ↔ ExcelService 直接耦合 | 4 個 UI 檔各自 `make_service()` → `load()` → 操作 → `close()`，並自行處理 `ExcelLockedError`；服務呼叫細節（順序、補欄、備份時機）散落在 UI | [中] |
| UI ↔ 檔案系統耦合 | UI 直接持有 `excel_path`，並在 `refresh_data()` 內直接讀檔（`records_page`、`home_page`） | [中] |
| `AppContext.current_records` 共享可變狀態 | 多個頁面直接指派 `ctx.current_records`，頁面間透過這個共享狀態隱式同步 | [中] |
| `settings_page` ↔ `home_page` 常數耦合 | `settings_page.py` 從 `home_page.py` import UI 常數（`DEFAULT_AUTO_REFRESH_SECS`、`MIN_AUTO_REFRESH_SECS`） | [低] |
| UI ↔ UI 呼叫 | `settings_page` 透過 `self.window().refresh_all_pages()` 反過來驅動主視窗；`entry_page`/`record_edit_dialog` 直接呼叫 `ctx.reload()` | [低] |
| 「統計卡片」UI 與服務分離不清 | 首頁卡片不走 `StatisticsService`，統計頁才走；同一概念兩處實作 | [中] |

### 18.3 硬編碼（最需注意者，詳見 §11.1）

| 項目 | 等級 |
| ---- | ---- |
| Excel 表頭候選名稱（客戶表頭不同即靜默失敗） | **[高]** |
| 公司判別規則與公司清單（業務綁定） | **[高]** |
| 出口/國內 固定兩值 | **[高]** |
| 表格欄位以「清單 + 數字索引」硬編 | [中] |
| 統計卡片硬編 11 張 | [中] |
| 表頭列掃描範圍（12 列 / 15 欄） | [中] |

### 18.4 命名與可讀性

| 項目 | 說明 | 等級 |
| ---- | ---- | ---- |
| 模組名 vs 實作形式不一致 | 「ValidationService」實為模組層函式，非類別 | [低] |
| 中英混雜命名 | 檔名／函式為英文，變數與註解為中文；部分 UI 物件名為英文縮寫（`chk_paper`、`chk_electronic`、`rep`、`sh`） | [低] |
| 過多短變數 | `d`、`q`、`c`、`r`、`svc`、`det`、`rec` | [低] |
| `statistics_page._build()` 中 11 個 `_card()` 呼叫的局部變數名 | `(_, a)`, `(_, b)`, ..., `(_, i2)` → 可讀性差 | [低] |
| 首頁單檔 53 個 `def`（39.3 KB） | 職責過多（日期控制、統計、搜尋、排序、分頁、自動刷新、表格呈現全在一檔） | **[中～高]**（維護困難） |
| `excel_service.py` 25.1 KB / 37 個 def | 讀、寫、欄位對應、補欄、格式複製、存檔全在一檔 | [中] |

### 18.5 缺少錯誤處理

| 項目 | 說明 | 等級 |
| ---- | ---- | ---- |
| `SettingsManager.save()` 無例外處理 | 唯讀環境直接拋 `OSError` | [中] |
| `logger.get_logger()` 的 `os.makedirs()` 無例外處理 | 同上 | [中] |
| `BackupService.__init__` 的 `os.makedirs()` 無例外處理 | 無權限時建構子即失敗 | [中] |
| `create_backup()` 失敗僅記 log，回傳 `None` 未被呼叫端檢查 | 備份失敗仍繼續寫入主檔 | [中] |
| `_store()` 只捕捉 `PermissionError` | 磁碟滿等其他寫入失敗會以原始例外往上拋，可能顯示英文訊息 | [中] |
| `open_folder()` 的非 Windows 分支 | `os.startfile` 不存在 → `AttributeError`（非 `OSError`），未被捕捉 | [低] |
| `column_map` 不完整時無警告 | 靜默漏寫／漏讀 | **[高]** |
| `MainWindow.refresh_all_pages()` 吞掉所有頁面例外 | 頁面 bug 不會被發現 | [中] |
| `ExcelService.load()` 不驗證必要欄位是否都存在 | 見上 | **[高]** |

### 18.6 Excel 結構耦合

| 項目 | 說明 | 等級 |
| ---- | ---- | ---- |
| 資料模型（`OQCRecord`）與 Excel 表頭名稱分離但**必須人工保持一致** | `FIELD_HEADER_CANDIDATES` 是「表頭文字 → 內部欄位名」的硬編對應，兩邊必須同步 | **[高]** |
| `read_all()` 與 `_write_record_at()` 皆為逐欄展開 | 新增欄位需在兩處各加一段程式碼 | **[高]** |
| 無「欄位定義」中央表 | 欄位的中文表頭、讀取邏輯、寫入邏輯、UI 標題分散在 6+ 個檔案 | **[高]** |
| 報告類型以代碼存（`1`/`2`/`1+2`） | 若客戶 Excel 用其他慣例，讀回會變成原字串，統計對不上 | [中] |
| 「刪除註記」欄以 `DEL:` 字串約定 | 無結構化欄位（如布林值「已刪除」） | [低] |
| 「數量/箱數」為選用欄位 | 舊檔無此欄時數量/箱數資訊完全缺失（畫面上為空），使用者無法察覺是「Excel 沒欄位」還是「真的未填」 | [中] |

### 18.7 UI 與資料處理耦合

| 項目 | 說明 | 等級 |
| ---- | ---- | ---- |
| 首頁自行計算統計 | `HomePage._render()` 直接加總與計數，未走服務層 | [中] |
| 表格欄位「顯示值」與「資料值」在同一處處理 | `_fill_table()` / `apply_filter()` 同時決定顯示文字（K 縮寫、`—`、`⚠`）與 tooltip | [低] |
| 顯示格式化邏輯分散 | `helpers.format_qty()` 是好的集中點，但呼叫位置分散在 5 處，且有 `_num_text`/`_qty_text` 兩個本地包裝 | [低] |
| 業務規則在 UI 中重複實作 | 「哪種日期算異常」在 3 個 UI 檔各有提示實作（皆呼叫 `helpers.is_plausible_date`，但文字與呈現方式各異） | [低] |

### 18.8 其他維護問題

| 項目 | 說明 | 等級 |
| ---- | ---- | ---- |
| 專案無授權宣告 | 無 `LICENSE`、無檔頭著作權聲明 | [中]（對外發行需處理） |
| 無版本號 | **已改善（2026/10）**：導入 `src/version.py`（`__version__` / `BUILD_DATE` / `CHANGELOG`），`main.py` 呼叫 `setApplicationVersion()`，標題列／側欄／狀態列／［設定］頁皆顯示版號；`bump_version.bat` 進版並由測試與打包驗證把關 | [已解決] |
| `requirements.txt` 未鎖版本 | `>=` 宣告 | [中] |
| 無 `pyproject.toml` / `setup.py` / lint／format／type-check 設定 | 無法 `pip install` 成套件；無標準化開發環境設定 | [中] |
| 大量註解提及「提示詞 §XX」 | 註解引用外部開發規格文件（該文件不在專案內）→ 未來維護者無法查證 | [低] |
| 註解中含「實際案例」敘述 | 如日期 2027 錯誤、SSID 中文問題等；有助理解意圖但屬敘事性註解 | [低] |
| `# __APPEND__` 標記 | `excel_service.py` 末尾的開發標記 | [低] |
| 多個未使用的 import | `QMenu`、`cd`、`QApplication`（records_page） | [低] |
| 測試未被 CI 執行 | 全部手動執行，且部分需特定環境變數與本機檔案 | [中] |
| `MAX_TABLE_ROWS = 30` 語意過時 | 分頁導入後僅用於狀態列文字顯示 | [低] |
| 底線開頭測試檔（`_layout_shot_check.py` 等） | 命名上區分「輔助檢查」與「正式測試」，但無文件說明差異 | [低] |

### 18.9 技術債分級統計（客觀計數）

| 等級 | 本節列出之項目數 |
| ---- | ---- |
| [高] | 8 |
| [中] | 24 |
| [低] | 21 |

> 其中最需注意的 [高] 項目為：**（1）Excel 表頭名稱硬編導致客製化障礙；（2）公司規則業務綁定；（3）出口/國內固定兩值；（4）公司清單兩處重複；（5）欄位讀寫逐欄展開無中央定義；（6）`column_map` 不完整時靜默失敗；（7）`load()` 不驗證必要欄位；（8）首頁單檔 53 函式職責過多**。

---


## 19. 商品化相關客觀資料

> 本節僅整理**技術事實**，不評估價格、不做商業結論、不推薦平台或客戶。

### 19.1 適合商品化的技術特性（程式碼可確認）

| 特性 | 客觀依據 |
| ---- | ---- |
| **單機執行，無外部依賴** | 無網路、無伺服器、無資料庫、無雲端；全專案無網路 API 呼叫 |
| **無需安裝伺服器／資料庫環境** | 唯一儲存體為 Excel 檔；設定為單一 JSON |
| **可打包成單一 exe** | `dist\OQC紀錄表登打小幫手.exe` 已存在（約 66.9 MB）；`.spec` 與 `build.bat` 完整 |
| **可做成免安裝版（可攜）** | `dist\OQC攜帶版\` 已存在；`runtime_base_dir()` 偵測 frozen 狀態，讀取 exe 同層 `config\` |
| **已有一鍵建置 + 驗證流程** | `make_portable.bat` + `tools\make_portable.py --build/--verify` |
| **依賴極少** | 執行期僅 2 個第三方套件（PySide6 + openpyxl） |
| **資料格式為通用 Excel** | 使用者可直接用 Excel 檢視／編輯資料，無專有格式 |
| **不破壞既有 Excel 版式** | 寫入時複製前一列／同列格式；補欄時只動表頭不動既有資料位置 |
| **刪除可逆** | 軟刪除設計（`DEL:` 標記），資料列完整保留 |
| **每次寫入皆有整檔備份** | `BackupService` 在 add/update/delete/補欄 前皆備份；備份永不自動刪除 |
| **有基本防呆** | 必填、值域、公司判別、日期合理性、重複單號警告、日期年份防呆（滾輪/PageUp 已停用） |
| **有操作記錄** | `logs\app_YYYYMMDD.log` 記錄新增／更新／刪除的列號與單號 |
| **主題可切換** | Light / Dark 兩套完整 QSS |
| **無外部資源檔** | 圖示由程式繪製，無 `.ico`/`.png`；打包不需 `datas` |
| **欄位位置不拘** | 依表頭文字對應欄位，不硬編 A~G；支援多種候選名稱與前綴比對 |
| **多個集中客製點已存在** | 公司規則（單一 dict）、報告類型（單一 dict）、Excel 表頭候選（單一 dict）、主題（單一模組）、表格樣式（單一模組） |
| **已有自動化測試資產** | 24 個測試腳本，含 Excel 整合測試與 GUI 煙霧測試 |
| **已有完整中文文件** | `README.md` 內容詳盡（功能、目錄結構、打包、快捷鍵、維護注意事項） |

### 19.2 可能阻礙商品化的技術特性（程式碼可確認）

| 特性 | 客觀依據 | 影響面向 |
| ---- | ---- | ---- |
| **Excel 表頭名稱硬編** | `FIELD_HEADER_CANDIDATES` 為寫死的候選字串 dict；客戶表頭用字不同即對應不到 | 交付給不同客戶時需改程式 |
| **欄位對應失敗時為靜默失敗** | `_locate_columns()` 不報錯；`_write_record_at()` 的 `if cmap.get(...)` 為假即不寫；畫面顯示 0 筆或資料缺失且無提示 | 交付後問題難以察覺／診斷 |
| **公司判別規則為特定業務綁定** | `COMPANY_RULES` = SCO/LIP/KOH/NDB/TON + 健略；未知前綴**拒絕存檔** | 換客戶即需改程式（不改會擋下所有存檔） |
| **公司清單在兩處重複** | `company_detector.ALL_COMPANIES` 與 `records_page.FILTER_KEYS` | 維護時易漏改 |
| **出口/國內為固定列舉兩值** | `helpers.SHIPMENT_TYPES`；驗證會擋 | 客戶用語不同即需改程式 |
| **報告類型為固定三值 + 固定 Excel 代碼** | `REPORT_TYPE_MAP`（`1`/`2`/`1+2`） | 客戶 Excel 慣例不同即需改程式 |
| **新增欄位需修改 4~8 個檔案** | 欄位表頭、讀取、寫入、UI 表頭、UI 索引常數、寬度、搜尋、匯出各一處 | 客製化成本高 |
| **無欄位定義中央表** | 欄位資訊分散於 6+ 個檔案 | 無法以設定檔驅動 |
| **UI 表格欄位以「清單 + 數字索引常數」定義** | `C_MONTH, C_DATE, ... = 0, 1, ...`；`MIN_WIDTHS` dict | 調整欄位順序易漏改 |
| **無多語系** | 全介面中文硬編 | 非中文客戶需改程式 |
| **無授權宣告** | 無 `LICENSE`、無檔頭著作權聲明 | 對外發行前必須處理 |
| **~~無版本號~~（已於 2026/10 解決）** | 導入 `src/version.py` 單一來源；`setApplicationVersion()`／標題列／側欄／狀態列／［設定］頁皆顯示；`tests/version_check.py` 強制「每次改版都要進版」 | 已可判斷使用者手上的版本 |
| **套件版本未鎖定** | `requirements.txt` 用 `>=` | 不同時間建置的 exe 內容可能不同 |
| **無 CI / 無套件化結構** | 無 `.github/`、無 `pyproject.toml`、無 `setup.py` | 無自動化驗證；無標準安裝方式 |
| **三個 `os.makedirs()` 無例外保護** | config／logs／backup 目錄建立 | 唯讀環境或無權限目錄會拋錯 |
| **`SettingsManager.save()` 無例外保護** | 寫 settings.json | 同上 |
| **紀錄管理表格排序為字串排序** | `setSortingEnabled(True)`（Qt 內建） | 日期欄在該頁排序非依日期順序 |
| **單一 Excel / 單一工作表** | `AppContext.excel_path`、`ExcelService.sheet_name` 各只有一個 | 多表／多檔需求不支援 |
| **無還原 UI** | 備份需手動複製 | 使用者體驗缺口 |
| **備份永不刪除** | `keep=KEEP_BACKUPS_FOREVER` 固定傳入 | 長期使用會累積磁碟用量 |
| **未接線程式碼存在** | `delete_record()`、`ValidationError` | 交付時需說明（本報告不建議處理，僅記錄事實） |
| **`tools/` 中有無關檔案** | `fix_hotspot.*`、`convert_report_to_word.ps1`、`README_hotspot.md` | 交付時需確認不同步外流無關內容 |
| **`config/settings.json` 含開發者本機路徑** | 見 §20 | 交付前需清除 |
| **`logs/` 與 `dist/logs/` 含歷史記錄** | 4 個 log 檔（約 143 KB） | 交付前需清除 |
| **Python 版本未強制檢查** | `build.bat` 訊息寫 3.10+；程式碼未檢查 | 環境差異可能導致不相容 |
| **`os.startfile()` 為 Windows 專屬** | `settings_page.py:301,311` | 跨平台需改 |
| **`open_folder()` 非 Windows 分支無保護** | `os.startfile` 在非 Windows 不存在 | 跨平台會崩潰 |
| **無交易 / 無原子寫入** | 直接 `workbook.save()` 覆寫原檔 | 儲存中斷可能損毀原檔（有備份可救） |
| **`.xlsm` 巨集保留未確認** | `keep_vba` 未使用 | 若客戶用巨集活頁簿需另行驗證 |
| **公式欄位讀不到值** | `data_only=False` | 若客戶表格用公式計算數量／日期，讀回為公式字串 |
| **無列印功能** | 無 `QPrinter` | 需列印的客戶不適用 |
| **無 PDF/Word/CSV 匯出** | 僅 `openpyxl.Workbook()` | 需其他格式的客戶不適用 |
| **無圖表** | 統計僅卡片與表格 | 需視覺化圖表的客戶不適用 |
| **無檢驗項目概念** | 9 個固定欄位、扁平結構 | 需檢驗明細的客戶不適用（需大改） |
| **無多人協作機制** | 無鎖定、無衝突處理 | 多人同時使用同一 Excel 會覆蓋 |
| **無帳號／權限** | 無使用者概念 | 需權限控管的場景不適用 |
| **資料為明文 Excel，無加密** | 純 openpyxl 讀寫 | 需資料保護的場景不適用 |
| **exe 約 66.9 MB、首次啟動需解壓** | `--onefile` 特性 | 交付體積與首次啟動體驗 |
| **exe 檔名含中文** | `OQC紀錄表登打小幫手.exe` | 部分工具鏈／環境處理不便 |
| **PySide6 為 LGPL v3** | 見 §14 | 授權合規性需確認（本報告不下結論） |
| **只支援 Windows（程式碼可確認的部分）** | `os.startfile`、`.bat` 腳本、README | 跨平台客戶不適用 |
| **單機／無網路** | 無網路程式碼 | 需雲端／遠端的場景不適用 |


### 19.3 適合客製化的地方（程式碼中可確認的結構）

| 面向 | 可修改位置 | 集中程度 |
| ---- | ---- | ---- |
| **公司判別規則** | `src/services/company_detector.py` 的 `COMPANY_RULES` + `COMPANY_FALLBACK`（單一 dict） | **集中**（註解明示只需改本檔） |
| **Excel 表頭名稱對應** | `src/services/excel_service.py` 的 `FIELD_HEADER_CANDIDATES`（單一 dict，支援多候選＋前綴比對，**不需改欄位位置**） | **集中** |
| **報告類型值域** | `src/utils/helpers.py` 的 `REPORT_TYPE_MAP` / `REPORT_VALUE_TO_TEXT`（單一 dict） | **集中** |
| **出口/國內值域** | `src/utils/helpers.py` 的 `SHIPMENT_TYPES`（單一 list） | **集中** |
| **可自動補欄清單** | `src/services/excel_service.py` 的 `AUTO_ADDABLE_COLUMNS`（單一 list） | **集中** |
| **UI 主題（配色／字型）** | `src/ui/theme.py` 的 `COMMON_QSS`、`_build_light()`、`_build_dark()`、`LIGHT_PALETTE`、`DARK_PALETTE` | **集中** |
| **表格樣式（對齊／字體／hover）** | `src/ui/widgets/table_style.py`（單一模組，兩頁共用） | **集中** |
| **首頁快捷區間與範圍選項** | `src/ui/home_page.py` 的 `QUICK_FILTERS`、`RANGE_OPTIONS` | **集中** |
| **首頁分頁與列表上限** | `src/ui/home_page.py` 的 `PAGE_SIZE`、`PAGING_MIN_ROWS`、`MAX_TABLE_ROWS` | **集中** |
| **自動刷新上下限** | `src/ui/home_page.py` 的 `MIN_AUTO_REFRESH_SECS`、`DEFAULT_AUTO_REFRESH_SECS` | **集中** |
| **日期合理性區間** | `src/utils/helpers.py` 的 `PAST_DAYS_LIMIT`、`FUTURE_DAYS_LIMIT` | **集中** |
| **匯出欄位** | `src/ui/records_page.py` 的 `COLUMNS`（畫面與匯出共用同一常數） | **集中** |
| **匯出檔名與工作表名** | `src/ui/records_page.py` 的 `export_excel()` 內 | **集中**（單一函式） |
| **軟刪除標記格式** | `src/services/excel_service.py` 的 `soft_delete_record()` | 集中（單一函式） |
| **備份命名規則** | `src/services/backup_service.py` 的 `create_backup()` | 集中（單一函式） |
| **數量輸入上限** | `src/ui/entry_page.py`、`record_edit_dialog.py` 的 `NumberBox(...)` 參數 | 兩處 |
| **設定鍵與預設值** | `src/utils/settings_manager.py` 的 `DEFAULTS`（單一 dict） | **集中** |
| **可修改的 UI 頁面** | 5 個獨立 `QWidget` 頁面檔 + 1 個 `QDialog`；新增頁面只需在 `PAGES`／`MainWindow` 註冊 | 模組化良好 |
| **可修改的統計** | `src/services/statistics_service.py`（純計算，與 UI 分離）+ `statistics_page.py`（呈現） | **分離良好** |
| **可修改的驗證規則** | `src/services/validation_service.py` 的 `validate_for_save()`（單一函式） | 集中 |
| **可修改的 Excel 讀取** | `ExcelService.read_all()`（單一函式；跳過規則、沿用規則、型別轉換全在此） | 集中 |

### 19.4 不適合承諾給客戶的功能（僅依目前程式碼判斷）

以下功能在**目前程式碼中不存在**，且**非小幅修改即可達成**：

| 功能 | 判斷依據 |
| ---- | ---- |
| 檢驗項目／檢驗明細／判定（合格不合格） | 無相關欄位與資料結構（`OQCRecord` 為扁平 9 欄）；需一對多關係 |
| 多人同時使用／雲端同步 | 無鎖定、無帳號、無衝突處理、無網路層 |
| 權限控管／稽核簽核流程 | 無帳號與角色概念 |
| 資料庫後端 | 無 DB 抽象層；一切以 Excel 為準（`excel_service.py:4` 明示） |
| 列印／PDF／Word 報表輸出 | 無任何相關 API 呼叫 |
| 圖表／視覺化分析 | 無 chart 相關程式庫 |
| 手機／平板／Web 版 | 純 Qt Widgets 桌面程式；無 Web 層 |
| 多語系介面 | 全中文硬編，無 i18n 機制 |
| 跨平台（macOS／Linux） | `os.startfile()`、`.bat` 腳本、README 均指向 Windows |
| 資料加密／欄位權限 | 明文 Excel，無加密模組 |
| 支援任意 Excel 格式（合併表頭、多區塊、公式欄位） | `_find_header_row()`、`_locate_columns()`、`read_all()` 的假設不支援 |
| 多檔案／多工作表彙總 | `AppContext` 與 `ExcelService` 皆為單檔單表 |
| 自動更新 | 無版本檢查、無更新機制 |
| 多人同時編輯不同列 | 無列級鎖定 |
| 與 ERP／MES／QMS 系統整合 | 無 API／整合層 |

### 19.5 客製化「模板化」可行性（客觀觀察）

| 觀察 | 事實 |
| ---- | ---- |
| 目前是否為「可設定驅動」的架構 | **不是**。所有欄位、公司規則、值域、UI 表頭皆寫在程式碼中；`settings.json` 只有 8 個鍵（皆為 UI 偏好與檔案路徑），**不含任何業務規則** |
| 最接近「模板化」的部分 | Excel 表頭名稱對應（`FIELD_HEADER_CANDIDATES`）——只需改一個 dict 即可支援不同表頭文字，但仍需**改程式碼並重新打包** |
| 最遠離「模板化」的部分 | 資料欄位本身（新增／刪除欄位需改 4~8 處）、業務值域（公司／出口國內／報告類型）、UI 欄位清單 |
| 若要「同一份 exe 交付不同客戶」 | 目前不可行（客戶的公司代碼、表頭、值域都寫死在程式碼中，且未知公司前綴會**拒絕存檔**） |
| 若要「每個客戶一份客製 exe」 | 目前可行，但每次客製需改程式碼 + 重新打包 + 重跑測試 |
| 是否已有版本管理機制支援多客戶分支 | 無 git 歷史可確認（[無法確認]）；無分支策略文件 |

---

## 20. 敏感資訊檢查

### 20.1 掃描範圍與方法

掃描目標：`src/**/*.py`、`main.py`、`tools/*.py`、`*.md`、`*.bat`、`*.spec`、`*.txt`、`config/settings.json`、`dist/**/settings.json`
掃描樣式：`password` / `passwd` / `pwd` / `api_key` / `apikey` / `secret` / `token` / `bearer` / `connection string` / Email 格式 / `C:\` 與 `D:\` 路徑 / `\Users\` / 使用者名稱。

### 20.2 檢查結果

| 類別 | 結果 | 位置（僅指出位置，不複製內容） |
| ---- | ---- | ---- |
| API Key | **[無]** | 全專案未發現 |
| Token | **[無]** | 僅 `tools/make_portable.py:189` 與 `tools/_verify_analysis_package.py:57` 出現「token」字樣，但為**程式註解與驗證用的正規表達式**，非實際憑證 |
| Password | **[無]** | 僅 `tools/_verify_analysis_package.py:55` 出現「password」字樣，為**驗證用的正規表達式**，非實際密碼 |
| Connection String | **[無]** | 未發現 |
| **真實公司名稱** | **[有]** | `src/services/company_detector.py:22-31`（`COMPANY_RULES` 的五個公司名稱字串）、`src/services/company_detector.py:31`（`COMPANY_FALLBACK`）；另 `src/ui/records_page.py:33`（`FILTER_KEYS`）重複同一份公司清單；`README.md` 亦有列出。**此為程式核心業務規則的一部分，非洩漏性憑證**，但屬真實企業名稱 |
| **真實客戶名稱** | **[無]** | 程式碼、設定檔、文件中**未發現**具體客戶名稱清單；`config/settings.json` 無客戶資料。`tests/date_year_sync_check.py` 的 docstring 中提及兩個**出通單號範例**（格式如 `SCO-220-26T9A0813`），非客戶名稱 |
| **個人資料** | **[有（僅 1 處）]** | `config/settings.json` 的 `excel_file` 欄位含**本機使用者名稱**（Windows 使用者資料夾名稱）。**詳細內容不寫入本報告** |
| 真實帳號 | **[無]** | 未發現 |
| Email | **[無]** | 未發現 |
| 內部伺服器位置 | **[無]** | 未發現 |
| **公司內部路徑** | **[有（僅 1 處）]** | `config/settings.json` 的 `excel_file` 欄位含公司內部的本機完整路徑（磁碟 + 使用者目錄 + 資料夾名稱）。**詳細內容不寫入本報告** |
| `tools/` 的無關檔案 | 含 Windows 熱點 SSID 相關腳本（`fix_hotspot.ps1` 約 57 KB） | 內容為通用網路設定腳本；**未逐行審閱其是否含特定 SSID／密碼**，僅依檔名與 README 判斷為無關殘留 → 若需交付，建議另行檢視 |

### 20.3 敏感資訊結論

- **發現敏感資訊位置（僅位置）**：
  1. `config/settings.json` 的 `excel_file` 欄位 — 含本機使用者名稱與公司內部路徑。
  2. `dist/config/settings.json` 與 `dist/OQC攜帶版/config/settings.json` — 同類型設定檔（內容較短）。
  3. `src/services/company_detector.py`（`COMPANY_RULES` / `COMPANY_FALLBACK`）與 `src/ui/records_page.py`（`FILTER_KEYS`）— 真實企業名稱（業務規則必要內容）。
  4. `README.md` — 亦列出上述企業名稱與公司代碼對應關係。
  5. `logs/` 與 `dist/logs/` 下的 `app_2026*.log` — 含曾操作的 Excel 路徑與出通單號（**未逐行開啟審閱內容**，僅依 logger 格式判斷含 `%s` 訊息如檔案路徑與單號）。
- **未發現**：API Key、Token、Password、Connection String、Email、真實帳號、內部伺服器位置。
- **未在本報告中複製任何敏感內容**。
- 本次任務**未修改任何檔案**（僅新增本報告檔 `OQC_PROJECT_EVALUATION.md`）。

---


# Executive Summary

## 1. 這個程式實際上是什麼

`OQC 紀錄表登打小幫手` 是一個以 Python 3 + PySide6（Qt 6 Widgets）撰寫的**單機 Windows 桌面工具**。它的唯一目的，是取代「用 Excel 手動登打 OQC 出貨紀錄」這件事：使用者在圖形介面上填寫一筆紀錄，程式把它寫進使用者指定的 Excel 檔中既有的表格裡，並提供查詢與統計。程式碼與註解多次明示設計原則——**「唯一正式資料來源 = 指定的 Excel OQC 紀錄表，不另建資料庫」**（`excel_service.py` 檔頭、`README.md` 第 3~4 行）。

它**不是** ERP、不是進銷存、不是 MES、不是完整 QMS、不是多人協作系統。程式碼中完全沒有帳號、權限、網路、伺服器、資料庫、API 串接等任何相關結構。它是「一個 Excel 表單的專用登打介面 + 查詢 + 統計」。

專案規模：`src/` 與 `main.py` 共 **29 個 Python 檔**（含 6 個空 `__init__.py`，2026/10 新增 `src/version.py`），核心邏輯約 3,450 行程式碼。執行期只依賴 **2 個第三方套件**（PySide6、openpyxl）。

## 2. 主要功能

已完成且可運作的功能包括：

- **快速登打**：單筆表單（日期／客戶名稱／出通單號／公司別／出口國內／報告類型／數量／箱數）。輸入出通單號時**即時自動判別公司**（`SCO→力禾`、`LIP→力垣`、`KOH→交邦`、`NDB→日電貿`、`TON→通盛`；無英文前綴→`健略`；未知前綴→**拒絕儲存**）。
- **首頁儀表板**：依「結束日 + 往前天數（當日／7／30 天／全部）」計算 6 張統計卡片（總筆數／出口／國內／公司數／數量合計／箱數合計），下方有可分頁、可搜尋、可排序的紀錄列表，支援 4 個快捷區間與可選的自動刷新。
- **紀錄管理**：讀取 Excel 原始資料，支援文字搜尋、公司下拉篩選、點欄排序、編輯（開 Dialog）、軟刪除、匯出目前篩選結果為新 Excel。
- **統計分析頁**：11 張統計卡片與 2 張統計表（今日／本月、公司別、客戶前 12、出口國內、報告類型）。
- **設定**：選擇 Excel 與工作表、Light/Dark 主題、自動刷新開關與間隔、寫入時自動補「數量」「箱數」欄（或一鍵立即補欄）。
- **資料保護**：每次新增／修改／刪除前**自動整檔備份**到 `backup\`；刪除採**軟刪除**（在「刪除註記」欄寫 `DEL:日期`，資料列完整保留，清除標記即恢復）。
- **防呆**：必填驗證、值域驗證、重複單號警告、日期合理性檢查（往前 3 年、往後 7 天）；並針對實際踩過的兩個 bug 做了專門修正——自製 `SafeDateEdit` 停用滾輪與 PageUp/PageDown（避免年份被誤改 2026→2027），自製 `NumberBox` 取代 `QSpinBox`（避免「未填」文字讓輸入被 Qt 吃掉）。

**未發現**的功能（程式碼中完全不存在）：檢驗項目／判定、列印、PDF/Word/CSV 匯出、圖表、多語系、帳號權限、資料庫、網路、多人協作、還原備份 UI、硬刪除 UI（方法存在但未接線）。

## 3. 使用者操作方式

啟動後看到左側 5 頁導覽（首頁／快速登打／紀錄管理／統計分析／設定）＋ 底部深淺色切換。首次使用需在［設定］選擇 Excel 檔。日常操作是：切到［快速登打］→ 填日期、客戶、出通單號（公司自動帶出）→ 選出口/國內 →（選填）數量箱數 → 按「儲存紀錄」（或 Ctrl+S）→ 程式驗證、備份、寫入、重讀並清空表單，然後可在首頁看今天的紀錄與統計。

首頁有 F5/R 刷新、Ctrl+F 搜尋、Esc 清空搜尋；快速登打有 Ctrl+S；數量框支援 ↑↓ 微調與長按連發。

## 4. Excel 資料流程

**Excel 是唯一資料源，且程式是「就地更新使用者既有的表格」，不是產生自己的資料檔。**

- 檔案與工作表**不寫死**：路徑來自 `config/settings.json`（由使用者在設定頁選擇），工作表名稱若不存在會自動 fallback 到第一個 sheet。
- 表頭列**不寫死位置**：`_find_header_row()` 掃描前 12 列 × 前 15 欄，需同一列同時出現「月份或日期 + 客戶 + 公司 + 出通單號」才判定。
- 欄位**不依賴固定順序**：`_locate_columns()` 以表頭「文字」對應欄號，並對每個欄位提供多個候選名稱（如 `出通單號`/`出貨單號`/`單號`），支援前綴比對。
- 讀取時：跳過「刪除註記」以 `DEL:` 開頭者、跳過全空列、**空白月/日於記憶體中向前沿用**（不寫回 Excel）。
- 寫入時：檢查檔案存在與是否被鎖定 → 整檔備份 → 找下一個空白列（或指定列）→ 逐欄寫值 → 複製前一列格式 → 強制日期格式 `yyyy/mm/dd` → `workbook.save()` 覆寫原檔。
- 程式可自動替 Excel 補上「數量」「箱數」兩欄（插在「刪除註記」左側，補欄前先備份），**不動既有欄位位置**。

## 5. 程式架構

分層清楚：UI 層（`src/ui/`，6 個頁面/對話框 + 3 個自訂元件 + theme）→ 狀態層（`AppContext` 共享 `current_records`、`excel_path`）→ 業務邏輯層（`validation_service` 驗證、`company_detector` 公司判別、`statistics_service` 統計）→ 資料處理層（`excel_service` 唯一 Excel 讀寫介面、`backup_service` 備份、`OQCRecord` 資料模型）→ 儲存（Excel + settings.json + logs）。

設計上有幾個亮點：**公司判別規則集中在單一 dict**（註解明示新增公司只改這一檔）、**Excel 表頭對應集中在單一 dict**、**報告類型對應集中在單一 dict**、**表格樣式集中成一個模組**（首頁與紀錄管理共用）、**統計服務與 UI 分離**（純計算，不依賴 Qt）。

架構上也有明顯的耦合：UI 直接持有 `ExcelService` 並自行協調 `load → 補欄 → 寫入 → close` 的順序與錯誤處理；`AppContext.current_records` 是可變共享狀態；首頁自行計算統計而不走 `StatisticsService`；`MainWindow.refresh_all_pages()` 完全吞掉所有頁面例外。


## 6. 客製化難度

- **最容易（改一個 dict 或完全免改）**：修改 Excel 欄位名稱對應（`FIELD_HEADER_CANDIDATES`）、修改匯出欄位、增加搜尋欄位、調整主題配色、增加統計（用既有欄位）。
- **中等**：增加一個新欄位（需改 4~8 個檔案：資料模型、Excel 表頭候選、讀取、寫入、UI 表單、UI 表格表頭與索引常數、寬度、搜尋、匯出——**因為讀寫是逐欄手寫而非資料驅動**）；換一套欄位語意相近的 Excel 表格。
- **困難**：增加檢驗項目（需一對多的資料結構，目前是扁平 9 欄）；完全不同的 Excel 結構（合併表頭、多區塊、公式欄位）；換成另一種業務紀錄表；新增帳號／多人／雲端／資料庫等架構性功能。

**核心問題**：目前**沒有「欄位定義的中央表」**。欄位的中文表頭、讀取邏輯、寫入邏輯、UI 標題、UI 索引常數分散在 6 個以上的檔案，新增一個欄位必須人工同步多處，漏改一處即造成欄位錯位或靜默漏寫。因此目前**不容易形成「同一份程式交付不同客戶」的模板**——每個客戶的公司代碼、表頭用字、值域都寫在程式碼中，且未知公司前綴會直接拒絕存檔。

## 7. 主要技術限制

單機／單一 Excel 檔／單一工作表；無資料庫、無網路、無帳號、無多人協作；資料為扁平「一列 = 一筆」結構，無明細概念；無列印、無 PDF/Word/CSV、無圖表；無多語系；只支援 `.xlsx`/`.xlsm`（`.xls` 不支援），且 `.xlsm` 巨集是否保留**[無法確認]**（未使用 `keep_vba`）；公式欄位讀回的是公式字串而非計算值（`data_only=False`）；無法處理合併表頭與多區塊表格。

效能上：每次操作都完整 `load_workbook()` 讀整份檔，且單一動作可能讀 2 次（如儲存時先讀單號再讀寫入）；`refresh_all_pages()` 讓多頁各自讀檔；無索引、無快取。**實際效能上限未測量**。

## 8. 部署限制

- 交付「原始碼」需要 Python 3（`build.bat` 訊息寫 3.10+，但程式碼未強制檢查）、需 `pip install -r requirements.txt`（PySide6 + openpyxl）。
- 交付「exe」**已可行且有實體產物**：`dist\OQC紀錄表登打小幫手.exe`（約 66.9 MB，PyInstaller `--onefile --windowed`），另有可攜版 `dist\OQC攜帶版\`（含同層 `config\` 與 `logs\`，可整包複製到 USB）。
- **不需要**網路、伺服器、資料庫、Microsoft Office（openpyxl 為純 Python）；**不需要**設定環境變數；放在使用者可寫目錄時**不需要**管理員權限。
- 需要 Windows（`os.startfile()`、`.bat` 腳本）、需要能寫入 `config\`、`logs\`、以及 Excel 同層的 `backup\` 目錄（**這三處的 `os.makedirs()` 都沒有例外保護**，唯讀或無權限環境會直接拋錯）。
- 交付前需處理的客觀事項：`config/settings.json` 含開發者本機路徑、`logs/` 與 `dist/logs/` 含歷史操作記錄、`tools/` 中有 4 個與本工具無關的檔案。

## 9. 主要技術風險

1. **靜默失敗**：若 Excel 的表頭文字不在候選清單內，`_locate_columns()` 對應不到 → 讀取時畫面顯示 0 筆、寫入時完全不寫入任何值，但程式仍回報「儲存成功」。`ExcelService.load()` 也不驗證必要欄位是否都存在。這在交付給外部使用者時最難診斷。
2. **寫入無原子性**：直接 `workbook.save()` 覆寫原檔，無暫存檔 + 原子替換。儲存中斷（斷電、強制關閉、磁碟滿）可能留下受損的 .xlsx（每次寫入前有整檔備份可手動復原，但程式沒有還原 UI）。
3. **備份失敗未被檢查**：`create_backup()` 失敗只記 log 並回 `None`，呼叫端不檢查回傳值，仍會繼續寫入主檔。
4. **備份永不刪除**：所有呼叫端固定傳 `keep=0`（永不刪除），長期使用會持續累積磁碟用量；`settings.json` 的 `keep_backups` 目前對寫入行為無作用。
5. **三個 `os.makedirs()` 無例外保護**（config／logs／backup），以及 `SettingsManager.save()` 無例外處理 → 無權限環境會直接崩潰。
6. **`refresh_all_pages()` 吞掉所有頁面例外** → 頁面 bug 不會被發現，使用者只看到空白頁。
7. **授權合規待確認**：專案內**無任何授權文件**（無 `LICENSE`、無檔頭著作權聲明、無第三方授權聲明），而 PySide6 為 **LGPL v3**、打包成 `--onefile` 單一 exe。**本報告僅陳述事實，不作法律結論**，但這是對外發行前必須由專業判斷的事項。
8. **多使用者覆蓋**：無鎖定機制，兩人同時開啟同一 Excel 各自儲存，後寫者覆蓋前寫者。

## 10. 目前程式成熟度的客觀描述

這是一個**功能完整、實際使用過、並經過多輪 bug 修正的個人／小團隊工具**，而非雛形：

- 具備完整的 CRUD、查詢、篩選、排序、分頁、統計、設定、備份、軟刪除、錯誤提示。
- 有針對實際踩到的問題做的專門修正（日期年份誤跳、數量輸入框無法打字、首頁與紀錄管理筆數不同步、可攜版打包中文路徑亂碼），且程式碼中留有詳細的原因說明與修正記錄。
- 有 24 個測試腳本（含 Excel 整合測試、GUI 煙霧測試、UI P0/P1/P2 驗收），但**未以 pytest 組織、未接 CI、部分需本機環境與真實檔案的副本**。
- 有完整的中文 `README.md`，涵蓋功能、目錄結構、執行、打包、快捷鍵與維護注意事項。
- 有可運作的打包設定與實際 exe 產物，並有「驗證 exe 是否含最新修正」的機制。
- 依賴極少（2 個第三方套件）、無外部資源檔、圖示由程式繪製。

**成熟度的邊界**在於「客製化」與「交付給第三方」兩件事上：

- 它是**為特定業務（特定 5 家公司代碼、特定表頭用字、特定出口/國內二分法、特定 9 欄結構）量身打造**的工具。換一套業務語意就需要改動多處程式碼。
- 對單一使用者、單一 Excel 檔、單一表格格式的場景，它已是可用且考慮周延的工具；對「一個產品交付多種客戶、每種客戶格式不同」的場景，目前缺乏欄位定義集中化與設定驅動機制。
- 部分錯誤情境（表頭對應不到、必填欄位缺失、權限不足）會以靜默失敗或原始英文例外呈現，這在自有環境可接受，在交付他人使用時會造成診斷困難。

**客觀結論**：程式碼是「**完成度高的單一用途內部工具**」，不是「**可立刻複製交付多客戶的產品**」；其技術債以「客製化障礙」（欄位無中央定義、業務規則硬編）與「授權／交付前置作業」（無授權宣告、含個人路徑與歷史 log）為主，而非功能缺失或功能錯誤。（原列為前置作業之一的「**無版本號**」已於 2026/10 導入 `src/version.py` 與 `bump_version.bat` 解決。）

---

**報告結束**

> 本報告為**唯讀技術盤點**，未修改任何原始程式、Excel、套件或進行任何重構。
> 報告中所有 `[無法確認]` 標記處，代表依現有程式碼無法客觀判定，需進一步實測或由專案擁有者確認。

