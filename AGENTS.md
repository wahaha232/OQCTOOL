# AGENTS.md — OQCTOOL 專案協作規範

本檔記錄 OQCTOOL 專案對 AI 代理的固定規範，供跨工作階段沿用。

## 回覆語言

- 對使用者的回覆一律使用繁體中文。

## 專案

- 技術：Python + PySide6 (Qt) + SQLite（內建 sqlite3）+ openpyxl。
- 正式資料來源：內建 SQLite 資料庫（預設 exe 旁 `data\oqc_records.db`，設定鍵 `db_file`；v1.8.0 起）。
  Excel 只用於「從 Excel 匯入」（唯讀）與「匯出 Excel」（產生新檔），程式不再寫回任何 Excel。
  資料庫與備份含客戶資料，不可 commit、不可放進可攜版散布資料夾。
- 進入點：`main.py`；原始碼於 `src/`，測試於 `tests/`。

## 測試指令

- 完整測試：`python -m pytest -q`
- 相關檢查腳本（`tests/*_check.py`）為獨立腳本，非 pytest 收集對象，需個別執行：
  - `python tests/quantity_k_display_check.py`
  - `python tests/login_time_check.py`
  - `python tests/settings_auto_columns_e2e.py`
  - `python tests/main_window_day_guard_check.py`
- `tests/ui_p2_check.py` 含 emoji，Windows cp950 主控台會 `UnicodeEncodeError`；
  以 `$env:PYTHONUTF8="1"` 執行即可。

## 工作原則

- 只修改任務明確指定的檔案與必要測試，不自行擴大範圍。
- 禁止未經要求的：大規模 refactor、新增 abstraction、改資料模型/Excel 格式、
  改 threading/QThread、把 Excel I/O 改成非同步。
- 未經明確要求，不 commit、不 push、不建立 release、不打包 portable。
- 動工前先確認 working tree 狀態；不碰與本次無關的既有未提交變更。
- 每項任務：分析 → 最小修改 → 測試 → 確認結果。
- 每次修正或改版都要進版：以
  `python -X utf8 tools/bump_version.py --patch --note "說明"`（或 `--minor`/`--major`）
  更新 `src/version.py`（版號＋BUILD_DATE＋CHANGELOG），並以 `--check` 確認一致；
  `tests/version_check.py` 會強制檢查，未進版會失敗。
- 每次修正或改版，進版後要重新編譯執行檔（可攜版）：
  `python -X utf8 tools/make_portable.py --build` →`python -X utf8 tools/make_portable.py`
  →`python -X utf8 tools/make_portable.py --verify`（或直接執行 `make_portable.bat`）。
  產物在 `dist/`（已 gitignore）；`--verify` 會一併檢查版本一致性與 exe 內容。
  APK 不適用：本專案為 Windows 桌面 exe（PySide6），無 Android 打包流程。

## 受保護模組（非任務明確指定不得修改）

- R1/R2/R3 防護、`StatisticsService`、`format_qty`、`table_style`、
  `company_detector`、`validation_service`、`BackupService` 核心邏輯、
  `SettingsManager` 原子寫入機制、HomePage 自動刷新架構。

## 階段結束報告格式

每個階段（Phase）結束時，以同一結構化報告收尾：

1. **Modified Files** — 表格：File / Change
2. **Changes** — 逐項（TASK N）：修改前 / 修改後 / 修改原因
3. **Tests** — 表格：Targeted tests / Full pytest / Related checks，標示 PASS/FAIL；
   若非本次造成的失敗，明確報告原始失敗，不為全綠而改無關程式
4. **Regression Risk** — 列出 Excel / UI / sorting / backup / record editing / reload 等風險
5. **Files NOT Changed** — 確認受保護模組未被修改
6. **Remaining Review Items** — 只列尚未處理項目，不自行處理

完成報告後即停止，不自行開始下一階段。

## 效能最佳化凍結（Phase 3 = NOT NEEDED）

Phase 1 / 2A / 2B / 2C = PASS，Phase 3 = NOT NEEDED；本輪 Excel I/O 最佳化正式結束。

自凍結起，除非未來出現「實際使用者可感知的效能問題」並具 benchmark 證據，
否則不得重新開啟 Phase 3。

未經使用者明確實證要求，禁止：

- 主動修改 Excel I/O architecture
- 引入 QThread / threading / async
- 導入 `read_only=True` / `iter_rows()`
- 修改 `AppContext.current_records` 架構
- 修改 R1 / R2 / R3
- 為 79 ms 等級的 `all_document_numbers()` 多餘 `read_all()` 做最佳化
- style-only refactor
- speculative optimization

後續工作只針對：明確 Bug、明確功能需求、明確 UI/UX 問題、明確測試失敗。

每次修改仍須維持：background/CLI-first、不自動開 GUI、不 focus stealing、
修改前先確認 scope、避免無關 refactor、完成後執行相關 regression tests。
