# OQCTOOL Phase 1 Modification Report

## 0. Pre-Work Findings（Review 與實際程式碼核對）

- 動工前 working tree **已有未提交變更**：`src/services/excel_service.py`、`src/services/statistics_service.py`、`src/ui/entry_page.py`、`src/ui/statistics_page.py`。本次未觸碰。
- `ensure_save_columns()` 與 `ensure_optional_columns()` 差異與 Review 一致：前者 = 後者 + 補「登錄時間」；編輯路徑原用 `ensure_optional_columns()`，故舊檔編輯不會補「登錄時間」。Review 結論成立。
- 未發現 Review 與程式碼矛盾。

## 1. Modified Files

| File | Change |
|---|---|
| `src/ui/records_page.py` | 數量/箱數欄改用數值排序（`_NumericSortItem`），顯示格式不變 |
| `src/ui/record_edit_dialog.py` | 編輯路徑 `ensure_optional_columns()` → `ensure_save_columns()` |
| `src/ui/settings_page.py` | 備份文案改為真實反映保留策略（動態讀取 `keep_backups`） |
| `src/ui/main_window.py` | `refresh_all_pages()` 例外改為 logger 記錄，不再 `pass` |
| `src/ui/app_context.py` | `reload()` 改用 `try/finally` 確保 `close()` |
| `tests/test_phase1_regressions.py` | 新增（TASK 1–5 回歸測試） |
| `AGENTS.md` | 新增（專案協作規範與階段報告格式） |

## 2. Changes

### TASK 1 — RecordsPage 數量欄數值排序
- **修改前**：`fill_row()` 產生純 `QTableWidgetItem`，Qt 以顯示字串排序 → `1000`(「1K」) < `99`、`1.2K` < `999`。
- **修改後**：新增 `_NumericSortItem(QTableWidgetItem)` 覆寫 `__lt__`，以真實整數比較；`C_QTY`/`C_BOX` 兩欄改用它，沿用原顯示文字、對齊、tooltip。其他欄位排序不變。
- **原因**：修正格式化字串排序錯誤，保留 UI 顯示。（未用 `Qt.EditRole`：Qt `operator<` 實際比較 `DisplayRole`，`EditRole` 無效，故採覆寫比較運算子的最小侵入方式。）

### TASK 2 — Backup 保留政策 UI 說明
- **修改前**：文案「所有備份都會永久保留，不會自動刪除」，與 `keep_backups=30` 實際清理行為不符。
- **修改後**：依 `settings.keep_backups`（預設 30）動態顯示：`>0` → 「只保留最近 N 份，超過的舊備份會自動刪除」；`=0` → 「永久保留」。未新增設定頁功能、未改 `BackupService`、未改預設值。
- **原因**：UI 與實際行為一致。

### TASK 3 — 編輯路徑統一 `ensure_save_columns()`
- **修改前**：`record_edit_dialog._validate_and_accept()` 用 `ensure_optional_columns()`（只補數量/箱數）。
- **修改後**：改用 `ensure_save_columns()`，與新增路徑 (`entry_page`) 一致，會一併補「登錄時間」。
- **原因**：修復舊檔編輯時「登錄時間」被靜默漏寫。未改 `ensure_save_columns()` 本身。

### TASK 4 — `refresh_all_pages` 不靜默吞例外
- **修改前**：`except Exception: pass`。
- **修改後**：`log.error(..., exc_info=True)`（沿用既有 `get_logger`），仍逐頁繼續、不外洩例外造成 UI crash。
- **原因**：保留容錯行為並留下可追查紀錄。

### TASK 5 — `AppContext.reload()` 確保 close
- **修改前**：`close()` 僅成功路徑；`load()`/`read_all()` 例外時 workbook 未釋放。
- **修改後**：`svc` 於 try 前初始化，`finally` 中 `close()`（含自身 try/except）。成功/失敗語意、R3 mtime guard、資料流均未變。
- **原因**：資源保證釋放。

## 3. Tests

| Test | Result |
|---|---|
| Targeted tests（`tests/test_phase1_regressions.py`，11 項） | **PASS** |
| Full pytest（`python -m pytest -q`） | **PASS**（56 passed = 基線 45 + 新增 11） |
| Related checks — `quantity_k_display_check.py` | **PASS** |
| Related checks — `login_time_check.py` | **PASS**（21/21） |
| Related checks — `settings_auto_columns_e2e.py` | **PASS** |
| Related checks — `main_window_day_guard_check.py` | **PASS** |
| Related checks — `ui_p2_check.py` | **PASS**（52 項；須 `PYTHONUTF8=1`） |
| Related checks — `gui_smoke_check.py` | **PASS** |

備註：`ui_p2_check.py` 直接執行因 Windows cp950 主控台無法輸出 emoji 丟 `UnicodeEncodeError`（發生於 `print`，非邏輯失敗）；`PYTHONUTF8=1` 即全數通過。既有環境編碼問題，與本次修改無關。

## 4. Regression Risk

- **Excel**：低。TASK 3 使編輯補「登錄時間」欄（原新增流程已如此）；未改 Excel 格式/資料模型。
- **UI**：低。TASK 2 僅文字；TASK 1 只換排序比較值，顯示不變。
- **sorting**：中低。數量/箱數改數值排序，其他欄位不動；已加正/反排序與顯示/tooltip 測試。
- **backup**：低。核心邏輯與預設值未改，僅文案。
- **record editing**：低。編輯補欄與新增一致；已驗證數量/箱數/登錄時間寫入無損。
- **reload**：低。成功/失敗語意與 R3 未變，僅新增 `finally` close；`main_window_day_guard_check` 確認無多餘 reload。

## 5. Files NOT Changed

- R1 / R2 / R3 防護 ✅
- `StatisticsService` ✅
- `format_qty` ✅
- `table_style` ✅
- `company_detector` ✅
- `validation_service` ✅
- `BackupService` core logic ✅（僅 `settings_page` 匯入其常數）
- threading / QThread ✅（未引入）
- HomePage auto-refresh architecture ✅

（`excel_service.py`、`statistics_service.py`、`entry_page.py`、`statistics_page.py` 於本次開始前即為 dirty，未由本次修改。）

## 6. Remaining Review Items（未處理）

- 重複 Excel load
- 主執行緒 Excel I/O（含 `read_only`、`iter_rows()` 效能改寫 / benchmark）
- HomePage background refresh 架構
- AppContext 整體 reload / 啟動載入次數大型重構
- StatisticsService 多趟掃描
- 其他 P2 / P3 項目

未自行處理，完成 TASK 1–5 後停止。未 commit、未 push、未打包。
