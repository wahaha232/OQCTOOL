# OQCTOOL Phase 2B Modification Report

承接 Phase 2A I/O Profiling，依建議方案 A（含 D）與 B、C 執行最小修改，
降低重複的 `load_workbook` / `read_all`。R1/R2/R3、`current_records` 架構、
受保護模組皆未改動。

## 1. Modified Files

| File | Change |
|---|---|
| `src/ui/records_page.py` | `refresh_data()` 改為以 `current_records` 重繪（不再重讀）；新增 `reload_data()` 供 F5；`delete_selected()` 於 `reload()` 後改用 `refresh_data()` |
| `src/ui/main_window.py` | `refresh_all_pages()` 維持逐頁呼叫 `refresh_data()`（更新註解；Phase 1 的例外記錄保留） |
| `src/ui/settings_page.py` | `refresh_data()` 改為單次 inspection（`_inspect_excel` / `_apply_inspection`）；`load_sheets()` 補 `close()` |
| `src/ui/record_edit_dialog.py` | 編輯流程重複單號檢查與寫入共用單一 `ExcelService`（`finally` 關閉） |
| `tests/test_phase2b_efficiency.py` | 新增 7 項回歸測試（方案 A~D＋R3） |

## 2. Changes

### 方案 A — RecordsPage 使用 current_records（cache）
- 修改前：`RecordsPage.refresh_data()` 執行 `make_service → load → read_all → close`，並在 `refresh_all_pages()` 時與 `AppContext.reload()` 重複讀取同一份 Excel。
- 修改後：`refresh_data()` 只 `apply_filter()`（渲染 `context.current_records`）；強制重讀獨立為 `reload_data()`，綁定「重新讀取(F5)」按鈕。
- 原因：與首頁／統計頁一致的快取語意；`MainWindow.refresh_all_pages()` 前必定已 `context.reload()`。
- 設計取捨：保留既有契約（`refresh_all_pages` 呼叫每頁 `refresh_data`），故未在 MainWindow 特判新方法名；既有 `main_window_day_guard_check.py` 不需修改即維持通過。

### 方案 D — Delete 不再重複讀取
- 修改前：`delete_selected()` 於 `context.reload()` 後呼叫 `refresh_data()`（再 load＋read）。
- 修改後：改呼叫 `refresh_data()`（cache 版）；`RecordRowMismatchError` 分支同理。
- 原因：reload 已更新快取，重讀為完全重複。

### 方案 B — SettingsPage 單次 inspection
- 修改前：`refresh_data()` → `load_sheets()` + `refresh_column_status()` + `refresh_stamp_status()`，同一 workbook 被開 3 次。
- 修改後：`refresh_data()` → `_apply_inspection()` → `_inspect_excel()` 僅載入一次，取得 sheet 名稱、`missing_columns()`、數量/箱數欄與登錄時間欄。
- 附帶修正：`load_sheets()` 建立 `ExcelService` 後未 `close()`（workbook 洩漏），已於 `finally` 補上。
- 原因：三項狀態只讀取少量中繼資料，可共用同一次載入。

### 方案 C — Edit 共用單一 service
- 修改前：`_validate_and_accept()` 先開一份 service 做重複單號檢查並關閉，再開第二份寫入，之後 `context.reload()` → 共 3 次 load。
- 修改後：重複單號檢查與寫入共用同一份已載入 workbook，`finally` 關閉。
- R3：mtime 基準於該次 `load()` 取得，寫入前 `ensure_source_unchanged()` 仍比對；期間外部修改會丟 `ExcelSourceChangedError` 並中止（已加測試）。

## 3. Tests

| Test | Result |
|---|---|
| Targeted tests（`tests/test_phase2b_efficiency.py`，7 項） | **PASS** |
| Full pytest（`python -m pytest -q`） | **PASS**（63 passed） |
| Related checks — `quantity_k_display_check.py` | **PASS** |
| Related checks — `login_time_check.py` | **PASS**（21/21） |
| Related checks — `settings_auto_columns_e2e.py` | **PASS** |
| Related checks — `main_window_day_guard_check.py` | **PASS** |
| Related checks — `gui_smoke_check.py` | **PASS** |
| Related checks — `ui_p2_check.py` | **PASS**（52 項；需 `PYTHONUTF8=1`） |

### I/O 變化（實測，synthetic 3,000 列；數字為呼叫次數）

| Scenario | load_workbook (前→後) | read_all (前→後) |
|---|---:|---:|
| Startup（reload + refresh_all_pages） | 5 → **2** | 2 → **1** |
| refresh_all_pages | 4 → **1** | 1 → **0** |
| SettingsPage.refresh_data | 3 → **1** | 0 → 0 |
| RecordsPage.refresh_data（cache） | 1 → **0** | 1 → **0** |
| RecordsPage.reload_data（F5） | — → 1 | — → 1 |
| Auto refresh（1 tick） | 1 → 1 | 1 → 1 |
| Add record | 2 → 2 | 2 → 2（save 1 / backup 1） |
| Edit | 3 → **2** | 2 → 2（save 1 / backup 1） |
| Delete | 3 → **2** | 2 → **1**（save 1 / backup 1） |

時間（同 synthetic 檔，load 為主要成本）：Startup 6.62s → 2.87s；
refresh_all_pages 5.17s → 1.42s；Settings refresh 3.91s → 1.38s；
Edit 4.09s → 3.01s；Delete 3.84s → 3.43s。

## 4. Regression Risk

- **Excel / 寫入**：低。未改 Excel 格式、寫入或備份；編輯改為單一 service，R3 由測試覆蓋。
- **UI**：低。顯示內容不變；`refresh_data` 對 RecordsPage 改為快取語意（呼叫端皆已 reload）。
- **sorting**：無影響（Phase 1 邏輯未動）。
- **backup**：無影響（`BackupService` 未改）。
- **record editing**：中低。service 生命週期集中為單一實例並 `finally` 關閉；已加 R3 中止測試。
- **reload / current_records**：低。`AppContext.reload()` 未改；`current_records` 仍為唯一快取來源。
- **SettingsPage**：低。讀取失敗時改以狀態文字呈現（refresh 路徑不再彈窗），獨立按鈕行為不變。

## 5. Files NOT Changed

- R1 / R2 / R3 防護（邏輯未改，僅編輯流程重構後仍套用）✅
- `AppContext` / `current_records` 架構 ✅（Phase 2B 未改 app_context）
- `StatisticsService` ✅
- `format_qty` ✅
- `BackupService` core logic ✅
- `table_style` ✅
- `company_detector` ✅
- `validation_service` ✅
- `SettingsManager` 原子寫入 ✅
- threading / QThread ✅（仍完全未引入）

## 6. Remaining Review Items

- **方案 E（P3，未做）**：`all_document_numbers()` 每次新增仍多一次 `read_all()`（約 60–200 ms）；價值低且會動到重複檢查流程，暫不處理。
- Phase 2A 觀察項（未處理）：背景／非同步 Excel I/O、`read_only=True`、`iter_rows()` 效能改寫與 benchmark、HomePage 背景刷新架構、AppContext 整體 reload／啟動載入次數重構、StatisticsService 多趟掃描、其他 P2/P3。

未 commit、未 push、未打包。
