# OQCTOOL Phase 3A — Full Functional Coverage Audit

本階段為 **READ / ANALYZE / AUDIT / TEST COVERAGE REVIEW**（唯讀）。
除本報告檔外，未修改任何 `src/`、`tests/`、`AGENTS.md`、`config/`；未新增 production code 或正式 tests；
未 commit／push／打包。所有診斷於 offscreen 執行，未開可見視窗、未搶焦點。

## 1. Repository Overview

| 區域 | 檔案 |
|---|---|
| 進入點 / 根目錄 | `main.py`、`requirements.txt`、`README.md`、`make_portable.bat`、`bump_version.bat`、`AGENTS.md` |
| `src/` | `version.py` |
| `src/models` | `oqc_record.py`（OQCRecord） |
| `src/services` | `excel_service.py`、`backup_service.py`、`validation_service.py`、`statistics_service.py`、`company_detector.py` |
| `src/utils` | `helpers.py`、`logger.py`、`settings_manager.py` |
| `src/ui` | `main_window.py`、`app_context.py`、`app_state.py`、`theme.py`、`home_page.py`、`entry_page.py`、`records_page.py`、`statistics_page.py`、`settings_page.py`、`record_edit_dialog.py` |
| `src/ui/widgets` | `number_box.py`、`safe_date_edit.py`、`table_style.py` |
| `config/` | `settings.json`（執行期；gitignored） |
| `tools/` | `bump_version.py`、`make_portable.py`、`archive/*` |
| `tests/` | 6 個 pytest `test_*.py` + 26 個獨立 `*_check.py`／腳本（含 `__init__.py` 共 35 檔） |
| 建置產物 | `dist/…exe`、`dist/logs/`、`logs/` |

註：依 `config/settings.json`，真實資料檔為 `D:\eddie-wu\Downloads\待續\新增 Microsoft Excel 工作表.xlsx`（不在 repo 內）。

## 2. Complete Feature Inventory

### Application / lifecycle
- **startup** `main.py:run()` → QApplication、SettingsManager、AppContext、apply_theme、MainWindow、條件式 `context.reload()`、`refresh_all_pages()`、show、`app.exec()`。
- **config loading** `SettingsManager`（原子寫入、未變更略過、損毀／缺檔容忍）`src/utils/settings_manager.py`。
- **logging** `get_logger()` 共用 TimedRotatingFileHandler `src/utils/logger.py`。
- **shutdown** N/A（無自訂關閉流程，用 Qt 預設）。
- **error handling** `MainWindow.refresh_all_pages()` 逐頁記錄失敗；`AppContext.reload()` 設定 `last_error`；`show_error_if_any()`。

### Excel / Data（`src/services/excel_service.py`）
`is_file_locked`、`ensure_writable`、`ensure_source_unchanged`（R3）、`load`、`sheet_names`、`_find_header_row`、`_locate_columns`、`read_all`（月/日向前沿用、報告類型轉換）、`all_document_numbers`、`all_customers`、`find_by_document`、`_insert_column_before`、`_style_header_like`、`missing_columns`、`has_created_at_column`、`ensure_optional_columns`、`ensure_save_columns`、`ensure_optional_columns_in_file`、`ensure_created_at_column`、`ensure_created_at_column_in_file`、`_next_write_row`、`_doc_at_row`、`_rows_with_document`、`resolve_row_for`（R1）、`add_record`、`update_record`、`_ensure_delete_marker_col`、`soft_delete_record`、`delete_record`、`_pure_date`、`_write_stamp`、`_write_record_at`、`_copy_row_format`、`_store`、`close`。錯誤類別：`ExcelLockedError`、`RecordRowMismatchError`（R1）、`ExcelSourceChangedError`（R3）。

### Record operations / validation / detection
- `ValidationService.validate_for_save`（必填、出貨別/報告類型檢查、公司規則、重複單號警告）。
- `company_detector.analyze` / `get_detect_company` + `COMPANY_RULES`/`COMPANY_FALLBACK`/`ALL_COMPANIES`。
- 重複、列身分、篩選/搜尋/排序、數量/箱數顯示 — 散見 `records_page`、`home_page`、`entry_page`、`helpers.format_qty`。

### Backup（`src/services/backup_service.py`）
`BackupService.create_backup`（唯一命名、撞名加序號）、`_prune_old_backups`（keep>0；keep=0 永不留刪）、`_backup_name_pattern`（R2 精確前綴）。還原功能：**N/A**。

### UI pages
- **MainWindow**：側欄導覽（5）、主題明暗、跨日守門員計時器、系統匣、`refresh_all_pages`、`show_error_if_any`。
- **AppContext**：`configure`、`set_theme`、`make_service`、`reload`。
- **HomePage**：日期區間/快捷篩選、卡片（8）、表格（9 欄、數值排序、搜尋、分頁）、自動刷新計時器、跨日、refresh-today/latest。
- **EntryPage**：SafeDateEdit、客戶可編輯下拉＋completer、單號→公司判別、出貨別/報告類型、NumberBox 數量/箱數、登錄時間顯示、`save_record`、跨日、貼上。
- **RecordsPage**：搜尋＋公司篩選、10 欄表、數值排序（數量/箱數）、F5 `reload_data`、快取 `refresh_data`、編輯/刪除、匯出 Excel。
- **StatisticsPage**：11 卡片＋公司/客戶表＋異常日期提示。
- **SettingsPage**：Excel 路徑/工作表、備份說明、主題、自動刷新、自動補欄、登錄時間欄、版本資訊、`_inspect_excel`。
- **RecordEditDialog**：編輯欄位、日期提示、單號→公司變更提示、驗證、R3 感知儲存。
- Widgets：`NumberBox`、`SafeDateEdit`、`table_style`。

### Statistics（`statistics_service.py`）
`today_records`、`this_month_records/export/domestic`、`company_stats(_by_shipment)`、`customer_stats(_by_shipment)`、`shipment_stats`、`report_stats`、`total_quantity`、`total_box_count`、`this_month_quantity/box_count`、`quantity_by_shipment`、`box_count_by_shipment`、`this_month_box_export/domestic`。

## 3. Test Inventory

**Pytest（`test_*.py`，6 檔、63 測試）：** `test_row_identity_guard.py`（16，R1/R3 真實 Excel）、`test_settings_and_backup_p1.py`（18，settings+backup R2）、`test_phase1_regressions.py`（11，排序/備份/欄位/reload/記錄）、`test_phase2b_efficiency.py`（7，快取/單次載入/R3）、`test_excel_service_integration.py`（2）、`test_company_detector.py`（6）、`test_logger_p1.py`（4）。

**獨立 `*_check.py`（26）：** quantity_k、quantity_box、login_time、settings_auto_columns_e2e、auto_refresh_columns、main_window_day_guard、date_year_guard/sync/e2e、home_date_filter、shipment_box_stats、version、paste_entry、_layout_shot、ui_p0/p1/p2、widgets_number_box、day_rollover_e2e、entry_number_input、gui_smoke、live_quantity_column、live_auto_column、live_add_roundtrip、live_final_state、_verify_build_contains、_verify_runtime_date_guard。

類型涵蓋：Unit、Integration、UI-smoke、E2E、Regression、Data-integrity、Error-handling、R1/R2/R3、Build-verification。

## 4. Feature → Test Coverage Matrix

| Feature | Source Location | Existing Test | Type | Status | Coverage |
|---|---|---|---|---|---|
| startup (run) | main.py | gui_smoke_check | UI-smoke | PASS | PARTIAL |
| config loading | settings_manager | test_settings_and_backup_p1 | Unit | PASS | COVERED |
| logging | logger.get_logger | test_logger_p1 | Unit | PASS | COVERED |
| refresh_all_pages error log | main_window | test_phase1_regressions | Error | PASS | COVERED |
| reload exception→close | app_context.reload | test_phase1_regressions | Error | PASS | COVERED |
| theme apply | theme.apply_theme | ui_p2_check | UI-smoke | PASS | COVERED |
| global day guard | main_window.check_day_rollover | main_window_day_guard, day_rollover_e2e | Regression | PASS | COVERED |
| system tray | main_window | quantity_box_check | UI-smoke | PASS | COVERED |
| version SSOT | version.py | version_check | Data-integrity | PASS | COVERED |
| workbook load | excel_service.load | 多項 | Integration | PASS | COVERED |
| sheet selection / names | load_sheets, sheet_names | 僅 fixture 使用 | — | PASS | PARTIAL |
| sheet not exists | load() fallback | — | — | — | NOT COVERED |
| read_all + forward-fill | read_all | test_read_forwardfill_and_mapping | Integration | PASS | COVERED |
| header/column detect | _locate_columns | auto_refresh/quantity checks | Integration | PASS | COVERED |
| report_type mapping | read_all | test_read_forwardfill_and_mapping | Integration | PASS | COVERED |
| record lookup | find_by_document | test_excel_service_integration | Integration | PASS | COVERED |
| document numbers list | all_document_numbers | test_read_forwardfill_and_mapping | Integration | PASS | COVERED |
| customer list | all_customers | test_read_forwardfill_and_mapping | Unit | PASS | COVERED |
| optional columns add | ensure_optional_columns | auto_refresh, settings_auto, phase1 | Integration | PASS | COVERED |
| ensure_save_columns (created_at) | ensure_save_columns | test_phase1_regressions | Integration | PASS | COVERED |
| created_at read/write | read_all/_write_stamp | login_time_check, quantity checks | Integration | PASS | COVERED |
| save (workbook.save) | _store | add/edit/delete tests | Integration | PASS | COVERED |
| R3 external change | ensure_source_unchanged | row_identity, phase2b | R3 | PASS | COVERED |
| Excel locked file | ensure_writable/ExcelLockedError | **無** | — | — | NOT COVERED |
| Excel missing file | load/FileNotFound | auto_refresh（缺檔→狀態） | Error | PASS | PARTIAL |
| corrupt/malformed workbook | load() | **無** | — | — | NOT COVERED |
| add record | add_record | integration, quantity, settings, live | Integration/E2E | PASS | COVERED |
| update record | update_record | row_identity, integration, phase1 | Integration | PASS | COVERED |
| soft delete | soft_delete_record | row_identity, quantity_box, live | Integration | PASS | COVERED |
| hard delete | delete_record | test_excel_service_integration | Integration | PASS | COVERED |
| duplicate doc warning | validate_for_save | **無** | — | — | NOT COVERED |
| validation required fields | validate_for_save | 部分（live_add_roundtrip） | Unit | PASS | PARTIAL |
| validation company rules | validate_for_save | live_add_roundtrip | E2E | PASS | COVERED |
| R1 row identity | resolve_row_for | test_row_identity_guard | R1 | PASS | COVERED |
| RecordsPage filter/search | records_page | 無直接 | — | — | PARTIAL |
| HomePage search/sort | _apply_search/_apply_sort | ui_p1_check | UI-smoke | PASS | COVERED |
| quantity display | helpers.format_qty | quantity_k_display_check | Data-integrity | PASS | COVERED |
| box display | _num_text | quantity_box_check | Data-integrity | PASS | COVERED |
| Records numeric sort | _NumericSortItem | test_phase1_regressions | Regression | PASS | COVERED |
| backup creation | create_backup | phase1, settings, auto_refresh | Data-integrity | PASS | COVERED |
| backup name collision | create_backup suffix | **無** | — | — | NOT COVERED |
| retention keep>0 | _prune_old_backups | test_settings_and_backup_p1 | Data-integrity | PASS | COVERED |
| retention keep=0 | create_backup | test_keep_zero_never_prunes | Data-integrity | PASS | COVERED |
| cleanup error tolerance | _prune | test_cleanup_failure_does_not_raise | Error | PASS | COVERED |
| R2 prefix collision | _backup_name_pattern | test_settings_and_backup_p1 | R2 | PASS | COVERED |
| backup restore | N/A | — | — | — | N/A |
| HomePage stats/list/filters | home_page | ui_p0/p1/p2, home_date_filter | UI-smoke | PASS | COVERED |
| HomePage auto-refresh | _setup_auto_refresh | auto_refresh_columns_check | Integration | PASS | COVERED |
| Records cache render | refresh_data | test_phase2b_efficiency | Unit | PASS | COVERED |
| Entry save + validate | entry.save_record | settings_auto, live_add_roundtrip, date_year_e2e | E2E | PASS | COVERED |
| Entry number input | NumberBox | entry_number_input, widgets_number_box | UI-smoke | PASS | COVERED |
| Entry paste/completer | customer_combo | paste_entry_check | UI-smoke | PASS | COVERED |
| Entry day rollover | _check_day_rollover | day_rollover_e2e | E2E | PASS | COVERED |
| StatisticsPage | statistics_page | shipment_box_stats, quantity, date_year_sync | Integration | PASS | COVERED |
| Settings inspection/status | _inspect_excel | settings_auto, phase2b | Integration | PASS | COVERED |
| Settings choose_excel (.xlsm) | choose_excel | **無** | — | — | NOT COVERED |
| Settings sheet switch/apply | apply_settings | 無直接 | — | — | PARTIAL |
| RecordEditDialog flow | _validate_and_accept | phase1, phase2b, date_year_guard, quantity_k | Integration | PASS | COVERED |
| EditDialog company-change confirm | _on_doc/_validate | 無直接 | — | — | PARTIAL |
| MainWindow nav/refresh | main_window | gui_smoke, ui_p2 | UI-smoke | PASS | COVERED |
| stats today/month/exp/dom | StatisticsService | shipment_box_stats_check | Data-integrity | PASS | COVERED |
| company/customer by shipment | _name_by_shipment | shipment_box_stats_check | Data-integrity | PASS | COVERED |
| shipment vs box semantics | shipment_stats/box_count_by_shipment | shipment_box_stats_check | Data-integrity | PASS | COVERED |
| total quantity/box | total_quantity/box_count | quantity checks | Data-integrity | PASS | COVERED |
| report_stats | report_stats | **無** | — | — | NOT COVERED |

## 5. Coverage Summary

| 狀態 | 數量 |
|---|---:|
| COVERED | 50 |
| PARTIAL | 8 |
| NOT COVERED | 7 |
| N/A | 1 |
| **合計列數** | **66** |

不推導任何百分比（避免無證據的假設）。

## 6. P0/P1/P2/P3 Coverage Gaps

**P0（資料安全／可能資料遺失）**
- **Excel 被鎖定**（`ensure_writable`/`is_file_locked` → `ExcelLockedError`）：`tests/` grep = 0。新增/編輯/刪除/settings 皆經此，未測。
- **損毀/格式錯誤 workbook**（`load()` 失敗）：未測；儲存路徑不得毀損或誤續。

**P1（核心功能 regression risk）**
- **`validate_for_save` 必填欄位錯誤**（缺客戶/日期/出貨別；非法 shipment_type/report_type）：無單元測試（僅 `live_add_roundtrip` 的公司規則快樂路徑）。
- **工作表不存在／切換**（`load()` fallback、`load_sheets`、`apply_settings`）：未測。
- **SettingsPage `choose_excel` 拒絕 `.xlsm`**：未測（防資料遺失警示）。
- **RecordsPage 篩選/搜尋＋編輯/刪除 UI 流程**：服務層已覆蓋，頁面層未覆蓋。
- **Excel 缺檔**：僅部分（auto-refresh 狀態）。

**P2（一般功能）**
- 重複出通單號警告路徑。
- RecordEditDialog 公司別變更確認路徑。
- 備份檔名撞名序號（`.2/.3`）。

**P3（edge／低風險）**
- `report_stats`（紙本/電子）。
- `all_customers` 執行期用途（僅測試用，無 UI 呼叫者）。
- `delete_record`（硬刪除）— 有測試但 UI 未使用（死路徑風險）。
- startup 端到端（`main.run`）smoke。

## 7. R1/R2/R3 Protection Coverage

| 防護 | 實作 | 測試 | 錯誤路徑 | 狀態 |
|---|---|---|---|---|
| **R1 列身分** | `resolve_row_for` + `expected_doc`（excel_service.py:555‑587、611‑631） | `test_row_identity_guard.py`（同列、插列後重定位、找不到中止、多筆中止、改單號各情境、空單號）；`test_phase2b` 編輯 | 正常＋失敗＋例外皆覆蓋（真實 Excel、讀回驗證、檔案不變） | COVERED |
| **R2 備份前綴清理** | `_backup_name_pattern`（backup_service.py:115‑128）、`_prune_old_backups` | `test_prune_backups_prefix_collision`、`test_prune_never_removes_source_by_prefix`、`test_prune_orders_by_filename_not_mtime`（真實檔） | 正常＋對抗（兄弟前綴、mtime 陷阱）皆覆蓋 | COVERED |
| **R3 外部 mtime 防護** | `ensure_source_unchanged`（excel_service.py:119‑141） | `test_write_mtime_guard`、`test_add_record_blocked_when_file_changed`、`test_soft_delete_blocked_when_file_changed`、`test_write_allowed_after_reload`、`test_phase2b` 編輯阻擋 | 正常＋失敗＋reload 復原皆覆蓋（真實 Excel、`utime`） | COVERED |

三者皆有真實資料回歸測試；未修改任何防護邏輯。

## 8. Test Quality Assessment

**STRONG**（真實資料＋結果斷言）：`test_row_identity_guard.py`、`test_settings_and_backup_p1.py`（備份）、`quantity_k_display_check.py`、`quantity_box_check.py`、`settings_auto_columns_e2e.py`、`live_quantity_column_check.py`、`live_auto_column_check.py`、`live_add_roundtrip.py`、`date_year_e2e_check.py`、`shipment_box_stats_check.py`、`auto_refresh_columns_check.py`、`test_phase2b_efficiency.py`（編輯單次載入＋R3）。

**ADEQUATE**：`test_excel_service_integration.py`、`test_company_detector.py`、`test_logger_p1.py`、`ui_p0/p1/p2_check.py`、`login_time_check.py`、`home_date_filter_check.py`、`date_year_guard/sync_check.py`、`day_rollover_e2e_check.py`、`version_check.py`、`paste_entry_check.py`、`entry_number_input_check.py`、`widgets_number_box_check.py`、`_layout_shot_check.py`、`test_phase1_regressions.py`。

**WEAK**（只驗呼叫/接線，未驗結果）：
- `test_refresh_all_pages_logs_and_continues` — 僅斷言 `log.error` 被呼叫（mock），未驗證落檔。
- `test_records_refresh_data_uses_cache_without_reading` — sentinel 確保不呼叫 `make_service`；未驗 UI 內容。
- `test_refresh_all_pages_calls_refresh_data_only` — 只驗 mock 呼叫次數。
- `test_settings_load_sheets_closes_service` — 只計 `close()` 次數，未驗 OS handle 真正釋放。
- `test_reload_closes_service_on_exception` / `_on_success` — 假 service 旗標，非真實 workbook。
- `_verify_build_contains.py` / `_verify_runtime_date_guard.py` — bytecode token 搜尋，非行為（刻意之建置檢查）。

## 9. Test / Code Mismatch

- **無失效匯入/移除 API**：`pytest` 全數收集並通過 → 無測試指向已移除函式。
- **僅 mock 覆蓋**：上述 WEAK 清單（接線非行為），雖符合其狹義目的，但不能取代 P0/P1 缺口。
- **fixture 與正式 schema 差異**：真實檔缺 `created_at`（及部分選填欄）。測試同時涵蓋兩種 schema（舊格式由 `auto_refresh_columns_check`、`test_phase1`；完整格式由其他），差異已被處理；但多數 fixture 含全部欄位，真實「無登錄時間」路徑僅由 `login_time_check`/`auto_refresh_columns_check` 覆蓋。
- **重複**：跨日 3 份（`main_window_day_guard`、`day_rollover_e2e`、`auto_refresh_columns`）；日期年份 3 份（`_guard`、`_sync`、`_e2e`）。屬刻意 Regression，穩定但重複。
- **未使用路徑**：`delete_record`（硬刪除）有測試但無 UI 呼叫（UI 用軟刪除）——測試有效，功能實質未用。
- **有副作用腳本**：`live_final_state_check.py` 會寫 `tests/_state.json`（gitignored）。本次未執行；該檔先前已存在（mtime 早於本工作階段）。

## 10. Existing Test Execution Results

| 測試 | 結果 |
|---|---|
| `python -m pytest -q` | **63 passed，0 failed，0 skipped，0 errors**（9.96 秒） |
| 檢查批次 A（14 支） | **全 exit 0**（quantity_k、quantity_box、login_time 21/21、settings_auto_columns、auto_refresh_columns、main_window_day_guard、date_year_guard 17/17、date_year_sync 20/20、date_year_e2e、home_date_filter、shipment_box_stats、version、paste_entry、_layout_shot） |
| 檢查批次 B — UI（7 支） | **全 exit 0**（ui_p0 52、ui_p1 58、ui_p2 52、widgets_number_box、day_rollover_e2e、entry_number_input 16/16、gui_smoke） |
| 檢查批次 C — live 真實檔（3 支） | **全 exit 0**（live_quantity_column、live_auto_column、live_add_roundtrip；皆回報「正式檔未被修改」） |
| 建置驗證（2 支） | **_verify_build_contains、_verify_runtime_date_guard exit 0** |
| 未執行 | `live_final_state_check.py`（會寫 `tests/_state.json`；為避免專案副作用而略過） |

編碼：最終執行以 `PYTHONUTF8=1` 進行，無編碼失敗；未設定時 emoji 腳本會 cp950 `UnicodeEncodeError`（僅顯示層，非邏輯）。

## 11. Recommended Tests

僅列建議，**未實作**。

| Priority | Feature | 現況 | 風險 | 建議測試 | 原因 |
|---|---|---|---|---|---|
| P0 | Excel 被鎖定 | NOT COVERED | 寫入被擋時處理不當 | 整合：開檔占用，斷言 add/update/soft_delete 丟 `ExcelLockedError` 且未寫入 | 貼近資料損失；核心寫入防護 |
| P0 | 損毀 workbook 載入 | NOT COVERED | 崩潰／半寫 | 整合：寫入壞 .xlsx，斷言 reload/存檔路徑回錯誤、檔案不變 | 防資料損毀 |
| P1 | 驗證必填欄位 | PARTIAL | 存進非法資料 | 單元：缺客戶/日期/出貨別＋非法 shipment_type/report_type → 錯誤 | 資料品質 |
| P1 | 工作表不存在／切換 | NOT COVERED | 讀寫錯工作表 | 整合：sheet 不在 workbook → fallback 第一個；apply_settings 切換 | 資料位置 |
| P1 | choose_excel .xlsm | NOT COVERED | 無聲遺失巨集 | UI/單元：選 .xlsm 顯示警告、不接受 | 防資料遺失 |
| P1 | RecordsPage 篩選/搜尋/編輯/刪除流程 | PARTIAL | UI regression | UI：設篩選/搜尋斷言列數；經頁面編輯/刪除 | 使用者核心 |
| P2 | 重複單號警告 | NOT COVERED | 無聲重複 | 單元：`validate_for_save` 帶既有單號 → 有 warning | 完整性 |
| P2 | 編輯對話框公司別變更確認 | PARTIAL | 寫錯公司 | UI：改前綴 → 確認流程 | §16 規則 |
| P2 | 備份撞名序號 | NOT COVERED | 備份被覆寫 | 單元：同時間戳 create_backup 兩次 → 檔名相異 | 備份完整性 |
| P3 | report_stats | NOT COVERED | 統計錯 | 單元：紙本/電子/紙本＋電子計數 | 統計正確 |
| P3 | startup run() smoke | PARTIAL | 啟動 regression | 無頭 smoke `main.run` 初始化路徑 | 生命週期 |

## 12. Final Assessment

**A. 核心功能是否已有足夠 regression coverage？** 就 **資料安全**（R1/R2/R3、備份輪替/前綴、Excel 往返回寫、數量/箱數、日期年份防呆、跨日）而言 **強**；就 **寫入防護錯誤路徑**（鎖定/損毀檔）與 **驗證錯誤分支** 而言 **不足**。

**B. 是否存在 P0/P1 未覆蓋功能？** **是。** P0：Excel 被鎖定路徑；損毀/格式錯誤 workbook 載入。P1：`validate_for_save` 必填錯誤；工作表不存在/切換；`.xlsm` 拒絕；RecordsPage 頁面層篩選/搜尋/編輯刪除。

**C. 哪些功能只有 PARTIAL？** startup `run()`；工作表選取/名稱；Excel 缺檔；驗證必填欄位；RecordsPage 篩選/搜尋；SettingsPage 工作表切換/套用；RecordEditDialog 公司別變更確認。

**D. 哪些測試品質不足？** 呼叫/mock-only 的 WEAK 清單（`test_refresh_all_pages_logs_and_continues`、`test_records_refresh_data_uses_cache_without_reading`、`test_refresh_all_pages_calls_refresh_data_only`、`test_settings_load_sheets_closes_service`、`test_reload_closes_service_on_*`）——驗接線非結果。

**E. 下一步應：** **ADD TESTS**。未發現 bug、交付物可建置可執行，故非 FIX BUG；P0 缺口（鎖定/損毀 workbook）使「無條件 RELEASE CANDIDATE」不成立，故非 RELEASE CANDIDATE；由於存在具體且有證據的缺口，HOLD 亦不適切。優先處理兩個 P0，其次 P1 驗證/工作表缺口。

---

未修改或新增任何程式檔；所有診斷於 offscreen 執行並已清除。Phase 3A 完成，就此停止。
