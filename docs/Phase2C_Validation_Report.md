# OQCTOOL Phase 2C 驗證報告

本階段為 **唯讀驗證與程式碼審查**（READ-ONLY REVIEW）。
除本報告檔外，未修改任何 `src/`、`tests/`、`AGENTS.md`；未新增／刪除其他檔案；
未 commit／push／打包。一次性診斷腳本置於系統暫存位置，使用後已刪除。

## 1. 環境

- Python 3.12.10、PySide6 6.11.2、openpyxl 3.1.5、Windows（win32）、Qt 平台：offscreen。
- 實際設定位於 `config\settings.json` → `excel_file = D:\eddie-wu\Downloads\待續\新增 Microsoft Excel 工作表.xlsx`，`sheet_name = NEW`。
- 方法：靜態呼叫點追蹤 + `grep` + 既有 `pytest`／`*_check.py` + 一次性暫存檢查腳本（用完刪除）。

## 2. RecordsPage 呼叫點稽核

`RecordsPage.refresh_data()` 現在只渲染 `context.current_records`（records_page.py:155‑166）。

| 呼叫者 | 呼叫 refresh_data 前是否先 reload | 風險 |
|---|---|---|
| `MainWindow.refresh_all_pages` ← `main.py` 啟動（`:38` reload → `:41` refresh） | 是 | 無 |
| `MainWindow.refresh_all_pages` ← `check_day_rollover`（main_window.py:171 reload → 172） | 是 | 無 |
| `MainWindow.refresh_all_pages` ← `set_dark`（main_window.py:272） | **否** | 無 — 僅切換主題，Excel 資料未變，`current_records` 仍為最後已知正確值 |
| `MainWindow.refresh_all_pages` ← `SettingsPage.reload_all`（`:490`，於 `context.reload()` `:489` 之後） | 是 | 無 |
| `RecordsPage.edit_selected`（records_page.py:271，對話框 accept 後） | 是 — `_validate_and_accept` 於 `accept()` 前呼叫 `context.reload()`（record_edit_dialog.py:304） | 無 |
| `RecordsPage.delete_selected` mismatch 分支（`:300`，reload 於 `:299`） | 是 | 無 |
| `RecordsPage.delete_selected` 成功路徑（`:307`，reload 於 `:306`） | 是 | 無 |
| F5「重新讀取」按鈕 | 不適用 — 連到 `reload_data`（records_page.py:147‑148），非 `refresh_data` | 無 |
| 訊號（signal） | 無 — 只有 `apply_filter` 被連接（`search_edit`、`company_filter`）；沒有任何訊號連到 `refresh_data` | 不適用 |

**結論：** 沒有任何路徑會在資料未更新時呼叫 `refresh_data()`。唯一未先 reload 的路徑（`set_dark`）不依賴最新的 Excel 資料。**未發現 `current_records` 過期風險。**

## 3. 編輯流程生命週期稽核

`RecordEditDialog._validate_and_accept()`（record_edit_dialog.py:222‑306）— 於 `:243` 建立單一 `svc`，並在 `:299‑303` 的 `finally` 關閉。

1. 重複單號檢查所用的 workbook 是否即最後儲存的 workbook — **是。** `others` 於 `:250` 由同一個 `svc` 讀出，稍後 `update_record`（`:281`）也用它儲存。
2. R3 mtime 基準是否正確建立 — **正確。** `svc.load()`（`:249`）會設定 `loaded_mtime`（excel_service.py:160‑163）。
3. 儲存前是否仍執行 `ensure_source_unchanged()` — **是。** `update_record → _prepare_write → ensure_writable → ensure_source_unchanged`（excel_service.py:143‑147、611‑628、119‑141）。
4. 重複檢查失敗是否一定 close — **是**（`:252` return → finally）。
5. 驗證例外是否一定 close — **是**（`vs.validate_for_save` 拋例外會落到 `:295` return → finally）。
6. `ExcelSourceChangedError` 是否一定 close — **是**（`:290` → finally）。
7. 儲存例外是否一定 close — **是**（`:283/:286/:295` → finally）。
8. 是否存在第二個 `ExcelService`／第二次 `load_workbook` — **無。** 對話框內僅一次；另一處為 `:304` 的 `context.reload()`（儲存後刷新快取，屬預期行為）。
9. 是否可能在 close 後仍使用 workbook — **無。** `update_record` 於 `finally` 前完成；`context.reload()` 使用新的 service。
10. 是否可能存到非重複檢查所用的 workbook — **不可能。** 全程單一 `svc`／workbook。

**結論：** 生命週期穩健，R3 保留並已被測試（`test_phase2b_efficiency.py::test_edit_r3_blocks_write_when_file_changes`）。

## 4. SettingsPage inspection 稽核

- `refresh_data()`（settings_page.py:171）→ `_apply_inspection()`（`:216`）→ `_inspect_excel()`（`:183`）：**恰好一次** `ExcelService`（一次 `load_workbook`）。
- `_inspect_excel()` 於 `finally` 關閉（`:209‑214`）→ **成功與例外皆保證 close**（例外時回 `None` 並記錄 `_inspect_error`）。
- inspection 後無偷偷重新載入：`_apply_inspection` 僅更新 widget。
- `load_sheets()`（獨立使用，`:302`）現在於 `finally` 關閉（`:321‑327`）→ **無洩漏**（Phase 2B 已修）。
- **殘留（既有、非 Phase 2B、且不在 `refresh_data` 路徑上）：** 獨立的 `refresh_column_status()`（`:357`）與 `refresh_stamp_status()`（`:382`）把 `svc.close()` 放在 `try` 內、讀取之後；若讀取中途丟例外則不會 close。屬按鈕專用路徑的輕微資源缺口，不影響正確性。
- 狀態文字一致性：`_apply_inspection` 重現原本「✓ 已有…」／「尚未有…」／「沒有登錄時間」等訊息（`:243‑261`）；唯一差異是刷新路徑在讀取失敗時不再彈出模態視窗，改以文字呈現。

## 5. 目前 Excel I/O 呼叫對照表

| 檔案 | 函式 | load_workbook | read_all | 原因 |
|---|---|---:|---:|---|
| `services/excel_service.py` | `load()` | 1（唯一實際呼叫，`:161`） | 0 | 開啟 workbook 的唯一來源 |
| `services/excel_service.py` | `read_all()` | 0 | — | 掃描記憶體中的 ws |
| `services/excel_service.py` | `all_document_numbers()` | 0 | 1（`:314`） | 單號重複檢查（新增路徑） |
| `services/excel_service.py` | `all_customers()`、`find_by_document()` | 0 | 各 1（`:318`、`:325`） | **src 內無呼叫者**（僅測試用）— 不在執行路徑上 |
| `ui/app_context.py` | `reload()` | 1 | 1 | 快取刷新（啟動／自動刷新／寫入後）— 必要 |
| `ui/records_page.py` | `reload_data()` | 1 | 1 | F5 手動重讀 — 必要 |
| `ui/home_page.py` | `_read_all()`（`:701`） | 1 | 1 | 手動刷新按鈕（refresh_today／refresh_latest）— 必要 |
| `ui/record_edit_dialog.py` | `_validate_and_accept()` | 1 | 1 | 編輯：重複檢查＋寫入（單一 svc）— 必要 |
| `ui/entry_page.py` | `save_record()` | 1 | 1（`all_document_numbers`） | 新增：重複檢查＋寫入 — 必要 |
| `ui/records_page.py` | `delete_selected()` | 1 | 0 | 寫入（軟刪除）— 必要 |
| `ui/settings_page.py` | `_inspect_excel()` | 1 | 0 | 工作表名稱＋欄位狀態（單次 inspection）— 必要 |
| `ui/settings_page.py` | `refresh_column_status()`／`refresh_stamp_status()`／`load_sheets()` | 各 1 | 0 | 按鈕專用的單一中繼資料讀取 — 必要 |
| `ui/settings_page.py` | `ensure_optional_columns_in_file`／`ensure_created_at_column_in_file` | 各 1 | 0 | 補欄寫入流程 — 必要 |

正常啟動／刷新路徑上，沒有任何呼叫點觸發**多餘**的 `load_workbook`。

## 6. 回歸測試結果

| 測試 | 結果 |
|---|---|
| `python -m pytest -q` | **PASS — 63 passed** |
| `quantity_k_display_check.py` | **PASS** |
| `login_time_check.py` | **PASS**（21/21） |
| `settings_auto_columns_e2e.py` | **PASS** |
| `main_window_day_guard_check.py` | **PASS** |
| `gui_smoke_check.py` | **PASS** |
| `ui_p2_check.py` | **PASS**（52 項；以 `PYTHONUTF8=1` 執行；未設定時的 cp950 `UnicodeEncodeError` 為主控台編碼問題，非邏輯失敗） |

## 7. 真實 Excel 驗證

檔案：`D:\eddie-wu\Downloads\待續\新增 Microsoft Excel 工作表.xlsx`（唯讀；未修改）。

| 指標 | 數值 |
|---|---:|
| 檔案大小 | 68,473 bytes（約 67 KB） |
| 工作表數 | 5（`3月`、`4月`、`NEW`、`工作表`、`工作表1`） |
| `NEW` 的 max_row / max_col | 1,516 / 17 |
| 資料列數（`read_all`） | 1,508 |
| 欄數 | 17 |
| App `load_workbook`（`data_only=False`） | **304.7 ms** |
| App `read_all` | **79.4 ms** |
| `AppContext.reload()` 端到端 | **468.6 ms**（ok、1,508 筆、無錯誤） |
| 是否含 `created_at` 欄 | **否**（column_map 無 `created_at`） |

**Phase 2B 的啟動／刷新路徑已在真實資料上驗證：** `reload()` 回 `True`、`current_records` = 1,508，且改為快取的 `RecordsPage.refresh_data` 不會再第二次讀取。（註：真實檔缺少「登錄時間」欄，Phase 1 的 `ensure_save_columns()` 行為正確且必要。）

## 8. 已確認的殘留瓶頸

僅列有證據者：

- **P3（唯一確認的殘留重複 I/O）：** `EntryPage.save_record` 呼叫 `all_document_numbers()` → 在已載入的 workbook 上多一次 `read_all()`（真實檔約 79 ms）。僅多一次記憶體內掃描，並非 `load_workbook`。
- **P3（資源，既有、非 Phase 2B）：** `SettingsPage.refresh_column_status()/refresh_stamp_status()` 若讀取中途丟例外，不保證 `close()`（僅按鈕路徑）。
- 啟動／刷新／編輯／刪除路徑上，已無其他多餘的 `load_workbook`。寫入後的 `context.reload()`（1 次 load + 1 次 read，真實檔約 0.38 秒）為刷新快取所必需。

未列任何推測性項目。

## 9. Phase 3 決策

**NOT NEEDED（不需要）**

理由（有證據）：
- 真實檔成本不高且已降低：`load_workbook` ≈ 305 ms；啟動現為 **2** 次載入（資料 reload + settings inspection），先前為 5 次；刷新為 1 次。
- 沒有 benchmark 顯示使用者可感知的延遲問題可由進一步修改解決；唯一殘留是單次記憶體內 `read_all`（約 79 ms，P3）。
- `read_only=True`、`iter_rows()`、背景／QThread I/O 在此**均無實測證據**顯示需要；貿然導入屬推測性，且會危及 R1/R2/R3 與 threading 限制。

## 10. 建議下一步

**HOLD Phase 3 — 停止最佳化。** Phase 2B 安全、完整，且已達到合理效能。若無具體 benchmark 顯示真實使用者需求，不要引入 `read_only`／`iter_rows`／QThread／背景 I/O。可選的低價值清理（例如 `all_document_numbers` 多一次的 `read_all`，以及兩個獨立狀態讀取方法的例外 close）可無限期延後，現階段不值得變動。

---

Phase 2C 完成，就此停止。
