# OQCTOOL_PROJECT_OPTIMIZATION_REPORT（第二輪：修改後複查）

- 分析對象：`D:\Visual Studio Code\PROJECT\OQCTOOL`（git `c87426b`，working tree clean）
- 分析日期：2026-10-08
- 模式：READ-ONLY（未修改專案；重現測試在系統暫存目錄進行，未碰正式 Excel / config）
- 範圍：以第一輪報告為基準，**只深入分析 5 個 commit 的變更**與其影響範圍，未變更且第一輪已判定無問題的檔案不重讀。

---

## 0. 變更驗證（Claim vs Evidence）

| 宣稱 | 驗證方式 | 結果 |
|---|---|---|
| 5 個 commit、working tree clean | `git log` / `git status` | ✅ 屬實 |
| 33 tests pass | `pytest tests -q`（停用 cache） | ✅ 33 passed / 6.1 s |
| pyflakes clean | `pyflakes src main.py tools` | ⚠️ 大致屬實：剩 3 類警告皆無害（`safe_date_edit.py:52` 字串型別註記、`main.py:21` 刻意保留的 side-effect import、`widgets/__init__.py` re-export） |
| P0-1 列號防護 | 審閱 diff + 暫存重現 | ⚠️ 防護有效，但**引入回歸 R1** |
| P0-2 拒絕 .xlsm | 審閱 diff | ✅ 對話框與建議清單都已排除 |
| P1-1 settings 原子寫入、未變更不寫檔 | 審閱 diff + 測試 | ✅ 正確（tmp → fsync → `os.replace`） |
| P1-2 `keep_backups` 生效 | 審閱 diff + 暫存重現 | ❌ **引入回歸 R2（會刪錯檔）** |
| P1-3 logger 共用 handler + 按日輪替 | 審閱 diff + 暫存重現 | ⚠️ 共用 handler 正確；輪替後檔名有誤導（R4） |
| P2-1 新增流程單次載入 | 審閱 diff | ⚠️ 省下 1 次載入，但**拉長覆蓋外部變更的時間窗（R3）** |
| P2-2/3 單一 build、整理目錄 | `ls` / git stat | ✅ build.bat 與 spec 已刪；hotspot 等工具移到 `tools/archive/`（仍在 repo） |

---

## 1. Executive Summary

- 第一輪的 5 項 Critical 中，**C2（xlsm）、C4（settings）、C5（git）已妥善解決**；C1（列號）與 C3（備份）**已處理，但修正本身各引入一個 HIGH 等級回歸**，都已在暫存環境實際重現：
  - **R1**：編輯紀錄時**只要修改「出通單號」就一定被擋下**，使用者無法修正單號打錯。
  - **R2**：備份清理用「檔名前綴」比對，同資料夾若有 `OQC紀錄表.xlsx` 與 `OQC紀錄表_2025.xlsx` 這類共用前綴的檔案，**會刪掉另一份檔案的備份，甚至刪掉剛建立的備份**。
- 兩者修法都很小（各約 5–15 行），且現有測試都沒涵蓋這兩種情境，所以 33 tests 全綠也沒抓到。
- 其餘變更品質良好，專案結構明顯更乾淨。**修完 R1、R2 後即可停止最佳化。**

---

## 2. Overall Assessment

| 面向 | 第一輪 | 第二輪 | 說明 |
|---|---|---|---|
| Architecture | PASS | PASS | 無變化 |
| Code Quality | PASS | PASS | dead code 已清 |
| Performance | WARNING | PASS | 新增流程少 1 次載入；自動刷新不再寫檔；log 降噪 |
| Reliability | WARNING | **WARNING** | 舊問題大多解決，但新增 R1/R2/R3 |
| Security | PASS | PASS | 無變化 |
| Dependencies | PASS | PASS | 無新增 |
| Build | WARNING | PASS | 單一流程 make_portable，含驗證步驟 |
| Testing | WARNING | WARNING | 新增 25 個有價值的 pytest；缺 R1/R2 情境 |
| Maintainability | WARNING | PASS | 已導入 git、目錄整理完成 |

---

## 3. Critical Findings

| ID | Severity | Location | Problem | Impact | Recommendation |
|---|---|---|---|---|---|
| R1 | **HIGH**（回歸，已重現） | `excel_service.update_record` → `resolve_row_for(excel_row, record.document_number)`；`record_edit_dialog.py:204,273` | 驗證身分時用的是**修改後的新單號**。只要使用者在編輯對話框改了出通單號，原列的單號（舊值）一定不符，再用新單號全表搜尋也找不到，結果丟出 `RecordRowMismatchError`。重現：`AAA-001` 改為 `AAA-002` → 「在 Excel 中找不到出通單號『AAA-002』」。 | 無法修正打錯的單號（常見操作），且錯誤訊息誤導成「資料已被他人刪除」 | `update_record` 增加 `expected_doc` 參數，由 dialog 傳入 `self.original_doc`（舊單號）做身分驗證；寫入時仍用新單號。並新增測試 `test_update_changes_document_number`。 |
| R2 | **HIGH**（回歸，已重現） | `backup_service._prune_old_backups`：`ename.startswith(stem)` + `os.path.getmtime` | (a) 前綴比對：`OQC.xlsx` 的清理會把 `OQC_old_*.xlsx` 也算成自己的備份。(b) `shutil.copy2` 會**保留來源檔的 mtime**，所以排序依據是「來源檔最後修改時間」而不是備份時間；遇到 (a) 時，**剛建立的備份可能比別人的舊而被刪掉**。重現：`keep=1` 清理後，`OQC.xlsx` 的備份 0 份，只剩 `OQC_old` 的 1 份。這段程式原本因 keep=0 從未執行，這次 P1-2 才把它啟動。 | 同資料夾有共用前綴的 Excel 時，備份被誤刪、無法回溯 | 改用精確樣式比對（regex `^{re.escape(stem)}_\d{8}_\d{6}_\d{3}(_\d+)?{ext}$`），依**檔名內的時間戳**排序，並明確排除本次 `target`。新增前綴碰撞測試。 |
| R3 | MEDIUM | `entry_page.py:388-418`（P2-1） | 為了省 1 次載入，workbook 在「重複單號警告」對話框期間一直保持載入。使用者停在對話框時，若他人／Excel 存了檔，按下「是」後會用**舊的記憶體內容整檔覆寫**，蓋掉那段期間的外部變更（`ensure_writable` 只檢查鎖定，不檢查內容是否改變）。沒有重複單號時時間窗只有毫秒級。 | 共用檔案情境下可能遺失他人剛存的資料（有備份可救） | 最小修法：只在顯示過重複警告後才重新 `load()`；或在 `load()` 時記錄 `os.path.getmtime`，`_store()` 前比對，不同就中止並要求重試（一併保護所有寫入路徑）。 |
| R4 | LOW | `utils/logger.py:_build_handler` | `TimedRotatingFileHandler` 的檔名在啟動時固定為 `app_{啟動日}.log`。程式過夜時，跨日後的新紀錄仍寫進「啟動日」檔名，舊內容被改名為 `app_YYYYMMDD.log.YYYY-MM-DD`（重現結果相同）。原本「跨日不換檔」的問題實際上變成「換檔但檔名對不上日期」。 | 只影響查 log 時的對應，不影響資料 | 固定檔名 `app.log` 讓 handler 自動加日期後綴，或自訂 `namer`。可延後處理。 |

---

## 4. Optimization Opportunities

### HIGH VALUE（值得立即處理）
1. R1：修正編輯單號被擋（約 5 行 + 1 個測試）。
2. R2：修正備份清理比對與排序（約 15 行 + 1 個測試）。

### MEDIUM VALUE（有時間再處理）
3. R3：寫入前做 mtime 比對（約 10 行，同時強化新增/修改/刪除/補欄全部寫入路徑）。
4. 重新評估 `keep_backups=30`：每次寫入都備份一份，若一天登打 50 筆，30 份約只能回溯**半天**。建議改為依天數保留（例如 30 天）或把預設值提高到 300–500。
5. `_rows_with_document` 沒有排除已軟刪除（`DEL:`）的列：同單號刪除後重新登打時，若列號又剛好位移，會誤判為「多筆重複」而中止。影響小，與 R1 一起修即可。

### LOW VALUE（不建議浪費開發時間）
- R4 log 檔名、`record_edit_dialog` 仍載入 2 次、`home_page._read_all` 與 `AppContext.reload` 重疊、`home_page.py` 拆分、exe 瘦身（目前 66.9 MB）。

---

## 5. Remove / Simplify Candidates

| 項目 | 目前狀態 → 建議 | 預期收益 | Risk |
|---|---|---|---|
| `tools/archive/`（hotspot 工具與分析包腳本，約 2,000 行） | 已移到 archive 但仍在 repo → 確定不用就從 repo 移除（git 歷史仍可找回） | 範圍更乾淨 | 無 |
| `docs/OQC_PROJECT_EVALUATION.md`（196 KB）+ 報告 `.docx` | 已移到 docs → 可保留；`.docx` 是 Markdown 的衍生檔，可不納入版控 | repo 體積 | 無 |
| `ExcelService.delete_record`（硬清空） | 仍保留且 UI 不使用 → 標註「僅測試用」或改為測試內部 helper | 防誤用 | 低 |

第一輪列出的 dead code 已全部清除，不再重複列出。

---

## 6. Performance Optimization

- 第一輪的效能項目已處理到合理程度：新增流程 3 次 → 2 次完整載入（實測每次省約 1.3 s @3000 列）；自動刷新不再寫 settings；欄位對應 log 改為 DEBUG。
- **不建議再做效能最佳化**。唯一需注意的是：P2-1 的省時是用 R3 的時間窗換來的，修 R3 時請以資料安全優先。

---

## 7. Architecture Optimization

- 新增的 `RecordRowMismatchError` + `resolve_row_for` 設計合理，位置正確（service 層），UI 只負責提示與重載。
- `backup_service.settings_keep_backups()` 在 service 層延遲 import `SettingsManager`，且每次備份都讀一次 settings.json。可接受，但更乾淨的做法是由 `AppContext` 把 `keep` 傳入 `ExcelService` → `BackupService`。**不必為此重構。**
- 無過度設計、無新增耦合問題。

---

## 8. Security Review

**Security Review = PASS**（本輪變更未引入外部輸入、指令執行或機密資訊）

---

## 9. Testing Review

- **改善**：新增 25 個 pytest（row guard 8、settings/backup 13、logger 4），全部使用 `tmp_path`，品質良好。
- **缺口**（正是 R1/R2 漏掉的原因）：
  1. 編輯時修改出通單號（R1）。
  2. 同一備份資料夾有共用前綴的 Excel（R2）。
  3. 備份檔 mtime 不等於備份時間（R2b）。
  4. 載入後、存檔前檔案被外部修改（R3）。
- 第一輪提到的「部分 `*_check.py` 讀取正式 `config/settings.json`」本輪未再深入；若已改為暫存設定則可結案。

---

## 10. Recommended Action Plan

### P0（立即處理）
1. **R1**：`update_record` 用舊單號驗證身分（含測試）。
2. **R2**：備份清理改為精確檔名比對 + 檔名時間戳排序 + 排除本次 target（含測試）。

### P1（高優先）
3. **R3**：寫入前 mtime 比對（或至少在重複警告後重新載入）。
4. 重新評估 `keep_backups` 預設值或改為依天數保留。

### P2（中優先）
5. `_rows_with_document` 排除軟刪除列。
6. 從 repo 移除 `tools/archive/`。

### P3（可以不做）
- R4 log 檔名、`record_edit_dialog` 雙重載入、`home_page` 拆分、exe 瘦身。

---

## 「這個專案現在到底還值不值得繼續最佳化？」

### **RECOMMENDED（僅限 P0 兩項回歸修正，完成後 → STOP）**

理由：
- 本輪修改整體品質好，架構、建置、維護性都已到位，效能與結構面 **Further optimization has diminishing returns.**
- 但 R1、R2 是**這次修改新引入、已實際重現的 HIGH 回歸**：一個讓「修正單號」這個日常操作失效，一個會誤刪備份——而備份正是其他所有防護的最後一道保險。兩者修正成本合計約 1–2 小時。
- 修完 R1、R2（建議順手處理 R3）並補上對應測試後，建議**停止最佳化**，之後只依功能需求修改。
