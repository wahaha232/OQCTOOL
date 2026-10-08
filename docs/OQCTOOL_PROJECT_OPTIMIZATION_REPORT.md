# OQCTOOL_PROJECT_OPTIMIZATION_REPORT

- 分析對象：`D:\Visual Studio Code\PROJECT\OQCTOOL`
- 分析日期：2026-10-07
- 模式：READ-ONLY（未修改專案任何檔案；本報告寫在專案目錄外）
- 技術棧：Python 3.12 + PySide6 + openpyxl，PyInstaller 單檔 exe，資料來源 = 單一 Excel 檔

---

## 0. PROJECT INVENTORY（摘要）

| 類別 | 數量 | 用途 | 核心? | 性質 |
|---|---|---|---|---|
| `src/**/*.py` | 25（約 5,000 行） | 主程式：ui / services / utils / models | 是 | 核心 |
| `main.py` | 1 | Entry point | 是 | 核心 |
| `tests/*.py` | 31（約 4,000 行） | 2 支 pytest（8 cases）+ 28 支獨立 `*_check.py` 腳本 | 否 | 測試 |
| `tools/*.py` | 5 | make_portable / bump_version（有用）、`_build/_scan/_verify_analysis_package`（一次性） | 否 | 部分 Legacy |
| `tools/fix_hotspot.ps1/.bat`、`convert_report_to_word.ps1`、`README_hotspot.md` | 4（約 1,750 行） | Win11 手機熱點連線診斷 — **與 OQC 無關** | 否 | 無關 / 應移出 |
| `*.bat` | 3 | build / make_portable / bump_version | 否 | Build |
| `.spec` | 1 | PyInstaller spec（被 .gitignore 忽略、build.bat 也沒用到） | 否 | Generated |
| `README.md` / `OQC_PROJECT_EVALUATION.md` | 2（後者 196 KB / 2,229 行） | 說明文件 / 前次盤點報告 | 否 | 文件 |
| `config/settings.json` | 1（+ dist 內 2 份） | 使用者偏好與 Excel 路徑 | 設定 | Runtime |
| `__pycache__/*.pyc`、`.pytest_cache` | 72+ | 快取 | 否 | Generated |
| `build/`、`dist/`（2 份 70 MB exe） | — | PyInstaller 輸出 | 否 | Generated |
| `logs/` | 8 個 log（最大 707 KB/日）+ hotspot 報告 | Runtime log | 否 | Runtime / 混入無關檔 |
| `%PORTABLE%/` | 空資料夾 | 舊版 make_portable.bat 環境變數展開失敗的殘留 | 否 | Temporary |
| 版本控制 | **無**（不是 git repo） | — | — | **風險** |

---

## 1. Executive Summary

- 整體狀態：**功能完整、結構清楚的小型單機工具**。分層（ui / services / utils / models）合理，無循環依賴，相依套件只有 PySide6 + openpyxl，已具備寫入前備份、軟刪除、鎖檔偵測、跨日處理與版本號機制。
- 重大問題：**有 1 項 HIGH 等級的資料正確性風險**（以快取列號直接寫入，未驗證該列是否仍為同一筆），以及 `.xlsm` 存檔會丟失巨集。兩者皆有備份兜底，不至於造成不可回復的遺失，但會造成「靜默寫錯列」。
- 效能：對一般規模（數千列）的 Excel 足夠；主要浪費在**每次儲存重複完整載入 Excel 3 次**、自動刷新每次都重寫 settings.json 與寫 INFO log，全部在 UI 執行緒。屬「中度、檔案變大才會有感」。
- 維護性：**沒有 git**、測試大多是無法一鍵執行的獨立腳本、多支測試直接讀取正式 `config/settings.json`。
- 是否建議重構：**不建議大規模重構**。建議做少量、針對性的修正（P0/P1 共約 1–2 人日）。

---

## 2. Overall Assessment

| 面向 | 評級 | 說明 |
|---|---|---|
| Architecture | PASS | 分層清楚、無循環依賴；`home_page.py`（916 行）偏大但可接受 |
| Code Quality | PASS | 有少量 dead code，註解充足 |
| Performance | WARNING | 重複載入 Excel、UI 執行緒阻塞（檔案大時才明顯） |
| Reliability | WARNING | 快取列號寫入、settings.json 非原子寫入、logger 不跟隨跨日 |
| Security | PASS | 無實質風險（見 §8） |
| Dependencies | PASS | 僅 2 個 runtime 依賴，皆有使用 |
| Build | WARNING | build.bat 與 spec / make_portable 三套流程並存；exe 70 MB 未瘦身 |
| Testing | WARNING | 僅 8 個 pytest case；28 支腳本無統一 runner，部分依賴正式設定檔 |
| Maintainability | WARNING | **無版本控制**；專案內混入無關工具與大型報告檔 |

---

## 3. Critical Findings

| ID | Severity | Location | Problem | Impact | Recommendation |
|---|---|---|---|---|---|
| C1 | HIGH | `ui/records_page.py:240-242`、`ui/record_edit_dialog.py:269-273` → `excel_service.soft_delete_record / update_record` | 刪除/修改用的是**畫面快取記錄的 `excel_row`**；寫入前雖重新 `load()`，但沒驗證該列的出通單號是否仍相同。若 Excel 在讀取後被他人/手動插列、排序、刪列，會**標記或覆蓋到另一筆資料**。 | 靜默寫錯列（有備份可回溯，但使用者不會察覺） | 寫入前比對 `ws.cell(excel_row, doc_col).value` 與 `rec.document_number`；不符則依單號重新定位或中止並提示。約 15 行。 |
| C2 | HIGH（若有使用 .xlsm）| `excel_service.load()` + `settings_page.py:191` 允許 `*.xlsm` | `openpyxl.load_workbook` 未帶 `keep_vba=True`，存回 `.xlsm` 會**移除所有巨集**。 | 正式檔巨集遺失 | 若確定不支援 xlsm → 從檔案對話框與 `suggest_excel_path` 移除；若要支援 → `.xlsm` 時加 `keep_vba=True`。 |
| C3 | MEDIUM | `services/backup_service.py` + 所有寫入點寫死 `KEEP_BACKUPS_FOREVER` | 每次新增/修改/刪除都整檔複製且**永不清理**；`keep_backups=30` 設定存在但從未生效（死設定）。測試日一天產生 420 份備份。 | 磁碟長期成長（每日筆數 × 檔案大小） | 改為依天數/份數保留（例如保留 90 天或 500 份），並讓 `keep_backups` 真正生效；或移除該設定避免誤導。 |
| C4 | MEDIUM | `utils/settings_manager.py:56-59, 46-54`；`ui/app_context.py:49-50` | settings.json 直接覆寫（非原子）；讀取失敗時**靜默回到預設值**；且 `reload()` 每次都 `save()`（自動刷新每 30–60 秒寫一次）。 | 寫入中斷 → 設定損毀 → 下次啟動 Excel 路徑消失、使用者不知原因 | 寫到 `.tmp` 再 `os.replace`；`reload()` 只在 sheet_name 實際變更時才存檔；讀取失敗時記 log 並保留 `.bak`。 |
| C5 | MEDIUM | 專案根目錄 | **沒有 git 版本控制**，只靠檔名與報告記錄修改史。 | 無法 diff / 回溯 / 確認 exe 對應哪版原始碼 | `git init` + 現有 `.gitignore` 即可（注意 `.gitignore` 目前忽略 `*.spec`，若要保留 spec 需調整）。 |

---

## 4. Optimization Opportunities

### HIGH VALUE（值得立即處理）
1. **C1 寫入前驗證列身分**（資料正確性，成本極低）。
2. **C2 .xlsm 處理**（二選一，成本極低）。
3. **導入 git**（C5，10 分鐘）。

### MEDIUM VALUE（有時間再處理）
4. **C3 備份保留策略**。
5. **C4 settings 原子寫入 + 停止每次 reload 寫檔**。
6. **減少 Excel 重複載入**：新增一筆＝`load` 做重複檢查 → 再 `load` 寫入 → `ctx.reload()` 再 `load`，共 3 次完整解析（修改流程相同）。可合併為「一次 load → 檢查 → 寫入 → 由已載入的 workbook 直接 `read_all()` 更新 `current_records`」。
7. **Logger 跨日**：`logger.py` 在第一次呼叫時就決定 `app_YYYYMMDD.log` 檔名，程式過夜不關機（專案明確支援此情境）時隔天仍寫入前一天的檔。改用 `TimedRotatingFileHandler(when="midnight")`，並讓所有子 logger 共用同一個 handler（目前每個具名 logger 各開一個 FileHandler 指向同檔）。
8. **Log 降噪**：`excel_service._locate_columns` 每次 load 都寫 INFO「欄位對應」，佔 10/07 log 約 70%（2,669 / 3,740 行）。改為 DEBUG 或只在對應結果變更時記錄。

### LOW VALUE（不建議浪費開發時間）
- 把 openpyxl 讀取移到背景執行緒（QThread）——只有 Excel 達數萬列時才有感。
- 拆分 `home_page.py`（916 行）——目前可讀，拆分收益低。
- 三個跨日計時器（main_window / home_page / entry_page）合併為一個 signal ——功能正確，僅是重複。
- exe 瘦身（PyInstaller `excludes` 掉未用 Qt 模組，70 MB → 約 40–50 MB）——單機工具，收益有限。

---

## 5. Remove / Simplify Candidates

| 項目 | 目前狀態 → 建議 | 預期收益 | Risk |
|---|---|---|---|
| `tools/fix_hotspot.ps1`、`fix_hotspot.bat`、`convert_report_to_word.ps1`、`README_hotspot.md`、`logs/hotspot_report.*`、`logs/~$tspot_report.docx` | 與 OQC 無關的熱點診斷工具（約 1,750 行）→ 移到獨立專案 | 專案範圍清楚，減少誤判 | 無 |
| `tools/_build_analysis_package.py`、`_scan_for_analysis.py`、`_verify_analysis_package.py` | 一次性分析包工具 → 刪除或移到 `tools/archive/` | 減少維護面 | 低 |
| `%PORTABLE%/` 空資料夾 | 舊 bat bug 殘留 → 刪除 | 清潔 | 無 |
| `OQC_PROJECT_EVALUATION.md`（196 KB） | 舊盤點報告，與 README 大量重疊 → 移到 `docs/` 或封存 | 根目錄清爽 | 無 |
| `OQC紀錄表登打小幫手.spec` + `build.bat` | 與 `make_portable.bat → tools/make_portable.py` 三套 build 並存；`build.bat` 若 `.venv` 已存在**不會 activate**，改用全域 Python → 保留 make_portable 一套，刪除 build.bat 或改為呼叫 make_portable.py | 單一 build 流程、降低打包錯誤 | 低 |
| `ExcelService.read_recent / latest_record_date / earliest_record_date / date_range / records_in_date_window` | 全專案（含測試）無呼叫 → 刪除 | 約 40 行 | 無 |
| `ExcelService.delete_record`（硬清空） | UI 只用 soft delete，僅測試使用 → 保留給測試或刪除；建議至少標註「僅測試用」 | 防止未來誤用造成實際清空 | 低 |
| `all_customers`、`find_by_document` | 僅測試使用 → 可留 | — | — |
| `helpers.date_to_month_int`、`statistics_service.company_stats_for`、`company_detector.describe / is_known_prefix`、`OQCRecord.to_excel_tuple` | 無任何引用 → 刪除 | 少量 dead code | 無 |
| `read_all()` 第 212–213 行 `if ...: pass`、`_insert_column_before` 兩分支皆 `return col`、檔尾 `# __APPEND__` | 無作用程式碼 → 刪除 | 可讀性 | 無 |
| `app_state.APP_TITLE` vs `version.APP_NAME` | 兩處定義應用名稱（字串還不完全相同，一個有空格）→ 統一用 `version.APP_NAME` | 單一來源 | 無 |
| `settings.backup_dir` | 設定頁固定寫空字串，實際不可設定 → 移除或真正開放 | 去除死設定 | 低 |

---

## 6. Performance Optimization

| 問題 | Impact | 值得做? |
|---|---|---|
| 每次新增/修改 = 3 次完整 `load_workbook` + `read_all`（UI 執行緒） | MEDIUM（檔案 5,000 列以上時每次儲存約數秒卡頓） | 是（見 §4-6） |
| 自動刷新每 tick：完整 load + 寫 settings.json + 寫 INFO log | LOW–MEDIUM | 是（只改 save 條件與 log level，成本極低） |
| 每次寫入整檔備份且永不清理 | MEDIUM（磁碟，非 CPU） | 是（C3） |
| `read_all` 逐格 `ws.cell()` 存取 | LOW | 否（改 `iter_rows(values_only=True)` 約可快 2–3 倍，但目前規模不必要） |
| `_copy_row_format` 每次 `.copy()` 樣式物件 | LOW | 否 |

---

## 7. Architecture Optimization

- **無過度設計**：沒有不必要的抽象層、DI 框架或 ORM；`AppContext` 作為共享狀態簡單有效。
- **耦合**：UI 頁面直接呼叫 `make_service() → load() → 操作 → close()`，同樣的「載入 + 例外處理 + 鎖檔提示」樣板在 entry / records / edit_dialog / settings / home 重複約 8 處。若要處理 §4-6，可在 `AppContext` 加一個 `with ctx.open_excel() as svc:` 之類的 helper，同時解決重複樣板與重複載入。**僅在做 §4-6 時順手處理，不需獨立重構。**
- `home_page._read_all()` 與 `AppContext.reload()` 功能重疊（都是讀全部 → 更新 `current_records`），可統一。
- 無 Circular dependency、無 God Class；`home_page.py` 為最大檔案，屬可接受範圍。

---

## 8. Security Review

**Security Review = PASS**

- 無 hard-coded secret / token / password。
- 無 `subprocess`/外部指令執行；檔案路徑皆由使用者透過檔案對話框選擇。
- 備註（非安全漏洞）：`config/settings.json` 與 `dist/config/settings.json` 內含開發者本機絕對路徑；可攜版 `dist/OQC攜帶版/config/settings.json` 已是乾淨預設值，打包流程正確。

---

## 9. Testing Review

- **現況**：
  - pytest 可收集的只有 2 支檔案、8 個 case（company_detector 6、Excel 新增/修改/刪除整合 2）。
  - 其餘 28 支 `*_check.py` / `live_*.py` 為手動執行腳本，無統一 runner，`.pytest_cache` 也只記錄到那 8 個 case。
  - **10 支腳本直接讀取正式 `config/settings.json`**（gui_smoke_check、live_*、day_rollover 等），會讀到使用者真實 Excel 路徑；部分 live 腳本雖會先複製到暫存檔，但依賴開發者本機環境、無法在其他機器重現。
  - 測試執行的 log 寫入正式 `logs/`，與正式使用紀錄混在一起（10/07 一天 420 筆「已建立備份」多為測試產生）。
- **缺口（依風險排序）**：
  1. C1 情境：Excel 在讀取後被插列/排序，修改與刪除是否仍命中正確列 — **無測試**。
  2. settings.json 損毀時的行為 — 無測試。
  3. 備份保留策略 — 無測試（目前也沒有策略）。
- **建議**：
  - 把有價值的 `*_check.py`（date_year_guard、quantity_box、shipment_box_stats、version_check）改成 `test_*.py` 讓 pytest 收集；一律使用 `tmp_path` 的設定檔與 Excel 複本。
  - UI 截圖/版面類（`_layout_shot_check`、`ui_p0/p1/p2_check`）屬一次性驗收，可封存，不必維護。
  - 不需要為每個函式補 unit test。

---

## 10. Recommended Action Plan

### P0（立即處理）
1. C1：update / soft-delete 寫入前驗證 `excel_row` 對應的出通單號。
2. C2：決定是否支援 `.xlsm`（移除選項或加 `keep_vba=True`）。
3. C5：`git init` 並提交目前版本。

### P1（高優先）
4. C4：settings.json 原子寫入；`reload()` 不再每次存檔。
5. C3：備份保留策略（並讓 `keep_backups` 生效或移除）。
6. Logger 改 `TimedRotatingFileHandler` + 共用 handler；欄位對應 log 降為 DEBUG。
7. 測試改用暫存設定檔，不讀正式 `config/settings.json`。

### P2（中優先）
8. 合併「重複檢查 + 寫入 + 重讀」為單次載入（順便收斂 8 處 load 樣板）。
9. 統一為單一 build 流程（make_portable），移除 build.bat / 無用 spec。
10. 移出 hotspot 工具與一次性分析腳本；清除 `%PORTABLE%`、dead code。
11. 將 4–5 支有價值的 check 腳本轉為 pytest。

### P3（可以不做）
- 背景執行緒讀 Excel、拆分 home_page.py、合併跨日計時器、exe 瘦身、`iter_rows` 最佳化。

---

## 「這個專案現在到底還值不值得繼續最佳化？」

### **RECOMMENDED**

理由：
- 核心程式碼已相對成熟，架構與依賴都精簡，**不需要重構**；大部分的效能與結構最佳化（P3）屬於 **Further optimization has diminishing returns.**
- 但仍有少數**低成本、高價值**的可靠性修正值得做：C1（可能靜默寫錯列）、C2（巨集遺失）、C4（設定損毀）、C5（無版本控制）。這幾項合計約 1 人日即可完成，能直接降低「正式 Excel 資料被寫錯」的風險——而 Excel 正是本工具唯一的正式資料來源。
- 完成 P0 + P1 後即可停止，之後只做功能需求驅動的修改。
