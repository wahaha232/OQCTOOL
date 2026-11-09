# OQCTOOL 改建內建資料庫 — 進度檔

> 總目標：改用內建 SQLite（Python 內建 sqlite3）當唯一正本，Excel 只保留「匯出」。
> 基準 commit：145a855（v1.7.3）。分支 main，不 push。
> 5 天分配：第1天 抽介面＋掃舊資料；第2天 SQLite 實作＋匯入試跑；第3天 正式匯入工具＋核對；
> 第4天 切換＋設定頁＋備份＋匯出；第5天 整理測試＋打包＋交付。

## 第 1 天（2026-11-09）— 已完成

commit：`7b7770b`（程式）＋ 當天文件 commit

### A. 資料存取介面（行為不變，底下仍是 Excel）
- [x] `src/services/storage_errors.py`：通用例外 `StorageError`、`StorageReadError`、`StorageLockedError`、
      `RecordConflictError`（有 `title` 屬性）、`DuplicateDocumentError`。
- [x] `ExcelLockedError` → 繼承 `StorageLockedError`；`ExcelSourceChangedError`、`RecordRowMismatchError` → 繼承
      `RecordConflictError`（title 分別為「Excel 已被修改」「資料已變動」）；`BackupFailedError`、`MissingColumnError` → `StorageError`。訊息文字不變。
- [x] `src/services/record_repository.py`：`RecordRepository`（抽象類別）＋ `ExcelRecordRepository`。
      方法：`list_records()`、`list_customers()`、`add_record(record, allow_duplicate=False)->紀錄編號`、
      `update_record(record_id, record, expected_doc=None, allow_duplicate=False)`、`soft_delete_record(record_id, document_number=None)`。
      方法自己開關 Excel；重複單號在「同一次載入」內檢查後寫入。
- [x] `OQCRecord.record_id`（Excel 實作＝`excel_row`；只帶 excel_row 時自動帶入）。
- [x] `AppContext.make_repository()`；app_context / entry_page / record_edit_dialog / records_page / home_page 改用 repository。
- [x] settings_page 的 Excel 專屬功能（工作表清單、欄位檢查、補欄位）**未動**（依計畫）。
- [x] `tests/test_record_repository.py`（17 項）。
- [x] grep 確認：UI（app_context、settings_page 除外）已無 `ExcelService` 及 `load/close/read_all` 直接呼叫；
      剩下的 `add_record/update_record/soft_delete_record` 都是 `repo.` 的呼叫。

### B. 舊資料唯讀掃描
- [x] `tools/scan_legacy_excel.py`：複製正式檔到 %TEMP% → 掃描 → 刪除複本；只輸出類型、筆數、列號。
- [x] 掃描前後比對正式 Excel 與 settings.json 的修改時間與雜湊：**完全未變**。
- 結果摘要（詳見日報）：有資料 1693 列、已刪除 4 列、未刪除 1689 列（與 read_all 一致）；
  重複單號（未刪除）8 組 16 列；日期空白 1173 列、月份空白 1263 列；客戶空白 327 列；公司空白 320 列；
  出口/國內空白 1026 列；報告類型非預期值 15 列；單號空白 1 列；無前綴單號公司不在清單 1 列；
  數量/箱數、運送方式、登錄時間格式、日期合理性皆無異常。

## 第 2 天（2026-11-09 排程執行）— 已完成

commit：`57403d6`（程式）＋ 當天文件 commit

### 0. 防止客戶資料進入 git
- [x] `.gitignore` 加入：`data/`、`*.db`、`*.db-wal`、`*.db-shm`、`*.db-journal`、`import_report_*.txt`、
      `oqc_records_backup_*.db`、`*.db.bak`。
- [x] 備份檔命名決定：`oqc_records_backup_YYYYMMDD_HHMMSS.db`（第 4 天實作備份時沿用）。
- [x] 在 `data\` 建測試 .db／.db-wal、在根目錄建 import_report／備份檔名測試檔 → `git check-ignore -v` 全部命中、
      `git status` 不出現 → 測試檔已刪除、`data\` 已移除。

### A. SQLite 實作（尚未接到畫面，程式仍用 Excel）
- [x] `src/services/sqlite_repository.py`：`SqliteRecordRepository`（同一個 `RecordRepository` 介面），另有 `get_record()`。
- [x] 資料表 `records`：OQCRecord 全部欄位＋`doc_key`（單號比對鍵）＋`report_type_raw`（報告類型原文）＋
      `deleted/deleted_at/deleted_note`＋`source_excel_row`＋`import_flags`＋`updated_at`。
- [x] 版本管理：`PRAGMA user_version`（目前 1）；`_MIGRATIONS` 依序升級；資料庫比程式新 → 拒絕開啟。
- [x] 日期存 ISO 文字（`YYYY-MM-DD`／`YYYY-MM-DD HH:MM:SS`，登錄時間四捨五入到秒）。
- [x] 寫入：`BEGIN IMMEDIATE` → 檢查 → 寫入 → `COMMIT`，任何錯誤 `ROLLBACK`。
- [x] PRAGMA：`journal_mode=DELETE`（不用 WAL）、`synchronous=FULL`、`foreign_keys=ON`（理由見日報）。
- [x] 單號重複規則與 Excel 版一致（去頭尾空白、不分大小寫、略過已刪除）；**不設 UNIQUE**（舊資料有重複），只建一般索引。
- [x] 資料庫檔不存在時不自動建立（避免路徑錯誤時默默從空白開始），需明確 `create_database()`。
- [x] `settings_manager.default_db_path()`：`<runtime_base_dir>\data\oqc_records.db`（打包後＝exe 旁）；
      若在網路磁碟／UNC／雲端同步資料夾（OneDrive、Dropbox、Google Drive…）→ 改用 `%LOCALAPPDATA%\OQCTOOL\data\`。
- [x] `ExcelService.iter_parsed_rows(include_deleted)`：read_all 與匯入共用同一套解析（read_all 行為不變）。

### B. 共用介面契約測試
- [x] `tests/test_record_repository.py` 改為 parametrize（excel／sqlite），共用契約 15 項 ×2；Excel 專屬 3 項；共通 2 項。
- [x] 新增 `tests/test_sqlite_repository.py`（20 項）、`tests/test_excel_importer.py`（8 項）。

### C. 匯入試跑（dry-run）
- [x] `src/services/excel_importer.py`：`import_excel()`（只匯入到新檔、單一交易、失敗回滾並刪檔）＋`verify_import()`（逐筆核對）。
- [x] `tools/import_dry_run.py`：唯讀讀 settings.json → 複製正式 Excel 到 %TEMP% → 匯入試跑資料庫 → 核對 → 刪除暫存資料夾。
- [x] 試跑結果：**一致**（有效筆數、已刪除筆數、數量合計、箱數合計、逐筆欄位全部一致；非預期差異 0）。
      唯一刻意差異：報告類型非預期文字 16 筆改存原文欄（依決定第 7 項）。暫存資料夾已刪；正式 Excel 與 settings.json 前後雜湊未變。

## 未完成項目
- 無（第 2 天目標 0、A、B、C 皆完成）。
- 未進版（version.py 未 bump）、未打包：依計畫留到第 5 天。

## 待使用者決定事項
1. （第 4 天切換前）重複單號提示文字目前是「已存在 Excel 中」，SQLite 版沿用同一句；建議切換時改為「已存在紀錄中」。
2. 報告類型非預期文字（試跑 16 筆）匯入後報告類型欄會是空白、原文另存：切換後畫面上這 16 筆的報告類型欄會從「顯示備註文字」變成「空白」。
   若希望畫面仍看得到原文，第 4 天可在編輯視窗或表格提示中顯示 `report_type_raw`。

## 隔天（第 3 天）要注意
- 第 3 天目標：正式匯入工具＋核對。可直接沿用 `excel_importer.import_excel()`／`verify_import()`，
  再包成可交給使用者執行的工具（含核對報告 `import_report_*.txt`，已被 .gitignore 忽略）。**正式匯入建檔不在 5 天內執行**。
- 試跑時 Excel 有效筆數為 1692（第 1 天掃描 1689）、報告類型非預期 16 筆（第 1 天 15 筆）：使用者這幾天仍持續登打，屬正常增加。
- SQLite 版與 Excel 版刻意不同處（已寫測試）：
  - 修改時以紀錄編號＋原單號確認身分；單號不符或已刪除 → `RecordNotFoundError`（屬 RecordConflictError，標題「資料已變動」），**不會**像 Excel 版依單號重新定位。
  - 單號空白的紀錄也能修改／刪除（Excel 版無法）。
  - 被其他程式鎖住時，讀取也可能失敗（DELETE 日誌模式下寫入者持有獨占鎖時）；單機單人使用影響極小。
- UI 尚未切換：`AppContext.make_repository()` 仍回傳 Excel 版；`record_edit_dialog` 已傳 `record_id`，切換時要確認其餘畫面沒有依賴 `excel_row`。
- 3 支檢查腳本依規則**未執行**（會寫回 settings.json）：`entry_number_input_check.py`、`gui_smoke_check.py`、`live_final_state_check.py`。
- 既有失敗（與本計畫無關）：`_layout_shot_check.py`、`shipment_box_stats_check.py`（預期統計卡 11 張，實際 13 張）。
- 檢查腳本會在 %TEMP% 留下暫存資料夾（含 2 個正式檔複本），今天跑完已全部刪除。

## 第 1 天提出的待決定事項（第 2 天已依下方「使用者決定」實作）
1. 重複出通單號（未刪除 8 組 16 列；含已刪除列另 4 組）：建議**全部保留匯入**，SQLite 不對單號設唯一限制，另加「重複」標記供核對。
2. 已刪除註記 4 列：建議**匯入並保留刪除狀態與刪除日期**（不丟棄），畫面照舊不顯示。
3. 日期空白 1173 列／月份空白 1263 列（目前讀取時沿用上一列）：建議匯入時**寫入沿用後的實際日期/月份**，並記錄「原本空白」旗標。
4. 客戶名稱空白 327 列（其中 318 列公司也空白）：是否代表「同上」？建議預設**原樣空白匯入＋標記**（與現在畫面一致）；若確認是「同上」再改為沿用上一列。
5. 公司別空白 320 列：建議**原樣保留**（依 §48 不重算歷史），僅標記；不自動依單號補。
6. 出口/國內空白 1026 列：建議原樣保留空白。
7. 報告類型非預期值 15 列（為備註類文字）：建議原文存到「原始值/備註」欄，報告類型欄留空。
8. 單號空白 1 列、無前綴單號公司不在清單 1 列：建議原樣匯入並標記待補。
9. 單號中間含空白 1099 列（看起來是正常格式）：建議原樣保存；重複比對維持現行規則（只去頭尾空白、不分大小寫）。
10. 活頁簿另有 4 張其他工作表：建議只匯入設定的工作表（NEW），其他不匯入。

## 使用者決定（2026-11-09 回覆）
- 第 4 項 客戶名稱空白 327 列：**不是「同上」，原樣留空白匯入**（不沿用上一列），照建議加標記。
- 第 1～3、5～10 項：使用者未另行指示，**依上方建議預設處理**。

## Telegram 發送紀錄
- 第 1 天日報 `docs/DB遷移日報_2026-11-09.md`：Exit Code 0，已完整送出（1 則訊息）。
- 第 2 天日報 `docs/DB遷移日報_2026-11-09_第2天.md`：Exit Code 0，已完整送出（1 則訊息）。
