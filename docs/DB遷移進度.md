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

## 第 3 天（2026-11-10 排程執行）— 已完成

commit：`3fc9f11`（程式）＋ 當天文件 commit

### A. 正式匯入工具（尚未接到設定頁，第 4 天接）
- [x] `src/services/formal_import.py`：`run_formal_import(xlsx, sheet, db_path, rebuild=False, progress=None)`。
      流程：前置檢查（不動任何檔）→ 備份 Excel（`backup\{檔名}_before_import_{時間}.xlsx`，不輪替）→
      重建時先備份舊資料庫（`backup\{資料庫}_backup_before_rebuild_{時間}.db`，不輪替）→
      匯入到暫存檔 `xxx.importing_{時間}.db`（每次從空資料庫開始）→ 逐筆核對 →
      寫 `import_report_{時間}.txt`（資料庫同層，含 Excel 列號與異常類型）→
      一致才把暫存檔換成目標檔；不一致則目標檔完全不動，暫存檔改名 `{資料庫}_import_failed_{時間}.db` 供檢查。
- [x] 匯入與核對都讀「剛做好的 Excel 備份」，確保備份、匯入、核對是同一份內容。
- [x] 目標已有資料 → `TargetNotEmptyError`（未選重建）；目標不是本程式的資料庫 → `TargetUnusableError`（重建也拒絕）；
      目標旁有 -journal/-wal 或被其他程式占用 → 拒絕取代。
- [x] **不寫入 settings.json**；結果以 `outcome.ok` 回傳，由呼叫端決定是否啟用（測試用攔截 `SettingsManager.save` 確認）。
- [x] `src/ui/import_dialog.py`：`ImportDialog`（選 Excel／工作表／目標資料庫、重建勾選＋確認、背景執行緒、進度條、結果、開啟報告）；
      成功發出 `import_succeeded(資料庫路徑)` 訊號。執行中不能關閉視窗。
- [x] 處理規則沿用「使用者決定」；新增標記：數量/箱數為文字 `quantity_text`／`box_text`（已照畫面規則轉數字）、
      轉不出數字 `quantity_unparsed`／`box_unparsed`（以 0 匯入，與畫面一致）。
- [x] `verify_import()` 另記差異明細（Excel 列號＋欄位）供報告。

### B. 資料庫備份
- [x] `SqliteBackupService`（在 `backup_service.py`）：用 sqlite3 backup API，先寫 `.partial` → `quick_check` 通過才改正式檔名。
      檔名 `oqc_records_backup_YYYYMMDD_HHMMSS_mmm.db`（第 2 天決定的命名再加毫秒，沿用既有輪替樣式），放資料庫同層 `backup\`。
- [x] 保留份數與輪替沿用 `BackupService`（keep=None → settings.keep_backups；0 全留；>0 留最近 N 份）；
      `create_backup(label=...)` 產生的特殊備份不計入輪替、不會被自動刪除。
- [x] 寫入前自動備份策略：`SqliteRecordRepository(db, backup_service=...)` 每次寫入前呼叫 `backup_if_due()`，
      **距最新一份備份滿 30 分鐘才備份**（Excel 版是每次寫入都備份）；需要備份卻失敗 → `BackupFailedError` 中止寫入（與 Excel 版一致）。
      未給 backup_service 時不備份（目前預設，第 4 天切換時在 `make_repository` 帶入）。
- [x] `BackupFailedError` 移到 `storage_errors.py`（`excel_service` 仍可匯入，舊程式不受影響）。

### C. 測試
- [x] 新增 `tests/test_formal_import.py`（12 項）、`tests/test_db_backup.py`（10 項）、`tests/test_import_dialog.py`（2 項，offscreen）；
      樣本 `tests/_import_samples.py`（假資料：重複單號、日期異常、文字數量、已刪除註記…）。
- [x] pytest 全部 215 項通過；檢查腳本 23 支執行，21 支通過、2 支為既有失敗（與本計畫無關，見下方）。
- [x] `tools/formal_import_trial.py`：正式 Excel 複本（%TEMP%）跑正式匯入＋重建重跑 → **一致**，兩次結果完全相同；
      暫存資料夾已刪除；正式 Excel 與 settings.json 前後雜湊未變。

## 未完成項目
- 無（第 3 天目標 A、B、C 皆完成）。
- 未進版（version.py 未 bump）、未打包：依計畫留到第 5 天。

## 待使用者決定事項
1. （第 4 天切換前）重複單號提示文字目前是「已存在 Excel 中」，SQLite 版沿用同一句；建議切換時改為「已存在紀錄中」。
2. 報告類型非預期文字（試跑 16 筆）匯入後報告類型欄會是空白、原文另存：切換後畫面上這 16 筆的報告類型欄會從「顯示備註文字」變成「空白」。
   若希望畫面仍看得到原文，第 4 天可在編輯視窗或表格提示中顯示 `report_type_raw`。
3. 資料庫自動備份間隔目前定為 30 分鐘（保留份數沿用設定的 keep_backups，預設 30 份）。若希望改成「每天第一次寫入」或其他間隔，第 4 天可放到設定頁。

## 隔天（第 4 天）要注意
- 第 4 天目標：切換＋設定頁＋備份＋匯出。
  - 設定頁接 `ImportDialog`：連 `import_succeeded` → 寫入設定（例如新增 `db_file`）並切換；預設目標用 `default_db_path()`。
  - `AppContext.make_repository()` 改回傳 `SqliteRecordRepository(db, backup_service=SqliteBackupService(db))`。
  - 切換後 settings_page 的 Excel 專屬功能（工作表清單、欄位檢查、補欄位）要改成「匯出」用途或隱藏。
- **正式匯入建檔不在 5 天內執行**（由使用者切換當天自己按）。
- SQLite 版與 Excel 版刻意不同處（第 2 天已記，仍有效）：修改以紀錄編號＋原單號確認身分；單號空白也能修改／刪除；被鎖時讀取也可能失敗。
- 3 支檢查腳本依規則**未執行**（會寫回 settings.json）：`entry_number_input_check.py`、`gui_smoke_check.py`、`live_final_state_check.py`。
- 既有失敗（與本計畫無關）：`_layout_shot_check.py`、`shipment_box_stats_check.py`（預期統計卡 11 張，實際 13 張）。
- 檢查腳本會在 %TEMP% 留下暫存資料夾：今天這次產生的（含 2 個正式檔複本）已逐一刪除；
  %TEMP% 另有先前執行留下的 oqc_*／oqctool_* 資料夾（只含 sample.xlsx 假資料、無正式檔複本），
  今天的自動清理被權限規則擋下（不允許萬用字元整批刪除共用暫存區），未處理。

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
- 第 3 天日報 `docs/DB遷移日報_2026-11-10.md`：Exit Code 0，已完整送出（1 則訊息）。
