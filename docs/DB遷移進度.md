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

## 第 4 天（2026-11-10，由第 5 天排程補做）— 已完成

commit：`78c509b`（程式）。原訂 11/11 的第 4 天排程（oqc-db-day4）今天 13:2x 曾被觸發，
偵測到本工作階段正在修改同一批檔案而主動中止、未改任何程式（見 `docs/DB遷移日報_2026-11-10_第4天_中止.md`）。
依規則 1，由第 5 天排程先補完第 4 天再做第 5 天。

### A. 切換到 SQLite
- [x] `AppContext.make_repository()` → `SqliteRecordRepository(db, backup_service=SqliteBackupService)`；設定鍵 `db_file`（空白＝`default_db_path()`）。
- [x] `excel_file`／`sheet_name` 保留，只用來預帶「從 Excel 匯入」來源。
- [x] 首次啟動：資料庫不存在 → 主視窗 `offer_first_run_setup()` 說明並引導（從 Excel 匯入／建立空白資料庫／稍後再說）；稍後再說各頁顯示 0 筆不崩潰；沒有資料庫時存檔會提示。
- [x] 錯誤訊息：快速登打、編輯、紀錄管理、首頁的 Excel 字樣改為資料庫用語（無法讀取資料庫、暫時無法存檔、資料已變動）。
### B. 移除首頁自動刷新
- [x] 移除計時器、狀態文字、常數、設定頁選項；舊設定鍵 `auto_refresh_*` 讀到時忽略（DEFAULTS 也移除）。
- [x] 跨日換日保留：首頁 `showEvent` ＋ 主視窗每 60 秒跨日守門員（`day_rollover_e2e_check` 通過）。
### C. 設定頁改版
- [x] 移除選擇/開啟 Excel、工作表、檢查欄位、自動補欄、補登錄時間欄。
- [x] 新增：資料庫位置（變更、網路/雲端位置警告、非資料庫檔拒絕）、從 Excel 匯入（接 ImportDialog）、建立空白資料庫、立即備份資料庫、開啟備份資料夾、備份保留份數。
- [x] 全部「變更即生效並存檔」（`SettingsManager.set_and_save`），移除「套用並存檔」；存檔失敗提示並還原控制項；保留份數離開欄位/Enter 才存，不合理值提示並還原。
### D. 匯出 Excel
- [x] `src/services/excel_exporter.py`；`SqliteRecordRepository.list_export_rows(include_deleted)`。
- [x] 欄位順序同原 OQC 紀錄表；日期/登錄時間為真正日期時間＋格式；月份/數量/箱數為數值；未填為空白儲存格；無法解析的手動登錄時間才寫文字；報告類型寫 1/2/1+2（匯入時的非預期原文照原文）；表頭凍結、欄寬。
- [x] 匯出範圍：全部（預設，未刪除）／目前篩選結果；全部可勾選含已刪除（多「刪除註記」欄）。不可覆蓋舊 Excel 或資料庫。
### E. 測試
- [x] 新增 `tests/db_switch_e2e.py`（57 項）、`tests/test_excel_exporter.py`（5 項）、`tests/_db_helpers.py`。
- [x] 改寫為 SQLite：phase1 的 reload/編輯測試、phase2b、date_year_*、home_date_filter、login_time、quantity_*、report_fix_ui、ui_p0/p1、keyword_warning_e2e、day_rollover、date_year_guard、gui_smoke、entry_number_input（後 4 支原本讀正式 config，已改暫存設定）。
- [x] 刪除：`auto_refresh_columns_check.py`、`settings_auto_columns_e2e.py`（功能已移除）、phase2b `test_settings_load_sheets_closes_service`。

## 第 5 天（2026-11-10 排程執行）— 已完成

commit：`0c1724e`（程式＋說明文件）＋ 當天文件 commit

### A. 清理
- [x] `excel_service.py` 只剩唯讀解析（load、表頭定位、`iter_parsed_rows`、`read_all`、close），1060 行 → 約 260 行。
- [x] 刪除 Excel 新增/修改/刪除、補欄、列號身分保護、mtime 外部修改檢查，以及 `ExcelLockedError`、`ExcelSourceChangedError`、`RecordRowMismatchError`、`MissingColumnError`、`ExcelRecordRepository`、`AppContext.make_service/configure`、`suggest_excel_path`。
- [x] grep 確認 src/tools/tests 無殘留引用；AppContext、各模組檔頭、README 改為「資料存在內建資料庫」。
- [x] 重複單號訊息改為「出通單號 X 已存在紀錄中，請確認是否重複登打」（第 3 天待決定第 1 項，依建議）。
### B. 測試
- [x] 契約測試只測 SQLite；刪除純 Excel 寫入細節測試（清單見第 5 天日報）。
- [x] live_* 4 支刪除，改為 `tests/live_db_roundtrip.py`：正式 Excel 複本（%TEMP%）匯入暫存資料庫 → 核對 → 新增/軟刪除 → 刪暫存；已實跑一致，正式 Excel 與 settings.json 雜湊未變。
- [x] pytest 178 項全過；檢查腳本 22 支，20 支通過，2 支為既有失敗（見下）。
### C. 打包
- [x] 版號 1.8.0（bump_version.py --minor），CHANGELOG 白話 6 條。
- [x] Pillow 排除：正式 Excel 複本在「有/無 Pillow」下匯入、核對、匯出結果完全相同且無警告 → spec 排除 `PIL`、requirements 移除 pillow。
- [x] `make_portable.bat` 打包成功、驗證全過：exe 27,552,406 bytes（約 26.3 MiB）；v1.7.3 為 28,364,771 bytes（約 27.1 MiB），小約 0.8 MB。exe 內確認無 PIL、有 sqlite3。
- [x] 修正 `make_portable.py` 的關閉程式範圍：原本 `taskkill /IM 同名exe` 會連使用者在別的資料夾正在用的版本一起關掉，改為只關 dist\ 內啟動的行程（本次打包時使用者的 v1.7.3 正在執行，未受影響）。
- [x] 新增隱藏參數 `--self-test <資料夾>`（`src/self_test.py`）：只在該資料夾產生假資料，跑「啟動→匯入樣本 Excel→新增一筆→匯出」。打包後 exe 在 %TEMP% 實跑 5 步驟全過，暫存資料夾已刪除。
### D. 交付文件
- [x] `docs/切換到資料庫操作說明.md`。

### 第 5 天補充修正（主工作階段回報）
- [x] commit `b4fd7fc`：打包版忽略非 windows 的 `QT_QPA_PLATFORM`（避免「no Qt platform plugin」錯誤視窗）；`main.py` 錯誤攔截補回 `QMessageBox` import（第 4 天誤刪）。
- [x] 新增 `tests/test_main_entry.py`（3 項）；pytest 181 全過；重新打包 exe 27,552,910 bytes；exe 一般啟動（含刻意設 offscreen）與 `--self-test` 皆正常、無錯誤視窗。
- 日報：`docs/DB遷移日報_2026-11-10_第5天_補充修正.md`。

## 未完成項目
- 無（第 4、5 天目標皆完成）。
- 未 push（依規則由使用者決定）。

## 待使用者決定事項
1. 是否推送到 GitHub（目前只 commit 在本機 main）。
2. 報告類型非預期原文（試跑 16 筆）：目前只保存在資料庫並在「匯出 Excel」時照原文輸出，畫面上報告類型欄為空白。是否要在編輯視窗/表格提示顯示原文？
3. 資料庫自動備份間隔固定 30 分鐘（設定頁未開放調整）。要改成可設定或其他規則嗎？
4. `docs/OQCTOOL_全部程式碼.txt`（11/09 產生、未納入 git）：正式匯入任務的前置檢查要求「沒有未 commit 的修改」，請決定 commit、刪除或加入 .gitignore，否則該任務會停在前置檢查。
5. 既有失敗的 2 支檢查腳本（`_layout_shot_check.py`、`shipment_box_stats_check.py` 預期統計卡 11 張、實際 13 張，v1.7.x 新增卡片後未更新）：是否在統計改善計畫（11/16～）一併更新預期值？

## 後續要注意
- 統計改善（11/16～11/18）、介面最佳化（11/19～11/20）完成並打包最終版後，才執行 oqc-release-import；在那之前繼續用 v1.7.3。
- 新版請放在獨立資料夾（例如 `桌面\TOOL\OQC紀錄表登打小幫手v1.8.x\`），不要覆蓋 v1.7.3；執行 oqc-release-import 時告訴它這個資料夾。
- 新版可攜資料夾的 `config\settings.json` 預設 `excel_file` 為空白：在 App 內匯入需手動選來源 Excel。
- 打包版為瘦身不含 Qt offscreen 外掛：GUI 自動測試請用原始碼執行；exe 冒煙用 `--self-test`。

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
- 第 5 天最終日報 `docs/DB遷移日報_2026-11-10_第5天.md`（含第 4 天補做）：Exit Code 0，已完整送出（2 則訊息）。
- 第 5 天補充修正日報 `docs/DB遷移日報_2026-11-10_第5天_補充修正.md`：Exit Code 0，已完整送出（1 則訊息）。
