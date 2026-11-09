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

## 未完成項目
- 無（第 1 天目標 A、B 皆完成）。
- 未進版（version.py 未 bump）、未打包：依計畫留到第 5 天一起處理。

## 待使用者決定事項（影響第 2 天 SQLite 設計與匯入）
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

## 隔天（第 2 天）要注意
- 先依上面「待決定事項」的**建議預設**設計資料表（保留原始值與標記欄位，之後改決定也不需重匯）；若使用者已回覆則依回覆。
- SQLite 實作要實作同一個 `RecordRepository` 介面；`record_id` 改為資料表主鍵。
- `DuplicateDocumentError` 的訊息文字目前寫「已存在 Excel 中」，第 4 天切換時再決定是否改字（會影響畫面文字）。
- 3 支檢查腳本會用正式 `config/settings.json` 建 AppContext（reload 會寫回 settings.json），依規則**未執行**：
  `entry_number_input_check.py`、`gui_smoke_check.py`、`live_final_state_check.py`。
- `live_auto_column_check.py`、`live_quantity_column_check.py` 會在 %TEMP% 留正式檔複本，跑完要刪（今天已刪）。
- 既有失敗（與本計畫無關，改動前就失敗）：`_layout_shot_check.py`、`shipment_box_stats_check.py`（預期統計卡 11 張，實際 13 張）。

## Telegram 發送紀錄
- 第 1 天日報 `docs/DB遷移日報_2026-11-09.md`：Exit Code 0，已完整送出（1 則訊息）。
