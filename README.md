# OQC 紀錄表登打小幫手

> **目前版本：v1.0.0（2026/10/07）** — 版本號統一記錄於 `src/version.py`；改版請執行 `bump_version.bat`。

依《OQC紀錄表登打小幫手開發規格》開發的桌面小工具（PySide6）。
**唯一正式資料來源 = 內建資料庫（SQLite，檔案 `data\oqc_records.db`）**（2026/11 v1.8.0 起）。
不需要外部 Excel：舊的 OQC 紀錄表可在［設定］「從 Excel 匯入」，需要 Excel 時用紀錄管理「匯出 Excel」產生新檔。
切換步驟見 `docs/切換到資料庫操作說明.md`。

---

## 版本與更新記錄

**版本號唯一來源：`src/version.py`**（`__version__` / `BUILD_DATE` / `CHANGELOG`）。

| 顯示位置 | 內容 |
| ---- | ---- |
| 視窗標題列 | `OQC 紀錄表登打小幫手 v1.0.0` |
| 左側側欄品牌下方 | `v1.0.0`（滑鼠移上去顯示版本＋日期） |
| 視窗底部狀態列右側 | `v1.0.0`（常駐，不會被跨日／錯誤訊息蓋掉） |
| ［設定］頁「軟體版本」 | `v1.0.0（2026/10/07）`＋最新一筆更新說明 |

### 改版流程（**每次改版都要進版**）

```bash
# 1) 進版並寫下這次改了什麼（patch=修正 / minor=新功能 / major=大改版）
bump_version.bat patch "修正統計卡片文字"
#    或  python -X utf8 tools/bump_version.py --patch --note "修正統計卡片文字"

# 2) 檢查版號與更新記錄是否一致
bump_version.bat check

# 3) 重新打包（打包前會自動擋下未進版的狀況）
make_portable.bat
```

`bump_version.bat` 會一次做完三件事，避免只改一半：

1. `__version__` 換新號（+0.0.1 / +0.1.0 / +1.0.0）
2. `BUILD_DATE` 換成今天
3. `CHANGELOG` 最前面插入一筆（版本／日期／變更說明）

**忘記進版會被擋下來**，不會默默交付「內容變了但版號沒變」的檔案：
- `tests/version_check.py`：驗證 `__version__` == `CHANGELOG[0]`、各處顯示一致、無硬編碼版號
- `tools/make_portable.py --verify`：打包後驗證會先跑版本一致性，不一致直接失敗

### 更新記錄（CHANGELOG）

| 版本 | 日期 | 變更 |
| ---- | ---- | ---- |
| v1.0.0 | 2026/10/07 | **導入版本號**：標題列／側欄／狀態列／［設定］頁皆可看到版本。統計分析新增「本月出口箱數」「本月國內箱數」卡片，「出口／國內」卡片標題明確標示為「件數」。修正程式開著過夜後統計分析／紀錄管理顯示前一天資料的問題（全域跨日守門員）。新增「登錄時間」欄。首頁版面調整。 |

> 完整更新記錄請見 `src/version.py` 的 `CHANGELOG`，或程式內［設定］頁「軟體版本」。

---

## 功能

| 類別 | 說明 |
| ---- | ---- |
| 首頁 | **刷新（讀取當天紀錄）**：重新讀取資料並自動以系統今日為基準、範圍切到「當日」，只看今天登打的紀錄；（v1.8.0 起移除「自動刷新」：資料只有本程式會寫入，存檔後各頁即時更新）；**跨日自動換日**：程式開著過夜時，隔天會自動把結束日換成新的今天（若你原本停在「舊的今天」）；**最近日期**：跳到資料中最新紀錄日期；**指定讀取日期**：可自選日期（含往前 當日/7/30 天/全部）統計與查看；統計卡片含筆數／出口／國內／公司數／**數量合計／箱數合計**；區間列表欄位含**數量（K）、箱數、登錄時間**（數量以 **K/KK** 呈現），最多顯示 30 筆；**版面**：控制列與統計卡片精簡化，列表約佔畫面高度 70% |
| 快速登打 | 輸入出通單號即時自動判別公司；公司欄位為唯讀；**新增「數量／箱數」輸入欄位（非必填，0＝未填）**，數量旁即時顯示 **K/KK** 對照，儲存後寫入資料庫並同步顯示於首頁統計；**按下儲存時自動記錄「登錄時間」**（唯讀顯示，不需輸入） |
| 左側導航 | 最小化會縮至工具列（系統匣）圖示；由圖示還原時**回到原本的最大化狀態**（修正先前還原會縮成小視窗的問題）；**全域跨日守門員**：主視窗每 60 秒檢查系統日期，跨日時自動重新讀取資料並刷新**全部五個頁面**（隔天早上直接切到統計分析／紀錄管理也不會看到前一天的舊資料） |
| 自動公司 | SCO→力禾、LIP→力垣、KOH→交邦、NDB→日電貿、TON→通盛；無英文字前綴→健略；未知前綴→拒絕儲存 |
| 統計 | 可選統計期間（本月／上月／本季／今年／全部／自訂）；件數、出口／國內、數量、箱數與上一期比較；資料完整度提示；客戶名稱自動合併；客戶／公司表可排序；月趨勢；報告類型與運送方式明細；**匯出統計 Excel**（v1.9.0） |
| **件數 vs 箱數（重要）** | **「件數」＝登打筆數（1 筆＝1 件）**，與「箱數」欄位是**兩個不同指標**。例如 1 筆出口紀錄可能有「數量 2,000、箱數 5」→ 件數 1、箱數 5。統計分析頁因此把兩者分開成不同卡片，不會互相混淆 |
| 紀錄管理 | 搜尋/排序/篩選、編輯/刪除；**匯出 Excel**（從資料庫產生新檔，欄位與原 OQC 紀錄表相同；日期、數量為真正的日期/數值，可直接排序加總；可選「目前篩選結果」或「全部」，全部可勾選含已刪除）；刪除為「軟刪除」(標記刪除日期，原資料完整保留並自列表隱藏) |
| 設定 | 資料庫位置（可變更，提醒不要放網路磁碟／雲端同步資料夾）、**從 Excel 匯入**、建立空白資料庫、**立即備份資料庫**、開啟備份資料夾、備份保留份數、Light/Dark 主題、關鍵字警告；**所有設定變更即生效並自動存檔** |
| 防呆 | 缺欄位擋下、報告類型非必填(可無隨貨報告)、重複單號提醒、公司判別變更需使用者套用 |
| 備份/Log | 新增／修改／刪除前自動備份資料庫到資料庫旁的 backup\（距上次備份滿 30 分鐘才再備份）；logs\app_日期.log |

## 目錄結構

```
OQCTOOL/
├─ main.py                     啟動
├─ requirements.txt
├─ make_portable.bat           一鍵打包 + 免安裝版（唯一的建置流程）
├─ bump_version.bat            進版（改版必跑）
├─ config/settings.json        偏好(資料庫路徑等)
├─ data/oqc_records.db         內建資料庫(正式資料；不進 git)
├─ src/
│  ├─ version.py               **版本號唯一來源(__version__/CHANGELOG)**
│  ├─ models/oqc_record.py     資料模型
│  ├─ services/
│  │   ├─ company_detector.py  公司判別規則(集中)
│  │   ├─ validation_service.py
│  │   ├─ record_repository.py 資料存取介面
│  │   ├─ sqlite_repository.py 內建資料庫(唯一正本)
│  │   ├─ excel_service.py     舊 Excel 唯讀解析(匯入用)
│  │   ├─ excel_importer.py / formal_import.py  從 Excel 匯入＋核對
│  │   ├─ excel_exporter.py    匯出 Excel(產生新檔)
│  │   ├─ backup_service.py    資料庫備份
│  │   └─ statistics_service.py
│  ├─ ui/                      各頁面與主視窗
│  └─ utils/                   helpers/logger/settings
├─ tools/
│  ├─ make_portable.py         免安裝版組裝(含版本檢查)
│  └─ bump_version.py          版本號進版工具
└─ tests/                      單元與整合測試
```

## 執行

安裝依賴後：

```bash
python -m pip install -r requirements.txt
python main.py
```

首次啟動時若還沒有資料庫，畫面會說明並引導「從 Excel 匯入」（或建立空白資料庫）；
選「稍後再說」也能先開啟程式，各頁顯示尚無資料。匯入會先備份 Excel、逐筆核對，一致才啟用。

**登錄時間欄位**：新增紀錄時，程式會自動在按下「儲存紀錄」的**當下**寫入一筆帶時分秒的時間戳
（`YYYY/MM/DD HH:MM:SS`），方便回溯「這筆資料是什麼時候登打的」；欄位在快速登打量面為**唯讀顯示**，使用者不需輸入。

匯入的舊資料若原本沒有登錄時間則留空；編輯儲存時會補上儲存當下的時間（手動改過則用手動時間）。

> 顯示規則：`created_at`（程式自動寫入的時間）與 `created_at_text`（使用者手動編輯的原文）；顯示時以手動原文優先。

**統計分析頁（v1.9.0 改版）**：

| 區塊 | 內容 | 說明 |
| -- | ---- | ---- |
| 統計期間 | 本月／上月／本季／今年／全部＋自訂起訖日期；「匯出統計」按鈕 | 全頁卡片與表格都依同一期間計算（含頭含尾，以紀錄日期為準），選擇會記住 |
| 摘要卡 | 件數、出口件數、國內件數、數量合計、箱數合計 | 件數／箱數／數量附「與上一期相比」；卡片附註顯示「另有 N 筆未填…」 |
| 總覽分頁 | 出口箱數、國內箱數、出口 AIR／BOAT／未填運送方式、報告類型 紙本／電子／紙本＋電子／未填 | AIR/BOAT 卡附註箱數 |
| 客戶／公司分頁 | 名稱、件數、出口、國內、箱數、數量；點表頭排序；客戶可切「前 12 名／全部」 | 客戶名稱寫法不同（全形、空白、大小寫）自動合併統計並提示 |
| 月趨勢分頁 | 每月件數、出口、國內、箱數、數量 | 期間 ≥2 個月顯示期間內各月；不足 2 個月顯示最近 12 個月 |

匯出統計：依目前期間產生新的 Excel（預設檔名 `OQC統計_<起日>_<迄日>.xlsx`），工作表有
總覽、客戶（全部）、公司別、月趨勢、報告類型、運送方式；數字為數值、表頭凍結，
與畫面數字完全一致（同一份計算結果），不會修改任何紀錄或既有檔案。

> **件數 vs 箱數**：件數＝登打筆數；箱數＝箱數欄加總，同一天同客戶＋同併箱代號只算 1 箱。
> 1 筆出口紀錄可能「數量 2,000、箱數 5」→ 件數 1、箱數 5，因此分成不同卡片。
> 首頁區間統計在相同起訖日下，件數／出口／國內／箱數／數量與統計頁一致
> （`tests/stats_export_check.py` 驗證）。

**跨日自動換日（2026/10）**：OQC 常態是「下班不關機、隔天繼續用」，程式提供三層守門避免看到過期日期：

| 層級 | 位置 | 行為 |
| ---- | ---- | ---- |
| 主視窗全域守門員 | `MainWindow._setup_day_guard` | 每 60 秒比對系統日期，一跨日就 `context.reload()` + 刷新**全部五頁**，並在狀態列提示「已跨日，資料自動重新載入（YYYY/MM/DD）」 |
| 首頁 | `HomePage._check_day_rollover` | `showEvent`（切回首頁）與主視窗跨日守門員觸發時檢查；**僅在你原本停在「舊的今天」時**才把結束日換成新今天 |
| 快速登打 | `EntryPage._check_day_rollover` | 30 秒 timer + `showEvent` / `focusInEvent` 三重保險 |

> 三層守門共用同一個狀態名稱 **`_today_marker`**（首頁／主視窗為 `datetime.date`，快速登打頁因控件是 `QDateEdit` 而為 `QDate`），
> 方便日後維護時一眼看出「這是在做跨日比對」。
>
> 設計原則：**不覆蓋你手動選定的歷史日期**。若你刻意把首頁查到 3 月的某一天，跨日只會重新載入資料，不會把你拉回今天。

**數量／箱數輸入框**：可直接用鍵盤輸入數字，右側上下按鈕可點擊（**長按會連發**），也支援鍵盤 ↑↓ 鍵每次加減 1。
留空即代表「未填」（顯示灰色「未填」提示字），不需要先清掉 0。若輸入超過欄位上限會自動截為上限值。
數量欄位右側會即時顯示 **K / KK 對照**（例：輸入 `2000` 顯示 `= 2K`），方便核對。

> 修正紀錄：舊版以 `QSpinBox` + `setSpecialValueText("未填")` 實作，當值為 0 時欄位顯示的文字不是數字，
> Qt 的驗證器會判定整段輸入無效，導致「用滑鼠點進欄位後打數字完全沒反應、上下按鈕也失效」。
> 現改為 `QLineEdit` + 數字驗證器（`src/ui/widgets/number_box.py`），輸入行為穩定。

**數量以 K / KK 呈現（2026/09 新增，2026/10 調整）**：畫面上的數量一律換算為 OQC 業界慣用寫法，**資料庫與統計仍存／算完整整數**。

| 原始數量 | 畫面顯示 |
| -------- | -------- |
| 600 | `0.6K` |
| 450 | `0.45K` |
| 9 | `0.009K` |
| 1,200 | `1.2K` |
| 1,777 | `1.777K` |
| 2,000 | `2K` |
| 4,500 | `4.5K` |
| 3,000,000 | `3KK` |

- **不足 1,000 也以小數 K 呈現**（2026/10 調整）：例 `600 → 0.6K`、`450 → 0.45K`、`250 → 0.25K`、`9 → 0.009K`（舊版直接顯示 `250`、`444`）。

- 套用位置：首頁「區間數量合計」卡片、首頁列表「數量（K）」欄、統計分析「本月數量合計」卡片、紀錄管理「數量（K）」欄、快速登打／編輯對話框的即時提示、儲存完成訊息。
- **縮寫後的小數不做四捨五入，尾數完整保留**：例 `1,777 → 1.777K`（**不會**變成 `1.78K`）、`1,234,567 → 1.234567KK`。只會去掉尾端多餘的 0（`2,000 → 2K` 而非 `2.000K`）。
- **統計卡片與列表的完整數字保留在滑鼠提示（tooltip）**，例如卡片顯示 `1.788K`、移上去顯示 `1,788`，資訊不漏。
- **箱數維持完整數字**（箱數不會是幾千箱，故不套用 K）。
- 換算規則集中於 `src/utils/helpers.py` 的 `format_qty()`，**僅供顯示**，不會寫回資料，排序／篩選／加總皆不受影響。

> 修正紀錄（2026/09/24）：`format_qty()` 原本以 `f"{x:.2f}"` 處理縮寫後的小數，最多只留 2 位並會進位，
> 導致 `1,777` 顯示成 `1.78K`（尾數 7 被吃掉）。現改為整數除法 + 尾端去 0，**完全不進位**，
> 顯示值可完整還原回原始整數。

## 介面最佳化（2026/09/23，P0 → P1 → P2）

只做 UI / UX 精修，**架構、資料流、統計邏輯完全未變**（驗收：`區間數量合計 = 444`、列表 `427 / 17` 與改動前一致）。

### P0：核心 UI

| 項目 | 內容 |
| ---- | ---- |
| 日期／範圍區 | 重排為「查詢範圍＋快捷＋動作」一列、「資料狀態／最後更新」一列；日期欄加最小寬度（不再被截斷） |
| 範圍＝全部 | 自動停用日期欄並淡化（該情況下日期不參與篩選） |
| 統計卡片層級 | 分「核心統計（總筆數／出口／國內）」與「數量統計（公司數／數量／箱數）」兩組；**總筆數字級最大**最突出；首頁卡片為**緊湊橫式**（標題左、數值右，高約 32px） |
| 數值格式 | 沿用既有 `helpers.format_qty()`，`444` 仍顯示 `444`（不會變成 `0.444K`）；`≥1000` 才顯示 K 並附完整數字小字 |
| 表格對齊 | 日期／出口國內置中、數量／箱數右對齊、客戶靠左 |
| 出通單號 | 等寬字體（Consolas），長單號易於比對；僅該欄位套用，不影響整體字體 |
| 固定表頭 | 垂直捲動時欄位名稱保持可見；表頭不可拖動 |
| Hover／Selected | 滑鼠移到列有清楚回饋、選取為整列單選（無誇張動畫） |
| 空白欄位 | 一律顯示 `—`（整表一致，不混用空白／N/A／-） |
| 最後更新 | 首頁狀態列顯示「最後更新：YYYY/MM/DD HH:MM」，屬輔助資訊不搶統計數字 |
| 筆數顯示 | 列表上方右側顯示「共 N 筆」，與統計卡片語意區隔 |
| 空狀態 | 無資料時顯示「此區間沒有紀錄」 |

### P1：進階 UX

| 項目 | 內容 |
| ---- | ---- |
| 日期快捷篩選 | `今天`／`近 7 天`／`近 30 天`／`本月` 一鍵切換；**手動日期篩選完整保留** |
| 自動刷新狀態 | 狀態列顯示「自動刷新：每 N 秒」；未啟用時顯示「自動刷新：關」（間隔仍由［設定］決定，未改動） |
| 排序 | 點表頭排序（日期／數量／箱數／公司／出通單號）；數量與箱數以**數值**排序（非字串），僅作用於列表 |
| 搜尋 | 單行搜尋框（公司／出通單號／客戶／日期），220ms debounce；**不影響統計卡片** |
| 分頁 | 每頁 30 筆；資料 <31 筆時整列隱藏（不強迫操作分頁） |
| 快捷鍵 | `F5`／`R` 重新讀取、`Ctrl+F` 搜尋、`Esc` 清除搜尋（僅 4 組，不濫建） |

### P2：視覺與進階

| 項目 | 內容 |
| ---- | ---- |
| Sidebar | 寬度 200 → 184px；圖示／文字間距一致、選取狀態加左側色條、hover 回饋、每顆按鈕有 tooltip |
| Theme 統一 | 背景／Surface／Border／Text／Secondary／Accent／Hover／Selected／Disabled 全集中於 `theme.py`；各頁不再自訂顏色（原本的 `color: gray` 全數改為 `QLabel#Hint`） |
| Dark Mode | 深淺色各自完整配色；目前主題以按鈕停用狀態標示；捲軸配色同步 |
| DPI／縮放 | 視窗最小尺寸 900×600（避免卡片／按鈕被切斷）；卡片等寬、表格欄位不消失 |

新增共用模組 `src/ui/widgets/table_style.py`（`setup_table` / `fill_row` / `make_item` / `autosize`），
讓首頁與紀錄管理兩張表使用同一套對齊、字體、固定表頭與 hover 規則，避免同一功能寫兩套。

## 疑難排解：手機熱點筆電連不上

若手機熱點已開啟、筆電（Win11）卻連不上或連上不能上網，已提供診斷／修復工具：

```bat
tools\archive\fix_hotspot.bat              REM 只診斷
tools\archive\fix_hotspot.bat -Fix         REM 診斷 + 修復（自動提權）
tools\archive\fix_hotspot.bat -Fix -Psk 你的熱點密碼
```

支援以 USB 偵錯（adb）交叉檢查手機側熱點設定。詳見
[tools/archive/README_hotspot.md](tools/archive/README_hotspot.md)。

> 此工具與 OQC 登打功能無關（純 Windows 網路環境診斷），已移入
> `tools/archive/` 與主要建置流程分開，避免混淆。

> 實測案例：熱點 SSID 含**中文＋全形標點**（例如「哈哈哈！你沒有網路」）時，
> Windows 的 SSID 比對／`netsh wlan connect` 極易失敗，導致「看得到熱點、輸入密碼也連不上」。
> 工具改以 **UTF-8 WLAN profile XML 匯入**方式連線來繞開此問題。

------

```bash
python tests/test_company_detector.py          # pytest 導向亦可
python tests/test_excel_service_integration.py
QT_QPA_PLATFORM=offscreen python tests/gui_smoke_check.py        # 離屏檢查
QT_QPA_PLATFORM=offscreen python tests/home_date_filter_check.py  # 首頁日期功能
QT_QPA_PLATFORM=offscreen python tests/quantity_box_check.py      # 數量/箱數 + 系統匣還原最大化
QT_QPA_PLATFORM=offscreen python tests/quantity_k_display_check.py     # 數量 K/KK 顯示(規則+各頁整合+不動資料)
QT_QPA_PLATFORM=offscreen python tests/db_switch_e2e.py                # 資料庫切換 e2e(首次啟動/增修刪/匯出型別/設定即存/換位置/跨日)
QT_QPA_PLATFORM=offscreen python tests/login_time_check.py             # 登錄時間(匯入/新增/顯示)+跨日換日
QT_QPA_PLATFORM=offscreen python tests/_layout_shot_check.py           # 首頁版面(列表約 70%/卡片緊湊)
QT_QPA_PLATFORM=offscreen python tests/widgets_number_box_check.py     # 數量輸入框元件(打字/上下鈕/未填)
QT_QPA_PLATFORM=windows python tests/ui_p0_check.py     # 介面最佳化 P0(47 項：日期/卡片/表格/hover/最後更新/筆數)
QT_QPA_PLATFORM=windows python tests/ui_p1_check.py     # 介面最佳化 P1(58 項：快捷篩選/排序/搜尋/分頁/快捷鍵)
QT_QPA_PLATFORM=windows python tests/ui_p2_check.py     # 介面最佳化 P2(52 項：Sidebar/Theme/Dark/DPI)
python tests/entry_number_input_check.py      # 快速登打頁數量/箱數輸入實測(建議於真實桌面執行)
python tests/live_db_roundtrip.py             # 用「正式 Excel 副本」匯入暫存資料庫後實測新增/刪除(不動正式檔)
QT_QPA_PLATFORM=offscreen python tests/date_year_guard_check.py   # 日期年份防呆(滾輪/PageUp 不再誤改年份)
QT_QPA_PLATFORM=offscreen python tests/date_year_e2e_check.py     # 日期年份防呆端對端(登打→存檔→資料庫→首頁)
QT_QPA_PLATFORM=offscreen python tests/date_year_sync_check.py    # 首頁/統計/紀錄管理 日期口徑一致性
QT_QPA_PLATFORM=offscreen python tests/main_window_day_guard_check.py   # 全域跨日：主視窗須刷新全部五頁
QT_QPA_PLATFORM=offscreen python tests/day_rollover_e2e_check.py        # 跨日過夜端對端(首頁/登打/主視窗三層守門)
QT_QPA_PLATFORM=offscreen python tests/shipment_box_stats_check.py      # 統計「件數 vs 箱數」分開計算 + 新增出口/國內箱數卡
QT_QPA_PLATFORM=offscreen python tests/stats_period_check.py           # 統計期間、時間基準、資料完整度、客戶名稱歸併
QT_QPA_PLATFORM=offscreen python tests/stats_day2_check.py             # 上一期比較、排序、報告類型、運送方式、月趨勢、版面
QT_QPA_PLATFORM=offscreen python tests/stats_export_check.py           # 匯出統計 Excel＝畫面、首頁與統計頁數字一致
QT_QPA_PLATFORM=offscreen python tests/version_check.py                 # 版本號一致性(每次改版必進版;含 UI 各處顯示)
python -X utf8 tools/bump_version.py --check                            # 版號 vs CHANGELOG 是否同步
python tests/_verify_build_contains.py "dist\OQC攜帶版\OQC紀錄表登打小幫手.exe"  # 驗證 exe 含新功能(含版本號/日期防呆/登錄時間/換日/版面)
python tests/_verify_runtime_date_guard.py "dist\OQC攜帶版\OQC紀錄表登打小幫手.exe"  # 驗證 exe 內防呆方法真的存在
```

（測試僅使用自行在 temp 產生的樣本檔／暫存資料庫，不碰正式設定與資料；live_db_roundtrip 只讀正式 Excel 的複本。）

## 打包成免安裝（可攜）版本

**打包前先確認已進版**（`bump_version.bat patch "這次改了什麼"`）；`make_portable.bat`
的驗證步驟會自動檢查版號與 `CHANGELOG` 是否同步，忘記進版會直接失敗。

打包前先跑完測試（含 `tests/live_db_roundtrip.py` 以正式 Excel 副本實測匯入與新增/刪除）：

```
make_portable.bat
```

產物：

| 檔案 | 說明 |
| ---- | ---- |
| `dist\OQC紀錄表登打小幫手.exe` | 單一執行檔（--onefile --windowed） |
| `dist\OQC攜帶版\` | **免安裝版資料夾**，整個複製到 USB／任何電腦即可執行 |

免安裝版結構（exe 會讀取「自己同層」的 `config\settings.json`，並把 log 寫到同層 `logs\`）：

```
OQC攜帶版\
├─ OQC紀錄表登打小幫手.exe
├─ config\settings.json     (資料庫路徑等偏好；預設留空 = 同層 data\oqc_records.db)
├─ data\oqc_records.db      (內建資料庫，匯入或建立後產生；backup\ 為資料庫備份)
└─ logs\                    (自動產生 app_日期.log)
```

> 不必安裝 Python 或任何套件，雙擊 exe 即可。目標電腦需為 64 位元 Windows。
> 第一次啟動會引導「從 Excel 匯入」舊的 OQC 紀錄表（或建立空白資料庫），詳見 `docs/切換到資料庫操作說明.md`。
> 資料庫請放本機磁碟，不要放網路磁碟或 OneDrive 等雲端同步資料夾。

> 注意：正式切換前建議先並行 1～2 週，每天匯出 Excel 與舊習慣對照。

## 建立免安裝版（一鍵）

```powershell
.\make_portable.bat
```

會先打包 exe，再輸出 `dist\OQC攜帶版\`（含 config 與 logs 目錄），可整包壓縮或複製到隨身碟。

`make_portable.bat` 只負責叫用 Python 工具，實際工作交給 `tools\make_portable.py`：

| 指令 | 作用 |
| ---- | ---- |
| `python -X utf8 tools\make_portable.py --build` | 只打包 exe |
| `python -X utf8 tools\make_portable.py` | 只組裝可攜版資料夾 |
| `python -X utf8 tools\make_portable.py --verify` | 只驗證打包內容 |

`--verify` 會依序檢查兩件事，全部通過才回 0：

| 檢查 | 內容 |
| ---- | ---- |
| `tests\_verify_build_contains.py` | exe 內的模組是否含各期功能 token（首頁新功能、NumberBox、`format_qty`、介面 P0/P1/P2、**2026/10 修正**、SafeDateEdit 日期防呆） |
| `tests\_verify_runtime_date_guard.py` | `wheelEvent` / `keyPressEvent` 等方法**真的被定義**（不只同名 token） |

> **2026/10 新增**：`--verify` 現在會檢查「登錄時間」`created_at` / `ensure_created_at_column` / `_write_stamp`、
> 跨日換日 `_check_day_rollover` / `_today_marker` / `showEvent`，以及首頁版面 `QHBoxLayout` 卡片、
> 主題 `Quick` / `CardValueHi`。**若 exe 是舊版，`--verify` 會回傳 1 並印出「EXE 缺少 2026/10 修正（過期版本，請重新打包）」，避免誤發舊檔。**
> 打包完成時也會印出 `exe 建置時間`，方便核對是否為最新版本。
>
> ⚠ 打包後仍需手動改日期，才會出現「修改日期還是舊的」的誤判 —— 請以 `--verify` 的結果為準，不要只看檔案總管的時間。

### ⚠ 維護注意：批次檔請保持純 ASCII

`cmd.exe` 讀取 `.bat` 的位元組時，用的是**啟動當下的 OEM 字碼頁**（繁中 Windows 為 cp950），
**檔內的 `chcp 65001` 對「已經讀進來的這一行」沒有幫助**。若在 UTF-8 無 BOM 的 `.bat` 裡寫中文路徑：

```bat
set PORTABLE=dist\OQC攜帶版     ← 讀成亂碼
mkdir "%PORTABLE%"              ← 變成 mkdir ""，失敗
copy  ... "%PORTABLE%\..."      ← 也跟著失敗
```

最麻煩的是 **`mkdir` 失敗不會中止腳本**，於是舊版 exe 留在 `OQC攜帶版\` 裡、
畫面卻顯示「完成」——使用者拿到的是沒有新修正的版本（2026/09/23 實際踩到）。

因此：**所有含中文的路徑與檔名一律集中放在 `tools\make_portable.py`**（Python 處理 UTF-8 正確），
`.bat` 只留 ASCII 呼叫。修改時請勿在 `.bat` 內新增中文字元。

