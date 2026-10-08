# 手機熱點 ↔ Win11 筆電 連線診斷／修復工具

當手機熱點已開啟（且已用 USB 連接、開啟 USB 偵錯），但筆電仍連不上或連上不能上網時使用。

## 快速使用

```bat
REM 1) 只診斷（免管理員）
tools\fix_hotspot.bat

REM 2) 診斷 + 修復（會自動請求管理員權限）
tools\fix_hotspot.bat -Fix

REM 3) 修復並直接連線（需提供熱點密碼）
tools\fix_hotspot.bat -Fix -Psk 你的熱點密碼

REM 4) 指定 SSID 與頻段偏好
tools\fix_hotspot.bat -Fix -Ssid "MyHotspot" -Band 2.4

REM 5) 診斷並輸出 Word (.docx) 報告
tools\fix_hotspot.bat -WordReport

REM 6) 診斷、輸出並自動開啟 Word 報告
tools\fix_hotspot.bat -WordReport -OpenWord
```

PowerShell 直接呼叫：

```powershell
powershell -ExecutionPolicy Bypass -File .\tools\fix_hotspot.ps1 -Fix -ReportPath .\logs\hotspot.json
```

## 參數

| 參數 | 說明 |
| --- | --- |
| `-Ssid` | 目標熱點名稱。省略時自動從手機（adb）讀取 |
| `-Fix` | 實際修復（需系統管理員）；預設只診斷 |
| `-Connect` | 保留旗標；`-Fix` 且已知 `-Ssid` 時即會嘗試連線 |
| `-Psk` | 熱點密碼，用於匯入 profile 後直接連線 |
| `-HiddenSsid` | 熱點為隱藏 SSID 時使用 |
| `-Band` | `Auto` / `2.4` / `5`，用於相容性檢查 |
| `-AdbPath` | 指定 `adb.exe` 路徑（預設自動尋找） |
| `-ReportPath` | 將結果輸出為 JSON 報告 |
| `-WordReport` | 同時將 JSON 報告轉為 Word（.docx）。未指定 `-ReportPath` 時預設為 `logs\hotspot_report.json` |
| `-WordPath` | 指定 .docx 輸出路徑（預設與 JSON 同目錄同名） |
| `-OpenWord` | 轉檔後自動開啟 Word（隱含 `-WordReport`） |

## Word 報告

`-WordReport` 會呼叫 `tools\convert_report_to_word.ps1`，透過 Word COM 產生繁體中文的診斷報告，
包含封面、結果總覽、環境資訊、診斷發現（依嚴重度排序並配色）、已執行的修復動作、建議處理順序等章節。

需求：需安裝 Microsoft Word。若轉檔失敗（例如未安裝 Word 或 COM 被封鎖），
JSON 報告仍會正常產生，並會提示可稍後手動轉檔的指令。

```powershell
# 手動轉檔（也是 -WordReport 內部實際執行的動作）
.\tools\convert_report_to_word.ps1 -ReportPath .\logs\hotspot_report.json -OpenAfter
```

## 檢查項目（15 項）

1. **作業系統 / VBS / 記憶體**：Windows 版本與組建、VBS/HVCI 狀態、記憶體壓力評估
2. **手機側熱點狀態**（透過 adb）：是否開啟、SSID、隱藏、安全性、頻道、裝置上限、用戶端隔離
3. **筆電無線網卡**：是否被停用、驅動狀態
4. **無線電**：軟體／硬體無線開關、飛航模式
5. **WLAN AutoConfig (WlanSvc)** 服務狀態
6. **設定檔比對**：是否連過該 SSID（含大小寫／全形差異）
7. **加密能力**：驅動是否支援 WPA3（WPA3-only 熱點對舊網卡不相容）
8. **頻段相容**：網卡是否支援熱點使用的頻段
9. **DHCP**：Wi-Fi 是否被設成固定 IP（熱點只發 DHCP）
10. **VPN 衝突**：Fortinet / Tailscale 是否搶走預設路由
11. **殘留路由**：指向已斷線網卡的無效預設路由
12. **防火牆網路設定檔**
13. **驅動版本／日期**：判斷是否為 25H2 上已知的舊驅動問題
14. **網域與企業無線原則**：是否加入網域、`AllowUserToAddProfiles` 是否被關閉、無線 GPO 機碼、Intune/MDM 管理狀態
15. **第三方無線用戶端軟體**

### 25H2 專屬處理

| 項目 | 說明 |
|---|---|
| `AllowUserToAddProfiles` 解析 | 25H2 的 `netsh wlan show settings` 常**不輸出**英文鍵名；改以「英文字串 → 繁中在地化字串 → 登錄檔 `Wlansvc\Config`」三層 fallback 解析 |
| VBS / HVCI | 透過 `root\Microsoft\Windows\DeviceGuard` 讀取；8 GB 機器上 VBS 會佔 1~2 GB |
| 驅動老舊判斷 | Intel 驅動主版本 < 23.x，或驅動日期超過 3 年，即標記為老舊 |

## 可自動修復的項目（`-Fix`）

| 症狀 | 修復動作 |
| --- | --- |
| 網卡被停用 | `Enable-NetAdapter` |
| WlanSvc 未執行 | 設為自動並啟動 |
| 無線電被關閉 | 開啟介面與 `wlan autoconfig` |
| 省電導致斷線 | 關閉網卡省電／設為最高效能 |
| 固定 IP | 改回 DHCP 並重設 DNS |
| 殘留路由 | 移除無效預設路由並更新租約 |
| 需要重掃 | 觸發 Wi-Fi 重新掃描 |
| 需連線 | 以 UTF-8 profile 匯入並連線（支援中文／全形 SSID） |

## 本機實際案例（已診斷）

- 手機：小米 `2311DRK48G`（`duchamp_global`，MTK），熱點 SSID = **「哈哈哈！你沒有網路」**
- 筆電：`Intel(R) Wireless-AC 9560`（支援 2.4G/5G，**不支援 6GHz**）
- **主因**：熱點 SSID 含 **中文＋全形標點「！」**。Windows 端 SSID 比對／netsh 傳參在非 ASCII 全形字元上極易失敗 → 出現「看得到熱點、輸入密碼也連不上」。工具改以 **UTF-8 profile XML 匯入** 的方式繞過此問題。
- **次因**：Wi-Fi 已斷線但仍殘留預設路由 `0.0.0.0/0 -> 192.168.190.1` 與 `192.168.190.0/24`，會讓連線後無法上網。
- **環境因素**：Fortinet SSL VPN 虛擬網卡與 Tailscale 同時存在，企業 VPN 常封鎖外部無線網路。

### 建議處理順序

1. **手機端**：把熱點 SSID 改成純英文數字（例如 `EddieHotspot`）、安全性設 `WPA2`、頻段設 `2.4GHz`、可連線裝置上限設 `≥ 1`
2. **筆電端**：先中斷 Fortinet VPN（Tailscale 可保留）
3. **更新無線驅動**（本機實測為 22.130.0.5 / 2022-03-15，已 1653 天未更新）→ 至 [Intel 無線驅動下載頁](https://www.intel.com/content/www/us/en/download/19351/) 或筆電官網更新 AC 9560 驅動至 23.x 以上
4. 以系統管理員執行：`tools\fix_hotspot.bat -Fix -Psk 你的密碼`
5. 若仍失敗：`netsh wlan show networks mode=bssid` 確認是否掃到熱點

### 本機環境實測數據（Windows 11 25H2)

| 項目 | 實測值 | 判讀 |
|---|---|---|
| OS | Windows 11 專業版 25H2 (build 26200.9168) | 可套用無線 GPO |
| VBS / HVCI | Running / True | 企業機標配，佔用 1~2 GB |
| 記憶體 | 已用 92%（可用 0.62 GB / 共 7.79 GB） | **高壓**，影響無線驅動重試 |
| 無線驅動 | Intel 22.130.0.5（2022-03-15，1653 天） | **偏舊**，25H2 上為已知風險 |
| 網域 | ndb.com.tw | 未偵測到封鎖 profile 匯入的 GPO |

## 網域／企業機（GPO）特別注意

若筆電是**公司網域機**（例如 `MW-EDDIE.ndb.com.tw`），熱點連不上往往與無線硬體無關，而是**企業原則**造成：

| 檢測項目 | 意義 | 若受限的影響 |
|---|---|---|
| `加入網域 = True` | 受公司 GPO 管理 | GPO 可能覆寫本機 Wi-Fi 設定 |
| `AllowUserToAddProfiles = No` | 不允許使用者新增 Wi-Fi 設定檔 | **`netsh wlan add profile` 一定失敗**，本工具的 UTF-8 profile 匯入也無法運作 |
| 無線相關 GPO 機碼 | `GPTWirelessPolicy` / `WlanSvc\GP` 有值 | 可能鎖定加密類型、限制可連線網路 |
| `Intune/MDM = True` | 裝置受 MDM 管理 | MDM 的 Wi-Fi 政策可能還原／刪除手動設定檔 |

**因應做法（依序嘗試）**

1. 先以 **系統匣 Wi-Fi 清單手動點選熱點**並輸入密碼 — 這條路徑繞過 profile 匯入，最不受 GPO 限制
2. 若出現「您的 IT 系統管理員已封鎖此網路」→ 確認是公司政策封鎖，需洽 IT 放行
3. 檢查 GPO：`gpresult /h gpresult.html`，看「無線網路 (IEEE 802.11) 原則」章節
4. 若只是本機原則擋住且你有管理員權限，可檢查：
   ```
   reg query "HKLM\SOFTWARE\Policies\Microsoft\Windows\WlanSvc"
   netsh wlan show settings
   ```

> 注意：**不建議**擅自修改公司 GPO 或登錄檔來繞過政策，可能違反公司資安規定。優先找 IT 處理。

## 注意事項

- 修復動作需要**系統管理員權限**；診斷多數免管理員即可。
- 工具**不會自動關閉 VPN**，只會提示，避免中斷公司網路。
- `-Psk` 密碼僅用於產生暫存 profile 檔，該檔在連線後會立刻刪除。
- 手機側檢查需 `adb` 與「USB 偵錯授權」；沒有 adb 也能單獨完成筆電側診斷。
