#Requires -Version 5.1
<#
.SYNOPSIS
    hotpot / Win11 laptop connectivity doctor (optional USB-debug + adb cross-check).

.DESCRIPTION
    Checks the 12 most common causes of "phone hotspot is on but laptop cannot connect".
    With -Fix it repairs what is safe to repair (requires Administrator).

.PARAMETER Ssid
    Target hotspot SSID. If omitted, it is read from the phone via adb.

.PARAMETER Fix
    Apply safe, reversible repairs (default: diagnose only).

.PARAMETER Connect
    Try to connect to the target SSID after diagnostics.

.PARAMETER Band
    Expected band: Auto / 2.4 / 5.

.PARAMETER AdbPath
    Path to adb.exe. Auto-detected from PATH or common install locations.

.PARAMETER ReportPath
    Write the diagnostic result as a JSON report.
    When -WordReport is used without -ReportPath, defaults to .\logs\hotspot_report.json.

.PARAMETER WordReport
    Also convert the JSON report into a Word (.docx) document.
    Requires -ReportPath (or the default is used). Uses convert_report_to_word.ps1.

.PARAMETER WordPath
    Target .docx path for -WordReport. Defaults to the JSON path with a .docx extension.

.PARAMETER OpenWord
    Open the generated Word document after conversion (implies -WordReport).

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\tools\fix_hotspot.ps1

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\tools\fix_hotspot.ps1 -Fix -Band 2.4 -ReportPath .\logs\hotspot.json

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File .\tools\fix_hotspot.ps1 -Fix -WordReport -OpenWord

.NOTES
    - Repairs (adapter/service/route/DHCP) need Administrator rights.
    - VPN is never disabled automatically; only reported.
    - -WordReport needs Microsoft Word installed (uses Word COM).
#>
[CmdletBinding()]
param(
    [string]$Ssid,
    [switch]$Fix,
    [switch]$Connect,
    [ValidateSet('Auto', '2.4', '5')]
    [string]$Band = 'Auto',
    [string]$AdbPath,
    [string]$ReportPath,
    [string]$Psk,
    [switch]$HiddenSsid,
    [switch]$WordReport,
    [string]$WordPath,
    [switch]$OpenWord
)

$ErrorActionPreference = 'Continue'
$script:Findings = New-Object System.Collections.Generic.List[object]
$script:Actions  = New-Object System.Collections.Generic.List[string]

# -OpenWord implies -WordReport
if ($OpenWord) { $WordReport = [switch]$true }

# -WordReport needs a JSON report; fall back to .\logs\hotspot_report.json
$script:WordConvScript = Join-Path $PSScriptRoot 'convert_report_to_word.ps1'
if ($WordReport) {
    if (-not $ReportPath) {
        $logDir = Join-Path (Split-Path -Parent $PSScriptRoot) 'logs'
        if (-not (Test-Path -LiteralPath $logDir)) {
            New-Item -ItemType Directory -Path $logDir -Force | Out-Null
        }
        $ReportPath = Join-Path $logDir 'hotspot_report.json'
    }
    if (-not (Test-Path -LiteralPath $script:WordConvScript)) {
        Write-Host "  [!] 找不到轉檔腳本，將只輸出 JSON：$($script:WordConvScript)" -ForegroundColor Yellow
        $WordReport = [switch]$false
    }
}

# Make Chinese output render correctly in legacy consoles
try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    $OutputEncoding = [System.Text.Encoding]::UTF8
} catch { }

function Add-Finding {
    param(
        [ValidateSet('OK', 'WARN', 'FAIL', 'INFO')][string]$Level,
        [string]$Area,
        [string]$Detail,
        [string]$Advice
    )
    $script:Findings.Add([pscustomobject]@{
        Level  = $Level
        Area   = $Area
        Detail = $Detail
        Advice = $Advice
    })
}

function Write-Head([string]$Text) {
    Write-Host ''
    Write-Host ('=' * 74) -ForegroundColor DarkCyan
    Write-Host "  $Text" -ForegroundColor Cyan
    Write-Host ('=' * 74) -ForegroundColor DarkCyan
}

function Test-Admin {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole(
        [Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Get-AdbPath {
    if ($AdbPath -and (Test-Path -LiteralPath $AdbPath)) { return (Resolve-Path -LiteralPath $AdbPath).Path }
    $cmd = Get-Command adb -ErrorAction SilentlyContinue
    if ($cmd) { return $cmd.Source }
    $candidates = @(
        "$env:LOCALAPPDATA\Android\Sdk\platform-tools\adb.exe",
        (Join-Path $env:USERPROFILE 'platform-tools\adb.exe'),
        'C:\platform-tools\adb.exe',
        'C:\adb\adb.exe'
    )
    $winget = Join-Path $env:LOCALAPPDATA 'Microsoft\WinGet\Packages'
    if (Test-Path $winget) {
        $hit = Get-ChildItem -Path $winget -Filter 'adb.exe' -Recurse -ErrorAction SilentlyContinue |
               Select-Object -First 1
        if ($hit) { return $hit.FullName }
    }
    foreach ($c in $candidates) { if (Test-Path -LiteralPath $c) { return $c } }
    return $null
}

# ---------------------------------------------------------------- ????(adb)
function Get-PhoneInfo {
    param([string]$Adb)

    $info = [ordered]@{
        Available        = $false
        Model            = $null
        HotspotActive    = $null
        Ssid             = $null
        Band24           = $false
        Band5            = $false
        Band6            = $false
        MaxClients       = $null
        MaxClientsHw     = $null
        Hidden           = $null
        SecurityType     = $null
        ClientIsolation  = $null
        ApInterface      = $null
        Clients          = @()
        WifiEnabled      = $null
        AirplaneMode     = $null
        Channels         = $null
        HasNonAscii      = $false
        HasFullWidth     = $false
    }

    if (-not $Adb) { return $info }

    try {
        $devices = & $Adb devices 2>$null | Select-String -Pattern '\sdevice$'
        if (-not $devices) { return $info }
        $info.Available = $true
    } catch { return $info }

    function Adb-Shell([string]$Cmd) {
        try { return (& $Adb shell $Cmd 2>$null | Out-String) } catch { return '' }
    }

    # SSID / 中文熱點名稱必須以 UTF-8 解碼，否則會拿到亂碼而無法比對
    function Adb-ShellUtf8([string]$Cmd) {
        try {
            $psi = New-Object System.Diagnostics.ProcessStartInfo
            $psi.FileName = $Adb
            $psi.Arguments = "shell $Cmd"
            $psi.RedirectStandardOutput = $true
            $psi.RedirectStandardError = $true
            $psi.UseShellExecute = $false
            $psi.CreateNoWindow = $true
            $psi.StandardOutputEncoding = [System.Text.Encoding]::UTF8
            $proc = [System.Diagnostics.Process]::Start($psi)
            $text = $proc.StandardOutput.ReadToEnd()
            $proc.WaitForExit()
            return $text
        } catch { return '' }
    }

    $model = Adb-Shell 'getprop ro.product.model'
    if ($model) { $info.Model = $model.Trim() }

    $props = Adb-Shell 'getprop'
    foreach ($line in ($props -split "`n")) {
        if ($line -match '\[(ro\.vendor\.wifi\.sap\.interface)\]:\s*\[(.*?)\]') { $info.ApInterface = $Matches[2] }
    }

    # Targeted greps keep the payload tiny (full dumpsys wifi is ~57k lines on MIUI)
    $dump = Adb-ShellUtf8 'dumpsys wifi'

    if ($dump) {
        if ($dump -match '(?m)^\s*Wi-Fi is (disabled|enabled)\s*$') {
            $info.WifiEnabled = ($Matches[1] -eq 'enabled')
        }
        if ($dump -match '(?m)^\s*AirplaneModeOn\s+(?<v>true|false)') {
            $info.AirplaneMode = ($Matches['v'].Value -eq 'true')
        }

        # Use the LAST AP_CONFIG record: it reflects the most recent hotspot configuration
        $apConfigs = [regex]::Matches(
            $dump,
            'what=CMD_UPDATE_AP_CONFIG[^\r\n]*?ssid\s*=\s*"(?<s>[^"\r\n]*)"(?<rest>.{0,1600})',
            [System.Text.RegularExpressions.RegexOptions]::Singleline)

        if ($apConfigs.Count -gt 0) {
            $last = $apConfigs[$apConfigs.Count - 1]
            $info.Ssid = $last.Groups['s'].Value.Trim()
            $rest = $last.Groups['rest'].Value
            if ($rest -match 'HiddenSsid\s*=\s*(?<v>true|false)') { $info.Hidden = ($Matches['v'] -eq 'true') }
            if ($rest -match 'SecurityType\s*=\s*(?<n>\d+)') { $info.SecurityType = [int]$Matches['n'] }
            if ($rest -match 'MaxClient\s*=\s*(?<n>\d+)') { $info.MaxClients = [int]$Matches['n'] }
            if ($rest -match 'Channels\s*=\s*\{(?<c>[^\}]*)\}') { $info.Channels = $Matches['c'].Trim() }
            if ($rest -match 'mIsClientIsolationEnabled\s*=\s*(?<v>true|false)') {
                $info.ClientIsolation = ($Matches['v'] -eq 'true')
            }
        }

        # Detect non-ASCII / full-width characters in the SSID (common cause of connect failures on Windows)
        if ($info.Ssid) {
            $info.HasNonAscii = ($info.Ssid -match '[^\x20-\x7E]')
            $info.HasFullWidth = ($info.Ssid -match '[\uFF01-\uFF5E\u3000]')
        }

        # Hardware capability
        $m = [regex]::Match($dump, 'MaximumSupportedClientNumber=(?<n>\d+)')
        if ($m.Success) { $info.MaxClientsHw = [int]$m.Groups['n'].Value }

        foreach ($pair in @(
            @{ Key = 'SupportedChannelListIn24g'; Prop = 'Band24' },
            @{ Key = 'SupportedChannelListIn5g';  Prop = 'Band5'  },
            @{ Key = 'SupportedChannelListIn6g';  Prop = 'Band6'  }
        )) {
            $mm = [regex]::Match($dump, [regex]::Escape($pair.Key) + '\[(?<v>[^\]]*)\]')
            if ($mm.Success -and $mm.Groups['v'].Value.Trim()) { $info.($pair.Prop) = $true }
        }

        # Latest SoftApManagers count tells whether the hotspot is currently running
        $managers = [regex]::Matches($dump, 'num SoftApManagers:(?<n>\d+)')
        if ($managers.Count -gt 0) {
            $info.HotspotActive = ([int]$managers[$managers.Count - 1].Groups['n'].Value -gt 0)
        }
    }

    $tethered = Adb-Shell 'dumpsys tethering'
    if ($tethered -match 'Tethering is not active|No tethered') { $info.HotspotActive = $false }
    elseif ($tethered -match 'WifiTethering|TETHERING_WIFI|SoftAp') { $info.HotspotActive = $true }

    # Connected clients as seen by the phone (best effort; ARP table)
    $neigh = Adb-Shell 'ip neigh'
    if ($neigh) {
        foreach ($l in ($neigh -split "`n")) {
            if ($l -match '^(?<ip>\d+\.\d+\.\d+\.\d+)\s+dev\s+(?<dev>\S+).*lladdr\s+(?<mac>[0-9a-f:]{17})') {
                $info.Clients += [pscustomobject]@{ IP = $Matches['ip']; Dev = $Matches['dev']; MAC = $Matches['mac'] }
            }
        }
    }



    return $info
}
# ---------------------------------------------------------------- 蝑?湔炎??
function Get-WifiAdapter {
    Get-NetAdapter -ErrorAction SilentlyContinue |
        Where-Object { $_.InterfaceDescription -match 'Wireless|Wi-Fi|WLAN|802\.11' -and $_.InterfaceDescription -notmatch 'Virtual|Direct' } |
        Select-Object -First 1
}

function Get-WifiRadioState {
    # netsh 輸出在中文系統為 CP950，直接比對中文易亂碼；改以 true/false 行序判斷無線電開關
    $raw = & netsh wlan show interfaces 2>$null | Out-String
    $state = [ordered]@{ SoftwareOn = $null; HardwareOn = $null; ConnectedSsid = $null; Channel = $null; Band = $null }
    if (-not $raw) { return [pscustomobject]$state }

    $radioLines = @(($raw -split "`r?`n") | Where-Object { $_ -match '\b(true|false)\b' })
    if ($radioLines.Count -ge 1) { $state.SoftwareOn = ($radioLines[0] -match 'true') }
    if ($radioLines.Count -ge 2) { $state.HardwareOn = ($radioLines[1] -match 'true') }

    if ($raw -match 'SSID\s*:\s*(?<v>.+)') { $state.ConnectedSsid = $Matches['v'].Trim() }
    if ($raw -match 'Channel\s*:\s*(?<v>\d+)') { $state.Channel = [int]$Matches['v'] }
    if ($raw -match 'Band\s*:\s*(?<v>[0-9.]+\s*GHz|\S+)') { $state.Band = $Matches['v'].Trim() }
    return [pscustomobject]$state
}

function Get-SystemHealth {
    <#
      Windows 11 Pro + domain machines usually have VBS/HVCI enabled by policy.
      On an 8 GB laptop, VBS can consume 1-2 GB, which increases memory pressure
      and can make the Wi-Fi driver's reconnect attempts slower / less reliable.
      Also reports the OS build so 25H2-specific behaviour is visible.
    #>
    $h = [ordered]@{
        Caption        = $null
        Build          = $null
        DisplayVersion = $null
        VbsStatus      = $null
        HvciEnabled    = $null
        CredentialGuard = $null
        TotalGB        = $null
        FreeGB         = $null
        UsedPercent    = $null
        MemoryPressure = $null
    }

    try {
        $os = Get-CimInstance Win32_OperatingSystem -ErrorAction Stop
        $h.Caption = $os.Caption
        $h.Build = $os.BuildNumber
        $h.TotalGB = [math]::Round($os.TotalVisibleMemorySize / 1MB, 2)
        $h.FreeGB = [math]::Round($os.FreePhysicalMemory / 1MB, 2)
        if ($h.TotalGB -gt 0) {
            $h.UsedPercent = [math]::Round((($h.TotalGB - $h.FreeGB) / $h.TotalGB) * 100, 1)
        }
    } catch { }

    # DisplayVersion (e.g. 25H2) lives in the registry
    try {
        $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction Stop
        if ($cv.DisplayVersion) { $h.DisplayVersion = $cv.DisplayVersion }
        elseif ($cv.ReleaseId) { $h.DisplayVersion = $cv.ReleaseId }
    } catch { }

    # Device Guard / VBS status via CIM
    try {
        $dg = Get-CimInstance -Namespace 'root\Microsoft\Windows\DeviceGuard' `
            -ClassName 'Win32_DeviceGuard' -ErrorAction Stop
        $code = $dg.VirtualizationBasedSecurityStatus
        $h.VbsStatus = switch ($code) {
            0 { 'Not enabled' }
            1 { 'Enabled but not running' }
            2 { 'Running' }
            default { "Unknown($code)" }
        }
        $h.HvciEnabled = ($dg.SecurityServicesRunning -contains 2)
        $h.CredentialGuard = ($dg.SecurityServicesRunning -contains 1)
    } catch { }

    if ($h.UsedPercent -ne $null) {
        if ($h.UsedPercent -ge 90) { $h.MemoryPressure = 'High' }
        elseif ($h.UsedPercent -ge 75) { $h.MemoryPressure = 'Medium' }
        else { $h.MemoryPressure = 'Low' }
    }

    return [pscustomobject]$h
}

function Get-WlanDriverDetail {
    <#
      Reads driver version/date for the Wi-Fi adapter. On Windows 11 25H2, old
      Intel drivers (notably 22.x for AC 9560) are a known cause of
      "network visible but association fails" behaviour.
    #>
    param($Adapter)

    $d = [ordered]@{
        Name    = $null
        Version = $null
        Date    = $null
        Provider = $null
        AgeDays = $null
        LooksOld = $false
        Note    = $null
    }
    if (-not $Adapter) { return [pscustomobject]$d }

    try {
        $drv = Get-CimInstance Win32_PnPSignedDriver -ErrorAction Stop |
               Where-Object { $_.DeviceName -eq $Adapter.InterfaceDescription } |
               Select-Object -First 1
        if ($drv) {
            $d.Name = $drv.DeviceName
            $d.Version = $drv.DriverVersion
            $d.Provider = $drv.DriverProviderName
            if ($drv.DriverDate) {
                $dt = [datetime]$drv.DriverDate
                $d.Date = $dt.ToString('yyyy-MM-dd')
                $d.AgeDays = [int]((Get-Date) - $dt).TotalDays
            }
        }
    } catch { }

    # Heuristics: Intel Wireless-AC 9xxx families on 25H2 want 23.x or newer
    if ($d.Version) {
        if ($d.Name -match 'Intel' -and $d.Version -match '^(\d+)\.' ) {
            $major = [int]$Matches[1]
            if ($major -lt 23) {
                $d.LooksOld = $true
                $d.Note = "Intel 無線驅動主版本 $major.x 偏舊，25H2 上已知可能造成「看得到熱點但關聯失敗」"
            }
        }
        if ($d.AgeDays -ne $null -and $d.AgeDays -gt 1095) {
            $d.LooksOld = $true
            if ($d.Note) { $d.Note += '；' } else { $d.Note = '' }
            $d.Note += "驅動已超過 3 年未更新（$($d.AgeDays) 天）"
        }
    }

    return [pscustomobject]$d
}

function Test-DomainPolicy {
    <#
      Domain-joined corporate laptops frequently block Wi-Fi profile import through:
        - WLAN Media/Policy Group Policy (WLAN policy blocks "add profile")
        - "Allow only Group Policy profiles" (AllowList / deny all user profiles)
        - netsh wlan show settings -> profile add/connection restrictions
      This function reports what would stand in the way of Connect-Hotspot.
    #>
    $r = [ordered]@{
        IsDomainJoined = $false
        Domain         = $null
        AllowUserProfiles = $null
        ShowDeniedNetworks = $null
        GpoWirelessKeys = @()
        WlanServiceProfilePolicy = @()
        ThirdPartyWlanClients = @()
        ManagedByIntune = $false
        Notes = @()
    }

    try {
        $cs = Get-CimInstance Win32_ComputerSystem -ErrorAction Stop
        $r.IsDomainJoined = [bool]$cs.PartOfDomain
        $r.Domain = $cs.Domain
    } catch { }

    # netsh wlan show settings exposes the "allow user profiles" switches.
    # NOTE: On Windows 11 25H2 (build 26200+) the English key names are often NOT
    # printed at all; we therefore fall back to registry + localized patterns.
    try {
        $set = & netsh wlan show settings 2>$null | Out-String
        if ($set -match 'AllowUserToAddProfiles\s*[:=]\s*(?<v>\S+)') { $r.AllowUserProfiles = $Matches['v'].Trim() }
        if ($set -match 'ShowDeniedNetworks\s*[:=]\s*(?<v>\S+)') { $r.ShowDeniedNetworks = $Matches['v'].Trim() }

        # Localized (zh-TW) lines, e.g. "允許使用者新增設定檔 : 是"
        if (-not $r.AllowUserProfiles -and
            $set -match '(?m)^\s*[^\r\n:]*允許[^\r\n:]*設定檔[^\r\n:]*[:：]\s*(?<v>是|否)\s*$') {
            $r.AllowUserProfiles = $(if ($Matches['v'] -eq '是') { 'Yes' } else { 'No' })
        }
        # Generic: any "add profile" style line
        if (-not $r.AllowUserProfiles -and
            $set -match '(?im)^\s*[^\r\n:]*add[^\r\n:]*profile[^\r\n:]*[:：]\s*(?<v>yes|no)\s*$') {
            $r.AllowUserProfiles = $Matches['v'].Trim()
        }

        foreach ($m in [regex]::Matches($set, '(?im)^\s*(?<k>[A-Za-z][A-Za-z0-9]*)\s+:\s+(?<v>yes|no|true|false)\s*$')) {
            $r.WlanServiceProfilePolicy += ("{0}={1}" -f $m.Groups['k'].Value, $m.Groups['v'].Value)
        }
        if ($set -match '(?im)(third[-\s]?party|Intel\s+PROSet|vendor)\s+.*(enabled|yes)') {
            $r.ThirdPartyWlanClients += $Matches[0].Trim()
        }
    } catch { }

    # Registry fallback for the WLAN service policy (present even on 25H2)
    foreach ($reg in @(
        @{ Path = 'HKLM:\SOFTWARE\Microsoft\Wlansvc\Config'; Name = 'AllowUserToAddProfiles' },
        @{ Path = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WlanSvc'; Name = 'AllowUserToAddProfiles' }
    )) {
        if ($r.AllowUserProfiles) { break }
        try {
            if (Test-Path $reg.Path) {
                $v = (Get-ItemProperty -Path $reg.Path -Name $reg.Name -ErrorAction Stop).($reg.Name)
                if ($null -ne $v) { $r.AllowUserProfiles = $(if ([int]$v -eq 1) { 'Yes' } else { 'No' }) }
                $r.WlanServiceProfilePolicy += ("{0}\{1}={2}" -f ($reg.Path -replace '^HKLM:\\', ''), $reg.Name, $v)
            }
        } catch { }
    }

    # Group Policy wireless (WLAN) settings live under the Wireless registry hives
    foreach ($path in @(
        'HKLM:\SOFTWARE\Policies\Microsoft\Windows\Wireless\GPTWirelessPolicy',
        'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WlanSvc\GP',
        'HKLM:\SOFTWARE\Policies\Microsoft\Windows\WlanSvc'
    )) {
        if (Test-Path $path) {
            try {
                $props = Get-ItemProperty -Path $path -ErrorAction Stop
                foreach ($p in $props.PSObject.Properties) {
                    if ($p.Name -like 'PS*') { continue }
                    $r.GpoWirelessKeys += ("{0}\{1} = {2}" -f ($path -replace '^HKLM:\\', ''), $p.Name, $p.Value)
                }
            } catch { }
        }
    }

    # Intune / MDM managed device check
    try {
        $mdm = Get-CimInstance -Namespace 'root\cimv2\mdm\dmmap' -ClassName 'MDM_DevDetail_Ext01' -ErrorAction Stop
        if ($mdm) { $r.ManagedByIntune = $true }
    } catch { }

    if ($r.IsDomainJoined) {
        $r.Notes += "電腦已加入網域 '$($r.Domain)'，企業 GPO 可能限制 Wi-Fi 設定檔的匯入"
    }
    if ($r.AllowUserProfiles -and $r.AllowUserProfiles -match '(?i)no|false') {
        $r.Notes += 'netsh 回報不允許使用者新增 Wi-Fi 設定檔（AllowUserToAddProfiles=No）→ profile 匯入會失敗'
    }
    if ($r.GpoWirelessKeys.Count -gt 0) {
        $r.Notes += '偵測到無線相關 GPO 機碼（見 GpoWirelessKeys），可能覆寫本機 Wi-Fi 設定'
    }
    if ($r.ThirdPartyWlanClients.Count -gt 0) {
        $r.Notes += '偵測到第三方無線用戶端軟體，可能接管 Wi-Fi 連線流程'
    }

    return [pscustomobject]$r
}

function Test-HotspotProfile {
    param([string]$TargetSsid)
    $raw = & netsh wlan show profiles 2>$null | Out-String
    $names = @()
    # 中文版標題為「所有使用者設定檔 :」，以「:+空白+名稱」且排除標題關鍵字的方式抓取
    foreach ($line in ($raw -split "`r?`n")) {
        if ($line -match '^\s*\S.*?:\s*(?<n>\S.*?)\s*$') {
            $candidate = $Matches['n'].Trim()
            if ($candidate -and
                $candidate -notmatch '^<?' -and
                $candidate -notmatch '^\s*$') {
                $names += $candidate
            }
        }
    }
    $names = @($names | Where-Object { $_ -and $_.Length -gt 0 } | Select-Object -Unique)
    $exact = $false
    $similar = @()
    if ($TargetSsid) {
        foreach ($n in $names) {
            if ($n -ceq $TargetSsid) { $exact = $true }
            elseif ($n -ieq $TargetSsid) { $similar += "大小寫不同：'$n'" }
            elseif (($n -replace '[\s\u3000]', '') -ieq ($TargetSsid -replace '[\s\u3000]', '')) {
                $similar += "含空白/全形差異：'$n'"
            }
        }
    }
    return [pscustomobject]@{ Profiles = $names; Exact = $exact; Similar = $similar }
}

function Get-SavedProfileDetail {
    param([string]$SsidName)
    if (-not $SsidName) { return $null }
    $raw = & netsh wlan show profile name="$SsidName" key=clear 2>$null | Out-String
    if (-not $raw) { return $null }
    $d = [ordered]@{ Auth = $null; Cipher = $null; Key = $null }
    # 以英文關鍵字優先，中文版介面則以「: 值」的欄位順序推斷
    $authLine = ($raw -split "`r?`n") | Where-Object { $_ -match 'Authentication|WPA|WEP|open' } | Select-Object -First 1
    if ($authLine) { $d.Auth = ($authLine -split ':', 2)[-1].Trim() }
    $cipherLine = ($raw -split "`r?`n") | Where-Object { $_ -match 'Cipher|CCMP|TKIP|GCMP' } | Select-Object -First 1
    if ($cipherLine) { $d.Cipher = ($cipherLine -split ':', 2)[-1].Trim() }
    $keyLine = ($raw -split "`r?`n") | Where-Object { $_ -match 'Key Content|Key\s*:' } | Select-Object -First 1
    if ($keyLine) { $d.Key = ($keyLine -split ':', 2)[-1].Trim() }
    return [pscustomobject]$d
}

function Test-DhcpConfig {
    param($Adapter)
    $result = [ordered]@{ IsDhcp = $true; Detail = @() }
    if (-not $Adapter) { return [pscustomobject]$result }
    try {
        $ip = Get-NetIPInterface -InterfaceIndex $Adapter.ifIndex -AddressFamily IPv4 -ErrorAction Stop
        if ($ip.Dhcp -ne 'Enabled') {
            $result.IsDhcp = $false
            $result.Detail += 'IPv4 為固定 IP（未使用 DHCP）'
        }
    } catch { }
    try {
        $dns = Get-DnsClientServerAddress -InterfaceIndex $Adapter.ifIndex -AddressFamily IPv4 -ErrorAction Stop
        if ($dns.ServerAddresses.Count -gt 0) {
            $result.Detail += ("自訂 DNS：" + ($dns.ServerAddresses -join ', '))
        }
    } catch { }
    return [pscustomobject]$result
}



function Test-VpnConflict {
    $vpns = Get-NetAdapter -ErrorAction SilentlyContinue |
        Where-Object { $_.InterfaceDescription -match 'VPN|Fortinet|Tailscale|WireGuard|OpenVPN|TAP|WAN Miniport' -and $_.Status -eq 'Up' }
    $result = [ordered]@{ ActiveVpns = @(); DefaultRouteViaVpn = $false }
    foreach ($v in $vpns) { $result.ActiveVpns += "$($v.Name) [$($v.InterfaceDescription)]" }
    try {
        $routes = Get-NetRoute -DestinationPrefix '0.0.0.0/0' -ErrorAction Stop
        foreach ($r in $routes) {
            $ad = Get-NetAdapter -InterfaceIndex $r.ifIndex -ErrorAction SilentlyContinue
            if ($ad -and $ad.InterfaceDescription -match 'VPN|Fortinet|Tailscale|WireGuard|OpenVPN') {
                $result.DefaultRouteViaVpn = $true
            }
        }
    } catch { }
    return [pscustomobject]$result
}


function Test-OrphanRoute {
    # Hotspot typical subnets: 192.168.43.x / 192.168.190.x / 192.168.232.x / ICS 192.168.137.x
    $hotspotNets = @('192.168.43.0/24', '192.168.190.0/24', '192.168.232.0/24', '192.168.137.0/24')
    $orphan = @()
    foreach ($r in (Get-NetRoute -DestinationPrefix '0.0.0.0/0' -ErrorAction SilentlyContinue)) {
        $ad = Get-NetAdapter -InterfaceIndex $r.ifIndex -ErrorAction SilentlyContinue
        if ($ad -and ($ad.InterfaceDescription -match 'Wireless|Wi-Fi') -and $ad.Status -ne 'Up') {
            $orphan += "介面 $($ad.Name) 已斷線但仍有預設路由 0.0.0.0/0 -> $($r.NextHop)"
        }
    }
    foreach ($net in $hotspotNets) {
        foreach ($r in (Get-NetRoute -DestinationPrefix $net -ErrorAction SilentlyContinue)) {
            $ad = Get-NetAdapter -InterfaceIndex $r.ifIndex -ErrorAction SilentlyContinue
            if ($ad) { $orphan += "殘留路由 $net 指向 $($ad.Name) (status=$($ad.Status))" }
        }
    }
    return $orphan
}

function Get-WlanDriverWpa3 {
    try {
        $raw = & netsh wlan show drivers 2>$null | Out-String
        $hits = @()
        foreach ($m in [regex]::Matches($raw, '(?im)(WPA3[^\r\n]*)')) { $hits += $m.Value.Trim() }
        return $hits
    } catch { return @() }
}



# ------------------------------------------------------------------ FIX ACTIONS
function Connect-Hotspot {
    <#
      Connecting to a hotspot whose SSID contains CJK / full-width characters is
      unreliable through "netsh wlan connect name=". The robust path is:
        1) write a profile XML file encoded as UTF-8 (no BOM issues for netsh)
        2) import it with "netsh wlan add profile"
        3) connect by name
      Returns $true when the adapter reports the target SSID afterwards.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$SsidName,
        [Parameter(Mandatory = $true)][string]$InterfaceName,
        [string]$Key,
        [switch]$Hidden
    )

    $safeName = ($SsidName -replace '[^\w\.\-]', '_')
    $xmlPath = Join-Path $env:TEMP ("hotspot_profile_{0}.xml" -f $safeName)
    $escaped = [System.Security.SecurityElement]::Escape($SsidName)

    if ($Key) {
        $security = @"
    <authEncryption>
      <authentication>WPA2PSK</authentication>
      <encryption>AES</encryption>
      <useOneX>false</useOneX>
    </authEncryption>
    <sharedKey>
      <keyType>passPhrase</keyType>
      <protected>false</protected>
      <keyMaterial>$([System.Security.SecurityElement]::Escape($Key))</keyMaterial>
    </sharedKey>
"@
    } else {
        $security = @"
    <authEncryption>
      <authentication>WPA2PSK</authentication>
      <encryption>AES</encryption>
      <useOneX>false</useOneX>
    </authEncryption>
"@
    }

    $hiddenTag = ''
    if ($Hidden) { $hiddenTag = '<nonBroadcast>true</nonBroadcast>' }

    $xml = @"
<?xml version="1.0" encoding="UTF-8"?>
<WLANProfile xmlns="http://www.microsoft.com/networking/WLAN/profile/v1">
  <name>$escaped</name>
  <SSIDConfig>
    <SSID>
      <name>$escaped</name>
    </SSID>
    $hiddenTag
  </SSIDConfig>
  <connectionType>ESS</connectionType>
  <connectionMode>auto</connectionMode>
  <MSM>
    <security>
$security
    </security>
  </MSM>
</WLANProfile>
"@

    try {
        [System.IO.File]::WriteAllText($xmlPath, $xml, (New-Object System.Text.UTF8Encoding($false)))
        & netsh wlan add profile filename="$xmlPath" interface="$InterfaceName" user=all 2>&1 | Out-Null
        Start-Sleep -Milliseconds 400
        & netsh wlan connect name="$SsidName" ssid="$SsidName" interface="$InterfaceName" 2>&1 | Out-Null

        for ($i = 0; $i -lt 10; $i++) {
            Start-Sleep -Seconds 1
            $st = Get-WifiRadioState
            if ($st.ConnectedSsid -and $st.ConnectedSsid -ieq $SsidName) { return $true }
        }
        return $false
    } finally {
        Remove-Item -LiteralPath $xmlPath -Force -ErrorAction SilentlyContinue
    }
}

function Invoke-FixActions {
    param($Adapter, $RadioState, $DhcpInfo, $OrphanRoutes, $TargetSsid, $Psk, $HiddenSsid)

    if (-not (Test-Admin)) {
        Write-Host '  [X] 修復需要系統管理員權限，請以「以系統管理員身分執行」重跑。' -ForegroundColor Red
        return
    }

    # 1) Adapter disabled -> enable
    if ($Adapter -and $Adapter.Status -eq 'Disabled') {
        try {
            Enable-NetAdapter -Name $Adapter.Name -Confirm:$false
            $script:Actions += "已啟用無線網卡：$($Adapter.Name)"
            Write-Host "  [v] 已啟用無線網卡 $($Adapter.Name)" -ForegroundColor Green
        } catch { Write-Host "  [X] 啟用網卡失敗：$($_.Exception.Message)" -ForegroundColor Red }
    }

    # 2) WlanSvc not running -> start + automatic
    $wlan = Get-Service -Name WlanSvc -ErrorAction SilentlyContinue
    if ($wlan -and $wlan.Status -ne 'Running') {
        try {
            Set-Service -Name WlanSvc -StartupType Automatic
            Start-Service -Name WlanSvc
            $script:Actions += '已啟動 WLAN AutoConfig (WlanSvc) 服務'
            Write-Host '  [v] 已啟動 WlanSvc' -ForegroundColor Green
        } catch { Write-Host "  [X] 啟動 WlanSvc 失敗：$($_.Exception.Message)" -ForegroundColor Red }
    }

    # 3) Software radio off -> on
    if ($RadioState -and $RadioState.SoftwareOn -eq $false -and $Adapter) {
        try {
            & netsh interface set interface name="$($Adapter.Name)" admin=enabled | Out-Null
            & netsh wlan set autoconfig enabled=yes interface="$($Adapter.Name)" | Out-Null
            $script:Actions += '已開啟 WLAN 無線電 (autoconfig)'
            Write-Host '  [v] 已開啟 WLAN 無線電' -ForegroundColor Green
        } catch { Write-Host "  [X] 開啟無線電失敗：$($_.Exception.Message)" -ForegroundColor Red }
    }

    # 4) Power saving off (hotspot often dropped by PS mode)
    if ($Adapter) {
        $done = $false
        try {
            $pm = Get-NetAdapterPowerManagement -Name $Adapter.Name -ErrorAction Stop
            if ($pm.DeviceSleepOnDisconnect -ne 'Disabled') {
                Disable-NetAdapterPowerManagement -Name $Adapter.Name -Confirm:$false -ErrorAction Stop
                $script:Actions += '已關閉網卡省電（DeviceSleepOnDisconnect）'
                Write-Host '  [v] 已關閉無線網卡省電' -ForegroundColor Green
                $done = $true
            }
        } catch { }
        if (-not $done) {
            try {
                powercfg /setacvalueindex SCHEME_CURRENT 19cbb8fa-5279-450e-9fac-8a3d5fedd0c1 12bbebe6-58d6-4636-95bb-3217ef867c1a 0 | Out-Null
                powercfg /setdcvalueindex SCHEME_CURRENT 19cbb8fa-5279-450e-9fac-8a3d5fedd0c1 12bbebe6-58d6-4636-95bb-3217ef867c1a 0 | Out-Null
                powercfg /setactive SCHEME_CURRENT | Out-Null
                $script:Actions += '已將無線網卡省電模式設為「最高效能」'
                Write-Host '  [v] 已設定無線網卡為最高效能（電源計劃）' -ForegroundColor Green
            } catch { Write-Host "  [!] 無法調整省電設定：$($_.Exception.Message)" -ForegroundColor Yellow }
        }
    }

    # 5) Static IP -> DHCP
    if ($DhcpInfo -and -not $DhcpInfo.IsDhcp -and $Adapter) {
        try {
            Set-NetIPInterface -InterfaceIndex $Adapter.ifIndex -AddressFamily IPv4 -Dhcp Enabled
            Set-DnsClientServerAddress -InterfaceIndex $Adapter.ifIndex -ResetServerAddresses
            ipconfig /renew | Out-Null
            $script:Actions += '已將 Wi-Fi 改回 DHCP 並重設 DNS'
            Write-Host '  [v] 已改回 DHCP 並重設 DNS' -ForegroundColor Green
        } catch { Write-Host "  [X] 改回 DHCP 失敗：$($_.Exception.Message)" -ForegroundColor Red }
    }

    # 6) Orphan / stale routes -> clean
    if ($OrphanRoutes -and $OrphanRoutes.Count -gt 0) {
        try {
            foreach ($r in (Get-NetRoute -DestinationPrefix '0.0.0.0/0' -ErrorAction SilentlyContinue)) {
                $ad = Get-NetAdapter -InterfaceIndex $r.ifIndex -ErrorAction SilentlyContinue
                if ($ad -and ($ad.InterfaceDescription -match 'Wireless|Wi-Fi') -and $ad.Status -ne 'Up') {
                    Remove-NetRoute -InterfaceIndex $r.ifIndex -DestinationPrefix '0.0.0.0/0' -Confirm:$false -ErrorAction SilentlyContinue
                }
            }
            if ($Adapter -and $Adapter.Status -eq 'Up') { ipconfig /renew "$($Adapter.Name)" | Out-Null }
            $script:Actions += '已清除無效預設路由並更新 DHCP 租約'
            Write-Host '  [v] 已清除無效路由 / 更新租約' -ForegroundColor Green
        } catch { Write-Host "  [!] 清除路由失敗：$($_.Exception.Message)" -ForegroundColor Yellow }
    }

    # 7) Force rescan
    if ($Adapter -and $Adapter.Status -eq 'Up') {
        try {
            & netsh wlan disconnect | Out-Null
            Start-Sleep -Milliseconds 600
            $script:Actions += '已觸發 Wi-Fi 重新掃描'
            Write-Host '  [v] 已觸發 Wi-Fi 重新掃描' -ForegroundColor Green
        } catch { }
    }

    # 8) Connect to target SSID (uses a UTF-8 profile so CJK SSIDs work)
    if ($TargetSsid -and $Adapter) {
        Write-Host "  [*] 嘗試連線熱點：$TargetSsid ..." -ForegroundColor Cyan
        try {
            $ok = Connect-Hotspot -SsidName $TargetSsid -InterfaceName $Adapter.Name -Key $Psk -Hidden:($HiddenSsid) 
            if ($ok) {
                $after = Get-WifiRadioState
                $script:Actions += "已成功連上熱點：$TargetSsid"
                Write-Host "  [v] 已成功連上 $TargetSsid（頻道 $($after.Channel)）" -ForegroundColor Green
            } else {
                Write-Host '  [!] 尚未連上。常見原因：' -ForegroundColor Yellow
                Write-Host '      - 熱點密碼不正確或未提供（可用 -Psk 指定）' -ForegroundColor DarkGray
                Write-Host '      - 手機熱點未開啟（請確認手機端狀態）' -ForegroundColor DarkGray
                Write-Host '      - 手機熱點為 WPA3-only（請改 WPA2/WPA3 混合）' -ForegroundColor DarkGray
            }
        } catch { Write-Host "  [X] 連線失敗：$($_.Exception.Message)" -ForegroundColor Red }
    }
}
# ------------------------------------------------------------------ MAIN
Write-Head '手機熱點 <-> Win11 筆電 連線診斷'
$isAdmin = Test-Admin
if ($isAdmin) {
    Write-Host '  以系統管理員執行：是' -ForegroundColor Green
} else {
    Write-Host '  以系統管理員執行：否（僅能診斷，無法修復）' -ForegroundColor Yellow
}
if ($Fix) {
    Write-Host '  模式：診斷 + 修復'
} else {
    Write-Host '  模式：僅診斷（加上 -Fix 才會修復）'
}

# --- 1. phone side via adb
Write-Head '1. 手機側熱點狀態（USB 偵錯 / adb）'
$adb = Get-AdbPath
$phone = Get-PhoneInfo -Adb $adb
if (-not $adb) {
    Add-Finding INFO '手機側' '找不到 adb.exe，跳過手機側檢查' '可安裝 Google Platform Tools，或改用筆電側結果判斷'
    Write-Host '  [!] 找不到 adb.exe，略過手機側檢查' -ForegroundColor Yellow
} elseif (-not $phone.Available) {
    Add-Finding WARN '手機側' 'adb 已安裝但沒有偵測到已授權的裝置' '確認手機已解鎖，並在 USB 偵錯授權視窗按「允許」'
    Write-Host '  [!] 無已授權的 adb 裝置（請在手機上允許 USB 偵錯）' -ForegroundColor Yellow
} else {
    Write-Host ("  手機型號        : {0}" -f $phone.Model)
    Write-Host ("  AP 介面         : {0}" -f $phone.ApInterface)
    Write-Host ("  熱點 SSID       : {0}" -f $(if ($phone.Ssid) { $phone.Ssid } else { '(未讀到)' }))
    Write-Host ("  Wi-Fi 開關      : {0}" -f $phone.WifiEnabled)
    Write-Host ("  飛航模式        : {0}" -f $phone.AirplaneMode)
    Write-Host ("  隱藏 SSID       : {0}" -f $phone.Hidden)
    Write-Host ("  安全性類型      : {0}" -f $phone.SecurityType)
    Write-Host ("  頻道設定        : {0}" -f $phone.Channels)
    Write-Host ("  可連線裝置上限  : {0} (硬體最大 {1})" -f $phone.MaxClients, $phone.MaxClientsHw)
    Write-Host ("  用戶端隔離      : {0}" -f $phone.ClientIsolation)
    Write-Host ("  支援頻段        : 2.4G={0} 5G={1} 6G={2}" -f $phone.Band24, $phone.Band5, $phone.Band6)
    if ($phone.Clients.Count -gt 0) {
        Write-Host '  手機看到的用戶端：'
        foreach ($c in $phone.Clients) { Write-Host ("    - {0}  ({1}, {2})" -f $c.IP, $c.Dev, $c.MAC) }
    }
    if (-not $Ssid -and $phone.Ssid) {
        $Ssid = $phone.Ssid
        Write-Host "  [i] 自動採用熱點 SSID：$Ssid" -ForegroundColor Cyan
    }
    if ($phone.HotspotActive -eq $true) {
        Add-Finding OK '手機側' "熱點運作中（SSID=$($phone.Ssid)，頻道設定=$($phone.Channels)）" '無'
    } else {
        Add-Finding FAIL '手機側' '手機端熱點目前沒有開啟' '請到「設定 > 網路與網際網路 > 無線基地台與網路共享」開啟熱點'
    }
    if ($phone.HasNonAscii -eq $true) {
        Add-Finding WARN '手機側' "熱點名稱含非 ASCII 字元：$($phone.Ssid)" '建議改成純英文數字（例如 MyHotspot123）以排除 Windows 端編碼/比對問題'
    }
    if ($phone.HasFullWidth -eq $true) {
        Add-Finding FAIL '手機側' '熱點名稱含全形標點（如 ！？，）' '全形字元常導致 Windows 無法正確比對 SSID，造成「輸入密碼也連不上」；請改為半形/純英文名稱'
    }
    if ($phone.Hidden -eq $true) {
        Add-Finding WARN '手機側' '熱點 SSID 設為隱藏' '隱藏 SSID 的熱點不會出現在掃描清單，必須手動輸入名稱才能連線'
    }
    if ($phone.ClientIsolation -eq $true) {
        Add-Finding WARN '手機側' '熱點開啟了「用戶端隔離」' '筆電仍可上網，但裝置之間無法互連；需要互連請關閉'
    }
    if ($phone.MaxClients -eq 0) {
        Add-Finding WARN '手機側' '可連線裝置上限為 0（0 代表由系統決定，通常仍可連線）' '若一直連不上，請把手機熱點的「可連線裝置上限」明確設為 >= 1'
    }
}

# --- 2. laptop wifi adapter
Write-Head '2. 筆電無線網卡 / 無線電狀態'
$sysHealth = Get-SystemHealth
$adapter = Get-WifiAdapter
$radio = Get-WifiRadioState

# OS / VBS / memory context (affects Wi-Fi stability on 8 GB machines)
if ($sysHealth.Caption) {
    Write-Host ("  作業系統        : {0} (build {1}{2})" -f `
        $sysHealth.Caption, $sysHealth.Build, $(if ($sysHealth.DisplayVersion) { ", $($sysHealth.DisplayVersion)" } else { '' }))
    Write-Host ("  記憶體          : 已用 {0}% (可用 {1} GB / 共 {2} GB)" -f `
        $sysHealth.UsedPercent, $sysHealth.FreeGB, $sysHealth.TotalGB)
    Write-Host ("  VBS / HVCI      : {0} / HVCI={1}" -f $sysHealth.VbsStatus, $sysHealth.HvciEnabled)
}
if ($sysHealth.MemoryPressure -eq 'High') {
    Add-Finding WARN '系統' ("記憶體壓力偏高（已用 {0}%，可用 {1} GB）" -f $sysHealth.UsedPercent, $sysHealth.FreeGB) `
        '關閉不必要的程式（瀏覽器分頁、Teams 等）後再試；記憶體吃緊會讓無線驅動重試變慢'
} elseif ($sysHealth.MemoryPressure -eq 'Medium') {
    Add-Finding INFO '系統' ("記憶體使用中等（已用 {0}%）" -f $sysHealth.UsedPercent) '目前仍可運作，但連線不穩時可先關閉背景程式'
}
if ($sysHealth.VbsStatus -eq 'Running' -and $sysHealth.TotalGB -le 9) {
    Add-Finding INFO '系統' ("VBS 執行中且記憶體僅 {0} GB，會佔用約 1~2 GB" -f $sysHealth.TotalGB) `
        'VBS 由企業原則控制，一般不需關閉；但可作為連線不穩的系統性因素參考'
}

if (-not $adapter) {
    Add-Finding FAIL '筆電網卡' '找不到實體無線網卡' '請於裝置管理員檢查無線網卡驅動是否正常'
    Write-Host '  [X] 找不到無線網卡' -ForegroundColor Red
} else {
    Write-Host ("  介面            : {0}" -f $adapter.Name)
    Write-Host ("  型號            : {0}" -f $adapter.InterfaceDescription)
    Write-Host ("  狀態            : {0}" -f $adapter.Status)
    Write-Host ("  連結速度        : {0}" -f $adapter.LinkSpeed)
    if ($adapter.Status -eq 'Disabled') {
        Add-Finding FAIL '筆電網卡' '無線網卡被停用' '以 -Fix 自動啟用，或於「網路連線」右鍵啟用'
    } elseif ($adapter.Status -ne 'Up') {
        Add-Finding INFO '筆電網卡' "無線網卡目前未連線（狀態 $($adapter.Status)）" '尚未連上熱點時為 Disconnected，屬正常'
    } else {
        Add-Finding OK '筆電網卡' '無線網卡運作中' '無'
    }
    Write-Host ("  軟體無線電      : {0}" -f $radio.SoftwareOn)
    Write-Host ("  硬體無線電      : {0}" -f $radio.HardwareOn)
    Write-Host ("  目前 SSID       : {0}" -f $(if ($radio.ConnectedSsid) { $radio.ConnectedSsid } else { '(未連線)' }))
    Write-Host ("  頻道 / 頻段     : {0} / {1}" -f $radio.Channel, $radio.Band)
    if ($radio.SoftwareOn -eq $false -or $radio.HardwareOn -eq $false) {
        Add-Finding FAIL '筆電網卡' '無線電被關閉（飛航模式或硬體開關）' '關閉飛航模式 / 按 Fn+F 無線快速鍵，或以 -Fix 開啟'
    } else {
        Add-Finding OK '筆電網卡' '無線電已開啟' '無'
    }
}

# --- 3. WLAN service
Write-Head '3. WLAN AutoConfig 服務'
$svc = Get-Service -Name WlanSvc -ErrorAction SilentlyContinue
if ($svc) { Write-Host ("  WlanSvc         : {0} / {1}" -f $svc.Status, $svc.StartType) }
if (-not $svc -or $svc.Status -ne 'Running') {
    Add-Finding FAIL '服務' 'WLAN AutoConfig 未執行（無法掃描/連線任何 Wi-Fi）' '以 -Fix 啟動，或到 services.msc 設為自動並啟動'
} else {
    Add-Finding OK '服務' 'WlanSvc 執行中' '無'
}

# --- 4. saved profile / SSID matching
Write-Head '4. 熱點設定檔比對'
$profiles = Test-HotspotProfile -TargetSsid $Ssid
Write-Host ("  已儲存設定檔數  : {0}" -f @($profiles.Profiles).Count)
foreach ($n in $profiles.Profiles) { Write-Host "    - $n" }
if ($Ssid) {
    if ($profiles.Exact) {
        Add-Finding OK '設定檔' "已存在 $Ssid 的設定檔" '無'
        $detail = Get-SavedProfileDetail -SsidName $Ssid
        if ($detail) { Write-Host ("  設定檔加密      : {0} / {1}" -f $detail.Auth, $detail.Cipher) }
    } elseif (@($profiles.Similar).Count -gt 0) {
        Add-Finding FAIL '設定檔' ("找不到完全相符的 SSID，但有相似設定檔：" + ($profiles.Similar -join '；')) 'SSID 大小寫/全形字元不同會導致自動連線失敗；請刪除舊設定檔後重新連線'
    } else {
        Add-Finding WARN '設定檔' "筆電從未連過 $Ssid（沒有設定檔）" '請在 Wi-Fi 清單點選熱點輸入密碼；若清單看不到熱點，見第 5、6 項'
    }
}

# --- 5. WPA3 capability
Write-Head '5. 無線網卡加密能力（WPA3 相容性）'
$wpa3 = Get-WlanDriverWpa3
if (@($wpa3).Count -eq 0) {
    Write-Host '  驅動未回報 WPA3 字樣' -ForegroundColor Yellow
    Add-Finding WARN '加密' '無線網卡驅動未回報支援 WPA3' '若手機熱點設為 WPA3-only，筆電會連不上；請把手機熱點改成 WPA2 或 WPA2/WPA3 混合'
} else {
    foreach ($w in ($wpa3 | Select-Object -First 8)) { Write-Host "    - $w" }
    Add-Finding INFO '加密' '驅動回報支援 WPA3' '若連線失敗且手機熱點為 WPA3-only，建議改為 WPA2 混合模式再試'
}

# --- 6. band compatibility
Write-Head '6. 熱點頻段與網卡相容性'
if ($adapter) {
    Write-Host ("  網卡            : {0}" -f $adapter.InterfaceDescription)
    if ($adapter.InterfaceDescription -match 'AC 9560|AC 8265|AC 7265|AC 9260|AX2|AX1') {
        Write-Host '  [i] 此網卡支援 2.4G / 5G（不支援 6GHz）' -ForegroundColor Cyan
        if ($phone.Band6 -and -not $phone.Band5 -and -not $phone.Band24) {
            Add-Finding FAIL '頻段' '手機熱點可能僅提供 6GHz' '請在手機熱點設定把頻段改成 2.4GHz 或 5GHz'
        } else {
            Add-Finding OK '頻段' '網卡支援 2.4G/5G，與手機熱點相容' '若仍連不上，優先改用手機熱點 2.4GHz（相容性最佳）'
        }
    } else {
        Add-Finding INFO '頻段' '未能自動判斷網卡頻段能力' '建議將手機熱點設為 2.4GHz 提高相容性'
    }
    if ($Band -eq '2.4') { Add-Finding INFO '頻段' '指定使用 2.4GHz' '請同步將手機熱點頻段設為 2.4GHz' }
    elseif ($Band -eq '5') { Add-Finding INFO '頻段' '指定使用 5GHz' '距離較遠或網卡較舊時，2.4GHz 較穩定' }
}

# --- 7. DHCP / DNS
Write-Head '7. IP 取得方式（DHCP）'
$dhcp = $null
if ($adapter -and $adapter.Status -eq 'Up') {
    $dhcp = Test-DhcpConfig -Adapter $adapter
    Write-Host ("  DHCP            : {0}" -f $dhcp.IsDhcp)
    foreach ($d in $dhcp.Detail) { Write-Host "    - $d" }
    if (-not $dhcp.IsDhcp) {
        Add-Finding FAIL 'DHCP' 'Wi-Fi 使用固定 IP，但熱點只提供 DHCP' '以 -Fix 改回自動取得 IP'
    } else {
        Add-Finding OK 'DHCP' 'Wi-Fi 使用 DHCP' '無'
    }
} else {
    Add-Finding INFO 'DHCP' 'Wi-Fi 目前未連線，無法檢查 DHCP 設定' '等連上後再檢查'
}

# --- 8. VPN conflict
Write-Head '8. VPN 與預設路由衝突'
$vpn = Test-VpnConflict
if (@($vpn.ActiveVpns).Count -gt 0) {
    foreach ($v in $vpn.ActiveVpns) { Write-Host "    - $v" }
    Add-Finding WARN 'VPN' ("偵測到作用中的 VPN 介面：" + ($vpn.ActiveVpns -join '；')) 'Fortinet/企業 VPN 常封鎖外部無線網路；連熱點前請先中斷 VPN'
    if ($vpn.DefaultRouteViaVpn) {
        Add-Finding FAIL 'VPN' '所有流量（0.0.0.0/0）目前走 VPN' '這是熱點無法上網最常見原因：先中斷 VPN 再連熱點；若須並用請 IT 設定排除熱點網段'
    }
} else {
    Add-Finding OK 'VPN' '沒有作用中的 VPN 介面' '無'
}

# --- 9. orphan routes
Write-Head '9. 殘留 / 無效路由'
$orphan = Test-OrphanRoute
if (@($orphan).Count -gt 0) {
    foreach ($o in $orphan) { Write-Host "  [!] $o" -ForegroundColor Yellow }
    Add-Finding WARN '路由' '存在殘留或指向已斷線網卡的路由' '以 -Fix 清除並更新 DHCP 租約'
} else {
    Add-Finding OK '路由' '無明顯殘留路由' '無'
}

# --- 10. firewall
Write-Head '10. 防火牆網路設定檔'
foreach ($fp in (Get-NetFirewallProfile -ErrorAction SilentlyContinue)) {
    Write-Host ("  {0,-8} 啟用={1} 預設輸入={2}" -f $fp.Name, $fp.Enabled, $fp.DefaultInboundAction)
}
Add-Finding INFO '防火牆' '防火牆開啟屬正常，不影響能否連上熱點' '若連上後無法上網，再與 IT 確認公司政策'

# --- 11. driver info
Write-Head '11. 無線網卡驅動資訊'
$drvDetail = Get-WlanDriverDetail -Adapter $adapter
if ($adapter) {
    try {
        $raw = & netsh wlan show drivers 2>$null | Out-String
        foreach ($key in @('Driver', 'Vendor', 'Radio types supported')) {
            foreach ($x in ([regex]::Matches($raw, "(?im)^\s*[^\r\n]*$key[^\r\n]*$") | Select-Object -First 2)) {
                Write-Host "  $($x.Value.Trim())"
            }
        }
    } catch { Write-Host '  [!] 無法讀取驅動資訊' -ForegroundColor Yellow }

    if ($drvDetail.Version) {
        Write-Host ("  驅動版本        : {0}" -f $drvDetail.Version)
        Write-Host ("  驅動日期        : {0}{1}" -f $drvDetail.Date, $(if ($drvDetail.AgeDays -ne $null) { "（$($drvDetail.AgeDays) 天前）" } else { '' }))
        Write-Host ("  驅動供應商      : {0}" -f $drvDetail.Provider)
    } else {
        Write-Host '  [!] 無法取得驅動版本（可能為系統內建驅動）' -ForegroundColor Yellow
    }

    if ($drvDetail.LooksOld) {
        Add-Finding WARN '驅動' $drvDetail.Note `
            '請至筆電官網或 Intel 下載最新無線驅動（AC 9560 建議 23.x 以上）後重試'
    } elseif ($drvDetail.Version) {
        Add-Finding OK '驅動' ("驅動版本 {0}（{1}）" -f $drvDetail.Version, $drvDetail.Date) '無'
    }
}

# --- 12. domain / enterprise policy
Write-Head '12. 網域與企業無線原則（GPO / MDM）'
$policy = Test-DomainPolicy
Write-Host ("  加入網域        : {0}" -f $policy.IsDomainJoined)
if ($policy.IsDomainJoined) { Write-Host ("  網域            : {0}" -f $policy.Domain) }
Write-Host ("  允許新增設定檔  : {0}" -f $(if ($policy.AllowUserProfiles) { $policy.AllowUserProfiles } else { '(未偵測到限制，預設為允許)' }))
Write-Host ("  由 Intune/MDM 管理: {0}" -f $policy.ManagedByIntune)
if ($policy.GpoWirelessKeys.Count -gt 0) {
    Write-Host '  無線相關 GPO 機碼：'
    foreach ($k in $policy.GpoWirelessKeys) { Write-Host "    - $k" -ForegroundColor DarkGray }
}
if ($policy.ThirdPartyWlanClients.Count -gt 0) {
    Write-Host '  第三方無線用戶端：'
    foreach ($t in $policy.ThirdPartyWlanClients) { Write-Host "    - $t" -ForegroundColor DarkGray }
}

if ($policy.AllowUserProfiles -and $policy.AllowUserProfiles -match '(?i)no|false') {
    Add-Finding FAIL '企業原則' '系統不允許使用者新增 Wi-Fi 設定檔（企業原則限制）' `
        '以 netsh 匯入 profile 會失敗；請洽 IT 將本機熱點加入允許清單，或改用系統匣 Wi-Fi 清單手動連線'
} elseif ($policy.IsDomainJoined) {
    Add-Finding WARN '企業原則' "電腦已加入公司網域（$($policy.Domain)）" `
        '若「以 UTF-8 profile 匯入」的方式失敗，通常是被 GPO 的 WLAN 原則擋下；可改用系統匣 Wi-Fi 清單手動連線測試'
} else {
    Add-Finding OK '企業原則' '電腦未加入網域，無企業無線原則限制' '無'
}

if ($policy.GpoWirelessKeys.Count -gt 0) {
    Add-Finding WARN '企業原則' "偵測到 $($policy.GpoWirelessKeys.Count) 筆無線相關 GPO 機碼" `
        'GPO 可能覆寫本機 Wi-Fi 設定；請與 IT 確認是否有封鎖外部熱點'
}
if ($policy.ManagedByIntune -eq $true) {
    Add-Finding INFO '企業原則' '裝置受 Intune / MDM 管理' 'MDM 的 Wi-Fi 設定檔政策也可能限制手動新增網路'
}

# --- summary
Write-Head '診斷摘要'
$order = @{ 'FAIL' = 0; 'WARN' = 1; 'INFO' = 2; 'OK' = 3 }
foreach ($f in ($script:Findings | Sort-Object { $order[$_.Level] })) {
    $color = switch ($f.Level) { 'FAIL' { 'Red' } 'WARN' { 'Yellow' } 'INFO' { 'Cyan' } default { 'Green' } }
    Write-Host ("  [{0,-4}] {1,-6} {2}" -f $f.Level, $f.Area, $f.Detail) -ForegroundColor $color
    if ($f.Advice -and $f.Advice -ne '無') { Write-Host ("           -> {0}" -f $f.Advice) -ForegroundColor DarkGray }
}
$failCount = @($script:Findings | Where-Object { $_.Level -eq 'FAIL' }).Count
$warnCount = @($script:Findings | Where-Object { $_.Level -eq 'WARN' }).Count
Write-Host ''
if ($failCount -gt 0) {
    Write-Host ("  結果：{0} 個嚴重問題、{1} 個警告" -f $failCount, $warnCount) -ForegroundColor Red
} elseif ($warnCount -gt 0) {
    Write-Host ("  結果：{0} 個嚴重問題、{1} 個警告" -f $failCount, $warnCount) -ForegroundColor Yellow
} else {
    Write-Host ("  結果：{0} 個嚴重問題、{1} 個警告" -f $failCount, $warnCount) -ForegroundColor Green
}

# --- fix
if ($Fix) {
    Write-Head '執行修復'
    $dhcpForFix = $null
    if ($adapter -and $adapter.Status -eq 'Up') { $dhcpForFix = $dhcp }
    Invoke-FixActions -Adapter $adapter -RadioState $radio -DhcpInfo $dhcpForFix -OrphanRoutes $orphan `
        -TargetSsid $Ssid -Psk $Psk -HiddenSsid $HiddenSsid
    Write-Host ''
    if ($script:Actions.Count -gt 0) {
        Write-Host '  已執行下列修復：' -ForegroundColor Green
        foreach ($a in $script:Actions) { Write-Host "    - $a" -ForegroundColor Green }
    } else {
        Write-Host '  沒有需要自動修復的項目（或缺少管理員權限）。' -ForegroundColor Yellow
    }
    Write-Host ''
    Write-Host '  建議後續手動確認：' -ForegroundColor Cyan
    Write-Host '    1) 手機熱點設定：頻段改 2.4GHz、安全性改 WPA2、可連線裝置上限 >= 1'
    Write-Host '    2) 筆電：先中斷 Fortinet VPN 再連熱點'
    Write-Host '    3) 重新掃描：netsh wlan show networks mode=bssid'
    if ($policy.AllowUserProfiles -and $policy.AllowUserProfiles -match '(?i)no|false') {
        Write-Host '    4) [企業原則] 本機不允許新增 Wi-Fi 設定檔，請洽 IT 或改用系統匣 Wi-Fi 清單手動連線' -ForegroundColor Yellow
    } elseif ($policy.IsDomainJoined) {
        Write-Host '    4) [企業原則] 若 profile 匯入失敗，請改用系統匣 Wi-Fi 清單手動點選熱點並輸入密碼' -ForegroundColor Yellow
    }
} else {
    Write-Host ''
    Write-Host '  以上為診斷結果。若要自動修復，請以系統管理員身分執行：' -ForegroundColor Cyan
    Write-Host '    powershell -ExecutionPolicy Bypass -File .\tools\fix_hotspot.ps1 -Fix -Band 2.4' -ForegroundColor White
}

# --- report
if ($ReportPath) {
    $report = [pscustomobject]@{
        Generated = (Get-Date).ToString('s')
        Ssid      = $Ssid
        Adapter   = $(if ($adapter) { $adapter.InterfaceDescription } else { $null })
        Fix       = [bool]$Fix
        DomainPolicy = [pscustomobject]@{
            IsDomainJoined     = $policy.IsDomainJoined
            Domain             = $policy.Domain
            AllowUserProfiles  = $policy.AllowUserProfiles
            ManagedByIntune    = $policy.ManagedByIntune
            GpoWirelessKeys    = $policy.GpoWirelessKeys
            ThirdPartyWlanClients = $policy.ThirdPartyWlanClients
            Notes              = $policy.Notes
        }
        System = [pscustomobject]@{
            Caption        = $sysHealth.Caption
            Build          = $sysHealth.Build
            DisplayVersion = $sysHealth.DisplayVersion
            TotalGB        = $sysHealth.TotalGB
            FreeGB         = $sysHealth.FreeGB
            UsedPercent    = $sysHealth.UsedPercent
            MemoryPressure = $sysHealth.MemoryPressure
            VbsStatus      = $sysHealth.VbsStatus
            HvciEnabled    = $sysHealth.HvciEnabled
            CredentialGuard = $sysHealth.CredentialGuard
        }
        Driver = [pscustomobject]@{
            Name     = $drvDetail.Name
            Version  = $drvDetail.Version
            Date     = $drvDetail.Date
            Provider = $drvDetail.Provider
            AgeDays  = $drvDetail.AgeDays
            LooksOld = $drvDetail.LooksOld
            Note     = $drvDetail.Note
        }
        Findings  = $script:Findings
        Actions   = $script:Actions
    }
    $report | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath $ReportPath -Encoding UTF8
    Write-Host ''
    Write-Host "  報告已輸出：$ReportPath" -ForegroundColor Cyan

    # --- optional Word conversion
    if ($WordReport) {
        if (-not $WordPath) { $WordPath = [System.IO.Path]::ChangeExtension($ReportPath, '.docx') }
        Write-Host ''
        Write-Host '  轉換為 Word 文件...' -ForegroundColor Cyan
        try {
            $convArgs = @{
                ReportPath = $ReportPath
                OutputPath = $WordPath
            }
            if ($OpenWord) { $convArgs['OpenAfter'] = $true }
            & $script:WordConvScript @convArgs
            if ($LASTEXITCODE -and $LASTEXITCODE -ne 0) {
                Write-Host "  [!] Word 轉檔回報錯誤碼 $LASTEXITCODE（JSON 報告仍可用）" -ForegroundColor Yellow
            }
        } catch {
            Write-Host "  [!] Word 轉檔失敗：$($_.Exception.Message)" -ForegroundColor Yellow
            Write-Host '      可稍後手動執行：' -ForegroundColor DarkGray
            Write-Host "      powershell -File `"$($script:WordConvScript)`" -ReportPath `"$ReportPath`"" -ForegroundColor DarkGray
        }
    }
}

