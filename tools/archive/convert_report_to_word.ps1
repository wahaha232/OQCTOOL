<#
.SYNOPSIS
    Convert fix_hotspot.ps1 JSON report into a Word (.docx) document.
.DESCRIPTION
    Uses Word COM automation. Output is written in Traditional Chinese.
.PARAMETER ReportPath
    Source JSON report path produced by fix_hotspot.ps1 -ReportPath.
.PARAMETER OutputPath
    Target .docx path. Defaults to same folder/name as the source.
.PARAMETER OpenAfter
    Open the document after conversion.
.EXAMPLE
    .\convert_report_to_word.ps1 -ReportPath ..\logs\hotspot_report.json
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$ReportPath,
    [string]$OutputPath,
    [switch]$OpenAfter
)

$ErrorActionPreference = 'Stop'
try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    $OutputEncoding = [System.Text.Encoding]::UTF8
} catch { }

function Write-Step([string]$Text) { Write-Host "  $Text" -ForegroundColor Cyan }
function Write-Ok([string]$Text) { Write-Host "  [v] $Text" -ForegroundColor Green }
function Write-Fail([string]$Text) { Write-Host "  [X] $Text" -ForegroundColor Red }

$src = Resolve-Path -LiteralPath $ReportPath -ErrorAction SilentlyContinue
if (-not $src) { Write-Fail "Report not found: $ReportPath"; exit 1 }
$src = $src.Path
Write-Step "Reading report: $src"

$json = Get-Content -LiteralPath $src -Raw -Encoding UTF8 | ConvertFrom-Json

if (-not $OutputPath) { $OutputPath = [System.IO.Path]::ChangeExtension($src, '.docx') }
$outDir = Split-Path -Parent $OutputPath
if ($outDir -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}
$OutputPath = [System.IO.Path]::GetFullPath($OutputPath)

# Word WdColor values
$levelColor = @{ 'FAIL' = 255; 'WARN' = 49407; 'INFO' = 12611584; 'OK' = 3394611 }
$levelOrder = @{ 'FAIL' = 0; 'WARN' = 1; 'INFO' = 2; 'OK' = 3 }

# ---------------------------------------------------------------- Word helpers
Write-Step "Starting Word..."
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$script:Sel = $null

function Add-Para {
    param(
        [string]$Text,
        [double]$Size = 10.5,
        [bool]$Bold = $false,
        [int]$Color = -1,
        [double]$SpaceAfter = 6,
        [int]$Align = 0,
        [string]$FontName = $script:FontName
    )
    $s = $script:Sel
    $s.TypeText($Text)
    $s.Font.Size = $Size
    $s.Font.Bold = $(if ($Bold) { 1 } else { 0 })
    $s.Font.Name = $FontName
    $s.Font.Color = $(if ($Color -ge 0) { $Color } else { 0 })
    $s.ParagraphFormat.Alignment = $Align
    $s.ParagraphFormat.SpaceAfter = $SpaceAfter
    $s.TypeParagraph()
    $s.Font.Bold = 0
    $s.Font.Size = 10.5
    $s.Font.Color = 0
    $s.ParagraphFormat.Alignment = 0
    $s.ParagraphFormat.SpaceAfter = 6
}

function Add-Heading {
    param([string]$Text)
    Add-Para -Text $Text -Size 15 -Bold $true -Color 6710886 -SpaceAfter 8
}

function Add-Blank {
    param([double]$Size = 8)
    Add-Para -Text '' -Size $Size -SpaceAfter 0
}

function Move-ToEnd {
    $p = $doc.Paragraphs.Last.Range
    $p.Collapse(0)   # wdCollapseEnd
    $p.Select()
    $script:Sel = $word.Selection
}

function Add-Row {
    param([string[]]$Cells, [double]$Size = 10, [bool]$Bold = $false, [int]$Color = -1)
    $line = ($Cells -join "`t`t")
    Add-Para -Text $line -Size $Size -Bold $Bold -Color $Color -SpaceAfter 2
}

# ---------------------------------------------------------------- labels
$T = @{
    Title1    = "手機熱點 ↔ Windows 11 筆電"
    Title2    = "連線問題診斷報告"
    Generated = "報告產生時間"
    SsidLabel = "目標熱點 (SSID)"
    ModeLabel = "執行模式"
    ModeFix   = "診斷 + 修復"
    ModeDiag  = "僅診斷"
    Sec1      = "一、結果總覽"
    Sec2      = "二、環境資訊"
    Sec3      = "三、診斷發現"
    Sec4      = "四、已執行的修復動作"
    Sec5      = "五、建議處理順序"
    HdFail    = "嚴重問題"
    HdWarn    = "警告"
    HdInfo    = "資訊"
    HdOk      = "正常"
    HdTotal   = "合計"
    TagFail   = "【嚴重】"
    TagWarn   = "【警告】"
    TagInfo   = "【資訊】"
    TagOk     = "【正常】"
    EnvOs     = "作業系統"
    EnvRam    = "記憶體"
    EnvRamP   = "記憶體壓力"
    EnvVbs    = "VBS / HVCI"
    EnvNic    = "無線網卡"
    EnvDrvV   = "驅動版本"
    EnvDrvS   = "驅動狀態"
    EnvDomain = "加入網域"
    EnvMdm    = "Intune / MDM"
    EnvSsid   = "目標熱點"
    RamFmt    = "已用 {0}%（可用 {1} GB / 共 {2} GB）"
    OsFmt     = "{0} {1} (build {2})"
    DrvFmt    = "{0}（{1}，{2} 天前）"
    DrvOld    = "偏舊，建議更新"
    DrvOk     = "正常"
    DomainYes = "是（{0}）"
    DomainNo  = "否"
    Yes       = "是"
    No        = "否"
    VbsFmt    = "{0} / HVCI={1}"
    NoAdvice  = "無"
    DiagOnly  = "本次為診斷模式，未執行任何修復動作。"
    FixHint   = "若要自動修復，請以系統管理員身分執行："
    FixCmd    = "    tools\fix_hotspot.bat -Fix -Psk 你的熱點密碼"
    Footer    = "由 fix_hotspot.ps1 自動產生 ｜ 來源報告：{0}"
    RecAscii  = "手機端：熱點名稱改為純英文數字（例如 EddieHotspot），安全性設 WPA2、頻段設 2.4GHz"
    RecDrv    = "筆電端：更新無線網卡驅動至 23.x 以上"
    RecNone   = "無特別建議，請依上方診斷發現逐項確認。"
}

$script:FontName = "Microsoft JhengHei"
$script:BodySize = 10.5

$doc = $null
try {
    $doc = $word.Documents.Add()
    $doc.PageSetup.PageWidth  = $word.CentimetersToPoints(21.0)
    $doc.PageSetup.PageHeight = $word.CentimetersToPoints(29.7)
    $doc.PageSetup.TopMargin    = $word.CentimetersToPoints(2.0)
    $doc.PageSetup.BottomMargin = $word.CentimetersToPoints(2.0)
    $doc.PageSetup.LeftMargin   = $word.CentimetersToPoints(2.0)
    $doc.PageSetup.RightMargin  = $word.CentimetersToPoints(2.0)

    $script:Sel = $word.Selection
    $script:Doc = $doc
    $script:Word = $word
    $doc.Content.Font.Name = $script:FontName
    $doc.Content.Font.Size = $script:BodySize

    # ---------------------------------------------------------- cover
    Add-Para -Text $T.Title1 -Size 18 -Bold $true -Color 6710886 -SpaceAfter 2 -Align 1
    Add-Para -Text $T.Title2 -Size 18 -Bold $true -Color 6710886 -SpaceAfter 12 -Align 1
    Add-Para -Text ("{0}：{1}" -f $T.Generated, $json.Generated) -Size 9 -SpaceAfter 2 -Align 1
    Add-Para -Text ("{0}：{1}" -f $T.SsidLabel, $json.Ssid) -Size 11 -Bold $true -SpaceAfter 2 -Align 1
    $modeText = if ($json.Fix) { $T.ModeFix } else { $T.ModeDiag }
    Add-Para -Text ("{0}：{1}" -f $T.ModeLabel, $modeText) -Size 9 -SpaceAfter 14 -Align 1

    # ---------------------------------------------------------- section 1
    $findings = @($json.Findings)
    $counts = @{}
    $nFail = 0; $nWarn = 0; $nInfo = 0; $nOk = 0
    foreach ($f in $findings) {
        switch ([string]$f.Level) {
            'FAIL' { $nFail++ }
            'WARN' { $nWarn++ }
            'INFO' { $nInfo++ }
            default { $nOk++ }
        }
    }

    Add-Heading -Text $T.Sec1
    $heads  = @($T.HdFail, $T.HdWarn, $T.HdInfo, $T.HdOk, $T.HdTotal)
    $values = @($nFail, $nWarn, $nInfo, $nOk, $findings.Count)
    Add-Row -Cells $heads  -Size 10 -Bold $true
    Add-Row -Cells @([string]$nFail, [string]$nWarn, [string]$nInfo, [string]$nOk, [string]$findings.Count) -Size 10
    Add-Blank
    # ---------------------------------------------------------- section 2
    Add-Heading -Text $T.Sec2
    $ramText   = $T.RamFmt -f $json.System.UsedPercent, $json.System.FreeGB, $json.System.TotalGB
    $osText    = $T.OsFmt  -f $json.System.Caption, $json.System.DisplayVersion, $json.System.Build
    $drvText   = $T.DrvFmt -f $json.Driver.Version, $json.Driver.Date, $json.Driver.AgeDays
    $drvState  = if ($json.Driver.LooksOld) { $T.DrvOld } else { $T.DrvOk }
    $domText   = if ($json.DomainPolicy.IsDomainJoined) { $T.DomainYes -f $json.DomainPolicy.Domain } else { $T.DomainNo }
    $vbsText   = $T.VbsFmt -f $json.System.VbsStatus, $json.System.HvciEnabled

    $kv = @(
        @($T.EnvOs,     $osText),
        @($T.EnvRam,    $ramText),
        @($T.EnvRamP,   [string]$json.System.MemoryPressure),
        @($T.EnvVbs,    $vbsText),
        @($T.EnvNic,    [string]$json.Adapter),
        @($T.EnvDrvV,   $drvText),
        @($T.EnvDrvS,   $drvState),
        @($T.EnvDomain, $domText),
        @($T.EnvMdm,    [string]$json.DomainPolicy.ManagedByIntune),
        @($T.EnvSsid,   [string]$json.Ssid)
    )

    foreach ($p in $kv) {
        Add-Para -Text ("{0}：{1}" -f $p[0], $p[1]) -Size 10 -SpaceAfter 2
    }
    Add-Blank

    # ---------------------------------------------------------- section 3
    Add-Heading -Text $T.Sec3
    $tagMap = @{ "FAIL" = $T.TagFail; "WARN" = $T.TagWarn; "INFO" = $T.TagInfo; "OK" = $T.TagOk }
    $sorted = @($findings | Sort-Object -Property @{ Expression = { $levelOrder[$_.Level] } })
    foreach ($f in $sorted) {
        $tag = $tagMap[$f.Level]
        if (-not $tag) { $tag = $T.TagInfo }
        $color = $levelColor[$f.Level]
        if ($null -eq $color) { $color = 0 }
        Add-Para -Text ("{0}[{1}] {2}" -f $tag, $f.Area, $f.Detail) -Size 11 -Bold $true -Color $color -SpaceAfter 1
        if ($f.Advice -and $f.Advice -ne $T.NoAdvice) {
            Add-Para -Text ("        -> {0}" -f $f.Advice) -Size 9.5 -Color 6710886 -SpaceAfter 8
        } else {
            Add-Blank -Size 4
        }
    }
    # ---------------------------------------------------------- section 4
    Add-Heading -Text $T.Sec4
    $actions = @($json.Actions)
    if ($actions.Count -gt 0) {
        foreach ($a in $actions) {
            Add-Para -Text ("  - {0}" -f $a) -Size 10.5 -Color $levelColor["OK"] -SpaceAfter 3
        }
    } else {
        Add-Para -Text $T.DiagOnly -Size 10 -SpaceAfter 3
        Add-Para -Text $T.FixHint  -Size 10 -SpaceAfter 3
        Add-Para -Text $T.FixCmd   -Size 10 -Color 6710886 -FontName "Consolas" -SpaceAfter 10
    }

    # ---------------------------------------------------------- section 5
    Add-Heading -Text $T.Sec5
    $recs = New-Object System.Collections.Generic.List[string]
    foreach ($r in @($json.Recommendations)) {
        if ($r) { $recs.Add([string]$r) }
    }
    if ($recs.Count -eq 0) {
        if ($json.Ssid -match "[^\x20-\x7E]" -and $T.RecAscii) { $recs.Add($T.RecAscii) }
        if ($json.Driver.LooksOld -and $T.RecDrv) { $recs.Add([string]$T.RecDrv) }
    }
    if ($recs.Count -eq 0) {
        Add-Para -Text $T.RecNone -Size 10.5 -SpaceAfter 5
    } else {
        $n = 1
        foreach ($r in $recs) {
            Add-Para -Text ("  {0}. {1}" -f $n, $r) -Size 10.5 -SpaceAfter 5
            $n++
        }
    }

    # ---------------------------------------------------------- footer
    Add-Blank -Size 8
    Add-Para -Text ("-" * 56) -Size 9 -Color 8421504 -SpaceAfter 3 -Align 1
    Add-Para -Text ($T.Footer -f (Split-Path -Leaf $src)) -Size 8.5 -Color 8421504 -SpaceAfter 0 -Align 1

    # ---------------------------------------------------------- save
    Write-Step "Saving document: $OutputPath"
    $doc.SaveAs2($OutputPath, 12)
    $doc.Close()
    Write-Ok "Created: $OutputPath"

    if ($OpenAfter) {
        $word.Visible = $true
        $word.Documents.Open($OutputPath) | Out-Null
        Write-Ok "Document opened"
    }
} catch {
    Write-Fail "Conversion failed: $($_.Exception.Message)"
    Write-Host ("  at line {0}: {1}" -f $_.InvocationInfo.ScriptLineNumber, $_.InvocationInfo.Line.Trim()) -ForegroundColor DarkYellow
    try { if ($doc) { $doc.Close(0) } } catch { }
    exit 1
} finally {
    if (-not $OpenAfter) {
        try { $word.Quit() } catch { }
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null } catch { }
    }
}
