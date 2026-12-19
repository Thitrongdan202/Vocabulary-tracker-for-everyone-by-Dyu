<#
.SYNOPSIS
    Vocabulary Tracker for Everyone by Dyu - Interactive Quick Installer (Windows PowerShell 5.1 & 7)
.DESCRIPTION
    Run in 1 line:
        irm https://raw.githubusercontent.com/Thitrongdan202/Vocabulary-tracker-for-everyone-by-Dyu/main/install.ps1 | iex
#>
param(
    [string]$Edition = "",
    [switch]$All,
    [string]$Select = "",
    [string]$Group = "",
    [string]$OutDir = "",
    [switch]$CheckOnly,
    [switch]$NoOpen
)

$ErrorActionPreference = "Stop"

try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    [Console]::InputEncoding  = [System.Text.Encoding]::UTF8
    $OutputEncoding = [System.Text.Encoding]::UTF8
} catch {}

try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
} catch {}

$REPO_RAW = "https://raw.githubusercontent.com/Thitrongdan202/Vocabulary-tracker-for-everyone-by-Dyu/main"

function U([string]$Text) {
    if ([string]::IsNullOrEmpty($Text)) { return "" }
    return [System.Text.RegularExpressions.Regex]::Replace(
        $Text,
        '\\u([0-9A-Fa-f]{4})',
        { param($m) [string][char][Convert]::ToInt32($m.Groups[1].Value, 16) }
    )
}

function Load-TrackerManifest {
    $localPath = ""
    if ($PSScriptRoot -and (Test-Path (Join-Path $PSScriptRoot "manifest.json"))) {
        $localPath = Join-Path $PSScriptRoot "manifest.json"
    } elseif (Test-Path (Join-Path (Get-Location).Path "manifest.json")) {
        $localPath = Join-Path (Get-Location).Path "manifest.json"
    }

    if ($localPath -ne "") {
        $rawJson = [System.IO.File]::ReadAllText($localPath, [System.Text.Encoding]::UTF8)
        return @{ Data = ($rawJson | ConvertFrom-Json); Source = $localPath; IsLocal = $true }
    }

    $manifestUrl = "$REPO_RAW/manifest.json"
    $lastErr = $null
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        try {
            $data = Invoke-RestMethod -Uri $manifestUrl -UseBasicParsing -TimeoutSec 30
            return @{ Data = $data; Source = $manifestUrl; IsLocal = $false }
        } catch {
            $lastErr = $_
            if ($attempt -lt 3) { Start-Sleep -Milliseconds 600 }
        }
    }
    throw ((U "Kh\u00F4ng t\u1EA3i \u0111\u01B0\u1EE3c manifest.json t\u1EEB GitHub: ") + $lastErr.Exception.Message)
}

function Get-DefaultOutDir {
    if ($env:VOCAB_OUT_DIR -and $env:VOCAB_OUT_DIR.Trim() -ne "") {
        return $env:VOCAB_OUT_DIR.Trim()
    }
    $desk = [Environment]::GetFolderPath("Desktop")
    if (-not $desk -or $desk.Trim() -eq "") {
        $desk = Join-Path $HOME "Desktop"
    }
    return (Join-Path $desk "Vocabulary-Tracker-by-Dyu")
}

function Resolve-EditionKeys([string]$RawChoice) {
    $c = $RawChoice.Trim().ToLowerInvariant()
    switch ($c) {
        { $_ -in @("", "1", "pro", "pro_macro", "xlsm") } { return @("pro_macro") }
        { $_ -in @("2", "offline", "universal", "excel_universal_offline") } { return @("excel_universal_offline") }
        { $_ -in @("3", "gs", "sheets", "google_sheets", "google_sheets_edition") } { return @("google_sheets_edition") }
        { $_ -in @("4", "m", "mobile", "mobile_portrait", "mobile_portrait_sheets") } { return @("mobile_portrait_sheets") }
        { $_ -in @("5", "all", "full", "a") } {
            return @("pro_macro", "excel_universal_offline", "google_sheets_edition", "mobile_portrait_sheets")
        }
        { $_ -in @("0", "q", "quit", "exit") } { return @() }
        default { return @("pro_macro") }
    }
}

function Resolve-TemplateSelection([string]$RawInput, $ManifestData) {
    $ids = New-Object System.Collections.Generic.List[int]
    $quit = $false
    $pickAll = $false

    $clean = $RawInput.Trim()
    if ($clean -eq "") { $clean = "ALL" }
    $tokens = $clean -split '[,\s;]+' | Where-Object { $_ -ne "" }

    $groupMap = @{
        "CAT" = "cats"; "CATS" = "cats"; "MEO" = "cats"; "C" = "cats"
        "DOG" = "dogs"; "DOGS" = "dogs"; "CHO" = "dogs"; "CUN" = "dogs"; "D" = "dogs"
        "CAPY" = "capybaras"; "CAPYBARA" = "capybaras"; "CAPYBARAS" = "capybaras"; "Y" = "capybaras"
        "BEAR" = "bears"; "BEARS" = "bears"; "GAU" = "bears"; "PANDA" = "bears"; "LOTSO" = "bears"; "B" = "bears"
        "FRIEND" = "friends"; "FRIENDS" = "friends"; "THO" = "friends"; "SEAL" = "friends"; "PENGUIN" = "friends"; "F" = "friends"
        "WILD" = "wild"; "W" = "wild"; "REDPANDA" = "wild"; "OTTER" = "wild"; "RAICA" = "wild"; "QUOKKA" = "wild"; "FENNEC" = "wild"; "HAMSTER" = "wild"
        "X" = "christmas"; "XMAS" = "christmas"; "NOEL" = "christmas"; "CHRISTMAS" = "christmas"; "REINDEER" = "christmas"; "OWL" = "christmas"; "SHIMA" = "christmas"; "SQUIRREL" = "christmas"; "HEDGEHOG" = "christmas"
    }

    foreach ($tok in $tokens) {
        $u = $tok.ToUpperInvariant()
        if ($u -in @("0", "Q", "QUIT", "EXIT")) {
            $quit = $true
            break
        } elseif ($u -in @("A", "ALL", "*")) {
            $pickAll = $true
        } elseif ($groupMap.ContainsKey($u)) {
            $gKey = $groupMap[$u]
            foreach ($tpl in $ManifestData.templates) {
                if ($tpl.group -eq $gKey -and -not $ids.Contains([int]$tpl.id)) {
                    $ids.Add([int]$tpl.id)
                }
            }
        } elseif ($u -match '^(\d+)-(\d+)$') {
            $a = [int]$Matches[1]; $b = [int]$Matches[2]
            if ($a -gt $b) { $tmp = $a; $a = $b; $b = $tmp }
            for ($n = $a; $n -le $b; $n++) {
                if ($n -ge 1 -and $n -le 30 -and -not $ids.Contains($n)) { $ids.Add($n) }
            }
        } elseif ($u -match '^\d+$') {
            $n = [int]$u
            if ($n -ge 1 -and $n -le 30 -and -not $ids.Contains($n)) { $ids.Add($n) }
        }
    }

    if ($pickAll) {
        $ids.Clear()
        foreach ($tpl in $ManifestData.templates) { $ids.Add([int]$tpl.id) }
    }

    return @{ Ids = @($ids); Quit = $quit }
}

function Test-ValidWorkbookFile([string]$Path) {
    if (-not (Test-Path $Path)) { return $false }
    $fi = Get-Item $Path
    if ($fi.Length -lt 10240) { return $false }
    $fs = [System.IO.File]::OpenRead($Path)
    try {
        $b0 = $fs.ReadByte()
        $b1 = $fs.ReadByte()
        return ($b0 -eq 0x50 -and $b1 -eq 0x4B)
    } finally {
        $fs.Dispose()
    }
}

function Download-WithRetry([string]$Url, [string]$DestPath, [bool]$IsWorkbook = $true) {
    $parent = Split-Path -Parent $DestPath
    if (-not (Test-Path $parent)) { New-Item -ItemType Directory -Force -Path $parent | Out-Null }

    $maxAttempts = 3
    for ($attempt = 1; $attempt -le $maxAttempts; $attempt++) {
        try {
            Invoke-WebRequest -Uri $Url -OutFile $DestPath -UseBasicParsing -TimeoutSec 60
            if ($IsWorkbook -and -not (Test-ValidWorkbookFile $DestPath)) {
                throw (U "File t\u1EA3i v\u1EC1 kh\u00F4ng \u0111\u00FAng \u0111\u1ECBnh d\u1EA1ng Excel (.xlsx/.xlsm)")
            }
            # Strip Mark-of-the-Web (MOTW) so Windows Excel opens .xlsm cleanly without red macro block bar
            Unblock-File -Path $DestPath -ErrorAction SilentlyContinue
            return $true
        } catch {
            Remove-Item -Force -ErrorAction SilentlyContinue $DestPath
            if ($attempt -lt $maxAttempts) {
                Start-Sleep -Milliseconds 600
            } else {
                Write-Host ((U "  [L\u1ED6I] Kh\u00F4ng t\u1EA3i \u0111\u01B0\u1EE3c ") + "$(Split-Path -Leaf $DestPath): $($_.Exception.Message)") -ForegroundColor Red
                return $false
            }
        }
    }
    return $false
}

# =============================================================================
# LOAD MANIFEST & OPTIONAL CHECK-ONLY MODE
# =============================================================================
$loaded = Load-TrackerManifest
$manifest = $loaded.Data

if ($CheckOnly) {
    $edKeys = @("pro_macro", "excel_universal_offline", "google_sheets_edition", "mobile_portrait_sheets")
    $fileCount = 0
    $missing = New-Object System.Collections.Generic.List[string]
    $rootDir = if ($loaded.IsLocal) { Split-Path -Parent $loaded.Source } else { "" }

    foreach ($tpl in $manifest.templates) {
        foreach ($ek in $edKeys) {
            $entry = $tpl.editions.$ek
            if (-not $entry -or -not $entry.path -or -not $entry.url) {
                $missing.Add("Manifest missing $ek for #$($tpl.num)")
            } else {
                $fileCount++
                if ($loaded.IsLocal) {
                    $disk = Join-Path $rootDir ($entry.path -replace '/', '\')
                    if (-not (Test-Path $disk)) { $missing.Add($entry.path) }
                }
            }
        }
    }
    Write-Host ((U "[CHECK] Ngu\u1ED3n manifest: ") + $loaded.Source) -ForegroundColor Cyan
    Write-Host (U "[CHECK] S\u1ED1 nh\u00F3m: $($manifest.groups.Count) | S\u1ED1 m\u1EABu: $($manifest.templates.Count) | S\u1ED1 file: $fileCount") -ForegroundColor Green
    if ($missing.Count -gt 0) {
        $missing | ForEach-Object { Write-Host "  [MISSING] $_" -ForegroundColor Red }
        exit 1
    }
    Write-Host (U "[CHECK] H\u1EE3p l\u1EC7 100% - S\u1EB5n s\u00E0ng t\u1EA3i!") -ForegroundColor Green
    return
}

# =============================================================================
# BANNER & STEP 1: EDITION SELECTION
# =============================================================================
Write-Host ""
Write-Host "========================================================================" -ForegroundColor Magenta
Write-Host (U "   \uD83D\uDC3E VOCABULARY TRACKER FOR EVERYONE BY DYU ($($manifest.version))") -ForegroundColor Yellow
Write-Host (U "   30 B\u00E9 Th\u00FA C\u01B0ng Chibi \u00D7 4 Phi\u00EAn B\u1EA3n (120 T\u1EC7p Mi\u1EC5n Ph\u00ED 100%)") -ForegroundColor Cyan
Write-Host "========================================================================" -ForegroundColor Magenta
Write-Host ""

$edChoiceRaw = $Edition
if ([string]::IsNullOrWhiteSpace($edChoiceRaw)) {
    Write-Host (U "  B\u01AF\u1EDAC 1 \u2014 CH\u1ECCN PHI\u00CAN B\u1EA2N MU\u1ED0N T\u1EA2I:") -ForegroundColor White
    Write-Host "  ----------------------------------------------------------------------" -ForegroundColor DarkGray
    Write-Host (U "  [1] Excel Pro Macro (.xlsm)  [\u2B50 KHUY\u00CAN D\u00D9NG TR\u00CAN WINDOWS]") -ForegroundColor Green
    Write-Host (U "      -> \u0110\u1EA7y \u0111\u1EE7 hi\u1EC7u \u1EE9ng m\u01B0\u1EE3t, n\u00FAt \u0110\u1ED5 X\u00FAc X\u1EAFc, t\u1EF1 l\u01B0u & Unblock-File t\u1EF1 \u0111\u1ED9ng") -ForegroundColor DarkGray
    Write-Host (U "  [2] Excel Universal Offline (.xlsx)  [Excel 2016 / 2019 / 2021 / 365]") -ForegroundColor Cyan
    Write-Host (U "      -> T\u01B0\u01A1ng th\u00EDch m\u1ECDi \u0111\u1EDDi Office, kh\u00F4ng Macro, th\u00FA c\u01B0ng t\u1EF1 l\u1EDBn 6 m\u1ED1c") -ForegroundColor DarkGray
    Write-Host (U "  [3] Google Sheets Desktop (.xlsx)  [D\u00E0nh cho tr\u00ECnh duy\u1EC7t]") -ForegroundColor Yellow
    Write-Host (U "      -> T\u1EA3i v\u1EC1 \u0111\u1EC3 import l\u00EAn Google Drive (k\u00E8m Apps Script)") -ForegroundColor DarkGray
    Write-Host (U "  [4] Google Sheets Mobile (.xlsx)  [D\u00E0nh cho \u0111i\u1EC7n tho\u1EA1i / iPad]") -ForegroundColor Magenta
    Write-Host (U "      -> B\u1ED1 c\u1EE5c 1 c\u1ED9t d\u1ECDc bo tr\u00F2n d\u1EC5 vu\u1ED1t tr\u00EAn App Google Trang t\u00EDnh") -ForegroundColor DarkGray
    Write-Host (U "  [5] T\u1EA3i tr\u1ECDn b\u1ED9 t\u1EA5t c\u1EA3 4 phi\u00EAn b\u1EA3n (120 t\u1EC7p)") -ForegroundColor White
    Write-Host (U "  [0] Tho\u00E1t") -ForegroundColor DarkGray
    Write-Host ""
    $edChoiceRaw = (Read-Host (U "  > Nh\u1EADp s\u1ED1 phi\u00EAn b\u1EA3n (1-5, m\u1EB7c \u0111\u1ECBnh [1])")).Trim()
    if ($edChoiceRaw -eq "") { $edChoiceRaw = "1" }
}

$selectedEditions = Resolve-EditionKeys $edChoiceRaw
if ($selectedEditions.Count -eq 0) {
    Write-Host (U "  T\u1EA1m bi\u1EC7t! Ch\u00FAc b\u1EA1n h\u1ECDc t\u1EEB v\u1EF1ng th\u1EADt vui m\u1ED7i ng\u00E0y!") -ForegroundColor Cyan
    return
}

# =============================================================================
# STEP 2: GROUP / TEMPLATE SELECTION
# =============================================================================
$selRaw = ""
if ($All) {
    $selRaw = "ALL"
} elseif (-not [string]::IsNullOrWhiteSpace($Group)) {
    $selRaw = $Group
} elseif (-not [string]::IsNullOrWhiteSpace($Select)) {
    $selRaw = $Select
}

if ([string]::IsNullOrWhiteSpace($selRaw)) {
    Write-Host ""
    Write-Host (U "  B\u01AF\u1EDAC 2 \u2014 CH\u1ECCN NH\u00D3M TH\u00DA C\u01AFNG HO\u1EB6C M\u1EAAU L\u1EBA (01\u201330):") -ForegroundColor White
    Write-Host "  ----------------------------------------------------------------------" -ForegroundColor DarkGray

    $groupColors = @{
        "cats" = "Magenta"; "dogs" = "Yellow"; "capybaras" = "Green"; "bears" = "Cyan"; "friends" = "White"; "wild" = "DarkYellow"; "christmas" = "Red"
    }
    foreach ($grp in $manifest.groups) {
        $col = if ($groupColors.ContainsKey($grp.id)) { $groupColors[$grp.id] } else { "Cyan" }
        Write-Host ("  [{0}] {1} ({2})" -f $grp.id, $grp.name_vi, $grp.range) -ForegroundColor $col
        foreach ($tpl in ($manifest.templates | Where-Object { $_.group -eq $grp.id })) {
            Write-Host ("      [{0}] {1,-28} - {2}" -f $tpl.num, $tpl.en_name, $tpl.vn_name) -ForegroundColor Gray
        }
    }
    Write-Host "  ----------------------------------------------------------------------" -ForegroundColor DarkGray
    Write-Host (U "  [All] T\u1EA3i c\u1EA3 30 m\u1EABu  |  Ho\u1EB7c nh\u1EADp t\u00EAn nh\u00F3m: christmas, wild, cats, dogs, capybaras, bears, friends") -ForegroundColor Green
    Write-Host (U "  [0]   Tho\u00E1t          |  Ho\u1EB7c nh\u1EADp s\u1ED1 l\u1EBB / d\u1EA3i s\u1ED1: vd 1, 6, 11, 26, 30  ho\u1EB7c  26-30") -ForegroundColor Yellow
    Write-Host ""
    $selRaw = (Read-Host (U "  > L\u1EF1a ch\u1ECDn c\u1EE7a b\u1EA1n (m\u1EB7c \u0111\u1ECBnh [All])")).Trim()
    if ($selRaw -eq "") { $selRaw = "ALL" }
}

$parsed = Resolve-TemplateSelection $selRaw $manifest
if ($parsed.Quit -or $parsed.Ids.Count -eq 0) {
    Write-Host (U "  Kh\u00F4ng c\u00F3 m\u1EABu n\u00E0o \u0111\u01B0\u1EE3c ch\u1ECDn. T\u1EA1m bi\u1EC7t!") -ForegroundColor Cyan
    return
}

# =============================================================================
# STEP 3: TARGET SAVE DIRECTORY
# =============================================================================
$defaultDir = Get-DefaultOutDir
$targetDir = $OutDir
$isNonInteractive = ($All -or -not [string]::IsNullOrWhiteSpace($Edition) -or -not [string]::IsNullOrWhiteSpace($Select) -or -not [string]::IsNullOrWhiteSpace($Group))
if ([string]::IsNullOrWhiteSpace($targetDir)) {
    if ($isNonInteractive) {
        $targetDir = $defaultDir
    } else {
        Write-Host ""
        Write-Host (U "  B\u01AF\u1EDAC 3 \u2014 CH\u1ECCN TH\u01AF M\u1EE4C L\u01AFU FILE:") -ForegroundColor White
        Write-Host (U "  M\u1EB7c \u0111\u1ECBnh: ") -NoNewline -ForegroundColor Cyan
        Write-Host $defaultDir -ForegroundColor Cyan
        $dirInput = (Read-Host (U "  > Nh\u1EA5n Enter \u0111\u1EC3 d\u00F9ng m\u1EB7c \u0111\u1ECBnh, ho\u1EB7c d\u00E1n \u0111\u01B0\u1EDDng d\u1EABn kh\u00E1c")).Trim()
        if ($dirInput -eq "") { $targetDir = $defaultDir } else { $targetDir = $dirInput }
    }
}
New-Item -ItemType Directory -Force -Path $targetDir | Out-Null

# =============================================================================
# BUILD DOWNLOAD QUEUE & RUN WITH PROGRESS + UNBLOCK-FILE
# =============================================================================
$queue = New-Object System.Collections.Generic.List[hashtable]
$includeGS = $false

foreach ($edKey in $selectedEditions) {
    if ($edKey -in @("google_sheets_edition", "mobile_portrait_sheets")) { $includeGS = $true }
    foreach ($id in $parsed.Ids) {
        $tpl = $manifest.templates | Where-Object { [int]$_.id -eq $id } | Select-Object -First 1
        $item = $tpl.editions.$edKey
        $leaf = Split-Path -Leaf $item.path
        $dest = if ($selectedEditions.Count -gt 1) {
            Join-Path (Join-Path $targetDir $edKey) $leaf
        } else {
            Join-Path $targetDir $leaf
        }
        $queue.Add(@{
            Url        = $item.url
            Dest       = $dest
            Label      = $leaf
            IsWorkbook = $true
        })
    }
}

if ($includeGS -and $manifest.extras -and $manifest.extras.google_apps_script) {
    $gs = $manifest.extras.google_apps_script
    $gsLeaf = Split-Path -Leaf $gs.path
    $queue.Add(@{
        Url        = $gs.url
        Dest       = (Join-Path $targetDir $gsLeaf)
        Label      = $gsLeaf
        IsWorkbook = $false
    })
}

Write-Host ""
Write-Host (U "  \u0110ang t\u1EA3i $($queue.Count) t\u1EC7p v\u1EC1: ") -NoNewline -ForegroundColor Cyan
Write-Host "$targetDir ..." -ForegroundColor Cyan
$okCount = 0
$total = $queue.Count

for ($i = 0; $i -lt $total; $i++) {
    $q = $queue[$i]
    $n = $i + 1
    $pct = [int][math]::Floor(($n * 100) / [math]::Max($total, 1))
    Write-Progress -Activity (U "T\u1EA3i Vocabulary Tracker by Dyu") -Status "[$n/$total] $($q.Label)" -PercentComplete $pct
    Write-Host ("  [{0}/{1}] " -f $n, $total) -NoNewline -ForegroundColor DarkGray

    if (Download-WithRetry -Url $q.Url -DestPath $q.Dest -IsWorkbook $q.IsWorkbook) {
        $kb = [math]::Round((Get-Item $q.Dest).Length / 1024, 1)
        Write-Host "[OK] $($q.Label) ($kb KB)" -ForegroundColor Green
        $okCount++
    }
}
Write-Progress -Activity (U "T\u1EA3i Vocabulary Tracker by Dyu") -Completed

Write-Host ""
Write-Host "========================================================================" -ForegroundColor Magenta
Write-Host (U "  HO\u00C0N T\u1EA4T: \u0110\u00E3 t\u1EA3i th\u00E0nh c\u00F4ng $okCount / $total t\u1EC7p!") -ForegroundColor Green
Write-Host (U "  Th\u01B0 m\u1EE5c:  ") -NoNewline -ForegroundColor White
Write-Host $targetDir -ForegroundColor White
if ($selectedEditions -contains "pro_macro") {
    Write-Host (U "  M\u1EB9o nh\u1ECF: \u0110\u00E3 t\u1EF1 \u0111\u1ED9ng ch\u1EA1y Unblock-File \u0111\u1EC3 g\u1EE1 ch\u1EB7n Windows \u2014 m\u1EDF .xlsm v\u00E0 b\u1EA5m Enable Content l\u00E0 d\u00F9ng ngay!") -ForegroundColor Yellow
} else {
    Write-Host (U "  M\u1EB9o nh\u1ECF: Nh\u1EA5p \u0111\u00FAp file .xlsx ho\u1EB7c t\u1EA3i l\u00EAn Google Drive l\u00E0 s\u1EED d\u1EE5ng ngay!") -ForegroundColor Yellow
}
Write-Host "========================================================================" -ForegroundColor Magenta

if (-not $NoOpen -and -not $isNonInteractive) {
    $openAns = (Read-Host (U "  M\u1EDF th\u01B0 m\u1EE5c v\u1EEBa t\u1EA3i ngay b\u00E2y gi\u1EDD? (Y/n)")).Trim()
    if ($openAns -eq "" -or $openAns -match '^[Yy]') {
        Start-Process explorer.exe $targetDir
    }
}
