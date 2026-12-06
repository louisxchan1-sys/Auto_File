<#
.SYNOPSIS
  BMKC 00_工作區 自動歸檔工具（Claude 與 Antigravity 共用）

.DESCRIPTION
  三階段：報告 → 批核 → 執行。
    -Mode Report  （預設）唯讀掃描，輸出 plan.csv ＋ report.md，不改動任何檔案。
    -Mode Execute 讀 plan.csv，只處理已批核項目；未加 -Apply 時只模擬（dry-run）。
    -Mode Undo    依變更紀錄把「移動」還原；未加 -Apply 時只模擬。
    -Mode Review  AI 代理改過 plan.csv（改類別／改目標／AI意見）後，重新產生 review.html。
    -Mode Learn   讀已審查的 plan.csv，把「記住」列寫入 overrides.json 及學習紀錄；
                  未加 -Apply 時只預覽；加 -Commit 會 git commit 並推送 main。
  審查：plan.csv 可在 Excel 編輯（另存「CSV UTF-8」），或開同一資料夾的 review.html。
    批核＝Y／N；改類別＝類別 ID 或「過時」；改目標＝目的資料夾（不含項目名，多個以 | 分隔）；
    記住＝Y（記住此項目名）或關鍵詞（名稱含此詞者同樣處理）。
  鐵律：只複製與移動，絕不刪除；歸檔及過時檔案都移入 900_已完成（不設封存區）；目標已有同名而內容不同者不覆蓋，列「衝突」。

.EXAMPLE
  .\Invoke-AutoFile.ps1                                   # 出報告
  .\Invoke-AutoFile.ps1 -Mode Execute -Plan <plan.csv> -Approve "1,3,5"          # 模擬
  .\Invoke-AutoFile.ps1 -Mode Execute -Plan <plan.csv> -Approve "1,3,5" -Apply   # 真正執行
  .\Invoke-AutoFile.ps1 -Mode Execute -Plan <plan.csv> -Approve "高,7,10-12"    # 高信心全部＋個別編號
  .\Invoke-AutoFile.ps1 -Mode Undo -ChangeLog <changes.csv> -Apply
  .\Invoke-AutoFile.ps1 -Mode Learn -Plan <plan.csv> -Apply -Commit
#>
[CmdletBinding()]
param(
    [ValidateSet('Report', 'Review', 'Execute', 'Undo', 'Learn')]
    [string]$Mode = 'Report',
    [string]$Root,
    [string]$NRoot,
    [string]$Config,
    [string]$OutDir,
    [string]$Plan,
    [string]$Approve,
    [string]$ChangeLog,
    [switch]$Apply,
    [string]$Overrides,
    [string]$Schedule,
    [string]$LearnLog,
    [switch]$Commit,
    [datetime]$Now = (Get-Date)
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $Config) { $Config = Join-Path $ScriptDir '..\config\routing.json' }
$Cfg = Get-Content -LiteralPath $Config -Raw -Encoding UTF8 | ConvertFrom-Json

$ConfigDir = Split-Path -Parent $Config
if (-not $Overrides) { $Overrides = Join-Path $ConfigDir 'overrides.json' }
if (-not $Schedule) { $Schedule = Join-Path $ConfigDir 'project-schedule.json' }
if (-not $LearnLog) { $LearnLog = Join-Path $ConfigDir 'learning-log.csv' }
$OvRules = @()
if (Test-Path -LiteralPath $Overrides) {
    $ovObj = Get-Content -LiteralPath $Overrides -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($ovObj.rules) { $OvRules = @($ovObj.rules) }
}
$ScheduleItems = @()
if (Test-Path -LiteralPath $Schedule) {
    $schObj = Get-Content -LiteralPath $Schedule -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($schObj.projects) { $ScheduleItems = @($schObj.projects) }
}
$PlanCols = 'ID', '信心', '動作', '項目', '來源', '類別', '目標', '狀態', '說明', 'AI意見', '批核', '改類別', '改目標', '記住'

$CsvEnc = 'UTF8'
if ($PSVersionTable.PSVersion.Major -ge 6) { $CsvEnc = 'utf8BOM' }
$Stamp = $Now.ToString('yyyyMMdd_HHmmss')

# ---------------- 共用函式 ----------------
function Test-AnyContains([string]$Text, $Patterns) {
    if (-not $Text -or -not $Patterns) { return $false }
    foreach ($p in $Patterns) {
        if ($p -and $Text.IndexOf([string]$p, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true }
    }
    return $false
}
function Test-AnyLike([string]$Name, $Patterns) {
    foreach ($p in $Patterns) { if ($Name -like $p) { return $true } }
    return $false
}
function Get-RelPath([string]$BaseDir, [string]$FullPath) {
    $trimmed = $BaseDir.TrimEnd('\', '/')
    if ($FullPath.StartsWith($trimmed, [StringComparison]::OrdinalIgnoreCase)) { return $FullPath.Substring($trimmed.Length).TrimStart('\', '/') }
    return $FullPath
}
function Get-Files([string]$Path) {
    # 只列一個工作項目內的檔案（不會掃全碟）
    if (Test-Path -LiteralPath $Path -PathType Leaf) { return @(Get-Item -LiteralPath $Path -Force) }
    return @(Get-ChildItem -LiteralPath $Path -Recurse -File -Force -ErrorAction SilentlyContinue |
        Where-Object { -not (Test-AnyLike $_.Name $Cfg.ignoreFiles) })
}
function Get-Md5([string]$Path) { (Get-FileHash -LiteralPath $Path -Algorithm MD5).Hash }
function Test-SameFile($FileA, $FileB) {
    if ($FileA.Length -ne $FileB.Length) { return $false }
    if ($FileA.LastWriteTimeUtc -eq $FileB.LastWriteTimeUtc) { return $true }
    return (Get-Md5 $FileA.FullName) -eq (Get-Md5 $FileB.FullName)
}

function Resolve-Root {
    if ($Root) { return $Root }
    foreach ($c in $Cfg.rootCandidates) { if (Test-Path -LiteralPath (Join-Path $c $Cfg.workspace)) { return $c } }
    throw "找不到 BMKC 根目錄，請用 -Root 指定。"
}

function Get-YearScope([string]$Name, [datetime]$LastWrite) {
    if (Test-AnyContains $Name $Cfg.scope.strongCurrent) { return '2627' }
    if (Test-AnyContains $Name $Cfg.scope.old) { return 'old' }
    if (Test-AnyContains $Name $Cfg.scope.weakCurrent) { return '2627' }
    if ($LastWrite -ge [datetime]$Cfg.scope.cutoffDate) { return '2627' }
    return 'old'
}

# 從項目名稱擷取明確活動日期（排除 26-27／2026-27 等學年寫法）；若有多個日期取最遲者
function Get-ItemEventDate([string]$Text) {
    if (-not $Text) { return $null }
    $best = $null
    function Try-PickDate([int]$Yr, [int]$Mo, [int]$Dy) {
        if ($Yr -lt 2020 -or $Yr -gt 2099 -or $Mo -lt 1 -or $Mo -gt 12) { return $null }
        $maxD = [datetime]::DaysInMonth($Yr, $Mo)
        if ($Dy -lt 1 -or $Dy -gt $maxD) { return $null }
        return (New-Object datetime($Yr, $Mo, $Dy))
    }
    foreach ($m in [regex]::Matches($Text, '(?<!\d)(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?!\d)')) {
        $dt = Try-PickDate ([int]$m.Groups[1].Value) ([int]$m.Groups[2].Value) ([int]$m.Groups[3].Value)
        if ($dt -and (-not $best -or $dt -gt $best)) { $best = $dt }
    }
    foreach ($m in [regex]::Matches($Text, '(?<!\d)(\d{1,2})[-/](\d{1,2})[-/](\d{4})(?!\d)')) {
        $dt = Try-PickDate ([int]$m.Groups[3].Value) ([int]$m.Groups[2].Value) ([int]$m.Groups[1].Value)
        if ($dt -and (-not $best -or $dt -gt $best)) { $best = $dt }
    }
    foreach ($m in [regex]::Matches($Text, '(?i)(?<!\d)(?:xx|\?\?)[-/](\d{1,2})[-/](\d{4})(?!\d)')) {
        $yr = [int]$m.Groups[2].Value; $mo = [int]$m.Groups[1].Value
        if ($yr -ge 2020 -and $yr -le 2099 -and $mo -ge 1 -and $mo -le 12) {
            $dt = Try-PickDate $yr $mo ([datetime]::DaysInMonth($yr, $mo))
            if ($dt -and (-not $best -or $dt -gt $best)) { $best = $dt }
        }
    }
    foreach ($m in [regex]::Matches($Text, '(\d{4})年(\d{1,2})月(?:(\d{1,2})日)?')) {
        $yr = [int]$m.Groups[1].Value; $mo = [int]$m.Groups[2].Value
        if ($yr -ge 2020 -and $yr -le 2099 -and $mo -ge 1 -and $mo -le 12) {
            $dy = if ($m.Groups[3].Success) { [int]$m.Groups[3].Value } else { [datetime]::DaysInMonth($yr, $mo) }
            $dt = Try-PickDate $yr $mo $dy
            if ($dt -and (-not $best -or $dt -gt $best)) { $best = $dt }
        }
    }
    return $best
}

# 查項目完成時間表（project-schedule.json）
function Find-Schedule([string]$Label, [string]$Name) {
    foreach ($p in $ScheduleItems) {
        if (-not $p.match) { continue }
        $pat = [string]$p.match
        if (($Label -and $Label.IndexOf($pat, [StringComparison]::OrdinalIgnoreCase) -ge 0) -or
            ($Name -and $Name.IndexOf($pat, [StringComparison]::OrdinalIgnoreCase) -ge 0)) {
            return $p
        }
    }
    return $null
}

# 判斷項目是否明顯未完成／跟進中（是則只同步不歸檔）
function Test-InProgress([string]$Text, [string]$Label = '') {
    $sch = Find-Schedule $Label $Text
    if ($sch) {
        $stVal = ([string]$sch.status).Trim()
        if ($stVal -eq '已完成') { return @{ Keep = $false; Reason = ''; ForceReview = $false } }
        if ($stVal -eq '待確認') {
            return @{ Keep = $true; Reason = '完成時間待確認，暫不歸檔（請告知預計完成日）'; ForceReview = $true }
        }
        if ($stVal -eq '進行中') {
            if ($sch.dueDate) {
                $due = [datetime]$sch.dueDate
                if ($due.Date -gt $Now.Date) {
                    return @{ Keep = $true; Reason = "項目跟進中（預計完成 $($due.ToString('yyyy-MM-dd'))），不歸檔"; ForceReview = $false }
                }
                return @{ Keep = $false; Reason = "已過預計完成日（$($due.ToString('yyyy-MM-dd'))），請確認是否已完成歸檔"; ForceReview = $true }
            }
            return @{ Keep = $true; Reason = '項目跟進中（未定完成日），不歸檔'; ForceReview = $false }
        }
    }
    if ($Cfg.completedPatterns -and (Test-AnyContains $Text $Cfg.completedPatterns)) {
        return @{ Keep = $false; Reason = ''; ForceReview = $false }
    }
    if ($Cfg.inProgressPatterns -and (Test-AnyContains $Text $Cfg.inProgressPatterns)) {
        return @{ Keep = $true; Reason = '名稱標示未完成／跟進中，不歸檔'; ForceReview = $false }
    }
    if ($Cfg.keepFutureDates) {
        $evDate = Get-ItemEventDate $Text
        if ($evDate -and $evDate.Date -gt $Now.Date) {
            return @{ Keep = $true; Reason = "活動日期在未來（$($evDate.ToString('yyyy-MM-dd'))），未完成不歸檔"; ForceReview = $false }
        }
    }
    return @{ Keep = $false; Reason = ''; ForceReview = $false }
}

# $Ctx＝上層資料夾名稱（只用作 context，例如上層是 THS）；關鍵詞只看 $Text 本身
function Find-Category([string]$Text, [string]$Ctx = '') {
    $hits = @()
    $bHit = $null
    $bCtx = $false
    foreach ($c in $Cfg.categories) {
        if ($c.context -and -not (Test-AnyContains "$Ctx $Text" $c.context)) { continue }
        if ($c.group -eq 'B') { $bCtx = $true }
        if (-not (Test-AnyContains $Text $c.keywords)) { continue }
        if ($c.group -eq 'B') { if (-not $bHit) { $bHit = $c } }
        else { $hits += $c }
    }
    if ($bHit) { $hits += $bHit }
    elseif ($bCtx) { $hits += [pscustomobject]@{ id = 'B-THS（未分子類）' } }
    if ($hits.Count -eq 1 -and $hits[0].id -eq 'B-THS（未分子類）') { return @{ Cat = $null; Ambiguous = $false; Ids = '看得出屬 THS，但看不出是哪一類（筆記、工作紙、測考…）' } }
    if ($hits.Count -eq 1) { return @{ Cat = $hits[0]; Ambiguous = $false } }
    if ($hits.Count -gt 1) { return @{ Cat = $null; Ambiguous = $true; Ids = ($hits | ForEach-Object { $_.id }) -join '／' } }
    return @{ Cat = $null; Ambiguous = $false }
}

function Get-CmcSub([string]$Text) {
    foreach ($m in $Cfg.cmcSubfolders) { if (Test-AnyContains $Text $m.keywords) { return $m.sub } }
    return ''
}

function Expand-Target([string]$Template, [string]$RootPath, [string]$NPath, [string]$CmcSub) {
    $cmc = Join-Path $RootPath $Cfg.cmcFolder
    if ($CmcSub) { $cmc = Join-Path $cmc $CmcSub }
    $Template = $Template.Replace('{CMC}', $cmc).Replace('{Root}', $RootPath)
    if ($Template.Contains('{N}')) {
        if (-not $NPath) { return $null }
        $Template = $Template.Replace('{N}', $NPath)
    }
    return $Template
}

# 比對來源與目標：missing / synced / partial / newer / conflict
function Get-SyncState([string]$Src, [string]$Dst) {
    if (-not (Test-Path -LiteralPath $Dst)) { return 'missing' }
    $isFile = Test-Path -LiteralPath $Src -PathType Leaf
    $files = Get-Files $Src
    if ($files.Count -eq 0) { return 'synced' }
    $have = 0; $newer = 0; $conf = 0
    foreach ($f in $files) {
        if ($isFile) { $d = $Dst } else { $d = Join-Path $Dst (Get-RelPath $Src $f.FullName) }
        if (Test-Path -LiteralPath $d -PathType Leaf) {
            $g = Get-Item -LiteralPath $d -Force
            if ($g.Length -eq $f.Length) { $have++ }
            elseif ($f.LastWriteTime -gt $g.LastWriteTime) { $newer++ }
            else { $conf++ }
        }
    }
    if ($conf -gt 0) { return 'conflict' }
    if ($newer -gt 0) { return 'newer' }
    if ($have -eq $files.Count) { return 'synced' }
    if ($have -gt 0) { return 'partial' }
    return 'missing'
}

function Get-VersionBase([string]$Name) {
    $ext = [IO.Path]::GetExtension($Name)
    $b = [IO.Path]::GetFileNameWithoutExtension($Name).Trim()
    $changed = $true
    while ($changed) {
        $changed = $false
        foreach ($rx in $Cfg.archiveRules.versionMarkers) {
            $n = [regex]::Replace($b, $rx, '', 'IgnoreCase').Trim()
            if ($n -ne $b -and $n) { $b = $n; $changed = $true }
        }
    }
    return ($b + $ext).ToLowerInvariant()
}

# 學習規則：exact＝項目名完全相同；contains＝項目名含關鍵詞。先 exact 後 contains，後加者優先。
function Find-Override([string]$Name) {
    $hit = $null
    foreach ($o in $OvRules) { if ($o.type -eq 'exact' -and $Name -eq $o.match) { $hit = $o } }
    if ($hit) { return $hit }
    foreach ($o in $OvRules) { if ($o.type -eq 'contains' -and $o.match -and $Name.IndexOf([string]$o.match, [StringComparison]::OrdinalIgnoreCase) -ge 0) { $hit = $o } }
    return $hit
}
function Get-CategoryById([string]$Id) {
    foreach ($c in $Cfg.categories) { if ($c.id -eq $Id) { return $c } }
    return $null
}
# 讀 plan.csv，並檢查 Excel 另存時有否弄壞編碼（須存為「CSV UTF-8」）
function Read-Plan([string]$Path) {
    $rows = @(Import-Csv -LiteralPath $Path -Encoding UTF8)
    if ($rows.Count -eq 0) { return @() }
    $names = @($rows[0].PSObject.Properties | ForEach-Object { $_.Name })
    if (-not ($names -contains '動作' -and $names -contains '項目' -and $names -contains '批核')) {
        throw "plan.csv 欄名讀不到（多半是 Excel 另存時改了編碼）。請在 Excel「另存新檔」選「CSV UTF-8（逗號分隔）」再試：$Path"
    }
    foreach ($r in $rows) {
        foreach ($k in '信心', 'AI意見', '改類別', '改目標', '記住') {
            if (-not ($r.PSObject.Properties.Name -contains $k)) { $r | Add-Member -NotePropertyName $k -NotePropertyValue '' }
        }
    }
    return $rows
}
function Test-Yes([string]$V) { return ($V -match '^\s*(Y|y|是|✓|OK|ok)\s*$') }
function Test-No([string]$V) { return ($V -match '^\s*(N|n|否|✗|X|x|NO|no)\s*$') }

# 讀取文件內文（docx／pptx／xlsx 解壓 XML；txt／md／csv 直接讀），只取前段文字作分類輔助
$script:ZipReady = $false
function Get-TextSnippet($Files, [int]$MaxFiles = 5, [int]$MaxChars = 3000) {
    $sb = New-Object System.Text.StringBuilder
    $n = 0
    foreach ($f in $Files) {
        if ($n -ge $MaxFiles) { break }
        if ($f.Length -gt 20MB) { continue }
        $ext = $f.Extension.ToLowerInvariant()
        try {
            if ($ext -in '.txt', '.md', '.csv') {
                $t = [IO.File]::ReadAllText($f.FullName)
                [void]$sb.Append(' ').Append($t.Substring(0, [Math]::Min($t.Length, $MaxChars))); $n++
            }
            elseif ($ext -in '.docx', '.pptx', '.xlsx') {
                if (-not $script:ZipReady) { Add-Type -AssemblyName System.IO.Compression; Add-Type -AssemblyName System.IO.Compression.FileSystem; $script:ZipReady = $true }
                $zip = [IO.Compression.ZipFile]::OpenRead($f.FullName)
                try {
                    $parts = @($zip.Entries | Where-Object { $_.FullName -match '^(word/document|ppt/slides/slide\d+|xl/sharedStrings)\.xml$' } | Select-Object -First 5)
                    foreach ($e in $parts) {
                        $rd = New-Object IO.StreamReader($e.Open())
                        $x = $rd.ReadToEnd(); $rd.Close()
                        $t = [regex]::Replace($x, '<[^>]+>', ' ')
                        [void]$sb.Append(' ').Append($t.Substring(0, [Math]::Min($t.Length, $MaxChars)))
                    }
                    $n++
                }
                finally { $zip.Dispose() }
            }
        }
        catch { }
    }
    return $sb.ToString()
}

# 審查頁：把資料嵌入 review-template.html
function Write-ReviewHtml($PlanRows, [string]$Dir) {
    $tpl = Join-Path $ScriptDir 'review-template.html'
    if (-not (Test-Path -LiteralPath $tpl)) { return $null }
    $data = [ordered]@{
        generated  = $Now.ToString('yyyy-MM-dd HH:mm')
        stamp      = $Stamp
        planDir    = (Resolve-Path -LiteralPath $Dir).Path
        cols       = $PlanCols
        categories = @($Cfg.categories | ForEach-Object { [ordered]@{ id = $_.id; group = $_.group } })
        rows       = @($PlanRows | Select-Object $PlanCols)
    }
    $json = (ConvertTo-Json -InputObject $data -Depth 5 -Compress).Replace('</', '<\/')
    $html = [IO.File]::ReadAllText($tpl, [Text.Encoding]::UTF8).Replace('/*__DATA__*/null', $json)
    $out = Join-Path $Dir 'review.html'
    [IO.File]::WriteAllText($out, $html, (New-Object System.Text.UTF8Encoding($false)))
    return $out
}

# AI 代理改過 plan.csv（改類別／改目標／AI意見）後，重新產生 review.html
function Invoke-Review {
    if (-not $Plan) { throw '請以 -Plan 指定 plan.csv' }
    $out = Write-ReviewHtml @(Read-Plan $Plan) (Split-Path -Parent $Plan)
    Write-Host "審查頁：$out"
    return $out
}

# ---------------- 階段 1：報告 ----------------
function Invoke-Report {
    $RootPath = Resolve-Root
    $NPath = $NRoot; if (-not $NPath) { $NPath = $Cfg.nRoot }
    $NOk = $NPath -and (Test-Path -LiteralPath $NPath)
    if (-not $NOk) { $NPath = $null }
    $Ws = Join-Path $RootPath $Cfg.workspace
    if (-not $OutDir) { $script:OutDir = Join-Path $ScriptDir "..\reports\$Stamp" }
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null

    $rows = New-Object System.Collections.ArrayList
    # 信心：高＝可一句批核；中＝建議看一眼；低＝必須人手決定
    function Add-Row($h) {
        $script:id++; $h['ID'] = $script:id
        foreach ($k in 'AI意見', '改類別', '改目標', '記住') { if (-not $h.ContainsKey($k)) { $h[$k] = '' } }
        if (-not $h.ContainsKey('信心')) {
            $h['信心'] = '中'
            if ($h['動作'] -like '待*') { $h['信心'] = '低' }
            elseif ($h['類別'] -in '暫存檔', 'N:互補') { $h['信心'] = '高' }
        }
        [void]$rows.Add([pscustomobject]$h)
    }
    $script:id = 0
    $script:OvHits = @{}

    $script:Ignored = 0
    $maxDepth = 3; if ($Cfg.maxDepth) { $maxDepth = [int]$Cfg.maxDepth }

    # 逐項判斷；資料夾本身判斷不到時，逐層判斷其子資料夾／檔案（例如 THS 內各資料夾分去不同位置）
    function Invoke-Item($i, [string]$Source, [string]$Ctx, [int]$Depth) {
        if (-not $i.PSIsContainer -and (Test-AnyLike $i.Name $Cfg.ignoreFiles)) {
            if ($Depth -eq 0 -and (Test-AnyLike $i.Name $Cfg.archiveRules.junkFiles)) {
                Add-Row @{ 動作 = '過時'; 項目 = $i.Name; 來源 = (Get-RelPath $RootPath $i.FullName); 類別 = '暫存檔'; 目標 = ''; 狀態 = '暫存／系統檔'; 說明 = '移入 900_已完成\過時檔案，不刪除'; 批核 = '' }
            }
            return ''
        }
        $files = Get-Files $i.FullName
        # 以內部檔案最新修改日期為準（資料夾本身的日期會因搬動而變）
        $last = [datetime]::MinValue
        foreach ($f in $files) { if ($f.LastWriteTime -gt $last) { $last = $f.LastWriteTime } }
        if ($last -eq [datetime]::MinValue) { $last = $i.LastWriteTime }
        $scope = Get-YearScope "$Ctx $($i.Name)" $last
        $rel = Get-RelPath $RootPath $i.FullName
        $label = $i.Name; if ($Depth -gt 0) { $label = Get-RelPath (Join-Path $RootPath $Cfg.workspace) $i.FullName }
        $ov = Find-Override $i.Name
        if ($ov) {
            $ovKey = "$($ov.type):$($ov.match)"; $script:OvHits[$ovKey] = 1 + [int]$script:OvHits[$ovKey]
            if ($ov.action -eq 'ignore') { $script:Ignored++; return $scope }
            if ($ov.action -in @('過時', '封存')) {
                Add-Row @{ 動作 = '過時'; 項目 = $label; 來源 = $rel; 類別 = '已學習：過時'; 目標 = ''; 狀態 = '依你過往決定'; 說明 = "學習規則「$($ov.match)」"; 批核 = ''; 信心 = '高' }
                return $scope
            }
        }

        if ($scope -eq 'old') {
            if ($Cfg.archiveRules.oldYear) {
                $conf = '中'; if (Test-AnyContains "$Ctx $($i.Name)" $Cfg.scope.old) { $conf = '高' }
                Add-Row @{ 動作 = '過時'; 項目 = $label; 來源 = $rel; 類別 = '舊年度'; 目標 = ''; 狀態 = '2526 或更早'; 說明 = "最後修改 $($last.ToString('yyyy-MM-dd'))"; 批核 = ''; 信心 = $conf }
            }
            return $scope
        }

        # 分類：學習規則 → 名稱 → 逐層子項目 → 內部檔名 → 文件內容
        $how = '名稱'
        $r = @{ Cat = $null; Ambiguous = $false }
        if ($ov -and $ov.category) {
            $oc = Get-CategoryById $ov.category
            if ($oc) { $r = @{ Cat = $oc; Ambiguous = $false }; $how = '學習' }
        }
        elseif ($ov -and $ov.targets) {
            $r = @{ Cat = [pscustomobject]@{ id = '自訂'; group = 'X'; targets = @($ov.targets) }; Ambiguous = $false }; $how = '學習'
        }
        if (-not $r.Cat) { $r = Find-Category $i.Name $Ctx; $how = '名稱' }

        if (-not $r.Cat -and $i.PSIsContainer -and $Depth -lt $maxDepth) {
            $kids = @(Get-ChildItem -LiteralPath $i.FullName -Force | Where-Object { $Cfg.exclude -notcontains $_.Name -and -not (-not $_.PSIsContainer -and (Test-AnyLike $_.Name $Cfg.ignoreFiles)) })
            # 只在有子資料夾時才拆開；只有檔案的資料夾視為一個整體
            if (@($kids | Where-Object { $_.PSIsContainer }).Count -gt 0) {
                $mark = $rows.Count; $markId = $script:id
                foreach ($k in $kids) { [void](Invoke-Item $k $Source "$Ctx $($i.Name)" ($Depth + 1)) }
                $added = @($rows | Select-Object -Skip $mark)
                if (@($added | Where-Object { $_.動作 -notlike '待用戶指派*' }).Count -gt 0) { return $scope }
                # 子項目全部判斷不到 → 撤回，改為整個資料夾一項
                if ($rows.Count -gt $mark) { $rows.RemoveRange($mark, $rows.Count - $mark) }
                $script:id = $markId
            }
        }
        if (-not $r.Cat -and -not $r.Ambiguous -and $i.PSIsContainer) {
            $r = Find-Category ($i.Name + ' ' + (($files | Select-Object -First 200 | ForEach-Object { $_.Name }) -join ' ')) $Ctx
            $how = '按資料夾內的檔名推斷，請核對'
        }
        if (-not $r.Cat -and -not $r.Ambiguous) {
            $snip = Get-TextSnippet $files
            if ($snip) {
                $r2 = Find-Category "$($i.Name) $snip" $Ctx
                if ($r2.Cat) { $r = $r2; $how = '按文件內文推斷，請核對' }
            }
        }
        if (-not $r.Cat) {
            $why = '名稱看不出屬於哪一類'; if ($r.Ambiguous) { $why = "同時像「$($r.Ids)」，請你揀一個" } elseif ($r.Ids) { $why = $r.Ids }
            $progUn = Test-InProgress "$Ctx $($i.Name)" $label
            if ($progUn.Reason) { $why = "$why；$($progUn.Reason)" }
            $act = '待用戶指派'
            if (($Now - $last).TotalDays -gt $Cfg.archiveRules.staleDays) { $act = '待用戶指派（可考慮移走）' }
            Add-Row @{ 動作 = $act; 項目 = $label; 來源 = $rel; 類別 = ''; 目標 = ''; 狀態 = '待用戶指派'; 說明 = $why; 批核 = '' }
            return $scope
        }
        $cat = $r.Cat
        $sub = ''; if ($cat.group -eq 'A') { $sub = Get-CmcSub ($i.Name + ' ' + (($files | Select-Object -First 50 | ForEach-Object { $_.Name }) -join ' ')) }
        $targets = @(); $states = @(); $notes = @()
        foreach ($t in $cat.targets) {
            $tgtBase = Expand-Target $t $RootPath $NPath $sub
            if (-not $tgtBase) { $notes += 'N: 未連線（不在校？），第三份待回校補做'; continue }
            $dstPath = Join-Path $tgtBase $i.Name
            $targets += $dstPath
            $states += (Get-SyncState $i.FullName $dstPath)
        }
        if ($cat.group -eq 'A' -and -not $sub) { $notes += 'CMC 文件內沒有合適的子資料夾，暫放 2627 第一層' }
        if ($cat.note) { $notes += $cat.note }
        if ($Depth -gt 0) { $notes += "按所在資料夾「$((Split-Path -Leaf (Split-Path -Parent $i.FullName)))」及本身名稱判斷" }
        if ($how -eq '學習') { $notes += "依你之前教過的規則「$($ov.match)」" }
        elseif ($how -ne '名稱') { $notes += $how }

        $syncedN = @($states | Where-Object { $_ -eq 'synced' }).Count
        if ($states -contains 'conflict') { $st = '兩邊內容不同' }
        elseif ($states -contains 'newer') { $st = '版本較新（工作區較新）' }
        elseif ($states.Count -gt 0 -and $syncedN -eq $states.Count) { $st = '已同步' }
        elseif ($cat.group -eq 'A' -and ($syncedN -gt 0 -or $states -contains 'partial')) { $st = '只同步了一處' }
        else { $st = '未同步' }

        $keepFull = (Test-AnyContains "$Ctx $($i.Name)" $Cfg.keepInPlacePatterns) -or $cat.keepInPlace
        $prog = Test-InProgress "$Ctx $($i.Name)" $label
        if ($keepFull) { $act = '只同步'; $notes += '全年／持續更新，不歸檔' }
        elseif ($prog.Keep) { $act = '只同步'; $notes += $prog.Reason }
        elseif ($st -eq '已同步') { $act = '歸檔' }
        else { $act = '同步歸檔' }
        if (-not $prog.Keep -and $prog.Reason) { $notes += $prog.Reason }
        if ($st -eq '兩邊內容不同') { $act = '待人手處理' }

        $explicitYear = (Test-AnyContains "$Ctx $($i.Name)" $Cfg.scope.strongCurrent) -or (Test-AnyContains "$Ctx $($i.Name)" $Cfg.scope.weakCurrent)
        if ($act -like '待*' -or $how -like '*推斷*') { $conf = '低' }
        elseif ($prog.ForceReview) { $conf = '中' }
        elseif ($how -eq '學習' -or $act -eq '無需處理') { $conf = '高' }
        elseif ($explicitYear -and -not $cat.note -and ($cat.group -ne 'A' -or $sub)) { $conf = '高' }
        else { $conf = '中' }
        Add-Row @{ 動作 = $act; 項目 = $label; 來源 = $rel; 類別 = $cat.id; 目標 = (($targets | ForEach-Object { Get-RelPath $RootPath $_ }) -join ' | '); 狀態 = $st; 說明 = ($notes -join '；'); 批核 = ''; 信心 = $conf }
        return $scope
    }

    $items = @()
    foreach ($c in @(Get-ChildItem -LiteralPath $Ws -Force | Where-Object { $Cfg.exclude -notcontains $_.Name })) {
        $items += @{ Item = $c; Source = 'ws'; Scope = '' }
    }
    # 900_已完成 內的檔案已處理完畢，不再掃描
    foreach ($it in $items) { $it.Scope = Invoke-Item $it.Item $it.Source '' 0 }

    # 重複舊版（只看工作區內、2627 範圍的檔案）
    if ($Cfg.archiveRules.duplicateVersions) {
        $wsFiles = @()
        foreach ($it in $items) { if ($it.Source -eq 'ws' -and $it.Scope -eq '2627') { $wsFiles += Get-Files $it.Item.FullName } }
        $groups = $wsFiles | Group-Object { (Split-Path -Parent $_.FullName) + '|' + (Get-VersionBase $_.Name) } | Where-Object { $_.Count -gt 1 }
        foreach ($g in $groups) {
            $sorted = @($g.Group | Sort-Object LastWriteTime -Descending)
            foreach ($o in ($sorted | Select-Object -Skip 1)) {
                Add-Row @{ 動作 = '過時'; 項目 = $o.Name; 來源 = (Get-RelPath $RootPath $o.FullName); 類別 = '重複舊版'; 目標 = ''; 狀態 = '有較新版本'; 說明 = "保留最新：$($sorted[0].Name)"; 批核 = '' }
            }
        }
    }

    # OneDrive ↔ N: 雙向核對
    $mirrorNote = ''
    if (-not $NOk) { $mirrorNote = 'N: 未連線（不在校內？），本次略過雙向核對。' }
    else {
        foreach ($p in $Cfg.mirrorPairs) {
            $MirrorL = Join-Path $RootPath $p.local; $MirrorR = Join-Path $NPath $p.n
            if (-not (Test-Path -LiteralPath $MirrorL) -or -not (Test-Path -LiteralPath $MirrorR)) { $mirrorNote += "缺資料夾：$($p.local) 或 N:\$($p.n)。"; continue }
            $lf = @{}; foreach ($f in (Get-Files $MirrorL)) { $lf[(Get-RelPath $MirrorL $f.FullName)] = $f }
            $rf = @{}; foreach ($f in (Get-Files $MirrorR)) { $rf[(Get-RelPath $MirrorR $f.FullName)] = $f }
            foreach ($k in $lf.Keys) {
                if (-not $rf.ContainsKey($k)) {
                    Add-Row @{ 動作 = '互補複製'; 項目 = $k; 來源 = (Get-RelPath $RootPath $lf[$k].FullName); 類別 = 'N:互補'; 目標 = (Join-Path $MirrorR $k); 狀態 = '只在 OneDrive'; 說明 = '常設批准'; 批核 = 'Y' }
                }
                elseif (-not (Test-SameFile $lf[$k] $rf[$k])) {
                    Add-Row @{ 動作 = '待人手處理'; 項目 = $k; 來源 = (Get-RelPath $RootPath $lf[$k].FullName); 類別 = 'N:互補'; 目標 = (Join-Path $MirrorR $k); 狀態 = '兩邊內容不同'; 說明 = '不覆蓋，請決定保留哪版'; 批核 = '' }
                }
            }
            foreach ($k in $rf.Keys) {
                if (-not $lf.ContainsKey($k)) {
                    Add-Row @{ 動作 = '互補複製'; 項目 = $k; 來源 = $rf[$k].FullName; 類別 = 'N:互補'; 目標 = (Get-RelPath $RootPath (Join-Path $MirrorL $k)); 狀態 = '只在 N:'; 說明 = '常設批准；如屬本組工作，問是否補入 CMC 文件'; 批核 = 'Y' }
                }
            }
        }
    }

    $planPath = Join-Path $OutDir 'plan.csv'
    $rows | Select-Object $PlanCols | Export-Csv -LiteralPath $planPath -NoTypeInformation -Encoding $CsvEnc

    $high = @($rows | Where-Object { $_.信心 -eq '高' })
    $review = @($rows | Where-Object { $_.信心 -ne '高' })
    $md = New-Object System.Text.StringBuilder
    [void]$md.AppendLine("# 自動歸檔稽核報告（$($Now.ToString('yyyy-MM-dd HH:mm'))）")
    [void]$md.AppendLine('')
    [void]$md.AppendLine("- 根目錄：$(Split-Path -Leaf $RootPath)　｜　N:：$(if ($NOk) {'已連線'} else {'未連線'})")
    [void]$md.AppendLine("- 信心：高 $($high.Count) 項（可一句批核）、須審查 $($review.Count) 項")
    foreach ($g in ($rows | Group-Object 動作)) { [void]$md.AppendLine("- $($g.Name)：$($g.Count) 項") }
    if ($script:Ignored) { [void]$md.AppendLine("- 依學習規則略過（你曾表示不處理）：$($script:Ignored) 項") }
    if ($script:OvHits.Count) { [void]$md.AppendLine("- 學習規則命中：" + (($script:OvHits.Keys | ForEach-Object { "$_ ×$($script:OvHits[$_])" }) -join '、')) }
    if ($mirrorNote) { [void]$md.AppendLine("- $mirrorNote") }
    foreach ($sec in @(@{ T = '須審查（中／低信心）'; R = $review }, @{ T = '高信心（可回覆「高信心全部執行」）'; R = $high })) {
        [void]$md.AppendLine('')
        [void]$md.AppendLine("## $($sec.T)")
        [void]$md.AppendLine('')
        [void]$md.AppendLine('| # | 信心 | 動作 | 項目 | 類別 | 建議目標 | 狀態 | 說明 |')
        [void]$md.AppendLine('|---|---|---|---|---|---|---|---|')
        foreach ($r in $sec.R) {
            [void]$md.AppendLine("| $($r.ID) | $($r.信心) | $($r.動作) | $($r.項目) | $($r.類別) | $($r.目標) | $($r.狀態) | $($r.說明) |")
        }
    }
    [void]$md.AppendLine('')
    [void]$md.AppendLine('## 審查方法')
    [void]$md.AppendLine('- 最快：開同一資料夾的 `review.html`，按 Y／N、揀類別，按「儲存」得 `plan_reviewed.csv`。')
    [void]$md.AppendLine('- Excel：編輯 `plan.csv` 的「批核／改類別／改目標／記住」欄，另存「CSV UTF-8」。')
    [void]$md.AppendLine('- 對話：回覆例如「高信心全部 Y；7 N 記住；9 改 A-校友會 記住；12 改目標 02_中文」。')
    [void]$md.AppendLine('- 改類別可填：' + (($Cfg.categories | ForEach-Object { $_.id }) -join '、') + '、過時')
    [void]$md.AppendLine('- 記住＝Y（記住此項目名）或填關鍵詞（名稱含此詞者下次同樣處理）。')
    [void]$md.AppendLine('')
    [void]$md.AppendLine('> 報告完成，未改動任何檔案。')
    [IO.File]::WriteAllText((Join-Path $OutDir 'report.md'), $md.ToString(), (New-Object System.Text.UTF8Encoding($true)))

    [void](Write-ReviewHtml @($rows) $OutDir)

    Write-Host "報告：$(Join-Path $OutDir 'report.md')"
    Write-Host "計劃：$planPath"
    Write-Host "審查：$(Join-Path $OutDir 'review.html')"
    return $planPath
}

# ---------------- 階段 3：執行 ----------------
$script:Log = New-Object System.Collections.ArrayList
$script:MadeDirs = @{}
function Write-Change($Op, $Src, $Dst, $Result) {
    [void]$script:Log.Add([pscustomobject]@{ 時間 = (Get-Date).ToString('s'); 操作 = $Op; 來源 = $Src; 目標 = $Dst; 結果 = $Result })
    Write-Host ("[{0}] {1} {2} → {3}" -f $Result, $Op, $Src, $Dst)
}
function Confirm-Dir([string]$Dir) {
    if (-not (Test-Path -LiteralPath $Dir) -and -not $script:MadeDirs.ContainsKey($Dir)) {
        $script:MadeDirs[$Dir] = $true
        if ($Apply) { New-Item -ItemType Directory -Path $Dir -Force | Out-Null }
        Write-Change 'MkDir' '' $Dir $(if ($Apply) { '完成' } else { '模擬' })
    }
}
# 複製（合併）：缺的才複製；同名相同略過；同名不同 → 衝突，不覆蓋
function Copy-Merge([string]$Src, [string]$Dst) {
    $ok = $true
    $isFile = Test-Path -LiteralPath $Src -PathType Leaf
    foreach ($f in (Get-Files $Src)) {
        if ($isFile) { $d = $Dst } else { $d = Join-Path $Dst (Get-RelPath $Src $f.FullName) }
        if (Test-Path -LiteralPath $d) {
            if (Test-SameFile $f (Get-Item -LiteralPath $d -Force)) { Write-Change 'Copy' $f.FullName $d '已存在相同' }
            else { Write-Change 'Copy' $f.FullName $d '衝突-不覆蓋'; $ok = $false }
            continue
        }
        Confirm-Dir (Split-Path -Parent $d)
        if ($Apply) { Copy-Item -LiteralPath $f.FullName -Destination $d }
        Write-Change 'Copy' $f.FullName $d $(if ($Apply) { '完成' } else { '模擬' })
    }
    return $ok
}
function Move-Safe([string]$Src, [string]$Dst) {
    if (Test-Path -LiteralPath $Dst) { Write-Change 'Move' $Src $Dst '目標已存在-略過'; return $false }
    Confirm-Dir (Split-Path -Parent $Dst)
    if ($Apply) { Move-Item -LiteralPath $Src -Destination $Dst }
    Write-Change 'Move' $Src $Dst $(if ($Apply) { '完成' } else { '模擬' })
    return $true
}
function Resolve-Full([string]$RootPath, [string]$PathText) {
    if ([IO.Path]::IsPathRooted($PathText)) { return $PathText }
    return (Join-Path $RootPath $PathText)
}

function Invoke-Execute {
    if (-not $Plan) { throw '請以 -Plan 指定 plan.csv' }
    $RootPath = Resolve-Root
    $rows = @(Read-Plan $Plan)
    $NPath = $NRoot; if (-not $NPath) { $NPath = $Cfg.nRoot }
    if ($NPath -and -not (Test-Path -LiteralPath $NPath)) { $NPath = $null }
    # -Approve：all／全部；高（全部高信心）；編號及範圍，如 "高,7,10-12"
    $ids = @()
    foreach ($tok in @($Approve -split '[,，、;；\s]+' | Where-Object { $_ })) {
        if ($tok -in 'all', '全部') { $ids += $rows | ForEach-Object { [int]$_.ID } }
        elseif ($tok -in '高', 'high') { $ids += $rows | Where-Object { $_.信心 -eq '高' } | ForEach-Object { [int]$_.ID } }
        elseif ($tok -match '^(\d+)\s*[-–~至]\s*(\d+)$') { $ids += ([int]$Matches[1])..([int]$Matches[2]) }
        elseif ($tok -match '^\d+$') { $ids += [int]$tok }
        else { throw "看不懂批核編號：$tok" }
    }
    # 不設封存區：已歸檔原件 → 900_已完成\2627；過時檔案 → 900_已完成\過時檔案\<日期>
    $doneDir = Join-Path $RootPath $Cfg.doneFolder
    $staleBase = Join-Path (Join-Path $RootPath $Cfg.staleFolder) $Now.ToString('yyyyMMdd')
    $skipped = 0

    # 套用審查修正：改類別／改目標 → 重新計算動作與目標
    $work = @()
    foreach ($r in $rows) {
        if (Test-No $r.批核) { continue }
        if (-not (($ids -contains [int]$r.ID) -or (Test-Yes $r.批核))) { continue }
        $act = $r.動作
        $tg = @($r.目標 -split '\s*\|\s*' | Where-Object { $_ })
        $newCat = ([string]$r.改類別).Trim()
        $newTgt = ([string]$r.改目標).Trim()
        if ($newCat -in @('過時', '封存')) { $act = '過時'; $tg = @() }
        elseif ($newCat -or $newTgt) {
            $cat = $null
            if ($newCat) {
                $cat = Get-CategoryById $newCat
                if (-not $cat) { Write-Change $act $r.來源 '' "類別「$newCat」不存在-略過"; $skipped++; continue }
            }
            $bases = @()
            if ($newTgt) { $bases = @($newTgt -split '\s*\|\s*' | Where-Object { $_ } | ForEach-Object { Resolve-Full $RootPath $_ }) }
            else {
                $sub = ''; if ($cat.group -eq 'A') { $sub = Get-CmcSub $r.項目 }
                foreach ($t in $cat.targets) {
                    $b = Expand-Target $t $RootPath $NPath $sub
                    if ($b) { $bases += $b } else { Write-Change 'Copy' $r.來源 $t 'N: 未連線-第三份待校內補做' }
                }
            }
            $tg = @($bases | ForEach-Object { Join-Path $_ (Split-Path -Leaf $r.來源) })
            $act = '同步歸檔'
            $progExec = Test-InProgress $r.項目 $r.項目
            if ($r.動作 -eq '只同步' -or ($cat -and $cat.keepInPlace) -or (Test-AnyContains $r.項目 $Cfg.keepInPlacePatterns) -or $progExec.Keep) { $act = '只同步' }
        }
        $work += [pscustomobject]@{ Row = $r; Act = $act; Targets = $tg }
    }

    # 先移走過時檔（例如工作項目內的重複舊版），再同步歸檔
    $ordered = @($work | Where-Object { $_.Act -eq '過時' }) + @($work | Where-Object { $_.Act -ne '過時' })
    foreach ($w in $ordered) {
        $r = $w.Row
        $srcPath = Resolve-Full $RootPath $r.來源
        if (-not (Test-Path -LiteralPath $srcPath)) { Write-Change $w.Act $srcPath '' '來源不存在-略過'; continue }
        switch -Regex ($w.Act) {
            '^(同步歸檔|只同步|歸檔)$' {
                $allOk = $true
                if ($w.Act -ne '歸檔') {
                    foreach ($t in $w.Targets) {
                        if (-not (Copy-Merge $srcPath (Resolve-Full $RootPath $t))) { $allOk = $false }
                    }
                }
                if ($w.Act -ne '只同步') {
                    # 已確認歸檔 → 原件移入 900_已完成\2627（子項目保留上層資料夾名）
                    $relW = Get-RelPath (Join-Path $RootPath $Cfg.workspace) $srcPath
                    if ($allOk) { [void](Move-Safe $srcPath (Join-Path $doneDir $relW)) }
                    else { Write-Change 'Move' $srcPath $doneDir '有衝突-暫不歸檔' }
                }
            }
            '^過時$' {
                $rel = Get-RelPath (Join-Path $RootPath $Cfg.workspace) $srcPath
                [void](Move-Safe $srcPath (Join-Path $staleBase $rel))
            }
            '^互補複製$' { [void](Copy-Merge $srcPath (Resolve-Full $RootPath $r.目標)) }
            '^無需處理$' { }
            default { Write-Change $w.Act $srcPath '' '須人手處理-略過'; $skipped++ }
        }
    }
    $logDir = Split-Path -Parent $Plan
    $logPath = Join-Path $logDir ("changes_{0}{1}.csv" -f $Stamp, $(if ($Apply) { '' } else { '_模擬' }))
    $script:Log | Export-Csv -LiteralPath $logPath -NoTypeInformation -Encoding $CsvEnc
    $c = @($script:Log | Where-Object { $_.操作 -eq 'Copy' -and $_.結果 -in '完成', '模擬' }).Count
    $m = @($script:Log | Where-Object { $_.操作 -eq 'Move' -and $_.結果 -in '完成', '模擬' }).Count
    $x = @($script:Log | Where-Object { $_.結果 -like '衝突*' -or $_.結果 -like '*略過*' }).Count
    $modeText = if ($Apply) { '已執行' } else { '模擬（未改動檔案，加 -Apply 才執行）' }
    Write-Host "$modeText：複製 $c 個檔案、移動 $m 項、尚待處理 $x 項。變更清單：$logPath"
    return $logPath
}

function Invoke-Undo {
    if (-not $ChangeLog) { throw '請以 -ChangeLog 指定 changes_*.csv' }
    $rows = @(Import-Csv -LiteralPath $ChangeLog -Encoding UTF8)
    [array]::Reverse($rows)
    foreach ($r in $rows) {
        if ($r.操作 -ne 'Move' -or $r.結果 -ne '完成') { continue }
        if ((Test-Path -LiteralPath $r.目標) -and -not (Test-Path -LiteralPath $r.來源)) {
            Confirm-Dir (Split-Path -Parent $r.來源)
            if ($Apply) { Move-Item -LiteralPath $r.目標 -Destination $r.來源 }
            Write-Change 'UndoMove' $r.目標 $r.來源 $(if ($Apply) { '完成' } else { '模擬' })
        }
        else { Write-Change 'UndoMove' $r.目標 $r.來源 '無法還原-略過' }
    }
    $logPath = Join-Path (Split-Path -Parent $ChangeLog) ("undo_{0}{1}.csv" -f $Stamp, $(if ($Apply) { '' } else { '_模擬' }))
    $script:Log | Export-Csv -LiteralPath $logPath -NoTypeInformation -Encoding $CsvEnc
    Write-Host "還原紀錄：$logPath"
    Write-Host '已複製的檔案不會自動移除（禁止刪除）；如需清理請人手處理。'
}

# ---------------- 學習：把審查修正變成下次的規則 ----------------
function ConvertTo-Template([string]$PathText, [string]$RootPath, [string]$NPath) {
    if (-not [IO.Path]::IsPathRooted($PathText)) { return '{Root}\' + $PathText.TrimStart('\', '/') }
    if ($RootPath -and $PathText.StartsWith($RootPath, [StringComparison]::OrdinalIgnoreCase)) { return '{Root}\' + (Get-RelPath $RootPath $PathText) }
    if ($NPath -and $PathText.StartsWith($NPath, [StringComparison]::OrdinalIgnoreCase)) { return '{N}\' + (Get-RelPath $NPath $PathText) }
    return $PathText
}

function Invoke-Learn {
    if (-not $Plan) { throw '請以 -Plan 指定已審查的 plan.csv' }
    $rows = @(Read-Plan $Plan)
    $RootPath = $null; try { $RootPath = Resolve-Root } catch { }
    $NPath = $NRoot; if (-not $NPath) { $NPath = $Cfg.nRoot }
    $list = New-Object System.Collections.ArrayList
    foreach ($o in $OvRules) { [void]$list.Add($o) }
    $newLog = @(); $added = @()
    $reportName = Split-Path -Leaf (Split-Path -Parent (Resolve-Path -LiteralPath $Plan).Path)

    foreach ($r in $rows) {
        $mem = ([string]$r.記住).Trim()
        $newCat = ([string]$r.改類別).Trim(); $newTgt = ([string]$r.改目標).Trim()
        $decision = ''
        if (Test-No $r.批核) { $decision = '拒絕' }
        elseif ($newCat) { $decision = "改類別:$newCat" }
        elseif ($newTgt) { $decision = "改目標:$newTgt" }
        elseif (Test-Yes $r.批核) { $decision = '接受' }
        if (-not $decision) { continue }
        # 每個決定都入學習紀錄，供代理分析習慣
        $newLog += [pscustomobject][ordered]@{ 日期 = $Now.ToString('yyyy-MM-dd'); 報告 = $reportName; 項目 = $r.項目; 原動作 = $r.動作; 原類別 = $r.類別; 信心 = $r.信心; 決定 = $decision; 記住 = $mem }
        if (-not $mem -or $decision -eq '接受') { continue }

        if (Test-Yes $mem) { $type = 'exact'; $match = $r.項目 } else { $type = 'contains'; $match = $mem }
        $rule = [ordered]@{ match = $match; type = $type }
        if ($decision -eq '拒絕') { $rule.action = 'ignore' }
        elseif ($newCat -in @('過時', '封存')) { $rule.action = '過時' }
        elseif ($newCat) {
            if (-not (Get-CategoryById $newCat)) { Write-Host "略過 #$($r.ID)：類別「$newCat」不存在"; continue }
            $rule.category = $newCat
        }
        else { $rule.targets = @($newTgt -split '\s*\|\s*' | Where-Object { $_ } | ForEach-Object { ConvertTo-Template $_ $RootPath $NPath }) }
        $rule.added = $Now.ToString('yyyy-MM-dd'); $rule.example = $r.項目
        for ($k = $list.Count - 1; $k -ge 0; $k--) { if ($list[$k].match -eq $match -and $list[$k].type -eq $type) { $list.RemoveAt($k) } }
        $obj = [pscustomobject]$rule
        [void]$list.Add($obj); $added += $obj
    }

    # 習慣分析：合併過往紀錄，找出重複的修正模式
    $allLog = @()
    if (Test-Path -LiteralPath $LearnLog) { $allLog = @(Import-Csv -LiteralPath $LearnLog -Encoding UTF8) }
    $allLog += $newLog
    $md = New-Object System.Text.StringBuilder
    [void]$md.AppendLine("# 學習結果（$($Now.ToString('yyyy-MM-dd HH:mm'))）")
    [void]$md.AppendLine('')
    [void]$md.AppendLine("- 本次決定：$($newLog.Count) 項；新增／更新學習規則：$($added.Count) 條；累積紀錄：$($allLog.Count) 項")
    foreach ($a in $added) {
        $what = if ($a.action -eq 'ignore') { '以後不再建議' } elseif ($a.action) { "以後建議$($a.action)" } elseif ($a.category) { "→ $($a.category)" } else { "→ $($a.targets -join ' | ')" }
        $how = if ($a.type -eq 'exact') { '名稱等於' } else { '名稱含' }
        [void]$md.AppendLine("- 規則：$how「$($a.match)」$what")
    }
    [void]$md.AppendLine('')
    [void]$md.AppendLine('## 修正模式（累積）')
    $byConf = $allLog | Group-Object 信心
    foreach ($g in $byConf) {
        $chg = @($g.Group | Where-Object { $_.決定 -ne '接受' }).Count
        [void]$md.AppendLine("- 信心「$($g.Name)」：$($g.Count) 項，被你修改或拒絕 $chg 項")
    }
    $pairs = $allLog | Where-Object { $_.決定 -like '改類別:*' -or $_.決定 -eq '拒絕' } |
        Group-Object { "$($_.原動作)／$($_.原類別) ⇒ $($_.決定)" } | Where-Object { $_.Count -ge 2 } | Sort-Object Count -Descending
    foreach ($g in $pairs) {
        $ex = ($g.Group | Select-Object -First 3 | ForEach-Object { $_.項目 }) -join '、'
        [void]$md.AppendLine("- 重複 $($g.Count) 次：$($g.Name)（例：$ex）")
    }
    [void]$md.AppendLine('')
    [void]$md.AppendLine('## 建議升級為正式規則（routing.json）')
    $sugg = 0
    foreach ($o in $list) {
        if ($o.type -ne 'contains' -or -not $o.category) { continue }
        $n = @($allLog | Where-Object { $_.決定 -eq "改類別:$($o.category)" -and ([string]$_.項目).IndexOf([string]$o.match, [StringComparison]::OrdinalIgnoreCase) -ge 0 }).Count
        if ($n -ge 3) { $sugg++; [void]$md.AppendLine("- 把關鍵詞「$($o.match)」加入 $($o.category) 的 keywords（已修正 $n 次）") }
    }
    $rej = $allLog | Where-Object { $_.決定 -eq '拒絕' -and $_.原類別 } | Group-Object 原類別 | Where-Object { $_.Count -ge 3 }
    foreach ($g in $rej) { $sugg++; [void]$md.AppendLine("- 類別「$($g.Name)」被拒絕 $($g.Count) 次，關鍵詞可能過寬，請代理檢視") }
    if (-not $sugg) { [void]$md.AppendLine('- 暫無（同一修正累積 3 次才建議）') }
    [void]$md.AppendLine('')
    [void]$md.AppendLine('> 代理：按 AGENTS.md「學習與自動優化」處理本檔建議，跑測試後 commit 合併 main。')
    $mdPath = Join-Path (Split-Path -Parent $Plan) ("learn_{0}.md" -f $Stamp)
    [IO.File]::WriteAllText($mdPath, $md.ToString(), (New-Object System.Text.UTF8Encoding($true)))
    Write-Host $md.ToString()

    if (-not $Apply) { Write-Host "預覽（未寫入規則，加 -Apply 才寫入）：$mdPath"; return $mdPath }
    $ovOut = [ordered]@{
        version = 1
        _說明   = '學習規則：由 -Mode Learn 從你的審查修正產生。type＝exact（名稱相同）／contains（名稱含 match）；category／targets／action（ignore＝不再建議、過時＝移入 900_已完成\\過時檔案）。可人手改。'
        rules   = @($list)
    }
    [IO.File]::WriteAllText($Overrides, (ConvertTo-Json -InputObject $ovOut -Depth 5), (New-Object System.Text.UTF8Encoding($false)))
    if ($newLog.Count) {
        if (Test-Path -LiteralPath $LearnLog) { $newLog | Export-Csv -LiteralPath $LearnLog -NoTypeInformation -Encoding $CsvEnc -Append }
        else { $newLog | Export-Csv -LiteralPath $LearnLog -NoTypeInformation -Encoding $CsvEnc }
    }
    Write-Host "已寫入：$Overrides、$LearnLog"

    if ($Commit) {
        $repo = Split-Path -Parent $ConfigDir
        try {
            git -C $repo add -- $Overrides $LearnLog
            if ($LASTEXITCODE) { throw 'git add 失敗' }
            git -C $repo commit -m ("學習：新增／更新 {0} 條規則、{1} 項決定（{2}）" -f $added.Count, $newLog.Count, $reportName) | Out-Host
            if ($LASTEXITCODE) { throw 'git commit 失敗（可能沒有變更）' }
            git -C $repo pull --rebase origin main | Out-Host
            if ($LASTEXITCODE) { throw 'git pull 失敗，請人手解決衝突' }
            git -C $repo push origin HEAD:main | Out-Host
            if ($LASTEXITCODE) { throw 'git push 失敗' }
            Write-Host '已推送到 main。'
        }
        catch { Write-Host "Git 推送未完成（規則已寫入本機）：$($_.Exception.Message)" }
    }
    return $mdPath
}

switch ($Mode) {
    'Report' { Invoke-Report }
    'Execute' { Invoke-Execute }
    'Undo' { Invoke-Undo }
    'Learn' { Invoke-Learn }
    'Review' { Invoke-Review }
}
