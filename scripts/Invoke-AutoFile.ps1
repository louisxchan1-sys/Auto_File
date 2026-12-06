<#
.SYNOPSIS
  BMKC 00_工作區 自動歸檔／封存工具（Claude 與 Antigravity 共用）

.DESCRIPTION
  三階段：報告 → 批核 → 執行。
    -Mode Report  （預設）唯讀掃描，輸出 plan.csv ＋ report.md，不改動任何檔案。
    -Mode Execute 讀 plan.csv，只處理已批核項目；未加 -Apply 時只模擬（dry-run）。
    -Mode Undo    依變更紀錄把「移動」還原；未加 -Apply 時只模擬。
  鐵律：只複製與移動，絕不刪除；目標已有同名而內容不同者不覆蓋，列「衝突」。

.EXAMPLE
  .\Invoke-AutoFile.ps1                                   # 出報告
  .\Invoke-AutoFile.ps1 -Mode Execute -Plan <plan.csv> -Approve "1,3,5"          # 模擬
  .\Invoke-AutoFile.ps1 -Mode Execute -Plan <plan.csv> -Approve "1,3,5" -Apply   # 真正執行
  .\Invoke-AutoFile.ps1 -Mode Undo -ChangeLog <changes.csv> -Apply
#>
[CmdletBinding()]
param(
    [ValidateSet('Report', 'Execute', 'Undo')]
    [string]$Mode = 'Report',
    [string]$Root,
    [string]$NRoot,
    [string]$Config,
    [string]$OutDir,
    [string]$Plan,
    [string]$Approve,
    [string]$ChangeLog,
    [switch]$Apply,
    [datetime]$Now = (Get-Date)
)

$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $Config) { $Config = Join-Path $ScriptDir '..\config\routing.json' }
$Cfg = Get-Content -LiteralPath $Config -Raw -Encoding UTF8 | ConvertFrom-Json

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

function Find-Category([string]$Text) {
    $hits = @()
    $bHit = $null
    $bCtx = $false
    foreach ($c in $Cfg.categories) {
        if ($c.context -and -not (Test-AnyContains $Text $c.context)) { continue }
        if ($c.group -eq 'B') { $bCtx = $true }
        if (-not (Test-AnyContains $Text $c.keywords)) { continue }
        if ($c.group -eq 'B') { if (-not $bHit) { $bHit = $c } }
        else { $hits += $c }
    }
    if ($bHit) { $hits += $bHit }
    elseif ($bCtx) { $hits += [pscustomobject]@{ id = 'B-THS（未分子類）' } }
    if ($hits.Count -eq 1 -and $hits[0].id -eq 'B-THS（未分子類）') { return @{ Cat = $null; Ambiguous = $false; Ids = 'THS 但未能判斷子類' } }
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

# ---------------- 階段 1：報告 ----------------
function Invoke-Report {
    $RootPath = Resolve-Root
    $NPath = $NRoot; if (-not $NPath) { $NPath = $Cfg.nRoot }
    $NOk = $NPath -and (Test-Path -LiteralPath $NPath)
    if (-not $NOk) { $NPath = $null }
    $Ws = Join-Path $RootPath $Cfg.workspace
    $Done = Join-Path $RootPath $Cfg.doneFolder
    if (-not $OutDir) { $script:OutDir = Join-Path $ScriptDir "..\reports\$Stamp" }
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null

    $rows = New-Object System.Collections.ArrayList
    function Add-Row($h) { $script:id++; $h['ID'] = $script:id; [void]$rows.Add([pscustomobject]$h) }
    $script:id = 0

    $items = @()
    foreach ($c in @(Get-ChildItem -LiteralPath $Ws -Force | Where-Object { $Cfg.exclude -notcontains $_.Name })) {
        $items += @{ Item = $c; Source = 'ws'; Scope = '' }
    }
    if (Test-Path -LiteralPath $Done) {
        foreach ($c in @(Get-ChildItem -LiteralPath $Done -Force)) { $items += @{ Item = $c; Source = 'done' } }
    }

    foreach ($it in $items) {
        $i = $it.Item
        if (-not $i.PSIsContainer -and (Test-AnyLike $i.Name $Cfg.ignoreFiles)) {
            if ($it.Source -eq 'ws' -and (Test-AnyLike $i.Name $Cfg.archiveRules.junkFiles)) {
                Add-Row @{ 動作 = '封存'; 項目 = $i.Name; 來源 = (Get-RelPath $RootPath $i.FullName); 類別 = '暫存檔'; 目標 = ''; 狀態 = '暫存／系統檔'; 說明 = '移入封存區，不刪除'; 批核 = '' }
            }
            continue
        }
        $files = Get-Files $i.FullName
        # 以內部檔案最新修改日期為準（資料夾本身的日期會因搬動而變）
        $last = [datetime]::MinValue
        foreach ($f in $files) { if ($f.LastWriteTime -gt $last) { $last = $f.LastWriteTime } }
        if ($last -eq [datetime]::MinValue) { $last = $i.LastWriteTime }
        $scope = Get-YearScope $i.Name $last
        $it.Scope = $scope
        $rel = Get-RelPath $RootPath $i.FullName

        if ($scope -eq 'old') {
            if ($it.Source -eq 'ws' -and $Cfg.archiveRules.oldYear) {
                Add-Row @{ 動作 = '封存'; 項目 = $i.Name; 來源 = $rel; 類別 = '舊年度'; 目標 = ''; 狀態 = '2526 或更早'; 說明 = "最後修改 $($last.ToString('yyyy-MM-dd'))"; 批核 = '' }
            }
            continue
        }

        # 分類：先看項目名，再看內部檔名
        $r = Find-Category $i.Name
        $how = '名稱'
        if (-not $r.Cat -and -not $r.Ambiguous -and $i.PSIsContainer) {
            $r = Find-Category ($i.Name + ' ' + (($files | Select-Object -First 200 | ForEach-Object { $_.Name }) -join ' '))
            $how = '內部檔名推斷，請核對'
        }
        if (-not $r.Cat) {
            $why = '無對應規則'; if ($r.Ambiguous) { $why = "同時符合 $($r.Ids)" } elseif ($r.Ids) { $why = $r.Ids }
            $act = '待用戶指派'
            if ($it.Source -eq 'ws' -and ($Now - $last).TotalDays -gt $Cfg.archiveRules.staleDays) { $act = '待用戶指派（可考慮封存）' }
            Add-Row @{ 動作 = $act; 項目 = $i.Name; 來源 = $rel; 類別 = ''; 目標 = ''; 狀態 = '待用戶指派'; 說明 = $why; 批核 = '' }
            continue
        }
        $cat = $r.Cat
        $sub = ''; if ($cat.group -eq 'A') { $sub = Get-CmcSub ($i.Name + ' ' + (($files | Select-Object -First 50 | ForEach-Object { $_.Name }) -join ' ')) }
        $targets = @(); $states = @(); $notes = @()
        foreach ($t in $cat.targets) {
            $tgtBase = Expand-Target $t $RootPath $NPath $sub
            if (-not $tgtBase) { $notes += 'N: 未連線，第三份待校內補做'; continue }
            $dstPath = Join-Path $tgtBase $i.Name
            $targets += $dstPath
            $states += (Get-SyncState $i.FullName $dstPath)
        }
        if ($cat.group -eq 'A' -and -not $sub) { $notes += 'CMC 文件無對應子資料夾，暫放 2627 根層' }
        if ($cat.note) { $notes += $cat.note }
        if ($how -ne '名稱') { $notes += $how }

        $syncedN = @($states | Where-Object { $_ -eq 'synced' }).Count
        if ($states -contains 'conflict') { $st = '兩邊內容不同' }
        elseif ($states -contains 'newer') { $st = '版本較新（工作區較新）' }
        elseif ($states.Count -gt 0 -and $syncedN -eq $states.Count) { $st = '已同步' }
        elseif ($cat.group -eq 'A' -and ($syncedN -gt 0 -or $states -contains 'partial')) { $st = '只同步了一處' }
        else { $st = '未同步' }

        $keep = (Test-AnyContains $i.Name $Cfg.keepInPlacePatterns) -or $cat.keepInPlace
        if ($it.Source -eq 'done') { $act = '只同步'; if ($st -eq '已同步') { $act = '無需處理' } }
        elseif ($keep) { $act = '只同步'; $notes += '全年／持續更新，不歸檔' }
        elseif ($st -eq '已同步') { $act = '歸檔' }
        else { $act = '同步歸檔' }
        if ($st -eq '兩邊內容不同') { $act = '待人手處理' }

        Add-Row @{ 動作 = $act; 項目 = $i.Name; 來源 = $rel; 類別 = $cat.id; 目標 = (($targets | ForEach-Object { Get-RelPath $RootPath $_ }) -join ' | '); 狀態 = $st; 說明 = ($notes -join '；'); 批核 = '' }
    }

    # 重複舊版（只看工作區內、2627 範圍的檔案）
    if ($Cfg.archiveRules.duplicateVersions) {
        $wsFiles = @()
        foreach ($it in $items) { if ($it.Source -eq 'ws' -and $it.Scope -eq '2627') { $wsFiles += Get-Files $it.Item.FullName } }
        $groups = $wsFiles | Group-Object { (Split-Path -Parent $_.FullName) + '|' + (Get-VersionBase $_.Name) } | Where-Object { $_.Count -gt 1 }
        foreach ($g in $groups) {
            $sorted = @($g.Group | Sort-Object LastWriteTime -Descending)
            foreach ($o in ($sorted | Select-Object -Skip 1)) {
                Add-Row @{ 動作 = '封存'; 項目 = $o.Name; 來源 = (Get-RelPath $RootPath $o.FullName); 類別 = '重複舊版'; 目標 = ''; 狀態 = '有較新版本'; 說明 = "保留最新：$($sorted[0].Name)"; 批核 = '' }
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

    $cols = 'ID', '動作', '項目', '來源', '類別', '目標', '狀態', '說明', '批核'
    $planPath = Join-Path $OutDir 'plan.csv'
    $rows | Select-Object $cols | Export-Csv -LiteralPath $planPath -NoTypeInformation -Encoding $CsvEnc

    $md = New-Object System.Text.StringBuilder
    [void]$md.AppendLine("# 自動歸檔稽核報告（$($Now.ToString('yyyy-MM-dd HH:mm'))）")
    [void]$md.AppendLine('')
    [void]$md.AppendLine("- 根目錄：$(Split-Path -Leaf $RootPath)　｜　N:：$(if ($NOk) {'已連線'} else {'未連線'})")
    foreach ($g in ($rows | Group-Object 動作)) { [void]$md.AppendLine("- $($g.Name)：$($g.Count) 項") }
    if ($mirrorNote) { [void]$md.AppendLine("- $mirrorNote") }
    [void]$md.AppendLine('')
    [void]$md.AppendLine('| # | 動作 | 項目 | 類別 | 建議目標 | 狀態 | 說明 |')
    [void]$md.AppendLine('|---|---|---|---|---|---|---|')
    foreach ($r in $rows) {
        [void]$md.AppendLine("| $($r.ID) | $($r.動作) | $($r.項目) | $($r.類別) | $($r.目標) | $($r.狀態) | $($r.說明) |")
    }
    [void]$md.AppendLine('')
    [void]$md.AppendLine('> 報告完成，未改動任何檔案。批核方式：回覆「1、3、5 執行」或「全部執行」，或在 plan.csv「批核」欄填 Y。')
    [IO.File]::WriteAllText((Join-Path $OutDir 'report.md'), $md.ToString(), (New-Object System.Text.UTF8Encoding($true)))

    Write-Host "報告：$(Join-Path $OutDir 'report.md')"
    Write-Host "計劃：$planPath"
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
    $rows = @(Import-Csv -LiteralPath $Plan -Encoding UTF8)
    $ids = @()
    if ($Approve -eq 'all' -or $Approve -eq '全部') { $ids = $rows | ForEach-Object { [int]$_.ID } }
    elseif ($Approve) { $ids = $Approve -split '[,，、\s]+' | Where-Object { $_ } | ForEach-Object { [int]$_ } }
    $archiveBase = Join-Path (Join-Path $RootPath $Cfg.archiveFolder) $Now.ToString('yyyyMMdd')
    $doneDir = Join-Path $RootPath $Cfg.doneFolder
    $skipped = 0

    # 先封存（例如工作項目內的重複舊版），再同步歸檔
    $ordered = @($rows | Where-Object { $_.動作 -eq '封存' }) + @($rows | Where-Object { $_.動作 -ne '封存' })
    foreach ($r in $ordered) {
        $approved = ($ids -contains [int]$r.ID) -or ($r.批核 -match '^(Y|y|是|✓|OK)$')
        if (-not $approved) { continue }
        $srcPath = Resolve-Full $RootPath $r.來源
        if (-not (Test-Path -LiteralPath $srcPath)) { Write-Change $r.動作 $srcPath '' '來源不存在-略過'; continue }
        switch -Regex ($r.動作) {
            '^(同步歸檔|只同步|歸檔)$' {
                $allOk = $true
                if ($r.動作 -ne '歸檔') {
                    foreach ($t in ($r.目標 -split '\s*\|\s*' | Where-Object { $_ })) {
                        if (-not (Copy-Merge $srcPath (Resolve-Full $RootPath $t))) { $allOk = $false }
                    }
                }
                if ($r.動作 -ne '只同步') {
                    if ($allOk) { [void](Move-Safe $srcPath (Join-Path $doneDir (Split-Path -Leaf $srcPath))) }
                    else { Write-Change 'Move' $srcPath $doneDir '有衝突-暫不歸檔' }
                }
            }
            '^封存$' {
                $rel = Get-RelPath (Join-Path $RootPath $Cfg.workspace) $srcPath
                [void](Move-Safe $srcPath (Join-Path $archiveBase $rel))
            }
            '^互補複製$' { [void](Copy-Merge $srcPath (Resolve-Full $RootPath $r.目標)) }
            default { Write-Change $r.動作 $srcPath '' '須人手處理-略過'; $skipped++ }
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

switch ($Mode) {
    'Report' { Invoke-Report }
    'Execute' { Invoke-Execute }
    'Undo' { Invoke-Undo }
}
