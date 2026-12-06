<#
  注意：PowerShell 變數名稱不分大小寫，請勿用只差大小寫的名稱（如 $R 與 $r）。
  離線測試：建立模擬 BMKC＋N: 資料夾（在 %TEMP%），跑「報告 → 模擬執行 → 真正執行 → 還原」，逐項核對。
  不會碰真實工作區。用法：powershell -ExecutionPolicy Bypass -File tests\Run-Tests.ps1
#>
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }
$Here = Split-Path -Parent $MyInvocation.MyCommand.Path
$ScriptPath = Join-Path $Here '..\scripts\Invoke-AutoFile.ps1'
$Base = Join-Path ([IO.Path]::GetTempPath()) ("AutoFileTest_" + (Get-Date -Format 'yyyyMMddHHmmss'))
$BmkcRoot = Join-Path $Base 'BMKC'; $NDir = Join-Path $Base 'N'
$Now = [datetime]'2026-12-06 12:00'
# 測試用獨立的學習規則檔，避免受你真實的 overrides.json 影響
$Ov = Join-Path $Base 'overrides.json'; $LL = Join-Path $Base 'learning-log.csv'
$script:Fail = 0; $script:Pass = 0
function Check([bool]$Cond, [string]$Msg) {
    if ($Cond) { $script:Pass++; Write-Host "PASS  $Msg" -ForegroundColor Green }
    else { $script:Fail++; Write-Host "FAIL  $Msg" -ForegroundColor Red }
}
function MkFile([string]$Path, [string]$Text, [string]$Date = '2026-10-15') {
    New-Item -ItemType Directory -Path (Split-Path -Parent $Path) -Force | Out-Null
    [IO.File]::WriteAllText($Path, $Text, (New-Object System.Text.UTF8Encoding($false)))
    (Get-Item -LiteralPath $Path).LastWriteTime = [datetime]$Date
}
function Snapshot { $h = @{}; Get-ChildItem -LiteralPath $Base -Recurse -File -Force | ForEach-Object { $h[$_.FullName] = (Get-FileHash -LiteralPath $_.FullName -Algorithm MD5).Hash }; return $h }

# ---------- 模擬資料 ----------
$WsDir = Join-Path $BmkcRoot '00_工作區'
$HkDir = Join-Path $BmkcRoot '03_行政\家校合作與對外聯繫'
$CmcDir = Join-Path $HkDir 'CMC 文件\2627'
MkFile "$WsDir\第二次家長日(23-01-2027)\通告.docx" '舊版通告' '2026-11-01'
MkFile "$WsDir\第二次家長日(23-01-2027)\通告_v2.docx" '新版通告內容' '2026-11-20'
MkFile "$WsDir\校友會第二次會議\議程.docx" '校友會議程'
MkFile "$HkDir\校友會\2026-2027\校友會第二次會議\議程.docx" '校友會議程'          # 只同步了一處
MkFile "$WsDir\寧夏姊妹學校交流團_2627\行程.docx" '工作區版本' '2026-10-01'
MkFile "$HkDir\姊妹學校\26-27\寧夏姊妹學校交流團_2627\行程.docx" '目標已有另一個較長的版本' '2026-11-01'  # 衝突
MkFile "$WsDir\THS 中四 Ch3 工作紙\Ch3工作紙.docx" 'ws'
MkFile "$WsDir\家長資訊發放(全年)\宣傳.pdf" 'pdf'
MkFile "$WsDir\雜項資料\a.txt" 'x'
MkFile "$WsDir\北區醫院賣旗日_25-26\便條.docx" 'old' '2026-06-27'
MkFile "$WsDir\舊資料夾無年份\b.docx" 'old' '2026-03-01'
MkFile "$WsDir\~`$暫存.docx" 'tmp'
MkFile "$WsDir\000_批改\x.txt" 'skip'
MkFile "$WsDir\900_已完成\2627\家教會第一次會議(03-09-2026)\紀錄.docx" 'done'
MkFile "$HkDir\家教會\26-27\家教會第一次會議(03-09-2026)\紀錄.docx" 'done'
MkFile "$CmcDir\家教會第一次會議(03-09-2026)\紀錄.docx" 'done'
MkFile "$NDir\家教會\26-27\家教會第一次會議(03-09-2026)\紀錄.docx" 'done'
MkFile "$HkDir\家教會\26-27\onlyLocal.docx" 'L'
MkFile "$NDir\家教會\26-27\onlyN.docx" 'N'
MkFile "$HkDir\家教會\26-27\diff.docx" 'local-diff'
MkFile "$NDir\家教會\26-27\diff.docx" 'n-diff-longer'
New-Item -ItemType Directory -Force -Path "$NDir\校友會\2026-2027", "$NDir\姊妹學校\26-27" | Out-Null
foreach ($sub in '01_旅遊與款待', '02_中文', '07_PTH') { New-Item -ItemType Directory -Force -Path (Join-Path $BmkcRoot $sub) | Out-Null }
Write-Host "模擬資料：$Base"

# ---------- 1. 報告 ----------
$before = Snapshot
$out = Join-Path $Base 'out'
$plan = & $ScriptPath -Overrides $Ov -LearnLog $LL -Mode Report -Root $BmkcRoot -NRoot $NDir -OutDir $out -Now $Now | Select-Object -Last 1
Check (Test-Path -LiteralPath $plan) '產生 plan.csv'
Check (Test-Path -LiteralPath (Join-Path $out 'report.md')) '產生 report.md'
$after = Snapshot
Check (@($before.Keys | Where-Object { $after[$_] -ne $before[$_] }).Count -eq 0) '報告階段沒有改動任何既有檔案'
$rows = @(Import-Csv -LiteralPath $plan -Encoding UTF8)
function Row([string]$Item) { $rows | Where-Object { $_.項目 -eq $Item } | Select-Object -First 1 }
$expect = @(
    @('第二次家長日(23-01-2027)', '同步歸檔', 'A-家教會'),
    @('校友會第二次會議', '同步歸檔', 'A-校友會'),
    @('寧夏姊妹學校交流團_2627', '待人手處理', 'A-姊妹學校'),
    @('THS 中四 Ch3 工作紙', '同步歸檔', 'B-THS工作紙'),
    @('家長資訊發放(全年)', '只同步', 'A-家教會'),
    @('雜項資料', '待用戶指派', ''),
    @('北區醫院賣旗日_25-26', '封存', '舊年度'),
    @('舊資料夾無年份', '封存', '舊年度'),
    @('~$暫存.docx', '封存', '暫存檔'),
    @('通告.docx', '封存', '重複舊版'),
    @('家教會第一次會議(03-09-2026)', '無需處理', 'A-家教會'),
    @('onlyLocal.docx', '互補複製', 'N:互補'),
    @('onlyN.docx', '互補複製', 'N:互補'),
    @('diff.docx', '待人手處理', 'N:互補')
)
foreach ($e in $expect) {
    $row = Row $e[0]
    Check ($row -and $row.動作 -eq $e[1] -and $row.類別 -eq $e[2]) ("報告：{0} → {1} {2}（實得：{3} {4}）" -f $e[0], $e[1], $e[2], $row.動作, $row.類別)
}
Check ((Row '校友會第二次會議').狀態 -eq '只同步了一處') '校友會狀態＝只同步了一處'
Check ((Row '第二次家長日(23-01-2027)').目標 -like '*CMC 文件\2627\家長日*') '家長日 → CMC 文件\家長日 子資料夾'
Check (-not (Row 'x.txt')) '排除 000_批改'
Check ((Row '第二次家長日(23-01-2027)').信心 -eq '高') '信心：有年份＋名稱吻合＝高'
Check ((Row '校友會第二次會議').信心 -eq '中') '信心：無年份標記＝中'
Check ((Row '雜項資料').信心 -eq '低') '信心：待用戶指派＝低'
Check (Test-Path -LiteralPath (Join-Path $out 'review.html')) '產生 review.html'
$html = [IO.File]::ReadAllText((Join-Path $out 'review.html'))
Check ($html.Contains('"rows":') -and -not $html.Contains('/*__DATA__*/')) 'review.html 已嵌入資料'

# ---------- 2. 模擬執行（無 -Apply） ----------
$log = & $ScriptPath -Overrides $Ov -LearnLog $LL -Mode Execute -Root $BmkcRoot -Plan $plan -Approve all -Now $Now | Select-Object -Last 1
$after = Snapshot
$changed = @($before.Keys | Where-Object { $after[$_] -ne $before[$_] }).Count
$extra = @($after.Keys | Where-Object { -not $before.ContainsKey($_) -and -not $_.StartsWith($out) }).Count
Check ($changed -eq 0 -and $extra -eq 0) '模擬執行沒有改動檔案（只在報告資料夾多了紀錄）'
Check ($log -like '*_模擬.csv') '模擬執行產生 _模擬 變更清單'

# ---------- 3. 真正執行 ----------
$log = & $ScriptPath -Overrides $Ov -LearnLog $LL -Mode Execute -Root $BmkcRoot -Plan $plan -Approve all -Apply -Now $Now | Select-Object -Last 1
$after = Snapshot
$hashesAfter = @{}; foreach ($v in $after.Values) { $hashesAfter[$v] = $true }
Check (@($before.Values | Where-Object { -not $hashesAfter.ContainsKey($_) }).Count -eq 0) '沒有任何檔案內容遺失（無刪除、無覆蓋）'
$DoneDir = Join-Path $WsDir '900_已完成\2627'
$ArchDir = Join-Path $WsDir ('_封存\' + $Now.ToString('yyyyMMdd'))
Check (Test-Path -LiteralPath "$HkDir\家教會\26-27\第二次家長日(23-01-2027)\通告_v2.docx") '第一份：家教會\26-27'
Check (Test-Path -LiteralPath "$CmcDir\家長日\第二次家長日(23-01-2027)\通告_v2.docx") '第二份：CMC 文件\2627\家長日'
Check (Test-Path -LiteralPath "$NDir\家教會\26-27\第二次家長日(23-01-2027)\通告_v2.docx") '第三份：N:\家教會\26-27'
Check (-not (Test-Path -LiteralPath "$HkDir\家教會\26-27\第二次家長日(23-01-2027)\通告.docx")) '重複舊版先封存，不會被同步'
Check (Test-Path -LiteralPath "$DoneDir\第二次家長日(23-01-2027)") '原件移入 900_已完成\2627'
Check (Test-Path -LiteralPath "$ArchDir\第二次家長日(23-01-2027)\通告.docx") '舊版移入封存區（保留相對路徑）'
Check (Test-Path -LiteralPath "$ArchDir\北區醫院賣旗日_25-26\便條.docx") '舊年度封存'
Check (Test-Path -LiteralPath "$WsDir\家長資訊發放(全年)\宣傳.pdf") '(全年) 只同步不歸檔'
Check (Test-Path -LiteralPath "$WsDir\寧夏姊妹學校交流團_2627\行程.docx") '衝突項目未被移動'
Check ([IO.File]::ReadAllText("$HkDir\姊妹學校\26-27\寧夏姊妹學校交流團_2627\行程.docx") -eq '目標已有另一個較長的版本') '衝突目標未被覆蓋'
Check (Test-Path -LiteralPath "$WsDir\雜項資料\a.txt") '待用戶指派不動'
Check (Test-Path -LiteralPath "$NDir\家教會\26-27\onlyLocal.docx") 'OneDrive → N: 互補'
Check (Test-Path -LiteralPath "$HkDir\家教會\26-27\onlyN.docx") 'N: → OneDrive 互補'
Check ([IO.File]::ReadAllText("$NDir\家教會\26-27\diff.docx") -eq 'n-diff-longer') '兩邊不同不覆蓋'
Check (Test-Path -LiteralPath "$BmkcRoot\01_旅遊與款待\01_教學\02_工作紙\THS 中四 Ch3 工作紙\Ch3工作紙.docx") 'THS 工作紙路由'

# ---------- 4. 還原 ----------
& $ScriptPath -Overrides $Ov -LearnLog $LL -Mode Undo -ChangeLog $log -Apply | Out-Null
Check (Test-Path -LiteralPath "$WsDir\第二次家長日(23-01-2027)\通告.docx") '還原：舊版搬回工作區'
Check (Test-Path -LiteralPath "$WsDir\北區醫院賣旗日_25-26\便條.docx") '還原：封存項目搬回'
Check (-not (Test-Path -LiteralPath "$DoneDir\第二次家長日(23-01-2027)")) '還原：900_已完成 搬回'

# ---------- 5. 審查修正 → 執行 → 學習 ----------
$out2 = Join-Path $Base 'out2'
$plan2 = & $ScriptPath -Overrides $Ov -LearnLog $LL -Mode Report -Root $BmkcRoot -NRoot $NDir -OutDir $out2 -Now $Now | Select-Object -Last 1
$rows2 = @(Import-Csv -LiteralPath $plan2 -Encoding UTF8)
foreach ($r in $rows2) {
    if ($r.項目 -eq '雜項資料') { $r.批核 = 'Y'; $r.改類別 = 'A-校友會'; $r.記住 = '雜項' }
    if ($r.項目 -eq '舊資料夾無年份') { $r.批核 = 'N'; $r.記住 = 'Y' }
    if ($r.項目 -eq '家長資訊發放(全年)') { $r.批核 = 'Y'; $r.改目標 = '02_中文' }
}
$rev = Join-Path $out2 'plan_reviewed.csv'
$rows2 | Export-Csv -LiteralPath $rev -NoTypeInformation -Encoding UTF8
& $ScriptPath -Overrides $Ov -LearnLog $LL -Mode Execute -Root $BmkcRoot -NRoot $NDir -Plan $rev -Approve '全部' -Apply -Now $Now | Out-Null
Check (Test-Path -LiteralPath "$HkDir\校友會\2026-2027\雜項資料\a.txt") '改類別：雜項資料 → 校友會'
Check (Test-Path -LiteralPath "$NDir\校友會\2026-2027\雜項資料\a.txt") '改類別：連 N: 第三份'
Check (Test-Path -LiteralPath "$WsDir\舊資料夾無年份\b.docx") '批核 N 優先於 -Approve 全部'
Check (Test-Path -LiteralPath "$BmkcRoot\02_中文\家長資訊發放(全年)\宣傳.pdf") '改目標：複製到指定資料夾'
Check (Test-Path -LiteralPath "$WsDir\家長資訊發放(全年)\宣傳.pdf") '改目標：(全年) 仍只同步不歸檔'
& $ScriptPath -Overrides $Ov -LearnLog $LL -Mode Learn -Plan $rev -Now $Now | Out-Null
Check (-not (Test-Path -LiteralPath $Ov)) '學習預覽（無 -Apply）不寫規則'
& $ScriptPath -Overrides $Ov -LearnLog $LL -Mode Learn -Plan $rev -Apply -Now $Now | Out-Null
$ovj = Get-Content -LiteralPath $Ov -Raw -Encoding UTF8 | ConvertFrom-Json
Check (@($ovj.rules).Count -eq 2) ('學習：寫入 2 條規則（實得 {0}）' -f @($ovj.rules).Count)
Check (@(Import-Csv -LiteralPath $LL -Encoding UTF8).Count -ge 3) '學習紀錄有寫入'
MkFile "$WsDir\雜項_第二批\c.txt" 'x'
$out3 = Join-Path $Base 'out3'
$plan3 = & $ScriptPath -Overrides $Ov -LearnLog $LL -Mode Report -Root $BmkcRoot -NRoot $NDir -OutDir $out3 -Now $Now | Select-Object -Last 1
$rows3 = @(Import-Csv -LiteralPath $plan3 -Encoding UTF8)
$r3 = $rows3 | Where-Object { $_.項目 -eq '雜項_第二批' } | Select-Object -First 1
Check ($r3 -and $r3.類別 -eq 'A-校友會' -and $r3.信心 -eq '高') '下次報告：關鍵詞規則自動分類（高信心）'
Check (-not ($rows3 | Where-Object { $_.項目 -eq '舊資料夾無年份' })) '下次報告：已拒絕並記住的項目不再出現'
$bad = Join-Path $Base 'bad.csv'
[IO.File]::WriteAllText($bad, "ID,??,??`r`n1,a,b`r", [Text.Encoding]::ASCII)
$threw = $false
try { & $ScriptPath -Overrides $Ov -LearnLog $LL -Mode Execute -Root $BmkcRoot -Plan $bad -Approve '1' -Now $Now | Out-Null } catch { $threw = $true }
Check $threw 'Excel 存錯編碼時停止並提示'
$log5 = & $ScriptPath -Overrides $Ov -LearnLog $LL -Mode Execute -Root $BmkcRoot -NRoot $NDir -Plan $plan3 -Approve '高,1-2' -Now $Now | Select-Object -Last 1
Check ($log5 -like '*_模擬.csv') '-Approve 支援「高」及範圍'

Write-Host ''
Write-Host ("結果：{0} 通過，{1} 失敗。模擬資料保留在 {2}（可人手刪除）" -f $script:Pass, $script:Fail, $Base)
if ($script:Fail) { exit 1 }
