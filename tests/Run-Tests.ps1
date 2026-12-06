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
# 測試用獨立的學習規則與時間表檔，避免受真實設定影響
$Ov = Join-Path $Base 'overrides.json'; $LL = Join-Path $Base 'learning-log.csv'
$Sch = Join-Path $Base 'project-schedule.json'
New-Item -ItemType Directory -Path $Base -Force | Out-Null
@'
{
  "version": 1,
  "projects": [
    { "match": "韓國交流團", "dueDate": "2027-07-01", "status": "進行中", "note": "下年才完成" },
    { "match": "校友會周年晚宴", "dueDate": "2026-12-01", "status": "進行中", "note": "已過預計完成日" }
  ]
}
'@ | Set-Content -LiteralPath $Sch -Encoding UTF8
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
MkFile "$WsDir\第一次家長日(23-11-2026)\通告.docx" '舊版通告' '2026-11-01'
MkFile "$WsDir\第一次家長日(23-11-2026)\通告_v2.docx" '新版通告內容' '2026-11-20'
MkFile "$WsDir\第二次家長日(23-01-2027)\通告.docx" '未來日期家長日' '2026-11-25'
MkFile "$WsDir\親子遊招標_已電郵待覆\報價.docx" '招標跟進中' '2026-11-25'
MkFile "$WsDir\旅款王2027 (已完成)\結果.docx" '已完活動' '2026-11-28'
MkFile "$WsDir\THS\韓國交流團籌備\行程.docx" '下年交流團' '2026-11-28'
MkFile "$WsDir\校友會周年晚宴_2627\名單.docx" '過期跟進項目' '2026-11-28'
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
# 子資料夾逐層判斷：THS 內各資料夾分去不同位置
MkFile "$WsDir\THS\中四 Ch3 工作紙\a.docx" 'ths-ws'
MkFile "$WsDir\THS\中五 小測\q.docx" 'ths-quiz'
MkFile "$WsDir\THS\不明資料\z.docx" 'ths-unknown'
# 文件內容判斷：名稱看不出，靠內文
MkFile "$WsDir\會議資料\note.txt" '本文件為校友會會員大會議程'
Add-Type -AssemblyName System.IO.Compression; Add-Type -AssemblyName System.IO.Compression.FileSystem
New-Item -ItemType Directory -Force -Path "$WsDir\交流文件" | Out-Null
$zp = "$WsDir\交流文件\行程表.docx"
$zip = [IO.Compression.ZipFile]::Open($zp, 'Create')
$sw = New-Object IO.StreamWriter($zip.CreateEntry('word/document.xml').Open())
$sw.Write('<w:document><w:body><w:p><w:r><w:t>2026-27 姊妹學校交流行程</w:t></w:r></w:p></w:body></w:document>'); $sw.Close(); $zip.Dispose()
(Get-Item -LiteralPath $zp).LastWriteTime = [datetime]'2026-10-15'
New-Item -ItemType Directory -Force -Path "$NDir\校友會\2026-2027", "$NDir\姊妹學校\26-27" | Out-Null
foreach ($sub in '01_旅遊與款待', '02_中文', '07_PTH') { New-Item -ItemType Directory -Force -Path (Join-Path $BmkcRoot $sub) | Out-Null }
Write-Host "模擬資料：$Base"

# ---------- 1. 報告 ----------
$before = Snapshot
$out = Join-Path $Base 'out'
$plan = & $ScriptPath -Overrides $Ov -Schedule $Sch -LearnLog $LL -Mode Report -Root $BmkcRoot -NRoot $NDir -OutDir $out -Now $Now | Select-Object -Last 1
Check (Test-Path -LiteralPath $plan) '產生 plan.csv'
Check (Test-Path -LiteralPath (Join-Path $out 'report.md')) '產生 report.md'
$after = Snapshot
Check (@($before.Keys | Where-Object { $after[$_] -ne $before[$_] }).Count -eq 0) '報告階段沒有改動任何既有檔案'
$rows = @(Import-Csv -LiteralPath $plan -Encoding UTF8)
function Row([string]$Item) { $rows | Where-Object { $_.項目 -eq $Item } | Select-Object -First 1 }
$expect = @(
    @('第一次家長日(23-11-2026)', '同步歸檔', 'A-家教會'),
    @('第二次家長日(23-01-2027)', '只同步', 'A-家教會'),
    @('親子遊招標_已電郵待覆', '只同步', 'A-家教會'),
    @('旅款王2027 (已完成)', '同步歸檔', 'B-THS活動'),
    @('THS\韓國交流團籌備', '待用戶指派', ''),
    @('校友會周年晚宴_2627', '同步歸檔', 'A-校友會'),
    @('校友會第二次會議', '同步歸檔', 'A-校友會'),
    @('寧夏姊妹學校交流團_2627', '待人手處理', 'A-姊妹學校'),
    @('THS 中四 Ch3 工作紙', '同步歸檔', 'B-THS工作紙'),
    @('家長資訊發放(全年)', '只同步', 'A-家教會'),
    @('雜項資料', '待用戶指派', ''),
    @('北區醫院賣旗日_25-26', '過時', '舊年度'),
    @('舊資料夾無年份', '過時', '舊年度'),
    @('~$暫存.docx', '過時', '暫存檔'),
    @('通告.docx', '過時', '重複舊版'),
    @('THS\中四 Ch3 工作紙', '同步歸檔', 'B-THS工作紙'),
    @('THS\中五 小測', '同步歸檔', 'B-THS小測'),
    @('THS\不明資料', '待用戶指派', ''),
    @('會議資料', '同步歸檔', 'A-校友會'),
    @('交流文件', '同步歸檔', 'A-姊妹學校'),
    @('onlyLocal.docx', '互補複製', 'N:互補'),
    @('onlyN.docx', '互補複製', 'N:互補'),
    @('diff.docx', '待人手處理', 'N:互補')
)
foreach ($e in $expect) {
    $row = Row $e[0]
    Check ($row -and $row.動作 -eq $e[1] -and $row.類別 -eq $e[2]) ("報告：{0} → {1} {2}（實得：{3} {4}）" -f $e[0], $e[1], $e[2], $row.動作, $row.類別)
}
Check ((Row '校友會第二次會議').狀態 -eq '只同步了一處') '校友會狀態＝只同步了一處'
Check ((Row '第一次家長日(23-11-2026)').目標 -like '*CMC 文件\2627\家長日*') '家長日 → CMC 文件\家長日 子資料夾'
Check ((Row '第二次家長日(23-01-2027)').說明 -like '*活動日期在未來*') '未來日期：標示不歸檔'
Check ((Row '親子遊招標_已電郵待覆').說明 -like '*未完成／跟進中*') '跟進中關鍵詞：標示不歸檔'
Check ((Row 'THS\韓國交流團籌備').說明 -like '*項目跟進中*2027-07-01*') '完成時間表：未到期項目標示跟進中'
Check ((Row '校友會周年晚宴_2627').信心 -eq '中' -and (Row '校友會周年晚宴_2627').說明 -like '*已過預計完成日*') '完成時間表：過期項目提示確認（中信心）'
Check (-not (Row 'x.txt')) '排除 000_批改'
Check (-not (Row '家教會第一次會議(03-09-2026)')) '900_已完成 不再掃描'
Check (-not (Row 'THS')) 'THS 上層不作一項，改為逐個子資料夾'
Check ((Row '會議資料').信心 -eq '低' -and (Row '會議資料').說明 -like '*內文推斷*') '內容推斷標低信心'
Check ((Row '第一次家長日(23-11-2026)').信心 -eq '高') '信心：有年份＋名稱吻合＝高'
Check ((Row '校友會第二次會議').信心 -eq '中') '信心：無年份標記＝中'
Check ((Row '雜項資料').信心 -eq '低') '信心：待用戶指派＝低'
Check (Test-Path -LiteralPath (Join-Path $out 'review.html')) '產生 review.html'
$html = [IO.File]::ReadAllText((Join-Path $out 'review.html'))
Check ($html.Contains('"rows":') -and -not $html.Contains('/*__DATA__*/')) 'review.html 已嵌入資料'

# ---------- 2. 模擬執行（無 -Apply） ----------
$log = & $ScriptPath -Overrides $Ov -Schedule $Sch -LearnLog $LL -Mode Execute -Root $BmkcRoot -Plan $plan -Approve all -Now $Now | Select-Object -Last 1
$after = Snapshot
$changed = @($before.Keys | Where-Object { $after[$_] -ne $before[$_] }).Count
$extra = @($after.Keys | Where-Object { -not $before.ContainsKey($_) -and -not $_.StartsWith($out) }).Count
Check ($changed -eq 0 -and $extra -eq 0) '模擬執行沒有改動檔案（只在報告資料夾多了紀錄）'
Check ($log -like '*_模擬.csv') '模擬執行產生 _模擬 變更清單'

# ---------- 3. 真正執行 ----------
$log = & $ScriptPath -Overrides $Ov -Schedule $Sch -LearnLog $LL -Mode Execute -Root $BmkcRoot -Plan $plan -Approve all -Apply -Now $Now | Select-Object -Last 1
$after = Snapshot
$hashesAfter = @{}; foreach ($v in $after.Values) { $hashesAfter[$v] = $true }
Check (@($before.Values | Where-Object { -not $hashesAfter.ContainsKey($_) }).Count -eq 0) '沒有任何檔案內容遺失（無刪除、無覆蓋）'
$DoneDir = Join-Path $WsDir '900_已完成\2627'
$ArchDir = Join-Path $WsDir ('900_已完成\過時檔案\' + $Now.ToString('yyyyMMdd'))
Check (Test-Path -LiteralPath "$HkDir\家教會\26-27\第一次家長日(23-11-2026)\通告_v2.docx") '第一份：家教會\26-27'
Check (Test-Path -LiteralPath "$CmcDir\家長日\第一次家長日(23-11-2026)\通告_v2.docx") '第二份：CMC 文件\2627\家長日'
Check (Test-Path -LiteralPath "$NDir\家教會\26-27\第一次家長日(23-11-2026)\通告_v2.docx") '第三份：N:\家教會\26-27'
Check (-not (Test-Path -LiteralPath "$HkDir\家教會\26-27\第一次家長日(23-11-2026)\通告.docx")) '重複舊版先移走，不會被同步'
Check (Test-Path -LiteralPath "$DoneDir\第一次家長日(23-11-2026)") '原件移入 900_已完成\2627'
Check (Test-Path -LiteralPath "$ArchDir\第一次家長日(23-11-2026)\通告.docx") '舊版移入 900_已完成\過時檔案（保留相對路徑）'
Check (Test-Path -LiteralPath "$WsDir\第二次家長日(23-01-2027)\通告.docx") '未來日期項目：只同步不歸檔（留在工作區）'
Check (Test-Path -LiteralPath "$WsDir\親子遊招標_已電郵待覆\報價.docx") '跟進中項目：只同步不歸檔（留在工作區）'
Check (Test-Path -LiteralPath "$DoneDir\旅款王2027 (已完成)\結果.docx") '標示「已完成」：覆蓋未來年份，正常歸檔'
Check (Test-Path -LiteralPath "$ArchDir\北區醫院賣旗日_25-26\便條.docx") '舊年度移入 900_已完成\過時檔案'
Check (Test-Path -LiteralPath "$BmkcRoot\01_旅遊與款待\02_評估\01_小測\中五 小測\q.docx") 'THS 子資料夾：小測路由'
Check (Test-Path -LiteralPath "$DoneDir\THS\中四 Ch3 工作紙\a.docx") 'THS 子資料夾：原件移入 900_已完成\2627\THS'
Check (Test-Path -LiteralPath "$WsDir\THS\不明資料\z.docx") 'THS 子資料夾：判斷不到的不動'
Check (-not (Test-Path -LiteralPath "$WsDir\_封存")) '不設封存區'
Check (Test-Path -LiteralPath "$WsDir\家長資訊發放(全年)\宣傳.pdf") '(全年) 只同步不歸檔'
Check (Test-Path -LiteralPath "$WsDir\寧夏姊妹學校交流團_2627\行程.docx") '衝突項目未被移動'
Check ([IO.File]::ReadAllText("$HkDir\姊妹學校\26-27\寧夏姊妹學校交流團_2627\行程.docx") -eq '目標已有另一個較長的版本') '衝突目標未被覆蓋'
Check (Test-Path -LiteralPath "$WsDir\雜項資料\a.txt") '待用戶指派不動'
Check (Test-Path -LiteralPath "$NDir\家教會\26-27\onlyLocal.docx") 'OneDrive → N: 互補'
Check (Test-Path -LiteralPath "$HkDir\家教會\26-27\onlyN.docx") 'N: → OneDrive 互補'
Check ([IO.File]::ReadAllText("$NDir\家教會\26-27\diff.docx") -eq 'n-diff-longer') '兩邊不同不覆蓋'
Check (Test-Path -LiteralPath "$BmkcRoot\01_旅遊與款待\01_教學\02_工作紙\THS 中四 Ch3 工作紙\Ch3工作紙.docx") 'THS 工作紙路由'

# ---------- 4. 還原 ----------
& $ScriptPath -Overrides $Ov -Schedule $Sch -LearnLog $LL -Mode Undo -ChangeLog $log -Apply | Out-Null
Check (Test-Path -LiteralPath "$WsDir\第一次家長日(23-11-2026)\通告.docx") '還原：舊版搬回工作區'
Check (Test-Path -LiteralPath "$WsDir\北區醫院賣旗日_25-26\便條.docx") '還原：過時項目搬回'
Check (Test-Path -LiteralPath "$WsDir\THS\中四 Ch3 工作紙\a.docx") '還原：子資料夾搬回原位'
Check (-not (Test-Path -LiteralPath "$DoneDir\第一次家長日(23-11-2026)")) '還原：900_已完成 搬回'

# ---------- 5. 審查修正 → 執行 → 學習 ----------
$out2 = Join-Path $Base 'out2'
$plan2 = & $ScriptPath -Overrides $Ov -Schedule $Sch -LearnLog $LL -Mode Report -Root $BmkcRoot -NRoot $NDir -OutDir $out2 -Now $Now | Select-Object -Last 1
$rows2 = @(Import-Csv -LiteralPath $plan2 -Encoding UTF8)
foreach ($r in $rows2) {
    if ($r.項目 -eq '雜項資料') { $r.批核 = 'Y'; $r.改類別 = 'A-校友會'; $r.記住 = '雜項' }
    if ($r.項目 -eq '舊資料夾無年份') { $r.批核 = 'N'; $r.記住 = 'Y' }
    if ($r.項目 -eq '家長資訊發放(全年)') { $r.批核 = 'Y'; $r.改目標 = '02_中文' }
    if ($r.項目 -eq 'THS\韓國交流團籌備') { $r.批核 = 'Y'; $r.改類別 = 'B-THS活動' }
}
$rev = Join-Path $out2 'plan_reviewed.csv'
$rows2 | Export-Csv -LiteralPath $rev -NoTypeInformation -Encoding UTF8
($rows2 | Where-Object { $_.項目 -eq '雜項資料' }).AI意見 = '測試：AI 覆核理由'
$rows2 | Export-Csv -LiteralPath (Join-Path $out2 'plan.csv') -NoTypeInformation -Encoding UTF8
& $ScriptPath -Overrides $Ov -Schedule $Sch -LearnLog $LL -Mode Review -Plan (Join-Path $out2 'plan.csv') -Now $Now | Out-Null
Check ([IO.File]::ReadAllText((Join-Path $out2 'review.html')).Contains('測試：AI 覆核理由')) 'Review 模式：AI 意見重新寫入 review.html'
& $ScriptPath -Overrides $Ov -Schedule $Sch -LearnLog $LL -Mode Execute -Root $BmkcRoot -NRoot $NDir -Plan $rev -Approve '全部' -Apply -Now $Now | Out-Null
Check (Test-Path -LiteralPath "$HkDir\校友會\2026-2027\雜項資料\a.txt") '改類別：雜項資料 → 校友會'
Check (Test-Path -LiteralPath "$NDir\校友會\2026-2027\雜項資料\a.txt") '改類別：連 N: 第三份'
Check (Test-Path -LiteralPath "$WsDir\舊資料夾無年份\b.docx") '批核 N 優先於 -Approve 全部'
Check (Test-Path -LiteralPath "$BmkcRoot\02_中文\家長資訊發放(全年)\宣傳.pdf") '改目標：複製到指定資料夾'
Check (Test-Path -LiteralPath "$WsDir\家長資訊發放(全年)\宣傳.pdf") '改目標：(全年) 仍只同步不歸檔'
Check (Test-Path -LiteralPath "$BmkcRoot\01_旅遊與款待\04_活動\2026-2027\韓國交流團籌備\行程.docx") '改類別（跟進中）：有同步備份到目標'
Check (Test-Path -LiteralPath "$WsDir\THS\韓國交流團籌備\行程.docx") '改類別（跟進中）：原件仍留工作區不歸檔'
& $ScriptPath -Overrides $Ov -Schedule $Sch -LearnLog $LL -Mode Learn -Plan $rev -Now $Now | Out-Null
Check (-not (Test-Path -LiteralPath $Ov)) '學習預覽（無 -Apply）不寫規則'
& $ScriptPath -Overrides $Ov -Schedule $Sch -LearnLog $LL -Mode Learn -Plan $rev -Apply -Now $Now | Out-Null
$ovj = Get-Content -LiteralPath $Ov -Raw -Encoding UTF8 | ConvertFrom-Json
Check (@($ovj.rules).Count -eq 2) ('學習：寫入 2 條規則（實得 {0}）' -f @($ovj.rules).Count)
Check (@(Import-Csv -LiteralPath $LL -Encoding UTF8).Count -ge 3) '學習紀錄有寫入'
MkFile "$WsDir\雜項_第二批\c.txt" 'x'
$out3 = Join-Path $Base 'out3'
$plan3 = & $ScriptPath -Overrides $Ov -Schedule $Sch -LearnLog $LL -Mode Report -Root $BmkcRoot -NRoot $NDir -OutDir $out3 -Now $Now | Select-Object -Last 1
$rows3 = @(Import-Csv -LiteralPath $plan3 -Encoding UTF8)
$r3 = $rows3 | Where-Object { $_.項目 -eq '雜項_第二批' } | Select-Object -First 1
Check ($r3 -and $r3.類別 -eq 'A-校友會' -and $r3.信心 -eq '高') '下次報告：關鍵詞規則自動分類（高信心）'
Check (-not ($rows3 | Where-Object { $_.項目 -eq '舊資料夾無年份' })) '下次報告：已拒絕並記住的項目不再出現'
$bad = Join-Path $Base 'bad.csv'
[IO.File]::WriteAllText($bad, "ID,??,??`r`n1,a,b`r", [Text.Encoding]::ASCII)
$threw = $false
try { & $ScriptPath -Overrides $Ov -Schedule $Sch -LearnLog $LL -Mode Execute -Root $BmkcRoot -Plan $bad -Approve '1' -Now $Now | Out-Null } catch { $threw = $true }
Check $threw 'Excel 存錯編碼時停止並提示'
$log5 = & $ScriptPath -Overrides $Ov -Schedule $Sch -LearnLog $LL -Mode Execute -Root $BmkcRoot -NRoot $NDir -Plan $plan3 -Approve '高,1-2' -Now $Now | Select-Object -Last 1
Check ($log5 -like '*_模擬.csv') '-Approve 支援「高」及範圍'

Write-Host ''
Write-Host ("結果：{0} 通過，{1} 失敗。模擬資料保留在 {2}（可人手刪除）" -f $script:Pass, $script:Fail, $Base)
if ($script:Fail) { exit 1 }
