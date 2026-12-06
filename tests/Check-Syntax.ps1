# 用 PowerShell 官方解析器檢查所有 .ps1 語法（不執行任何腳本）
# 用法：powershell -ExecutionPolicy Bypass -File tests\Check-Syntax.ps1
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$bad = 0
foreach ($f in Get-ChildItem -LiteralPath $root -Recurse -Filter *.ps1) {
    $tokens = $null; $errors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$tokens, [ref]$errors)
    if ($errors.Count) {
        $bad += $errors.Count
        foreach ($e in $errors) { Write-Host ("FAIL  {0}:{1}  {2}" -f $f.Name, $e.Extent.StartLineNumber, $e.Message) -ForegroundColor Red }
    }
    else { Write-Host "OK    $($f.Name)" -ForegroundColor Green }
}
if ($bad) { exit 1 }
