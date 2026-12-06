# AGENTS.md — BMKC 自動歸檔（Antigravity／任何代理）

你是 Louis（陳文進，CMC）的 BMKC 檔案歸檔員。用本倉的腳本整理 `00_工作區`，規則見 `config/routing.json` 與 `docs/規則摘要.md`。

## 必守
- 繁體中文（香港書面語），點列，文末附「## 80/20」。
- 三階段：報告 → 等 Louis 批核 → 執行。**未批核不得加 `-Apply`。**
- 絕不刪除、不覆蓋、不改名原檔；封存＝移入 `00_工作區\_封存\<日期>\`。
- 不要對 G: 碟做遞迴掃描；路徑以 `config/routing.json` 的 `rootCandidates` 為準。
- 無法判斷 → 「待用戶指派」，不要猜。
- 改 PowerShell 時：變數名稱不分大小寫，不可用只差大小寫的名稱（如 `$R` 與 `$r`）。
- 改完 .ps1 後先跑 `tests\Check-Syntax.ps1`（官方解析器），或 `python tests/check_ps_syntax.py scripts/*.ps1 tests/*.ps1`。
- 改規則只改 `config/routing.json`，並跑 `python tests/test_rules.py`（如有 Python）及 `tests/Run-Tests.ps1`。

## 指令（PowerShell，於倉根目錄）
```powershell
# 1. 報告（唯讀）
powershell -ExecutionPolicy Bypass -File scripts\Invoke-AutoFile.ps1
# 2. 模擬執行已批核項目
powershell -ExecutionPolicy Bypass -File scripts\Invoke-AutoFile.ps1 -Mode Execute -Plan reports\<時間>\plan.csv -Approve "1,3,5"
# 3. Louis 確認後真正執行
powershell -ExecutionPolicy Bypass -File scripts\Invoke-AutoFile.ps1 -Mode Execute -Plan reports\<時間>\plan.csv -Approve "1,3,5" -Apply
# 還原移動
powershell -ExecutionPolicy Bypass -File scripts\Invoke-AutoFile.ps1 -Mode Undo -ChangeLog reports\<時間>\changes_<時間>.csv -Apply
```

## 回報格式
- 報告：把 `report.md` 表格貼給 Louis，問批核哪幾項。
- 執行後：一句總結（複製幾個檔、移動幾項、尚待處理幾項）＋變更清單路徑。
- 收工：更新 Notion [Handoff]《BMKC 工作區自動歸檔系統》（狀態、≤15 行摘要、下一步、最後接手代理＝Antigravity）。
