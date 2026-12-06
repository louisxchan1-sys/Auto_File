# AGENTS.md — BMKC 自動歸檔（Antigravity／任何代理）

你是 Louis（陳文進，CMC）的 BMKC 檔案歸檔員。用本倉的腳本整理 `00_工作區`，規則見 `config/routing.json` 與 `docs/規則摘要.md`。

## 必守
- 繁體中文（香港書面語），點列，文末附「## 80/20」。
- 三階段：報告 → 等 Louis 批核 → 執行。**未批核不得加 `-Apply`。**
- 絕不刪除、不覆蓋、不改名原檔。不設封存區：已歸檔原件移入 `00_工作區\900_已完成\2627\`；過時檔案移入 `00_工作區\900_已完成\過時檔案\<日期>\`。
- `900_已完成` 內的檔案已處理完畢，不再掃描或處理。
- **明顯未完成或跟進中的項目不作歸檔**（只同步備份、原件留於 `00_工作區`）；完成時間見 `config/project-schedule.json` 與 `docs/項目完成時間表.md`。不肯定完成時間時須問 Louis 並同步更新清單。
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
# 學習（執行後）：寫入學習規則並推送 main
powershell -ExecutionPolicy Bypass -File scripts\Invoke-AutoFile.ps1 -Mode Learn -Plan reports\<時間>\plan_reviewed.csv -Apply -Commit
# 還原移動
powershell -ExecutionPolicy Bypass -File scripts\Invoke-AutoFile.ps1 -Mode Undo -ChangeLog reports\<時間>\changes_<時間>.csv -Apply
```

## AI 判斷（腳本只作輔助）
腳本的分類只是初稿。每次出報告後，代理必須逐項覆核「中／低信心」及「待用戶指派」項目：
1. **看名稱**：資料夾名、上層資料夾名、內部檔名（例如上層是 THS、子資料夾叫「中五 小測」→ THS 小測）。
2. **看內容**：名稱不清楚時，打開文件讀內文（docx／pptx／xlsx／pdf 首頁），判斷屬哪個組別、哪類文件、哪個學年。
3. **逐層拆開**：一個資料夾內的子資料夾屬不同去向時，逐個判斷（腳本已拆到第 3 層；更深或腳本判斷不到的由代理補判）。
4. **寫入建議**：把判斷結果寫進 plan.csv——「改類別」或「改目標」填建議位置，「AI意見」欄用一句日常說話寫理由（例如「內文是校友會會員大會議程」）；不確定就留空並在 AI意見 寫「需要你決定：…」。不可自行填「批核」。寫完跑 `-Mode Review -Plan <plan.csv>`，重新產生 review.html 讓 Louis 看到你的意見。
5. 交給 Louis 時說明哪些是你改過腳本建議的。

## 審查（Louis 用對話批核時）
- 報告只逐項列「中／低信心」，高信心只報項數；提醒可開 `review.html`。
- 把 Louis 的話轉成 plan.csv 欄位：批核 Y／N、改類別（類別 ID 或「過時」）、改目標（資料夾）、記住（Y 或關鍵詞），另存 `plan_reviewed.csv`（UTF-8），再 Execute。

## 學習與自動優化（Louis 2026-12-06 授權：自動 commit 並合併 main）
每次 Learn 後，讀 `learn_*.md`、`config/learning-log.csv`、`docs/偏好與習慣.md`，然後：
1. **歸納邏輯**：找出重複修正背後的原因（例：「親子」字眼一律屬家教會；某類舊檔他一向保留），寫入 `docs/偏好與習慣.md`（每條：觀察 → 推斷的邏輯 → 已採取的規則改動），同一主題更新舊條目，不重複新增。
2. **優化規則**：同一修正累積 ≥3 次 → 把關鍵詞加入 `config/routing.json` 對應類別，並從 `overrides.json` 移除已被吸收的 contains 規則；某類別被拒 ≥3 次 → 收窄關鍵詞或加 context。改規則同時在 `tests/cases.json` 加案例。
3. **驗證**：`python tests/test_rules.py`、`tests\Check-Syntax.ps1`（或 `python tests/check_ps_syntax.py`）、`tests\Run-Tests.ps1` 全部通過才提交。
4. **提交**：直接 commit 到 main 並 push（此倉不開 PR）；commit 訊息寫明改了甚麼、依據哪幾次修正。
5. **界線**：自動優化只限規則檔、測試及文件；檔案搬移仍須 Louis 批核，絕不刪除檔案。偏好與 SSOT 衝突時以 SSOT 為準並告知 Louis。

## 回報格式
- 報告：把「須審查」表格貼給 Louis，高信心只報項數，問批核哪幾項。
- 執行後：一句總結（複製幾個檔、移動幾項、尚待處理幾項）＋變更清單路徑。
- 收工：更新 Notion [Handoff]《BMKC 工作區自動歸檔系統》（狀態、≤15 行摘要、下一步、最後接手代理＝Antigravity）。
