---
description: 整理 BMKC 00_工作區（報告→批核→執行）
---
1. 在倉根執行 `powershell -ExecutionPolicy Bypass -File scripts\Invoke-AutoFile.ps1`，取得 `reports\<時間>\report.md`。
2. 按 AGENTS.md「AI 判斷」覆核中／低信心及待指派項目（名稱、上層資料夾、文件內容），把建議寫入 plan.csv 的「改類別／改目標／AI意見」。
3. 把「須審查（中／低信心）」表格交給 Louis，高信心只報項數，提醒可開 `review.html`；停下等批核。
4. 把 Louis 的批核／修正寫入 `plan_reviewed.csv`（或用他由 review.html／Excel 儲存的檔），先以 `-Mode Execute -Plan <plan_reviewed.csv>` 模擬，簡述將會發生的操作。
5. Louis 確認後加 `-Apply` 執行；回報變更清單路徑及一句總結。
6. 跑 `-Mode Learn -Plan <plan_reviewed.csv> -Apply -Commit`，再按 AGENTS.md「學習與自動優化」分析習慣、優化規則、測試、commit 合併 main。
7. 「待人手處理」「待用戶指派」逐項問 Louis；新增 CMC 文件子資料夾前必須先問。
8. 更新 Notion [Handoff]《BMKC 工作區自動歸檔系統》。
