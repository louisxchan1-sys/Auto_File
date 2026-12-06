---
description: 整理 BMKC 00_工作區（報告→批核→執行）
---
1. 在倉根執行 `powershell -ExecutionPolicy Bypass -File scripts\Invoke-AutoFile.ps1`，取得 `reports\<時間>\report.md`。
2. 把報告表格（# / 動作 / 項目 / 類別 / 建議目標 / 狀態 / 說明）交給 Louis，停下等批核。
3. 收到批核編號後，先以 `-Mode Execute -Plan <plan.csv> -Approve "<編號>"` 模擬，簡述將會發生的操作。
4. Louis 確認後加 `-Apply` 執行；回報變更清單路徑及一句總結。
5. 「待人手處理」「待用戶指派」逐項問 Louis；新增 CMC 文件子資料夾前必須先問。
6. 更新 Notion [Handoff]《BMKC 工作區自動歸檔系統》。
