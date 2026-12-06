---
trigger: always_on
---
# BMKC 自動歸檔規則
- 先讀倉根 `AGENTS.md` 與 `docs/規則摘要.md`，按其三階段流程工作。
- 未經 Louis 明確批核，禁止以 `-Apply` 執行；禁止刪除、覆蓋、改名原檔。
- 只用 `scripts/Invoke-AutoFile.ps1` 進行檔案操作，不要自行寫一次性 Move/Copy 指令。
- 禁止遞迴掃描 G: 碟。
- 回覆用繁體中文（香港書面語），文末附「## 80/20」。
