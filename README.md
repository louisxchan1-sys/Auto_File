# Auto_File — BMKC 工作區自動歸檔系統

把 `00_工作區` 的未分類文件自動判斷歸檔位置，過時無用者建議移入 `900_已完成\過時檔案`（只移不刪，不設封存區）。Claude 與 Antigravity 共用同一規則檔與腳本。

| 檔案 | 用途 |
|---|---|
| `config/routing.json` | 規則正本：路由表、年度判斷、過時檔案準則、N: 對照 |
| `scripts/Invoke-AutoFile.ps1` | 執行腳本：Report（預設，唯讀）／Execute（無 `-Apply` 只模擬）／Undo |
| `tests/Run-Tests.ps1` | 離線模擬測試（在 %TEMP% 建假資料） |
| `tests/test_rules.py`、`tests/cases.json` | 規則單元測試（Python，可選） |
| `docs/規則摘要.md` | 人類可讀規則 |
| `docs/claude-project-instruction.md` | Claude project instruction v3 |
| `AGENTS.md`、`.agent/` | Antigravity 入口、rules、workflow |
| `docs/測試步驟.md` | 工作電腦測試步驟 |
