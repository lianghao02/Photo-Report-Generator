# Agent 協作規則

本專案共用程式、測試、文件與 CI；Codex、Antigravity 與 Claude Code 統一讀取專案根目錄 `AGENTS.md`（全域規則維持於 `00_Dev-Control-Center/configs/AGENTS.md`）。

- 平行開發或隔離任務時，依全域憲法以獨立工作區或分支隔離，不讓兩個 Agent 同時操作同一工作目錄。
- 提交前執行 `scripts/qa.ps1`，並依本專案既有 `README.md` 的測試方式進行功能驗收。
