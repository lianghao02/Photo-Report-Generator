# HANDOFF

## 核心元資料 (Metadata)
- **Repository**：lianghao02/Photo-Report-Generator
- **Branch**：main
- **Commit SHA**：待提交（遠端基線 `0103de4` = `v2.6.0`）
- **Skill Version**：v1.0.0
- **Task Type**：FIX
- **Local Path Hint**：04_Photo-Report-Generator

---

## 目前狀態
可交付（`v2.6.1` 線上網頁版修訂與全套自動化驗證完成，待使用者確認後提交與推送；桌面安裝包與免安裝版依指示維持 `v2.6.0` 不重包）。

## 本輪目標
依 `v2.6.0` 健檢結果，推出線上網頁版修補版 `v2.6.1`，在不更動三大公務 Word／PDF 版型與桌面打包的前提下，修復縮圖滑鼠拖曳排序回歸缺陷、`mergeProjectFiles()` 遺漏 `caseSubject` 欄位、`clearAll()` 未重置已儲存簽章，並補齊回歸測試與對齊版本號及專案文件。

## 基準與已確認事實 (Baseline & Confirmed Facts)
- 專案版本號六處對齊為 `2.6.1`／`v2.6.1`（`version.txt`、`package.json`、`package-lock.json`、`src-tauri/tauri.conf.json`、`src-tauri/Cargo.toml`、`src-tauri/Cargo.lock`），`index.html`、`README.md` 與 `CHANGELOG.md` 同步對齊。
- 遠端 `origin/main` 目前為 `0103de4`（對應 GitHub Release `v2.6.0`，含該版 Tauri 桌面安裝包與免安裝版）。
- 全專案維持 **0 處行內 `on*` 事件屬性**、嚴格 Tauri CSP（無 `script-src-attr 'unsafe-inline'`），以及三大公務版型（`up_down_2`、`left_right_2`、`landscape_3`）Golden Baseline 一致。

## 已完成 (Completed)
- **P1 縮圖拖曳排序修復**：`js/ui/workspace-render-ui.js` 事件委派改將目標 `.photo-thumb-card` 傳入 `app.beginCardPointerDrag(idx, event, card)`；`js/app.js` 改以傳入卡片或 `event.target.closest('.photo-thumb-card')` 解析拖曳卡片（不再誤抓 `#thumbGrid` 容器），並於 `clearCardPointerDragVisuals()` 補上防禦性容器樣式清理。
- **P2 進度彙整補齊對象欄位**：`js/app.js` `mergeProjectFiles()` 補入 `'caseSubject'`，使併入他份 `.prp`／`.photo-report` 進度檔時可依既有規則補填空白「對象／嫌疑人」。
- **P2 清空照片重置儲存簽章**：`js/app.js` `clearAll()` 於記錄歷程後呼叫 `this.markProjectSaved('clear')`，避免清空至 0 張後殘留舊 `savedProjectSignature`。
- **回歸測試補齊**：`tests/e2e/photo-report.spec.js` 新增第 `[12/5]` 節，以 Playwright 真實 `page.mouse` 拖曳驗證縮圖換位且 `#thumbGrid` 不被套用 `.pointer-drag-lead`／`transform`，並驗證 `mergeProjectFiles` 補填 `caseSubject` 與 `clearAll()` 重置未存狀態。
- **文件與版本對齊**：升版至 `v2.6.1`，重建 `vendor/tailwind.css` 與 `index.html` `?v=v2.6.1-<hash>` 靜態快取標籤；同步修正 `README.md`（字數上限說明、目錄模組、Tauri 檔案大小與 Chrome GPO 限制）、`CHANGELOG.md`、`docs/DEVELOPMENT_RULES.md`（移除過時 `.agents`/`.gemini` 路徑說明）與本檔 `HANDOFF.md`。

## 異動檔案 (Changed Files)
- 修改：`js/ui/workspace-render-ui.js`、`js/app.js`、`tests/e2e/photo-report.spec.js`、`index.html`、`version.txt`、`package.json`、`package-lock.json`、`src-tauri/tauri.conf.json`、`src-tauri/Cargo.toml`、`src-tauri/Cargo.lock`、`CHANGELOG.md`、`README.md`、`docs/DEVELOPMENT_RULES.md`、`HANDOFF.md`

## 刻意未修改 (Do Not Do / Deliberately Omitted)
- 依使用者選擇方案 A（只更線上網頁版 `v2.6.1`），未執行 `scripts/build-portable.ps1` 重建 Tauri 桌面 `.exe`／`Portable.zip`，亦未建立新的桌面 GitHub Release 附件。
- 未更動 `vendor/` 第三方函式庫版本或三大 Word／PDF 版型尺寸。

## 尚未完成 (Remaining Work)
- **P1 (阻斷/必須)**：無。
- **P2 (重要/當次)**：無。
- **P3 (改善建議/暫緩)**：未來若有大型版本變動（例如需要新版桌面執行檔）再一併執行 `scripts/build-portable.ps1` 並更新 GitHub Release 桌面安裝包；燈箱標記與並排裁切邏輯可於後續架構整理時獨立拆檔。

## 驗證結果 (Validation)
### 已執行測試與結果
- `powershell -ExecutionPolicy Bypass -File scripts\prepare-web.ps1`：通過（重建 Tailwind 並自動更新 `index.html` `?v=v2.6.1-<hash>` 與 `web/`）。
- `npm run test:all`：全部通過：
  - 單元測試 `5/5`（`validation`、`audit`、`history`、`selection`、`project-core`）。
  - Playwright E2E 4 份（`photo-report.spec.js`〔含第 `[12/5]` 節真實滑鼠拖曳／對象合併／清空狀態回歸〕、`desktop-policy.spec.js`、`layout.spec.js`、`project-integrity.spec.js`）。
  - Golden Baseline（Word／Excel／PDF 結構與三種版型匯出）。
- `powershell -ExecutionPolicy Bypass -File scripts\qa.ps1`：通過。
- `python d:\Development\GitHub\00_Dev-Control-Center\scripts\check_release_versions.py 04`：通過（`版本=2.6.1`）。
### 尚未驗證項目
- 本輪未重建與啟動測試 Tauri 桌面 `.exe`（依方案 A 略過）。
- 尚未 `git commit`、`git tag` 或 `git push`（待使用者確認）。
### 已知風險 (Known Risks)
- 受機關 Chrome GPO（`DefaultCookiesSetting = 4`）控管環境下，File System Access 固定資料夾寫入仍需使用 Edge 或改走瀏覽器預設下載區。
- 線上網頁版升至 `v2.6.1` 後，若未另建 `v2.6.1` 桌面 Release，桌面版「檢查更新」仍會對應最新 GitHub Release（`v2.6.0`）；網頁版使用者開啟 GitHub Pages 即可直接取得 `v2.6.1` 修復。

## Git 狀態
- Commit：本輪待提交（遠端基線 `0103de4`）
- Push：否（待使用者確認）
- Working Tree：Modified
- Branch：main

## 下一步建議動作 (Next Recommended Action)
待使用者確認後執行 `git commit` 並 `git push origin main` 發布線上網頁版 `v2.6.1`（視需求決定是否一併打上 `v2.6.1` 標籤或等下次含桌面版再建 Release）。

## 發布狀態 (Release Status)
線上網頁版 `v2.6.1` 可發布（待提交推送）；桌面版維持 `v2.6.0`。
