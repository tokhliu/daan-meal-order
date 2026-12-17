# DaanMeal — 合班晚餐訂購系統

綁定在 Google 試算表上的 Apps Script 網頁應用程式，用 clasp 管理。完整的架構、分頁規格、流程和已知問題請看 [docs/系統分析紀錄.md](docs/系統分析紀錄.md)。

## 檔案
- `程式碼.js`：後端（GAS V8）；`Index.html`：前端單頁表單；`Query.html`：訂餐查詢頁（網址加 `?page=query`）；`appsscript.json`：專案設定。只有這四個檔會被 `clasp push` 上傳（見 `.claspignore`）。
- `docs/`：說明文件。開發進度、待上線步驟和待決定事項記在 [docs/進度紀錄.md](docs/進度紀錄.md)，完成一段工作要更新它。必要分頁與欄位格式見 [docs/試算表分頁說明.md](docs/試算表分頁說明.md)；改動分頁名稱或欄位位置時要同步更新它。
- `backup/`：舊版備份與試算表範例檔，**不會被執行**，也不進 git（可能含個資），修改時不要參考它。

## 修改慣例
- 日期運算用 `yyyy-MM-dd` 字串，搭配 `ymdParts_/dow_/addDays_`（UTC），Date 和字串的轉換用 `ymdOf_/dateOf_`（試算表時區）。
- 寫入試算表的使用者文字一律經過 `safeText_()`，防止公式注入。
- 寫入訂餐明細時要在 `LockService.getScriptLock()` 內進行（表單送出只寫訂餐明細）。
- 後端不信任前端：金額和份數都依後端菜單重新計算。
- 回傳給前端的資料不能包含 Date，要先轉成文字。
- 分頁名稱集中在 `SHEET` 常數；訂餐明細的欄位索引用 `D.*`。

## 部署
`clasp push`，再到 GAS 編輯器更新部署版本。這裡沒有自動化測試，要在試算表或網頁上手動驗證。
