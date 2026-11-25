# DaanMeal — 合班晚餐訂購系統

綁定在 Google 試算表上的 Apps Script 網頁應用程式，用 clasp 管理。完整的架構、分頁規格、流程和已知問題請看 [系統分析紀錄.md](系統分析紀錄.md)。

## 檔案
- `程式碼.js`：後端（GAS V8）；`Index.html`：前端單頁表單。
- `backup_20261124.html`：舊版備份，**不會被執行**，修改時不要參考它。

## 修改慣例
- 日期運算用 `yyyy-MM-dd` 字串，搭配 `ymdParts_/dow_/addDays_`（UTC），Date 和字串的轉換用 `ymdOf_/dateOf_`（試算表時區）。
- 寫入試算表的使用者文字一律經過 `safeText_()`，防止公式注入。
- 寫入訂餐紀錄和訂餐明細時要在 `LockService.getScriptLock()` 內進行。
- 後端不信任前端：金額和份數都依後端菜單重新計算。
- 回傳給前端的資料不能包含 Date，要先轉成文字。
- 分頁名稱集中在 `SHEET` 常數；訂餐明細的欄位索引用 `D.*`。

## 部署
`clasp push`，再到 GAS 編輯器更新部署版本。這裡沒有自動化測試，要在試算表或網頁上手動驗證。
