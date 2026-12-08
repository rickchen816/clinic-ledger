# clinic-ledger｜隨手記帳本

診所多帳戶收支記帳網頁。

- `index.html`：記帳網頁本身，由 GitHub Pages 發布在 https://rickchen816.github.io/clinic-ledger/
- `apps-script/程式碼.gs`：Google Apps Script 後端的備份，負責把資料寫進 Google 試算表「隨手記帳本」、讀取統計、刪除紀錄

## 注意

`apps-script/程式碼.gs` 只是備份。真正在執行的版本在 Google 試算表「隨手記帳本」→ 擴充功能 → Apps Script 裡。
修改後端時，兩邊要一起更新，並在 Apps Script 用「管理部署作業 → 編輯 → 新版本」更新原本的部署，網址才不會變。
