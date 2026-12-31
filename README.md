# Hungsui Assistant

貓奴日常、週期追蹤、開銷分類，做成可以加到手機主畫面的網頁 app（GitHub Pages）。

- 資料仍然存在 Google Drive 的三份試算表（Expenditures 只讀），透過 `apps-script/Code.gs`（Google Apps Script 網頁應用程式）讀寫。
- 程式碼裡沒有任何紀錄資料；Apps Script 需要密碼才會回應。
- Apps Script 部署後的網址填在 `config.js`。

`tuner/` 是吉他調音器，可以單獨打開，也是 app 裡的「調音器」分頁：用麥克風聽音，聲音只在手機上處理，不會上傳，也不需要密碼。
