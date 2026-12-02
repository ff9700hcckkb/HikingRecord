登山記錄網站 GitHub Pages 上傳說明
================================

【上傳到 GitHub Pages 網站根目錄】
index.html
icon.png
apple-touch-icon.png

這三個檔案要放在同一層。上傳後可用手機瀏覽器開啟網站，選「加入主畫面」。
如果之前加過主畫面，請移除舊捷徑後重新加入。

【Apps Script 程式，請勿上傳公開 GitHub】
apps_script/hiking_all.gs

此檔含網站登入密碼和 Google Sheets 設定，請只貼到你自己的 Google Apps Script 專案，
儲存後在「部署 > 管理部署作業」新增版本並部署。
目前網站 index.html 已設定為你提供的新 /exec 網址。

【檢查】
把 ?action=health 加在 Apps Script /exec 網址後，應回傳：
{"ok":true,"version":"hiking-20261201-2"}
若不是此版本，請檢查部署是否使用最新 Apps Script 程式。

【安全提醒】
目前 Apps Script 仍透過 URL 參數傳遞密碼，裝備寫入端點亦未完整驗證。
因此請勿將 Apps Script 程式放到公開 GitHub，並避免分享含密碼的 API 網址。
本次主要完成手機主畫面 ICON 整合，不改動其他既有功能。
