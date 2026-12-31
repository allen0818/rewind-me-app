# Rewind me

影片「稍後看」片單：看到想之後找時間看、或看完想回顧的影片，貼上連結就存好，可以分類、加標籤、排定日期、寫帶時間點的筆記。截圖等圖片也能存進來一起管理。另有「稍後做」模式，管理待訪、待買、待辦等清單，每個項目可附一張圖片（例如想買的東西）。

以 **Google Apps Script** 架成網頁，資料存在你自己 Google Drive 裡的一份試算表（一部影片一列），不依賴其他服務。

## 功能

- 貼上連結（可連標題一起貼）按 Enter 即存；自動辨識 YouTube、Bilibili、Vimeo、TikTok、IG、FB、X、Twitch
- 自動抓標題、縮圖、頻道（YouTube／Vimeo 用官方 oEmbed，其他網站讀 Open Graph 資訊；Vimeo 含片長）
- 圖片：按「圖片」從相簿選或拍照，電腦可 Ctrl+V 貼上截圖或拖進頁面；上傳前會縮到最長邊 1600px，存在 Google Drive 的「Rewind me 圖片」資料夾，和影片一樣可分類、寫筆記、標狀態（刪除時圖片移到 Drive 垃圾桶，30 天內可救回）
- 「稍後做」模式：頂部切換「稍後看／稍後做」；待訪、待買、待辦等清單（可新增、改名、刪除），輸入一行按 Enter 即存，可附連結、日期、備註，點圓圈標記完成；電腦版各清單並排，手機版一次看一個
- 「分享 App」：複製網址、產生 TinyURL 短網址、一鍵傳到 LINE（網址帶 `openExternalBrowser=1`，從 LINE 點開會用手機瀏覽器）
- 三種狀態：待看／想回顧／已看完
- 依分類篩選，搜尋、排序，隨機挑一部
- 分類管理：新增、改名（影片一起改）、刪除（影片變未分類）；清單存在 `categories` 工作表
- 排定日期，到期或逾期會標示
- 筆記中寫 `12:34` 會變成跳到 YouTube 該時間點的連結
- 「給自己的話」：「稍後做」頁面下方一段可隨時編輯的文字，存在 `settings` 工作表
- 頁尾可直接開啟試算表（資料本身就在試算表，備份用「檔案 → 下載」）

## 檔案

| 路徑 | 說明 |
|---|---|
| `apps-script/Code.gs` | 伺服器端：讀寫試算表的 `videos` 工作表 |
| `apps-script/Index.html` | 網頁介面 |
| `legacy/claude-artifact/index.html` | 早期在 claude.ai artifact 上的版本（已不使用，留作紀錄） |

## 安裝

1. 建立一份 Google 試算表（網址列輸入 `sheets.new`），命名為「Rewind me」。
2. 選單「擴充功能」→「Apps Script」。
3. 把 `程式碼.gs` 內容換成 `apps-script/Code.gs`。
4. 左側「檔案」旁 ＋ →「HTML」，命名 `Index`，內容換成 `apps-script/Index.html`。
5. 存檔；函式選單選 `setup` →「執行」，依提示授權（「進階」→「前往…（不安全）」→「允許」，這是自己寫的程式未經 Google 審核的正常提示）。
6. 「部署」→「新增部署作業」→ 類型「網頁應用程式」；執行身分「我」，存取權「只有我自己」→ 部署。
7. 打開結尾為 `/exec` 的網址即可使用；手機可「加到主畫面」。

## 更新程式

修改 `apps-script/` 下的檔案後，貼回 Apps Script 編輯器，先執行一次 `setup`（有新權限時會要求授權），再到「部署」→「管理部署作業」→ 編輯（鉛筆）→ 版本選「新版本」→ 部署。網址不變。

## 資料格式

`videos` 工作表欄位：`id, url, title, cat, tags, status, pri, mins, plan, note, created, updated, watched, thumb, author, img`（`img` 為圖片在 Drive 的檔案 ID，連結類項目留空）。
`categories` 工作表：A 欄一列一個分類名稱。
`lists` 工作表（稍後做）：`id, list, text, url, note, due, done, created, updated, doneAt, img`（`img` 為附圖在 Drive 的檔案 ID，每項最多一張）。
`settings` 工作表：A 欄 key、B 欄 value（`note` = 給自己的話；`imgFolder` = 圖片資料夾 ID；`todoLists` = 稍後做的清單名稱，JSON 陣列）。
可直接在試算表編輯，但請勿更動 `id` 欄。
