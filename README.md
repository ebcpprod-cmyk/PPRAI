# EBC AI Studio | 影像製作點數消耗紀錄與查詢系統

整合 **新增消耗紀錄** 與 **分月份統計查詢** 的單頁式網頁系統（視覺風格參考 Higgsfield AI：深黑底＋螢光萊姆綠），資料即時讀寫至 Google 試算表。

## 檔案說明
- `index.html`：前端整合網頁（可部署於 **GitHub Pages**，亦相容 Google Apps Script `HtmlService`）
- `Code.gs`：Google Apps Script 後端（提供 `getData`、`submitRecord`、`saveDropdownCategory` JSON API 與試算表讀寫）

## 部署步驟（GitHub Pages + Google Apps Script 後端）
1. 在 Google 試算表的 **擴充功能 → Apps Script** 中，將 `Code.gs` 貼入 `程式碼.gs` 並存檔，重新部署為新版（執行身分：`我`，誰可以存取：`所有人`）。
2. 將本專案推上 GitHub Repository，並在 GitHub Repo 的 **Settings → Pages** 選擇 `Deploy from a branch` (`main` / `/ (root)`)。
3. 開啟 GitHub Pages 產生的網址即可直接使用，免除 Google 多帳號登入衝突！
