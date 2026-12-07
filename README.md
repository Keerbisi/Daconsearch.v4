# 達康找片

此網頁為個人製作之非官方平台，使用公開編輯資料庫，協助快速搜尋達康.come 歷年影片、查看演出公告、音樂喜劇 EP 歌詞與全站敲碗互動。

## 檔案說明
- `index.html`：主網頁（單頁靜態檔案，已內建資料庫連線設定）
- `apps_script_v4.gs`：對應的 Google Apps Script 後端程式碼（非網頁執行必需，僅供備份與更新試算表 API 使用）

## GitHub Pages 上架步驟
1. 在 GitHub 建立一個新的公開 Repository（或開啟現有 Repository）。
2. 將 `index.html`（與本 `README.md`）上傳到 Repository 根目錄並 Commit。
3. 前往 Repository 的 **Settings** → **Pages**。
4. 在 **Build and deployment / Source** 選擇 **Deploy from a branch**，分支選 `main`、資料夾選 `/ (root)`，點擊 **Save**。
5. 等待約 1 分鐘，頁面上方即會顯示可公開瀏覽的 GitHub Pages 網址。
