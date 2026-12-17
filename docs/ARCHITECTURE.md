# Excel 密碼移除工具｜靜態網頁與 PWA 企劃書

## 程式目的

讓使用 MacBook 或 Windows 的報表操作人員，從 Chrome 或 Edge 批次處理電商平台報表。操作人員首次匯入密碼本，之後選平台、拖入檔案，即可下載一包可直接開啟的 Excel。報表讀取、解密、命名和打包全程在操作裝置的瀏覽器內完成。

使用者可以直接開啟靜態網頁，也可以將同一個網址安裝為 PWA。PWA 完成首次載入及資源快取後，可離線執行相同流程。[PWA 安裝說明](https://developer.mozilla.org/en-US/docs/Web/Progressive_web_apps/Guides/Making_PWAs_installable) · [Service Worker 與離線快取](https://web.dev/learn/pwa/service-workers)

## 架構

```mermaid
flowchart LR
    User["操作人員"] --> UI["平台分頁、拖放與批次進度"]
    UI <-->|"匯入與載入密碼本參數"| DB["IndexedDB"]
    UI -->|"平台、File、該平台密碼設定"| Worker["Web Worker"]
    Worker <--> Core["Excel 解密、ZIP 解壓、店家比對與打包"]
    Worker -->|"檔案狀態及結果 ZIP"| UI
    UI --> Download["下載至本機"]
    Pages["GitHub Pages 靜態資源"] --> Cache["Service Worker 快取"]
    Cache --> UI
```

| 規劃路徑 | 職責 |
| --- | --- |
| `docs/index.html`、`docs/src/ui/` | 平台分頁、密碼本設定、選檔、進度和下載 |
| `docs/src/settings/` | 驗證 JSON，讀寫 IndexedDB，更新或清除密碼本 |
| `docs/src/core/` | 平台規則、Excel 解密、ZIP 讀寫和輸出命名。這是兩個瀏覽器版本共用的程式 |
| `docs/src/report-worker.js` | 接收一批檔案，逐檔處理並回傳進度與結果 |
| `docs/manifest.webmanifest`、`docs/sw.js`、`docs/assets/icons/` | 安裝資訊、共用 Logo 的發布副本、離線資源與版本更新 |

共用核心以檔案內容和密碼本資料為輸入，將報表結果及錯誤回傳給呼叫端。畫面和 IndexedDB 由各版本的入口管理，Worker 只取得當批所選平台需要的資料。Chrome／Edge 擴充功能打包時，將同一套核心與 Worker 編入自己的安裝包。[擴充功能企劃書](../browser-extension/ARCHITECTURE.md)

### 部署與離線

- GitHub Pages 發布位置採用 `main` 分支的 `/docs`。入口、安裝起始位置、圖示及 Worker 資源採相對路徑，讓專案網址下的子路徑也能正確載入。[GitHub Pages 發布來源](https://docs.github.com/en/pages/getting-started-with-github-pages/configuring-a-publishing-source-for-your-github-pages-site)
- Service Worker 依版本快取頁面、CSS、JavaScript、解密所需的 WebAssembly 與圖示。顯示「離線可用」前，須確認必要資源都已快取。新版本準備就緒時，在批次結束後提示重新載入。[Service Worker 生命週期](https://web.dev/learn/pwa/service-workers#lifecycle)
- 網頁標誌使用相對路徑 `assets/icons/logo.svg`。PWA 安裝資訊引用同目錄下的 `icon-192.png` 和 `icon-512.png`。這些檔案由共用 SVG 產生，與 `/docs` 一起發布。[共用品牌素材](../assets/README.md)
- 網站只部署工具資源。密碼本由使用者匯入，報表與下載結果由當次工作頁面管理。

## 功能規格

### 密碼本

1. 首次由使用者選取 `mapping/shops_master.json`。解析 UTF-8 JSON 並驗證 `platform_index[平台][密碼]` 對應的 `shop_name`、`shop_id`、`shop_account`，以及可選的 `shops`。
2. 將**解析後的參數與密碼值**存入 IndexedDB，包含 `platform_index` 和店家資料。下次開啟同一網站或 PWA 時自動載入。
3. 成功匯入才整份取代舊設定。匯入失敗時保留既有設定，並指出缺少或格式不符的欄位。設定頁提供更換及清除密碼本。
4. 畫面顯示已載入的日期與支援平台，處理結果及錯誤訊息只顯示必要的檔名、平台與原因。

### 平台分頁與處理規則

在工作區頂部放一列橫向平台分頁。「蝦皮」和「東森」以文字標籤顯示，選中的平台有醒目底色。右側的「進階工具」提供匯入、更換和清除密碼本。分頁和選單可用滑鼠或鍵盤操作。

- 選「蝦皮」時，工作區顯示「移除 Excel 開啟密碼」，拖放區提示接受含 `Order.all` 的 `.xlsx`，批次執行蝦皮 Excel 解密。
- 選「東森」時，工作區顯示「解壓報表 ZIP」，拖放區提示接受 `.zip`，批次執行東森解壓與 Excel 改名。
- 各平台在頁面開啟期間各自保留待處理清單。執行中的平台分頁維持鎖定，完成或取消後可切換。若拖入格式符合另一個平台的檔案，提示可切換的分頁。

| 平台 | 接受的輸入 | 處理方式 | 店家命名依據 |
| --- | --- | --- | --- |
| 蝦皮 | 檔名含 `Order.all` 的 `.xlsx` | 用 `Shopee` 平台已知密碼解開 Excel，輸出原始未加密的工作簿內容 | 成功解密的候選密碼對應店家 |
| 東森 | 帶密碼的 `.zip` | 用 `ETMall` 平台已知密碼解開外層 ZIP。取出其中無密碼的 `.xlsx`，保留 Excel 內容並改名 | 成功解開 ZIP 的密碼對應店家，沿用到該壓縮檔內的 Excel |

- 平台名稱比對忽略大小寫。若蝦皮檔已無密碼，可採檔名中的唯一店家帳號或店名，也可採該平台唯一的店家。無法確認時列為失敗並提示原因。
- 東森 ZIP 可有多份 Excel，也可包含子目錄。輸出 ZIP 只保留改名後的 Excel 檔名。若內層 Excel 也有開啟密碼，列為超出東森本次處理規格的失敗項目。
- 第一版驗收以蝦皮 `.xlsx`、東森 `.zip` 為範圍。舊 `.xls`、RAR 和其他平台排入後續評估。

### 批次與輸出

1. 選平台後可拖放或選取多個檔案。畫面依該平台的規則檢查副檔名和檔頭，格式不符時指出原因。開始後固定該批的平台與密碼本設定。
2. Worker 以單檔為單位處理，回報待處理、處理中、成功與失敗。單一失敗後繼續處理其他檔案。取消時停止後續處理，已成功的報表可下載。
3. 輸出採用 `{shop_name}_{shop_id}_{shop_account}_{YYYYMMDD_HHMMSS}_{NN}.xlsx`。以底線取代路徑分隔符號及其他無法用於檔名的字元。流水號從 `01` 開始，同一個結果包中的同名項目往後編號。
4. 完成後可一次下載無密碼的 `解密結果.zip`。已成功的 `.xlsx` 使用 ZIP Store 模式打包，省去重複壓縮。無成功項目時顯示失敗清單，停用下載。
5. 報表內容、暫存結果與 ZIP 都只保存於當次批次。下載、清除或開始新批次時釋放不再使用的暫存物件。

## 開發企劃

| 階段 | 工作 | 完成條件 |
| --- | --- | --- |
| 1. 確認解密格式 | 準備蝦皮的測試報表及東森的測試 ZIP，以 JavaScript 或 WebAssembly 驗證可用的 Excel 與 ZIP 解密方案 | 蝦皮輸出可在 Excel 開啟。東森能正確解開並保留內層 Excel 的檔案內容。按樣本記錄已支援的 Excel 加密格式和 ZIP 加密方式 |
| 2. 完成批次共用核心 | 實作兩條平台路線、檔名規則、錯誤回傳、Worker 及 ZIP 輸出 | 用同一組測試檔驗證正確密碼、失敗後續跑、店家歸屬及同名避免覆蓋 |
| 3. 完成 PWA 操作 | 加入頁首平台切換欄、進階工具、IndexedDB、拖放、進度及下載 | 切換分頁會切換檔案規則與處理路線。重新開啟後可讀取已存的密碼本參數 |
| 4. 發布與驗收 | 部署到 GitHub Pages，測試安裝、離線、快取更新和批次耗時 | 在 macOS 與 Windows 的 Chrome／Edge 完成下列驗收，再發布 |

## 驗收規格

- 在頁首切換「蝦皮」與「東森」，驗證選中樣式、工作區標題、拖放提示、待處理清單及執行路線都隨平台更新。「進階工具」可以開啟密碼本管理。
- 蝦皮加密 `.xlsx` 經處理後可直接在 Excel 開啟，工作表、公式及格式可用。
- 東森 ZIP 含多份 Excel 時全部取出，輸出檔名包含正確店家資訊，Excel 內容與解壓出的原件一致。
- 密碼錯誤、檔案損壞、拖錯平台與店家資訊不明都有獨立提示。同一批其他檔案繼續處理，下載結果只包含成功項目。
- 匯入後重新開啟仍能處理報表。離線狀態下，已完成快取的 PWA 能開啟、解密和下載。
- 在瀏覽器開發工具核對，匯入與批次操作期間的報表、密碼及結果皆留在本機。以代表性批次記錄時間及記憶體使用情形，據此確認可支援的批次大小。
