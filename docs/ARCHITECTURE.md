# Excel 密碼移除工具｜靜態網頁與 PWA 企劃書

## 程式目的

讓使用 MacBook 或 Windows 的報表操作人員，從 Chrome 或 Edge 批次處理七個電商平台的報表。首次使用可手動新增店家密碼，或匯入 JSON／CSV／XLSX。之後選平台、拖入檔案，即可下載一包可直接開啟的 Excel。報表讀取、解密、命名和打包全程在操作裝置的瀏覽器內完成。

使用者可以直接開啟靜態網頁，也可以將同一個網址安裝為 PWA。PWA 完成首次載入及資源快取後，可離線執行相同流程。[PWA 安裝說明](https://developer.mozilla.org/en-US/docs/Web/Progressive_web_apps/Guides/Making_PWAs_installable) · [Service Worker 與離線快取](https://web.dev/learn/pwa/service-workers)

## 架構

```mermaid
flowchart LR
    User["操作人員"] --> UI["平台分頁、拖放與批次進度"]
    UI <-->|"手動設定、匯入及載入密碼本參數"| DB["IndexedDB"]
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
| `docs/src/settings/` | 驗證手動設定和 JSON／CSV／XLSX，讀寫 IndexedDB |
| `docs/templates/` | 匯入設定頁提供的英文及繁中 CSV／XLSX 範本，納入離線快取 |
| `docs/src/core/` | 平台規則、Excel 解密、ZIP 讀寫和輸出命名。這是兩個瀏覽器版本共用的程式 |
| `docs/src/report-worker.js` | 接收一批檔案，逐檔處理並回傳進度與結果 |
| `docs/manifest.webmanifest`、`docs/sw.js`、`docs/assets/` | 安裝資訊、共用 Logo 的發布副本、離線資源與版本更新 |

共用核心以檔案內容和密碼本資料為輸入，將報表結果及錯誤回傳給呼叫端。畫面和 IndexedDB 由各版本的入口管理，Worker 只取得當批所選平台需要的資料。Chrome／Edge 擴充功能打包時，將同一套核心與 Worker 編入自己的安裝包。[擴充功能企劃書](../browser-extension/ARCHITECTURE.md)

### 部署與離線

- Manifest 使用 `/excel_password_remover/` 作為固定安裝識別碼，讓同一 GitHub Pages 網域下的應用程式各有自己的識別碼。頁首優先呼叫瀏覽器的 Web Install API，其次使用瀏覽器提供的安裝事件。無法從網頁觸發時，按鈕顯示 Chrome／Edge 的選單步驟。[Chrome Web Install API](https://developer.chrome.com/docs/modern-web-guidance/guides/pwa/install-web-app)
- GitHub Pages 發布位置採用 `main` 分支的 `/docs`。入口、安裝起始位置、圖示及 Worker 資源採相對路徑，讓專案網址下的子路徑也能正確載入。[GitHub Pages 發布來源](https://docs.github.com/en/pages/getting-started-with-github-pages/configuring-a-publishing-source-for-your-github-pages-site)
- Service Worker 依版本快取頁面、CSS、JavaScript、解密所需的 WebAssembly 與圖示。顯示「離線可用」前，須確認必要資源都已快取。新版本準備就緒時，在批次結束後提示重新載入。[Service Worker 生命週期](https://web.dev/learn/pwa/service-workers#lifecycle)
- 網頁標誌使用相對路徑 `assets/logo.svg`。PWA 安裝資訊引用同目錄下的 PNG 圖示。這些檔案由共用 SVG 產生，與 `/docs` 一起發布。[共用品牌素材](../assets/README.md)
- 網站只部署工具資源。密碼本由使用者在本機維護，報表與下載結果由當次工作頁面管理。

## 功能規格

### 密碼本

1. 從頁首開啟獨立的「密碼本設定」頁面，可手動新增、編輯或刪除店家密碼。新增表單提供平台、店家名稱、店家 ID、店家帳號及報表密碼。點擊清單中的「編輯」會在該筆展開表單，儲存或取消後於原位置收合。
2. JSON 匯入可直接使用 `mapping/shops_master.json`。CSV 與 XLSX 共用同一套英文及繁中欄位對應規則。XLSX 沿用本機 ZIP 讀取模組，取第一個工作表及第 1 列欄名。設定頁可下載兩種格式的英文和繁中範本。[匯入欄位與編碼](README.md#密碼本設定)
3. 將解析後的 `platform_index` 與店家資料存入 IndexedDB。下次開啟同一網站或 PWA 時自動載入。
4. 成功匯入會整份取代原設定。匯入失敗會保留原設定並顯示原因。設定頁顯示儲存時間與各平台的密碼筆數，店家密碼清單依顯示順序從 1 編號，並以不同色條、底色和平台名稱區分平台。使用者也可清除整份密碼本。
5. 新增和編輯表單都關閉自動完成。Chrome 內建的 Google 密碼管理工具可辨識登入密碼欄位，因此在 Chrome 中以圓點遮罩的一般文字欄位接收報表密碼。表單也提供第三方密碼管理器的忽略標記。[Chromium 密碼管理工具說明](https://chromium.googlesource.com/chromium/src.git/%2Bshow/refs/heads/lkgr/docs/security/faq.md#TOC-Why-does-the-Password-Manager-ignore-autocomplete-off-for-password-fields-)

### 平台分頁與處理規則

工作區在寬畫面以單列分頁呈現七個平台，並以平台配色標示密碼筆數和目前選取的項目。窄畫面使用下拉選單，顯示平台名稱及密碼筆數。兩種介面共用同一個平台選擇和待處理清單，可用滑鼠或鍵盤操作。頁首可開啟密碼本設定。

- 選「蝦皮」時，工作區顯示「移除 Excel 開啟密碼」，拖放區提示接受含 `Order.all` 的 `.xlsx`，批次執行蝦皮 Excel 解密。
- 選「東森」時，工作區顯示「解壓報表 ZIP」，拖放區提示接受 `.zip`，批次執行東森解壓與 Excel 改名。
- 各平台在頁面開啟期間各自保留待處理清單。執行中的平台分頁維持鎖定，完成或取消後可切換。若拖入格式符合另一個平台的檔案，提示可切換的分頁。

| 平台 | 接受的輸入 | 處理方式 | 店家命名依據 |
| --- | --- | --- | --- |
| 蝦皮 | 檔名含 `Order.all` 的 `.xlsx` | 用 `Shopee` 平台已知密碼解開 Excel，輸出原始未加密的工作簿內容 | 成功解密的候選密碼對應店家 |
| 東森 | 帶密碼的 `.zip` | 用 `ETMall` 平台已知密碼解開外層 ZIP。取出其中無密碼的舊版 `.xls` 或 `.xlsx`，保留內容和副檔名並改名 | 成功解開 ZIP 的密碼對應店家，沿用到該壓縮檔內的 Excel |
| MOMO | `.xlsx`、無開啟密碼的 `.xls`、內含 Excel 的 `.zip` | 使用 `MOMO` 密碼處理 Excel 或 ZIP。輸出檔名加上分類碼，如 `A1102_2`、`C1105` | 依解密用的密碼或檔名確認店家 |
| PChome、Yahoo、ＭＯ店＋、Coupang | `.xlsx`、無開啟密碼的 `.xls`、內含 Excel 的 `.zip` | 使用 `PChome`、`Yahoo`、`mo_store_plus` 或 `coupang` 的設定處理 Excel 或 ZIP | 依解密用的密碼或檔名確認店家 |

- 平台索引比對忽略大小寫。處理無密碼的報表時，可依檔名中的唯一店家帳號或店名，也可採該平台唯一店家。無法確認時列為失敗並提示原因。
- 東森 ZIP 可有多份 Excel，也可包含子目錄。輸出 ZIP 只保留改名後的 Excel 檔名。若內層 Excel 也有開啟密碼，列為超出東森本次處理規格的失敗項目。

### Python 版平台設定對照

原本的 Python／Windows 工具有七個平台入口。除了蝦皮和東森，還有下列五個平台，均已在原程式中登記平台資料夾和對應的密碼本索引。[Python 平台分流](../python/scripts/password_remover/batch.py) · [Python 操作說明](../python/操作說明.md)

| 平台 | Python 輸入資料夾 | 既有處理規則 |
| --- | --- | --- |
| MOMO | `input/MOMO_files/` | 依平台密碼處理，並將 `A1102_2`、`C1105` 等分類碼放入輸出檔名 |
| PChome | `input/PChome_files/` | 依 `PChome` 平台密碼處理，以店家資料命名 |
| Yahoo | `input/Yahoo_files/` | 依 `Yahoo` 平台密碼處理，以店家資料命名 |
| ＭＯ店＋ | `input/mo_store_plus_files/` | 使用 `mo_store_plus` 平台密碼，Excel 檔名有 `MO_Store_Plus` 時也可分流至此平台 |
| Coupang | `input/coupang_files/` | 依 `coupang` 平台密碼處理，目前 Python 版比對平台名稱時忽略大小寫 |

PWA 已提供七個平台分頁，店家依目前儲存的密碼本設定。RAR 與設有開啟密碼的舊版 `.xls` 可使用 Python／Windows 版處理。

### 批次與輸出

1. 選平台後可拖放或選取多個檔案。畫面依該平台的規則檢查副檔名和檔頭，格式不符時指出原因。開始後固定該批的平台與密碼本設定。
2. Worker 以單檔為單位處理，回報待處理、處理中、成功與失敗。單一失敗後繼續處理其他檔案。取消時停止後續處理，已成功的報表可下載。
3. 一般輸出採用 `{shop_name}_{shop_id}_{shop_account}_{YYYYMMDD_HHMMSS}_{NN}.{ext}`。MOMO 在時間戳前加上分類碼，東森使用 `{通路}_訂單明細_{YYYYMMDD}_{HHMMSS}_{NN}.{ext}`。保留原報表的 `xls` 或 `xlsx` 副檔名，以底線取代無法用於檔名的字元。同一個結果包中的同名項目依流水號編號。
4. 完成後可一次下載無密碼的 `解密結果.zip`。已成功的 Excel 使用 ZIP Store 模式打包。無成功項目時顯示失敗清單，停用下載。
5. 報表內容、暫存結果與 ZIP 都只保存於當次批次。下載、清除或開始新批次時釋放不再使用的暫存物件。

## 開發企劃

| 階段 | 工作 | 完成條件 |
| --- | --- | --- |
| 1. 確認解密格式 | 準備蝦皮的測試報表及東森的測試 ZIP，以 JavaScript 或 WebAssembly 驗證可用的 Excel 與 ZIP 解密方案 | 蝦皮輸出可在 Excel 開啟。東森能正確解開並保留內層 Excel 的檔案內容。按樣本記錄已支援的 Excel 加密格式和 ZIP 加密方式 |
| 2. 完成批次共用核心 | 實作七個平台設定、檔名規則、錯誤回傳、Worker 及 ZIP 輸出 | 驗證正確密碼、單檔失敗後續跑、店家歸屬及同名避免覆蓋 |
| 3. 完成 PWA 操作 | 加入平台切換欄、獨立密碼本設定、IndexedDB、拖放、進度及下載 | 可切換各平台的檔案規則及路線。手動新增或匯入 JSON／CSV／XLSX 後，重開仍能讀取設定 |
| 4. 發布與驗收 | 部署到 GitHub Pages，測試安裝、離線、快取更新和批次耗時 | 在 macOS 與 Windows 的 Chrome／Edge 完成下列驗收，再發布 |

## 驗收規格

- 在桌面確認七個平台分頁同列呈現。縮窄視窗後確認下拉選單仍選中同一平台，並驗證拖放提示、待處理清單及執行路線。
- 密碼本設定可手動維護或匯入 JSON／CSV／XLSX。確認 CSV 與 XLSX 的兩種語言範本都能下載、填寫及重新匯入，失敗時保留原設定。
- 確認店家清單序號依顯示順序更新、平台配色可辨識，在清單下方編輯時維持捲動位置。
- 蝦皮加密 `.xlsx` 經處理後可直接在 Excel 開啟，工作表、公式及格式可用。
- 東森 ZIP 只含舊版 `.xls` 或混有 `.xlsx` 時，都能取出無密碼的報表。輸出檔名包含正確店家資訊，內容與解壓出的原件一致，副檔名也保留原格式。
- MOMO、PChome、Yahoo、ＭＯ店＋和 Coupang 各驗證 Excel、ZIP 及店家命名，MOMO 另外確認分類碼。
- 密碼錯誤、檔案損壞、拖錯平台與店家資訊不明都有獨立提示。同一批其他檔案繼續處理，下載結果只包含成功項目。
- 匯入後重新開啟仍能處理報表。離線狀態下，已完成快取的 PWA 能開啟、解密和下載。
- 在瀏覽器開發工具核對，匯入與批次操作期間的報表、密碼及結果皆留在本機。以代表性批次記錄時間及記憶體使用情形，據此確認可支援的批次大小。
