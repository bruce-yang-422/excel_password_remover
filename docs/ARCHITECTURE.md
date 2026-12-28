# Excel 密碼移除工具｜網頁與 PWA 架構

## 程式目的

讓使用 MacBook 或 Windows 的報表操作人員，從 Chrome 或 Edge 批次處理七個電商平台的報表。首次使用可手動新增店家密碼，或匯入 JSON／CSV／XLSX。選平台、拖入檔案後，可從結果清單單獨或批次下載 Excel。報表讀取、解密、轉換與命名在操作裝置的瀏覽器內完成。

使用者可以直接開啟靜態網頁，也可以將同一個網址安裝為 PWA。PWA 完成首次載入及資源快取後，可離線執行相同流程。[PWA 安裝說明](https://developer.mozilla.org/en-US/docs/Web/Progressive_web_apps/Guides/Making_PWAs_installable) · [Service Worker 與離線快取](https://web.dev/learn/pwa/service-workers)

## 跨平台限制與發布門檻

**macOS 與 Windows 均須能使用網頁工具，並能安裝和離線使用 PWA。** 同一份 GitHub Pages 網頁資源須在下列四種組合，以正式穩定版瀏覽器完成驗收。

| 作業系統 | Chrome | Microsoft Edge |
| --- | --- | --- |
| macOS | 必須通過 | 必須通過 |
| Windows | 必須通過 | 必須通過 |

每組須在對應作業系統上實測網頁與安裝後的 PWA，確認首次安裝、離線重開及新版快取更新。功能驗收包含密碼本手動維護、JSON／CSV／XLSX 匯入、範本下載、七平台批次、取消與報表下載。使用含繁中檔名及舊版 `.xls` 的樣本確認輸出可開啟，並記錄作業系統、瀏覽器和發布版本。四組皆通過才可標示跨平台支援及交付發布。

瀏覽器流程禁止依賴 Python、PowerShell、Windows EXE、Excel／Office COM、固定磁碟路徑及原生輔助程式。使用共用的 JavaScript、Web Worker、IndexedDB 和標準檔案 API，讓兩種作業系統使用相同的匯入、報表處理及命名規則。

## 架構

```mermaid
flowchart LR
    User["操作人員"] --> UI["平台選單、檔案清單與批次狀態"]
    UI <-->|"手動設定、匯入及載入密碼本參數"| DB["IndexedDB"]
    UI -->|"平台、File、該平台密碼設定"| Worker["Web Worker"]
    Worker <--> Core["Excel 解密與轉換、ZIP 解壓、店家比對"]
    Worker -->|"檔案狀態及成功的報表"| UI
    UI --> Download["下載至本機"]
    Pages["GitHub Pages 靜態資源"] --> Cache["Service Worker 快取"]
    Cache --> UI
```

| 路徑 | 職責 |
| --- | --- |
| `docs/index.html`、`docs/src/ui/` | 響應式工作區、密碼本設定、選檔、批次與下載狀態、PWA 控制與站內說明 |
| `docs/src/settings/` | 驗證手動設定和 JSON／CSV／XLSX，讀寫 IndexedDB |
| `docs/templates/` | 匯入設定頁提供的英文及繁中 CSV／XLSX 範本，納入離線快取 |
| `docs/src/core/` | 平台規則、Excel 解密與轉檔、ZIP 讀寫和輸出命名，供擴充功能封裝使用 |
| `docs/src/report-worker.js` | 接收一批檔案，逐檔處理並回傳進度與結果 |
| `docs/src/vendor/sheetjs/` | 離線轉換舊版 `.xls` 的 SheetJS CE 0.20.3 模組及 Apache 2.0 授權。 [套件來源](https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz) |
| `docs/manifest.webmanifest`、`docs/sw.js`、`docs/assets/` | 安裝資訊、共用 Logo 的發布副本、離線資源與版本更新 |

網頁版是共用程式的來源。擴充功能實作時，工作頁、平台規則、密碼本設定、Worker 和範本從本目錄封裝並保留相對路徑。兩種入口的 IndexedDB 各依瀏覽器與來源保存，Worker 只取得當批平台所需的資料。共用功能調整後，須驗證網頁與安裝包都能執行同一批樣本。[擴充功能開發規格](../browser-extension/ARCHITECTURE.md#共用來源與執行邊界)

### 部署與離線

- 網站使用自訂網域 `excel-unlock.stack-base.com`（`docs/CNAME`），獨立於其他 GitHub Pages 專案的網域。Manifest 以 `/` 作為固定安裝識別碼，不會與同帳號其他 PWA 的識別碼衝突。頁首優先呼叫瀏覽器的 Web Install API，其次使用瀏覽器提供的安裝事件。無法從網頁觸發時，按鈕顯示 Chrome／Edge 的選單步驟。[Chrome Web Install API](https://developer.chrome.com/docs/modern-web-guidance/guides/pwa/install-web-app)
- GitHub Pages 發布位置採用 `main` 分支的 `/docs`。入口、安裝起始位置、圖示及 Worker 資源採相對路徑，讓專案網址下的子路徑也能正確載入。[GitHub Pages 發布來源](https://docs.github.com/en/pages/getting-started-with-github-pages/configuring-a-publishing-source-for-your-github-pages-site)
- Service Worker 依版本快取頁面、CSS、本機 JavaScript 模組、轉檔套件、圖示及四份空白範本。顯示「離線可用」前，會確認必要資源都已快取。首次快取完成後，頁面就地更新離線狀態。新版本準備就緒時，待批次結束後顯示「立即更新」，使用者可重新載入以套用新版。發布頁面或資源變更時，更新 `docs/sw.js` 的 `CACHE_VERSION`，並確認新資源已列入 `PRECACHE_ASSETS`。[Service Worker 生命週期](https://web.dev/learn/pwa/service-workers#lifecycle)
- 網頁標誌使用相對路徑 `assets/logo.svg`。PWA 安裝資訊引用同目錄下的 PNG 圖示。這些檔案由共用 SVG 產生，與 `/docs` 一起發布。[共用品牌素材](../assets/README.md)
- 網站只部署工具資源。密碼本由使用者在本機維護，報表與下載結果由當次工作頁面管理。

## 功能規格

### 密碼本

1. 從頁首的「密碼本設定」或工作區的「設定報表密碼」開啟設定頁。「新增店家」和「匯入密碼本」各自展開表單。手動新增可填寫平台、店家名稱、店家 ID、店家帳號及報表密碼。點擊清單中的「編輯」會在該筆展開表單，儲存或取消後於原位置收合。使用者也可刪除個別店家。
2. JSON 匯入可直接使用 `mapping/shops_master.json`。CSV 支援 UTF-8 或 Big5，與 XLSX 共用英文及繁中欄位對應規則。XLSX 沿用本機 ZIP 讀取模組，取未加密活頁簿的第一張工作表及第 1 列欄名。設定頁可下載兩種格式的英文和繁中範本。[匯入欄位與編碼](README.md#密碼本設定)
3. 將解析後的 `platform_index` 與店家資料存入 IndexedDB。下次開啟同一網站或 PWA 時自動載入。
4. 成功匯入會整份取代原設定。匯入失敗會保留原設定並顯示原因。設定頁顯示最後更新、設定來源與各平台筆數。清單可依平台篩選，也可搜尋店家名稱、ID 或帳號。篩選結果依顯示順序從 `01` 編號，並以色條、底色和平台名稱區分平台。使用者也可清除整份密碼本。
5. 新增和編輯表單都關閉自動完成。Chrome 內建的 Google 密碼管理工具可辨識登入密碼欄位，因此在 Chrome 中以圓點遮罩的一般文字欄位接收報表密碼。表單也提供第三方密碼管理器的忽略標記。[Chromium 密碼管理工具說明](https://chromium.googlesource.com/chromium/src.git/%2Bshow/refs/heads/lkgr/docs/security/faq.md#TOC-Why-does-the-Password-Manager-ignore-autocomplete-off-for-password-fields-)

### 工作區與平台切換

工作區以冷灰和白色區分版面，以 Excel 綠標示主要操作。視窗寬度超過 `720px` 時，左側清單顯示七個平台和各自的密碼組數，右側呈現所選平台的規則、選檔和處理結果。`720px` 以下改用上方原生下拉選單。兩種介面共用目前平台、密碼組數及待處理清單。桌面可用方向鍵及 `Home`／`End` 切換平台。

- 該平台尚未有店家密碼時，右側顯示「設定報表密碼」。從這個提示進入設定頁並完成設定後，返回時焦點移到選檔或開始處理按鈕。選取檔案後，上傳區縮成一列，清單顯示檔案狀態和可採取的操作。
- 各平台在同一分頁開啟期間各自保留待處理清單。批次開始後鎖定平台和密碼本。完成後切換平台、加入新檔案或清空清單時，釋放已完成批次的結果。若選入其他平台的檔案，依目前平台的選檔規則顯示原因。
- 工作區下方的狀態欄顯示等待設定、已選檔案、處理進度、取消及完成結果。供輔助技術讀取的狀態欄使用 `role="status"`。頁尾獨立顯示作者、網站最後更新日期、站內「操作說明」和 GitHub 圖示。

### 平台處理規則

- 選「蝦皮」時，工作區顯示含 `Order.all` 的 `.xlsx` 選檔規則，批次執行蝦皮 Excel 解密。
- 選「東森」時，工作區顯示加密 ZIP 的選檔規則，批次執行東森解壓與 Excel 改名。

| 平台 | 接受的輸入 | 處理方式 | 店家命名依據 |
| --- | --- | --- | --- |
| 蝦皮 | 檔名含 `Order.all` 的 `.xlsx` | 用 `Shopee` 平台已知密碼解開 Excel，輸出原始未加密的工作簿內容 | 成功解密的候選密碼對應店家 |
| 東森 | 帶密碼的 `.zip` | 用 `ETMall` 平台已知密碼解開外層 ZIP。取出其中無密碼的舊版 `.xls` 或 `.xlsx`，保留內容和副檔名並改名 | 成功解開 ZIP 的密碼對應店家，沿用到該壓縮檔內的 Excel |
| MOMO | `.xlsx`、無開啟密碼的 `.xls`、內含 Excel 的 `.zip` | 使用 `MOMO` 密碼處理 Excel 或 ZIP。輸出檔名加上分類碼，如 `A1102_2`、`C1105` | 依解密用的密碼或檔名確認店家 |
| PChome、Yahoo、ＭＯ店＋、Coupang | `.xlsx`、無開啟密碼的 `.xls`、內含 Excel 的 `.zip` | 使用 `PChome`、`Yahoo`、`mo_store_plus` 或 `coupang` 的設定處理 Excel 或 ZIP | 依解密用的密碼或檔名確認店家 |

- 平台索引比對忽略大小寫。處理無密碼的報表時，可依檔名中的唯一店家帳號或店名，也可採該平台唯一店家。無法確認時列為失敗並提示原因。
- 東森 ZIP 可有多份 Excel，也可包含子目錄。成功的 Excel 以改名後的檔名逐份列出。若內層 Excel 也有開啟密碼，列為超出東森本次處理規格的失敗項目。

### Python 版平台設定對照

原本的 Python／Windows 工具有七個平台入口。除了蝦皮和東森，還有下列五個平台，均已在原程式中登記平台資料夾和對應的密碼本索引。[Python 平台分流](../python/scripts/password_remover/batch.py) · [Python 操作說明](../python/操作說明.md)

| 平台 | Python 輸入資料夾 | 既有處理規則 |
| --- | --- | --- |
| MOMO | `input/MOMO_files/` | 依平台密碼處理，並將 `A1102_2`、`C1105` 等分類碼放入輸出檔名 |
| PChome | `input/PChome_files/` | 依 `PChome` 平台密碼處理，以店家資料命名 |
| Yahoo | `input/Yahoo_files/` | 依 `Yahoo` 平台密碼處理，以店家資料命名 |
| ＭＯ店＋ | `input/mo_store_plus_files/` | 使用 `mo_store_plus` 平台密碼，Excel 檔名有 `MO_Store_Plus` 時也可分流至此平台 |
| Coupang | `input/coupang_files/` | 依 `coupang` 平台密碼處理，目前 Python 版比對平台名稱時忽略大小寫 |

PWA 的七個平台共用本機密碼本。處理 RAR 或設有開啟密碼的舊版 `.xls` 時，網頁版顯示格式提示，並引導使用者使用 Python／Windows 版。

### 批次與輸出

1. 選平台後可拖放或選取多個檔案。畫面依該平台的規則檢查副檔名和檔頭，格式不符時指出原因。該平台有密碼設定且至少有一個檔案通過檢查時，顯示「開始處理」。開始後固定該批的平台與密碼本設定。
2. Worker 以單檔為單位處理，回報待處理、處理中、成功與失敗。單一失敗後繼續處理其他檔案。取消時停止後續處理，已成功的報表可下載。
3. 一般輸出採用 `{shop_name}_{shop_id}_{shop_account}_{NN}_{YYYYMMDD}_{HHMM}_{識別碼}.{ext}`。MOMO 在流水號前加上分類碼，東森使用 `{shop_name}_訂單明細_{NN}_{YYYYMMDD}_{HHMM}_{識別碼}.{ext}`。以底線取代無法用於檔名的字元。同批的同名項目依流水號編號，並共用批次開始時的本機日期、時分及 7 碼十六進位識別碼。
4. Web Worker 以本機 SheetJS CE 模組將直接選取且沒有開啟密碼的 `.xls` 轉成 `.xlsx`。直接選取的 `.xlsx` 保留格式。ZIP 解壓後，成功的 `.xls`／`.xlsx` 報表各自保留原格式。
5. Worker 以 `ArrayBuffer` 傳回成功的報表。主頁面以 `Blob` 和物件 URL 建立個別下載連結，並從同一份連結清單執行「下載全部報表」。失敗項目在來源檔案下列出原因。移除檔案、清除清單或開始新批次時，撤銷對應的物件 URL。

## 開發企劃

| 階段 | 工作 | 完成條件 |
| --- | --- | --- |
| 1. 確認解密格式 | 以蝦皮測試報表及東森測試 ZIP 驗證本機 JavaScript 的 Excel 與 ZIP 解密流程 | 蝦皮輸出可在 Excel 開啟。東森能正確解開並保留內層 Excel 的檔案內容。按樣本記錄已支援的 Excel 加密格式和 ZIP 加密方式 |
| 2. 完成批次共用核心 | 實作七個平台設定、檔名規則、錯誤回傳、Worker 及 Excel 輸出 | 驗證正確密碼、單檔失敗後續跑、店家歸屬及同名避免覆蓋 |
| 3. 完成 PWA 操作 | 加入平台切換欄、獨立密碼本設定、IndexedDB、拖放、進度及下載 | 可切換各平台的檔案規則及路線。手動新增或匯入 JSON／CSV／XLSX 後，重開仍能讀取設定 |
| 4. 發布與驗收 | 以待發布的網頁版本測試安裝、離線、快取更新及批次流程 | macOS 與 Windows 上的 Chrome、Edge 共四組皆通過後，再發布到 GitHub Pages |

## 驗收規格

- 完整執行 [跨平台發布矩陣](#跨平台限制與發布門檻)，在各組合確認能從頁首或瀏覽器選單安裝 PWA，並記錄實測結果。
- 在桌面確認左側清單呈現七個平台。縮窄視窗後確認上方下拉選單仍選中同一平台，並驗證拖放提示、待處理清單及執行路線。
- 確認選檔後上傳區縮成一列，狀態欄依序顯示等待處理、進度與可下載份數。取消處理後，已成功的報表仍可下載。確認頁尾獨立於狀態欄，站內操作說明可離線開啟。
- 密碼本設定可手動維護或匯入 JSON／CSV／XLSX。確認 CSV 與 XLSX 的兩種語言範本都能下載、填寫及重新匯入，失敗時保留原設定。
- 確認店家搜尋與平台篩選可同時使用，序號依篩選後的顯示順序更新，並在清單下方編輯時維持捲動位置。
- 蝦皮加密 `.xlsx` 經處理後可直接在 Excel 開啟，工作表、公式及格式可用。
- 東森 ZIP 只含舊版 `.xls` 或混有 `.xlsx` 時，都能取出無密碼的報表。輸出檔名包含正確店家資訊，內容與解壓出的原件一致，副檔名也保留原格式。
- MOMO、PChome、Yahoo、ＭＯ店＋和 Coupang 各驗證 Excel、ZIP 及店家命名，MOMO 另外確認分類碼。
- 確認直接選取的 `.xls` 可轉成有效的 `.xlsx`，並可從清單單獨或批次下載所有成功的報表。
- 密碼錯誤、檔案損壞、拖錯平台與店家資訊不明都有獨立提示。同一批其他檔案繼續處理，下載結果只包含成功項目。
- 匯入後重新開啟仍能處理報表。離線狀態下，已完成快取的 PWA 能開啟、解密和下載。
- 在瀏覽器開發工具核對，匯入與批次操作期間的報表、密碼及結果皆留在本機。以代表性批次記錄時間及記憶體使用情形，據此確認可支援的批次大小。
