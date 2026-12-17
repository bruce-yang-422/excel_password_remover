# Excel 密碼移除工具｜Chrome／Edge 擴充功能企劃書

## 程式目的

規劃讓經常在 Chrome 或 Edge 下載電商報表的操作人員，從瀏覽器工具列開啟批次工具，使用 PWA 共用核心處理七個電商平台的報表。擴充功能規劃為可獨立安裝、可離線執行的 macOS 和 Windows 版本。密碼本、報表和輸出結果都在瀏覽器內處理。

## 架構

```mermaid
flowchart LR
    Toolbar["瀏覽器工具列圖示"] --> Background["MV3 背景 Service Worker"]
    Background -->|"開啟擴充功能頁籤"| App["批次處理頁面"]
    App <-->|"手動設定、匯入及載入密碼本參數"| DB["擴充功能的 IndexedDB"]
    App <-->|"批次任務／進度／結果"| Worker["報表 Web Worker"]
    Worker --> Core["安裝包內的共用處理核心"]
    App --> Download["本機下載 ZIP"]
```

| 規劃路徑 | 職責 |
| --- | --- |
| `browser-extension/manifest.json` | Manifest V3、版本、圖示、工具列入口和背景服務登記 |
| `browser-extension/background.js` | 在使用者點擊圖示時，開啟擴充功能自己的完整頁籤 |
| `browser-extension/app/` | 獨立的密碼本設定、平台切換、拖放、批次進度和下載 |
| `browser-extension/assets/icons/` | 共用 Logo 的封裝素材，包含頁面 SVG 及工具列和擴充功能所用的 PNG |
| `browser-extension/dist/` | 可載入測試的擴充功能成品。內含本機 Worker、共用核心和依賴 |
| `browser-extension/Releases/` | 可分享或提交商店的 ZIP 安裝包 |

共用核心以 [PWA 企劃書](../docs/ARCHITECTURE.md#架構) 的 `docs/src/core/` 為來源。發布時，將該核心、Worker、解密函式庫、WebAssembly 及圖示一起打包。擴充功能的頁籤維持批次狀態，背景 Service Worker 專責工具列事件。如此可在關閉工具列選單後繼續處理，直到使用者關閉工作頁籤。[Manifest V3 遠端程式碼規則](https://developer.chrome.com/docs/extensions/develop/migrate/remote-hosted-code) · [擴充功能 Service Worker](https://developer.chrome.com/docs/extensions/develop/concepts/service-workers/basics)

### Manifest 與本機資料

- 設定 `manifest_version: 3`，以 `chrome.action.onClicked` 搭配 `chrome.tabs.create` 開啟擴充功能自己的頁面。第一版僅提供手動選檔及 Blob 下載，保留空白的 `permissions` 與 `host_permissions`。[Chrome Tabs API](https://developer.chrome.com/docs/extensions/reference/api/tabs#permissions)
- 將 `assets/icons/` 複製到安裝包內的相同位置。Manifest 的 `icons` 與 `action.default_icon` 使用其中的 PNG，操作頁實際顯示 `logo.svg`。[共用品牌素材](../assets/README.md) · [Chrome 擴充功能圖示規格](https://developer.chrome.com/docs/extensions/reference/manifest/icons)
- JavaScript 與 WebAssembly 由安裝包本身載入。若選用 WebAssembly 解密後端，將 Manifest V3 的擴充功能頁面 CSP 設為允許本機程式碼及 `wasm-unsafe-eval`。[擴充功能頁面 CSP](https://developer.chrome.com/docs/extensions/reference/manifest/content-security-policy)
- 驗證後將實際密碼本參數存入擴充功能頁面的 IndexedDB。下次開啟同一個擴充功能即可載入。Chrome、Edge 和 PWA 的儲存空間各自獨立，使用者在各版本分別設定或匯入。[擴充功能儲存範圍](https://developer.chrome.com/docs/extensions/develop/concepts/storage-and-cookies)
- 安裝包只包含程式與圖示，報表與解密結果保留在當次工作頁籤。

## 功能規格

### 操作流程

1. 點擊工具列圖示，開啟完整處理頁籤。首次使用時手動設定店家密碼或匯入密碼本。
2. 選擇對應的電商平台分頁，拖入或選取多個檔案。
3. 確認檔案格式與所選平台相符後開始。顯示每檔名稱、狀態和失敗原因。
4. 下載無密碼的 `解密結果.zip`。結果包收錄成功的 `.xls` 與 `.xlsx`，各自保留原副檔名。

### 密碼本設定

頁首「密碼本設定」開啟獨立操作頁，可手動新增、編輯、刪除店家密碼，或匯入 JSON／CSV／XLSX。CSV 與 XLSX 都接受英文和繁中欄名，並提供兩種語言的下載範本。店家密碼清單依顯示順序從 1 編號，並以色條、底色和平台名稱區分平台。編輯表單在選中的店家項目內展開，儲存或取消後於原位置收合。匯入驗證通過後才整份取代原設定，頁面也可清除密碼本。[共用匯入欄位與編碼](../docs/README.md#密碼本設定)

新增和編輯表單沿用 PWA 的欄位設定。在 Chrome 中使用圓點遮罩的文字欄位接收報表密碼，以減少 Google 密碼管理工具的登入提示。第三方密碼管理器透過各自的欄位標記辨識是否略過。

### 平台路線

操作頁面沿用 PWA 的七個平台選項。寬畫面採單列分頁，窄畫面採下拉選單。兩種介面都顯示平台名稱及密碼筆數，並維持相同的選取狀態和待處理清單。

- 選蝦皮時顯示「移除 Excel 開啟密碼」，只接受符合蝦皮規格的 `.xlsx`。選東森時顯示「解壓報表 ZIP」，接受 `.zip` 並執行東森解壓與改名規則。
- 切換分頁時顯示該平台的待處理清單和拖放提示。批次執行期間鎖定平台，完成或取消後可切換。

| 平台 | 選檔限制 | 執行及命名 |
| --- | --- | --- |
| 蝦皮 | 含 `Order.all` 的 `.xlsx` | 使用蝦皮密碼本移除 Excel 開啟密碼，以有效密碼對應的店家資料命名 |
| 東森 | 帶密碼的 `.zip` | 使用東森密碼本解開 ZIP，保留其中無密碼的舊版 `.xls` 或 `.xlsx`，以 ZIP 成功解壓時辨識的店家資料命名 |
| MOMO | `.xlsx`、無開啟密碼的 `.xls`、內含 Excel 的 `.zip` | 使用 `MOMO` 平台設定處理，輸出檔名保留分類碼 |
| PChome、Yahoo、ＭＯ店＋、Coupang | `.xlsx`、無開啟密碼的 `.xls`、內含 Excel 的 `.zip` | 使用各平台密碼設定及店家資料命名，其中ＭＯ店＋使用 `mo_store_plus` 索引 |

七個平台均列入擴充功能實作與驗收規格，沿用 PWA 的平台辨識、異常檔案回報及同名流水號。RAR 與設有開啟密碼的舊版 `.xls` 可使用 Python／Windows 版處理。[共用處理規格](../docs/ARCHITECTURE.md#功能規格)

### 批次、下載及離線

- 每批使用開始當下的密碼本與平台設定。Worker 逐檔處理，單檔失敗後繼續其他檔案。
- 工作頁籤提供取消與清除。取消時保留當批已成功的項目供下載。關閉工作頁籤即結束當批，重新開啟後可載入既有密碼本。
- 成功結果的檔名沿用 PWA 的各平台命名規則，保留原報表的 `xls` 或 `xlsx` 副檔名。[批次與輸出](../docs/ARCHITECTURE.md#批次與輸出)
- 程式與解密相關資源均由安裝包提供。首次安裝後，可在離線狀態開啟擴充功能頁面、匯入設定、解密和下載。

## 開發企劃

| 階段 | 工作 | 完成條件 |
| --- | --- | --- |
| 1. 接入共用核心 | 確認七個平台的用例，將核心及解密依賴打包為可離線載入的模組 | 輸入同一批測試檔，擴充功能與 PWA 產出的 Excel 內容、命名及店家歸屬一致 |
| 2. 建立 Manifest 與操作頁 | 接上工具列事件、完整頁籤、桌面單列分頁、窄畫面下拉選單和 Worker | 在 Chrome／Edge 從工具列開啟工作頁後，可以切換七個平台的檔案規則及處理路線 |
| 3. 完成資料儲存及下載 | 提供手動維護、JSON／CSV／XLSX 匯入與清除，加入批次結果、英文及繁中範本下載 | 重開擴充功能仍可用已儲存的密碼本，下載 ZIP 可正常解開 |
| 4. 封裝與發布 | 將成品放入 `dist/`，整理 Windows／macOS 測試結果，建立以 `manifest.json` 為根層的 ZIP 安裝包 | 安裝包在兩種瀏覽器均通過離線驗收，備妥供 Chrome Web Store 和 Microsoft Edge Add-ons 發布的產物 |

本機驗收以開發人員模式載入 `dist/`，並選擇直接包含 `manifest.json` 的資料夾。[Chrome 本機載入](https://developer.chrome.com/docs/extensions/get-started/tutorial/hello-world#load-unpacked) · [Edge 本機載入](https://learn.microsoft.com/en-us/microsoft-edge/extensions-chromium/getting-started/extension-sideloading)

## 驗收規格

- 從工具列開啟工作頁籤後，確認桌面單列分頁與窄畫面選單都提供七個平台，並驗證對應的拖放提示及執行路線。
- 透過頁首「密碼本設定」手動維護店家密碼，驗證 JSON／CSV／XLSX 匯入、英文與繁中範本下載、清單序號及平台配色。
- 在 macOS 和 Windows 的 Chrome／Edge 各測一次安裝、工具列入口、密碼本匯入及完整批次。
- 匯入後重啟瀏覽器仍能使用原設定。重新匯入無效檔案時顯示原因，舊設定仍可用。
- 使用一批有效與無效報表混合的測試檔，確認檔名、店家歸屬、成功／失敗數量及 ZIP 內容符合共用規格。
- 東森加密 ZIP 只含舊版 `.xls` 時，可依店家命名並下載原始 `.xls` 內容。
- 中途切換到另一個頁籤後，工作頁籤保留進度。取消批次後，可下載已成功的檔案。
- 關閉網路後，仍可從工具列開啟擴充功能並完成七個平台的測試批次。檢查擴充功能包與操作期間的網路紀錄，確認執行程式來自安裝包，報表和密碼留在本機。
