# Excel 密碼移除工具｜Chrome／Edge 擴充功能企劃書

## 程式目的

讓經常在 Chrome 或 Edge 下載電商報表的操作人員，能從瀏覽器工具列直接開啟批次工具，處理蝦皮加密 Excel 及東森加密 ZIP。此版定位為可獨立安裝、可離線執行的擴充功能，適用 macOS 和 Windows。密碼本、報表和輸出結果都在瀏覽器內處理。

## 架構

```mermaid
flowchart LR
    Toolbar["瀏覽器工具列圖示"] --> Background["MV3 背景 Service Worker"]
    Background -->|"開啟擴充功能頁籤"| App["批次處理頁面"]
    App <-->|"匯入與載入密碼本參數"| DB["擴充功能的 IndexedDB"]
    App <-->|"批次任務／進度／結果"| Worker["報表 Web Worker"]
    Worker --> Core["安裝包內的共用處理核心"]
    App --> Download["本機下載 ZIP"]
```

| 規劃路徑 | 職責 |
| --- | --- |
| `browser-extension/manifest.json` | Manifest V3、版本、圖示、工具列入口和背景服務登記 |
| `browser-extension/background.js` | 在使用者點擊圖示時，開啟擴充功能自己的完整頁籤 |
| `browser-extension/app/` | 密碼本匯入、平台切換、拖放、批次進度和下載 |
| `browser-extension/assets/icons/` | 共用 Logo 的封裝素材，包含頁面 SVG 及工具列和擴充功能所用的 PNG |
| `browser-extension/dist/` | 可載入測試的擴充功能成品。內含本機 Worker、共用核心和依賴 |
| `browser-extension/Releases/` | 可分享或提交商店的 ZIP 安裝包 |

共用核心以 [PWA 企劃書](../docs/ARCHITECTURE.md#架構) 的 `docs/src/core/` 為來源。發布時，將該核心、Worker、解密函式庫、WebAssembly 及圖示一起打包。擴充功能的頁籤維持批次狀態，背景 Service Worker 專責工具列事件。如此可在關閉工具列選單後繼續處理，直到使用者關閉工作頁籤。[Manifest V3 遠端程式碼規則](https://developer.chrome.com/docs/extensions/develop/migrate/remote-hosted-code) · [擴充功能 Service Worker](https://developer.chrome.com/docs/extensions/develop/concepts/service-workers/basics)

### Manifest 與本機資料

- 設定 `manifest_version: 3`，以 `chrome.action.onClicked` 搭配 `chrome.tabs.create` 開啟擴充功能自己的頁面。第一版僅提供手動選檔及 Blob 下載，保留空白的 `permissions` 與 `host_permissions`。[Chrome Tabs API](https://developer.chrome.com/docs/extensions/reference/api/tabs#permissions)
- 將 `assets/icons/` 複製到安裝包內的相同位置。Manifest 的 `icons` 與 `action.default_icon` 使用其中的 PNG，操作頁實際顯示 `logo.svg`。[共用品牌素材](../assets/README.md) · [Chrome 擴充功能圖示規格](https://developer.chrome.com/docs/extensions/reference/manifest/icons)
- JavaScript 與 WebAssembly 由安裝包本身載入。若選用 WebAssembly 解密後端，將 Manifest V3 的擴充功能頁面 CSP 設為允許本機程式碼及 `wasm-unsafe-eval`。[擴充功能頁面 CSP](https://developer.chrome.com/docs/extensions/reference/manifest/content-security-policy)
- 首次選取 `mapping/shops_master.json` 後，驗證並將**實際密碼本參數**存入擴充功能頁面的 IndexedDB。下次開啟同一個擴充功能即可載入。Chrome、Edge 和 PWA 的儲存空間各自獨立，使用者在需要使用的版本中各匯入一次。[擴充功能儲存範圍](https://developer.chrome.com/docs/extensions/develop/concepts/storage-and-cookies)
- 使用者可更新或清除密碼本。新檔驗證通過後才取代既有設定。安裝包只包含程式與圖示，報表與解密結果保留在當次工作頁籤。

## 功能規格

### 操作流程

1. 點擊工具列圖示，開啟完整處理頁籤。首次使用時匯入密碼本。
2. 選擇「蝦皮」或「東森」分頁，拖入或選取多個檔案。
3. 確認檔案格式與所選平台相符後開始。顯示每檔名稱、狀態和失敗原因。
4. 下載無密碼的 `解密結果.zip`。結果包只收錄成功的 `.xlsx`。

### 平台路線

操作頁籤頂部與 PWA 採用相同的橫向平台切換欄。「蝦皮」和「東森」是可辨識的文字分頁，選中項目有醒目底色。右側「進階工具」可匯入、更換或清除密碼本。

- 選蝦皮時顯示「移除 Excel 開啟密碼」，只接受符合蝦皮規格的 `.xlsx`。選東森時顯示「解壓報表 ZIP」，接受 `.zip` 並執行東森解壓與改名規則。
- 切換分頁時顯示該平台的待處理清單和拖放提示。批次執行期間鎖定平台，完成或取消後可切換。

| 平台 | 選檔限制 | 執行及命名 |
| --- | --- | --- |
| 蝦皮 | 含 `Order.all` 的 `.xlsx` | 使用蝦皮密碼本移除 Excel 開啟密碼，以有效密碼對應的店家資料命名 |
| 東森 | 帶密碼的 `.zip` | 使用東森密碼本解開 ZIP，保留其中無密碼的 `.xlsx`，以 ZIP 成功解壓時辨識的店家資料命名 |

平台辨識、已無密碼的蝦皮檔、異常檔案回報及同名流水號沿用 [共用處理規格](../docs/ARCHITECTURE.md#功能規格)。首版處理上述兩條路線，其他平台、RAR 及舊 `.xls` 排入後續評估。

### 批次、下載及離線

- 每批使用開始當下的密碼本與平台設定。Worker 逐檔處理，單檔失敗後繼續其他檔案。
- 工作頁籤提供取消與清除。取消時保留當批已成功的項目供下載。關閉工作頁籤即結束當批，重新開啟後可載入既有密碼本。
- 成功結果的檔名使用 `{shop_name}_{shop_id}_{shop_account}_{YYYYMMDD_HHMMSS}_{NN}.xlsx`，由共用模組統一處理。
- 程式與解密相關資源均由安裝包提供。首次安裝後，可在離線狀態開啟擴充功能頁面、匯入設定、解密和下載。

## 開發企劃

| 階段 | 工作 | 完成條件 |
| --- | --- | --- |
| 1. 接入共用核心 | 確認蝦皮及東森用例，將核心及解密依賴打包為可離線載入的模組 | 輸入同一批測試檔，擴充功能與 PWA 產出的 Excel 內容及店家歸屬一致 |
| 2. 建立 Manifest 與操作頁 | 接上工具列事件、完整頁籤、橫向平台切換欄和 Worker | 在 Chrome／Edge 從工具列開啟工作頁後，可以切換蝦皮與東森的檔案規則及處理路線 |
| 3. 完成資料儲存及下載 | 提供本機密碼本參數匯入、替換、清除，加入批次結果和 Blob 下載 | 重開擴充功能仍可用已匯入密碼本，下載 ZIP 可正常解開 |
| 4. 封裝與發布 | 將成品放入 `dist/`，整理 Windows／macOS 測試結果，建立以 `manifest.json` 為根層的 ZIP 安裝包 | 安裝包在兩種瀏覽器均通過離線驗收，備妥供 Chrome Web Store 和 Microsoft Edge Add-ons 發布的產物 |

本機驗收以開發人員模式載入 `dist/`，並選擇直接包含 `manifest.json` 的資料夾。[Chrome 本機載入](https://developer.chrome.com/docs/extensions/get-started/tutorial/hello-world#load-unpacked) · [Edge 本機載入](https://learn.microsoft.com/en-us/microsoft-edge/extensions-chromium/getting-started/extension-sideloading)

## 驗收規格

- 從工具列開啟工作頁籤後，確認頁首可切換蝦皮與東森，對應的標題、拖放提示及執行路線正確。透過右側「進階工具」可管理密碼本。
- 在 macOS 和 Windows 的 Chrome／Edge 各測一次安裝、工具列入口、密碼本匯入及完整批次。
- 匯入後重啟瀏覽器仍能使用原設定。重新匯入無效檔案時顯示原因，舊設定仍可用。
- 使用一批有效與無效報表混合的測試檔，確認檔名、店家歸屬、成功／失敗數量及 ZIP 內容符合共用規格。
- 中途切換到另一個頁籤後，工作頁籤保留進度。取消批次後，可下載已成功的檔案。
- 關閉網路後，仍可從工具列開啟擴充功能並完成蝦皮與東森批次。檢查擴充功能包與操作期間的網路紀錄，確認執行程式來自安裝包，報表和密碼留在本機。
