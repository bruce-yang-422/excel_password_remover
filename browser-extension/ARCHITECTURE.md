# Excel 密碼移除工具｜Chrome／Edge 擴充功能開發規格

## 程式目的

讓 macOS 和 Windows 的操作人員從 Chrome 或 Edge 工具列開啟批次工具，離線處理七個電商平台的報表。密碼本、報表和輸出結果都在瀏覽器內處理。

目前目錄包含開發規格與圖示。Manifest V3、工具列入口、工作頁及安裝包依本文件實作，並以 [PWA 的現有功能](../docs/ARCHITECTURE.md#功能規格) 為基準。

## 跨平台限制與發布門檻

**macOS 與 Windows 均須可安裝並完成全部操作。** 同一份擴充功能包須在下列四種組合，以正式穩定版瀏覽器完成安裝與功能驗收。

| 作業系統 | Chrome | Microsoft Edge |
| --- | --- | --- |
| macOS | 必須通過 | 必須通過 |
| Windows | 必須通過 | 必須通過 |

每組須在對應作業系統上實測本機載入、工具列開啟、離線重開及完整報表流程。功能驗收包含密碼本手動維護、JSON／CSV／XLSX 匯入、範本下載、七平台批次、取消與 ZIP 下載。使用含繁中檔名及舊版 `.xls` 的樣本確認輸出可開啟，並記錄作業系統、瀏覽器與安裝包版本。四組皆通過才可標示跨平台支援及交付發布。

執行環境限定為瀏覽器和安裝包內的資源。各平台共用同一套程式及處理規則，檔案以標準選檔、拖放和 Blob 下載處理。瀏覽器流程禁止依賴 Python、PowerShell、Windows EXE、Excel／Office COM、原生訊息主機、固定磁碟路徑及遠端程式碼。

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

| 開發及封裝路徑 | 職責 |
| --- | --- |
| `browser-extension/manifest.json` | Manifest V3、版本、圖示、工具列入口和背景服務登記 |
| `browser-extension/background.js` | 在使用者點擊圖示時，開啟擴充功能自己的完整頁籤 |
| `browser-extension/build.mjs` | 封裝入口，從儲存庫取得既有網頁工作區與共用資源，產生 `dist/` 和分享 ZIP |
| `browser-extension/assets/icons/` | 共用 Logo 的封裝素材，包含頁面 SVG 及工具列和擴充功能所用的 PNG |
| `browser-extension/dist/` | 開發模式載入目錄，根層包含 `manifest.json`、`background.js` 及 `assets/icons/` |
| `browser-extension/dist/app/` | 封裝後的工作頁，包含 `index.html`、`src/`、`templates/` 及 `assets/logo.svg` |
| `browser-extension/Releases/` | 分享用 ZIP，例如 `Excel_Password_Remover_Browser_Extension_v3.0.1.zip`，根層為 `manifest.json` |

### 共用來源與執行邊界

- 從 `docs/index.html` 和 `docs/src/ui/` 封裝操作頁，直接使用 `docs/src/settings/`、`docs/src/core/`、`docs/src/report-worker.js` 和 `docs/templates/`。保留 `app/` 內的模組及資源相對路徑。解密、解壓與打包使用共用的本機 JavaScript。[網頁版程式分工](../docs/ARCHITECTURE.md#架構)
- 擴充功能入口開啟 `app/index.html`，工作頁在執行環境初始化時略過 PWA 安裝、網站 Service Worker 註冊及網站更新提示。離線狀態由安裝包是否包含必要資源決定。操作頁、模組、圖示與四份空白範本均隨包提供。
- 工作頁保留 `docs/index.html` 頁首下方的使用聲明及頁尾的開源聲明，說明本工具與任何電商平台無關、不需登入平台帳號、資料只在本機處理。兩處的 GitHub 原始碼連結以 `target="_blank"` 開啟新分頁，不需額外權限，也不影響離線處理。
- 背景 Service Worker 專責工具列事件。使用者點擊後開啟獨立工作頁，工作頁建立自己的模組型 Web Worker。工作頁以 `START_BATCH` 傳入批次 ID、平台、當批檔案及該平台的密碼設定，Worker 用 `FILE_START`、`FILE_RESULT`、`FILE_CANCELLED` 與 `BATCH_COMPLETE` 回報。取消時傳 `CANCEL_BATCH`，從下一檔停止處理。
- 工作頁保留待處理清單、進度及 ZIP。背景服務休眠或切換到其他瀏覽器分頁時，批次仍由工作頁繼續處理。[Manifest V3 遠端程式碼規則](https://developer.chrome.com/docs/extensions/develop/migrate/remote-hosted-code) · [擴充功能 Service Worker](https://developer.chrome.com/docs/extensions/develop/concepts/service-workers/basics)

### Manifest 與本機資料

- Manifest 使用 `manifest_version: 3`、`version: "3.0.1"`、`version_name: "v3.0.1"`，並在 `background.service_worker` 登記 `background.js`。工具列 `action` 使用 `chrome.action.onClicked`，以 `chrome.tabs.create({ url: chrome.runtime.getURL('app/index.html') })` 開啟工作頁。第一版使用手動選檔及 Blob 下載，`permissions` 與 `host_permissions` 皆為空。 [Chrome Action API](https://developer.chrome.com/docs/extensions/reference/api/action) · [Chrome Tabs API](https://developer.chrome.com/docs/extensions/reference/api/tabs#permissions)
- Manifest 的 `name` 使用「Excel 密碼移除工具」。`description` 說明「在瀏覽器內移除你自己 Excel 報表的開啟密碼，資料不會上傳」，不列出任何電商平台的品牌名稱，避免被誤認為假冒平台或釣魚工具。`homepage_url` 指向 GitHub 原始碼儲存庫。平台名稱只出現在工作頁的平台選單。[Chrome 線上應用程式商店計畫政策](https://developer.chrome.com/docs/webstore/program-policies/policies)
- Manifest 的 `icons` 與 `action.default_icon` 使用 `assets/icons/` 的 16、32、48、128 像素 PNG。將共用 SVG 封裝到 `app/assets/logo.svg` 供工作頁顯示。[共用品牌素材](../assets/README.md) · [Chrome 擴充功能圖示規格](https://developer.chrome.com/docs/extensions/reference/manifest/icons)
- 頁面、Worker 和 JavaScript 模組從安裝包載入，沿用 Manifest V3 預設的擴充功能頁面 CSP。[擴充功能頁面 CSP](https://developer.chrome.com/docs/extensions/reference/manifest/content-security-policy)
- 驗證後將實際密碼本參數存入擴充功能頁面的 IndexedDB。下次開啟同一個擴充功能即可載入。Chrome、Edge 和 PWA 的儲存空間各自獨立，使用者在各版本分別設定或匯入。[擴充功能儲存範圍](https://developer.chrome.com/docs/extensions/develop/concepts/storage-and-cookies)
- 安裝包包含程式、圖示與空白範本。密碼本保存在擴充功能的 IndexedDB，報表與解密結果保留在當次工作頁籤。

## 功能規格

### 操作流程

1. 點擊工具列圖示，開啟完整處理頁籤。首次使用時手動設定店家密碼或匯入密碼本。
2. 選擇對應的電商平台分頁，拖入或選取多個檔案。
3. 確認檔案格式與所選平台相符後開始。顯示每檔名稱、狀態和失敗原因。
4. 下載無密碼的 `解密結果.zip`。結果包收錄成功的 `.xls` 與 `.xlsx`，各自保留原副檔名。

### 密碼本設定

頁首「密碼本設定」開啟獨立操作頁，「新增店家」和「匯入檔案」各自展開表單。JSON 沿用 `shops_master.json` 的 `platform_index` 結構。CSV 接受 UTF-8 或 Big5，XLSX 讀取未加密活頁簿的第一張工作表。兩種表格格式都接受英文或繁中欄名，並提供四份空白範本。匯入驗證成功後整份取代原設定，頁面也可清除密碼本。[共用匯入欄位與編碼](../docs/README.md#密碼本設定)

店家清單可依平台篩選，也可搜尋店家名稱、ID 或帳號。依篩選後的顯示順序從 `01` 編號，並顯示符合筆數。以色條、底色與平台名稱區分平台。使用者可編輯或刪除個別店家，編輯在該筆展開，儲存或取消後收合。

新增和編輯表單沿用 PWA 的欄位設定。在 Chrome 中使用圓點遮罩的文字欄位接收報表密碼，以減少 Google 密碼管理工具的登入提示。第三方密碼管理器透過各自的欄位標記辨識是否略過。

### 平台路線

操作頁面沿用 PWA 的七個平台選項。寬畫面採單列分頁，窄畫面採下拉選單。兩種介面都顯示平台名稱及密碼筆數，並維持相同的選取狀態和待處理清單。

- 選蝦皮時顯示含 `Order.all` 的 `.xlsx` 選檔規則。選東森時顯示加密 ZIP 的選檔規則，解壓後以店家資料改名。
- 切換分頁時顯示該平台的待處理清單和拖放提示。批次執行期間鎖定平台，完成或取消後可切換。

| 平台 | 選檔限制 | 執行及命名 |
| --- | --- | --- |
| 蝦皮 | 含 `Order.all` 的 `.xlsx` | 使用蝦皮密碼本移除 Excel 開啟密碼，以有效密碼對應的店家資料命名 |
| 東森 | 帶密碼的 `.zip` | 使用東森密碼本解開 ZIP，保留其中無密碼的舊版 `.xls` 或 `.xlsx`，以 ZIP 成功解壓時辨識的店家資料命名 |
| MOMO | `.xlsx`、無開啟密碼的 `.xls`、內含 Excel 的 `.zip` | 使用 `MOMO` 平台設定處理，輸出檔名保留分類碼 |
| PChome、Yahoo、ＭＯ店＋、Coupang | `.xlsx`、無開啟密碼的 `.xls`、內含 Excel 的 `.zip` | 使用各平台密碼設定及店家資料命名，其中ＭＯ店＋使用 `mo_store_plus` 索引 |

七個平台沿用 PWA 的平台辨識、異常檔案回報及同名流水號。RAR 與設有開啟密碼的舊版 `.xls` 超出共用瀏覽器版支援範圍，擴充功能須在兩種作業系統上顯示相同的格式提示。[共用處理規格](../docs/ARCHITECTURE.md#功能規格)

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
| 4. 封裝與發布 | 產生 `dist/` 及 `Releases/`，確認 ZIP 根層包含 `manifest.json` | macOS 與 Windows 各自在 Chrome、Edge 通過本機載入與離線流程，再交付發布包 |

建置入口完成後，開發者從儲存庫根目錄執行 `node browser-extension/build.mjs`。本機驗收至 `chrome://extensions` 或 `edge://extensions` 開啟開發人員模式，載入 `browser-extension/dist/`。[Chrome 本機載入](https://developer.chrome.com/docs/extensions/get-started/tutorial/hello-world#load-unpacked) · [Edge 本機載入](https://learn.microsoft.com/en-us/microsoft-edge/extensions/getting-started/extension-sideloading)

## 驗收規格

- 從工具列開啟工作頁籤後，確認桌面單列分頁與窄畫面選單都提供七個平台，並驗證對應的拖放提示及執行路線。
- 透過頁首「密碼本設定」手動維護店家密碼，驗證 JSON／CSV／XLSX 匯入、英文與繁中範本下載、搜尋、平台篩選、清單序號及平台配色。
- 工作頁顯示頁首使用聲明與頁尾開源聲明，原始碼連結可開啟。Manifest 的 `description` 不含電商平台品牌名稱，`homepage_url` 指向 GitHub 儲存庫。
- 完整執行 [跨平台發布矩陣](#跨平台限制與發布門檻)，記錄四組結果與使用的樣本。
- 匯入後重啟瀏覽器仍能使用原設定。重新匯入無效檔案時顯示原因，舊設定仍可用。
- 使用一批有效與無效報表混合的測試檔，確認檔名、店家歸屬、成功／失敗數量及 ZIP 內容符合共用規格。
- 東森加密 ZIP 只含舊版 `.xls` 時，可依店家命名並下載原始 `.xls` 內容。
- 中途切換到另一個頁籤後，工作頁籤保留進度。取消批次後，可下載已成功的檔案。
- 關閉網路後，仍可從工具列開啟擴充功能並完成七個平台的測試批次。檢查擴充功能包與操作期間的網路紀錄，確認執行程式來自安裝包，報表和密碼留在本機。
