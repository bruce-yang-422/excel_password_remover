# 靜態網頁／GitHub Pages／PWA 版

本目錄包含「Excel 密碼移除工具」的靜態網頁與可離線執行的 PWA。GitHub Pages 從 `main` 分支的 `/docs` 發布。[開啟網頁版](https://excel-unlock.stack-base.com/)

## 操作流程

1. 桌面從左側清單選擇平台，窄畫面則使用上方下拉選單。平台名稱旁的數字是已設定的密碼組數。
2. 若看到「設定報表密碼」，先新增店家或匯入密碼本，再按「返回處理報表」。
3. 按「選擇報表檔案」或把多個檔案拖到選檔區。右側工作區會顯示所選平台的格式規則和檔案清單。如果檔案不符合規則，原因會出現在對應的檔名下方。
4. 按「開始處理」，在工作區下方的狀態欄查看進度。需要中止時可按「取消剩餘檔案」，已處理成功的報表仍可下載。
5. 從結果清單逐份下載。有多份結果時，可按「下載全部報表」。

頁尾獨立顯示作者、網站最後更新日期、「操作說明」和 GitHub 圖示。點「操作說明」可在同一頁查看步驟。

## 目錄結構

| 路徑 | 職責 |
| --- | --- |
| `docs/index.html`、`docs/src/ui/` | 平台側欄與下拉選單、密碼本設定、拖放選檔、狀態欄、下載與站內說明 |
| `docs/src/settings/` | 密碼本資料驗證、JSON／CSV／XLSX 匯入與 IndexedDB 本機讀寫 |
| `docs/templates/` | 可下載的英文與繁中 CSV／XLSX 範本 |
| `docs/src/core/` | 平台規則、Excel 處理與轉檔、ZIP 讀寫、店家比對與輸出命名 |
| `docs/src/report-worker.js` | 批次報表 Web Worker，逐檔處理、支援取消並傳回可下載的報表 |
| `docs/src/vendor/sheetjs/` | 自帶的 SheetJS CE 模組，用於離線轉換直接選取的舊版 `.xls` |
| `docs/manifest.webmanifest`、`docs/sw.js`、`docs/assets/` | PWA 安裝設定、圖示資源與版本化離線快取 |

## 密碼本設定

可從工作區的「設定報表密碼」或頁首的「密碼本設定」開啟設定頁。新增店家時填寫平台、店家名稱、店家 ID、店家帳號和報表密碼。若已有密碼本，先按「匯入密碼本」，再按「選擇密碼本檔案」。

- **JSON** 可直接選取現有的 `mapping/shops_master.json`，使用 UTF-8 編碼。
- **CSV** 支援 UTF-8 或 Big5。檔案第一列為欄名。
- **XLSX** 支援無開啟密碼的活頁簿，讀取第一個工作表，第 1 列為欄名。有前導零的 ID、帳號或密碼請以文字格式輸入，XLSX 範本已設定文字格式。

CSV 和 XLSX 都接受下列英文與繁中欄名，可逐欄混用。

| 英文 | 繁中 |
| --- | --- |
| `platform` | 平台 |
| `shop_name` | 店家名稱 |
| `shop_id` | 店家 ID |
| `shop_account` | 店家帳號 |
| `password` | 報表密碼 |

可在密碼本設定頁下載空白範本。[繁中 XLSX](templates/password-book-zh-TW.xlsx) · [英文 XLSX](templates/password-book-en.xlsx) · [繁中 CSV](templates/password-book-zh-TW.csv) · [英文 CSV](templates/password-book-en.csv)

已儲存的店家依目前清單順序從 `01` 編號，可用平台篩選並搜尋店家名稱、ID 或帳號。點某筆的「編輯」會在原位置展開表單，也可以刪除個別店家。成功匯入會整份取代原設定，匯入失敗會保留原設定。密碼本存入該瀏覽器的 IndexedDB，重新開啟同一網站或 PWA 時會自動載入。

## 平台與檔案格式

七個平台各有自己的待處理清單。批次處理期間會鎖定平台，完成或取消後可再切換。

- **蝦皮（`Shopee`，檔名含 `Order.all` 的 `.xlsx`）**
  - ECMA-376 Agile Encryption（v4.4，AES-128/192/256 CBC/CFB，SHA-1/256/384/512）
  - ECMA-376 Standard Encryption（v2.2/3.2/4.2，AES-128/192/256 ECB，SHA-1）
  - 未加密 `.xlsx`（依檔名中的唯一店家帳號、店名或單一店家歸屬）
- **東森（`ETMall`，帶密碼的 `.zip`）**
  - PKWARE ZipCrypto（含一般 CRC 與 Data Descriptor 模式）
  - WinZip AES-128 / AES-192 / AES-256（AE-1 / AE-2）
  - 取出內層無密碼 `.xlsx`／`.xls`（支援多檔、子目錄、BIFF8 `.xls` 與 HTML／XML 表格 `.xls`）；若內層 Excel 亦設開啟密碼則列為失敗項目
- **MOMO、PChome、Yahoo、ＭＯ店＋、Coupang**
  - 各自使用所選平台的店家密碼設定。支援 `.xlsx`、無開啟密碼的 `.xls`，以及包含 Excel 的 ZIP。ZIP 可有密碼或無密碼。
  - MOMO 輸出檔名會在流水號前加入分類碼，例如 `A1102_2`、`C1105`。

RAR 與設有開啟密碼的舊版 `.xls` 可使用 Python／Windows 版。

## 結果清單與下載

結果列在對應的輸入檔名下方。每份報表可單獨下載，有兩份以上時可用「下載全部報表」。若瀏覽器詢問是否允許網站下載多個檔案，可在提示中允許。完成一批後，請先下載要保留的報表。切換平台、清空清單或加入下一批檔案時，會清除這一批的暫存結果。

| 輸入 | 可下載的輸出 |
| --- | --- |
| `.xlsx` | `.xlsx` |
| 無開啟密碼的 `.xls` | 轉成 `.xlsx`。舊格式的進階版面與物件可能無法保留 |
| `.zip` | 解壓後逐份下載成功的 `.xls`／`.xlsx` 報表，保留包內原格式 |

報表共用批次開始時的本機日期、時分及 7 碼十六進位雜湊識別碼。

- 一般報表 `{shop_name}_{shop_id}_{shop_account}_{NN}_{YYYYMMDD}_{HHMM}_{識別碼}.{ext}`
- 東森報表 `{shop_name}_訂單明細_{NN}_{YYYYMMDD}_{HHMM}_{識別碼}.{ext}`

MOMO 檔名會在 `{NN}` 之前加上分類碼。

## 本機預覽

於專案根目錄啟動任一靜態伺服器即可於 `http://localhost:8080/` 預覽（Service Worker 需於 `localhost` 或 `https://` 運作）：

```bash
python -m http.server 8080 --directory docs
```

如需測試 GitHub Pages 子路徑部署，可於專案根目錄執行 `python -m http.server 8080` 並開啟 `http://localhost:8080/docs/`。

## 安裝 PWA

在 Chrome 或 Edge 開啟網頁後，點頁首「安裝為應用程式」並依瀏覽器提示完成安裝。若頁首顯示「安裝方式」，點開即可查看瀏覽器選單的操作步驟。從已安裝的應用程式開啟時，頁首會隱藏安裝入口。[Chrome 安裝說明](https://support.google.com/chrome/answer/9658361?hl=zh-Hant) · [Edge 安裝說明](https://support.microsoft.com/zh-tw/edge/install-manage-or-uninstall-apps-in-microsoft-edge)

頁首顯示「離線可用」後，即可斷線開啟網頁並執行批次。新版就緒時，等目前批次完成再點「立即更新」，可在目前分頁套用新版。其他開啟中的分頁可各自選擇更新時機。
