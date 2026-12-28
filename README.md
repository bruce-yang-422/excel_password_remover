<p align="center">
  <img src="assets/Excel_Password_Remover_logo.svg" alt="Excel 密碼移除工具標誌" width="120">
</p>

<h1 align="center">Excel 密碼移除工具</h1>

<p align="center">
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-blue.svg" alt="License: MIT"></a>
  <img src="https://img.shields.io/badge/version-v3.0.1-orange.svg" alt="Version v3.0.1">
  <img src="https://img.shields.io/badge/python-3.9%2B-green.svg" alt="Python 3.9+">
  <img src="https://img.shields.io/badge/PWA-offline%20ready-107C41.svg" alt="PWA">
  <a href="https://excel-unlock.stack-base.com/"><img src="https://img.shields.io/badge/web-excel--unlock.stack--base.com-107C41.svg" alt="網頁版"></a>
</p>

<p align="center">
  <strong>繁體中文</strong> ｜ <a href="README-en.md">English</a>
</p>

批次移除**你自己的** Excel 報表開啟密碼。電商賣家從後台下載的訂單、對帳報表通常會加上密碼，本工具依照你事先整理的密碼本逐一嘗試，一次解開整批報表，再依店家資料自動命名並輸出。

**網頁版：<https://excel-unlock.stack-base.com/>**

## 這個工具會做什麼、不會做什麼

- **只用你提供的密碼**：依密碼本逐一嘗試，不會暴力破解或猜測未知密碼。
- **完全在本機處理**：網頁版在瀏覽器內解密，沒有後端伺服器，報表與密碼不會上傳；密碼本只存在該裝置瀏覽器的 IndexedDB。
- **不需要登入**：不會要求輸入任何電商平台或 Google 帳號。
- **與任何電商平台無關**：這是開源的個人專案，未獲任何平台授權或背書。

請只處理你有權存取的檔案。

## 版本

| 版本 | 適合對象 | 說明 |
| --- | --- | --- |
| [網頁／PWA 版](docs/README.md) | 大多數使用者 | 開網頁即可使用。首次完成快取後可離線處理。目標瀏覽器為 macOS 與 Windows 上的 Chrome 和 Edge |
| [Python／Windows 版](python/README.md) | 需要處理 RAR 或加密 `.xls` | 原始碼、Windows 執行檔與分享壓縮包，另附 [操作說明](python/操作說明.md) |
| [Chrome／Edge 擴充功能版](browser-extension/README.md) | 開發中 | 目前只有 [開發規格](browser-extension/ARCHITECTURE.md) 與圖示素材 |

## 支援的平台

下表列出網頁版接受的報表。平台對應 JSON 密碼本的 `platform_index` 鍵值，比對時忽略大小寫。

| 平台 | 密碼本鍵值 | 輸入格式與規則 |
| --- | --- | --- |
| 蝦皮 | `Shopee` | 檔名含 `Order.all` 的 `.xlsx` |
| 東森 | `ETMall` | 帶密碼的 `.zip`，取出內層無密碼的 `.xls`／`.xlsx` |
| MOMO | `MOMO` | `.xlsx`、無開啟密碼的 `.xls` 或內含 Excel 的 `.zip`。輸出檔名保留分類碼，如 `A1102_2`、`C1105` |
| PChome | `PChome` | `.xlsx`、無開啟密碼的 `.xls` 或內含 Excel 的 `.zip` |
| Yahoo | `Yahoo` | `.xlsx`、無開啟密碼的 `.xls` 或內含 Excel 的 `.zip` |
| ＭＯ店＋ | `mo_store_plus` | `.xlsx`、無開啟密碼的 `.xls` 或內含 Excel 的 `.zip` |
| Coupang | `coupang` | `.xlsx`、無開啟密碼的 `.xls` 或內含 Excel 的 `.zip` |

## 支援的加密格式

| 檔案 | 加密方式 | 網頁版 | Python 版 |
| --- | --- | :---: | :---: |
| `.xlsx` | ECMA-376 Agile／Standard Encryption（AES） | ✅ | ✅ |
| `.xls` | 舊版 RC4／XOR 加密 | 僅限無密碼檔案 | ✅ |
| `.zip` | PKWARE ZipCrypto | ✅ | ✅ |
| `.zip` | WinZip AES-128／192／256 | ✅ | — |
| `.rar` | RAR 加密壓縮檔 | — | ✅ |

不支援 `.xlsb`、`.ods` 與雲端試算表連結。

## 運作流程

```mermaid
flowchart LR
    Book["密碼本<br/>platform_index"] --> Try
    Input["報表<br/>.xlsx / .xls / .zip / .rar"] --> Select["依平台分流"]
    Select --> Try["以該平台密碼逐一嘗試"]
    Try -->|"解開"| Shop["以成功的密碼<br/>對應店家"]
    Try -->|"無密碼"| Match["依檔名比對店家帳號、店名<br/>或平台唯一店家"]
    Try -->|"全部失敗"| Fail["列為失敗並記錄原因"]
    Shop --> Name["依店家資料命名"]
    Match --> Name
    Name --> Out["網頁版：報表清單與下載<br/>Python 版：output/ 資料夾"]
```

- 每個檔案獨立處理，單檔失敗不影響其他檔案。
- 原始檔案不會被修改或刪除。
- 同名結果以流水號 `NN` 區隔，不會互相覆蓋。

## 快速開始

### 網頁／PWA 版

1. 開啟 <https://excel-unlock.stack-base.com/>。桌面從左側清單選擇電商平台，窄畫面則使用上方下拉選單。
2. 若平台尚未設定店家密碼，按「設定報表密碼」，新增店家或匯入 JSON、CSV 或 XLSX 密碼本，再按「返回處理報表」。
3. 按「選擇報表檔案」或把報表拖進選檔區。確認清單後按「開始處理」，可在工作區下方的狀態欄查看進度。
4. 完成後從結果清單逐份下載。有多份結果時，可按「下載全部報表」。

頁尾的「操作說明」可直接在網站內開啟。若要安裝為應用程式，使用頁首的安裝入口。等頁首顯示「離線可用」後即可離線處理。[網頁版操作與安裝說明](docs/README.md)

### Python／Windows 版（Release）

Release 版支援 Windows 10/11，不需安裝 Python 或 WinRAR。

1. 解壓縮 `Excel_Password_Remover_v3.0.1.rar`。
2. 將密碼本放在執行檔同層的 `mapping/shops_master.json`。
3. 將報表放入對應的 `input/<平台>_files/` 資料夾。
4. 雙擊 `Excel密碼移除工具_v3.0.1.exe`，在 `output/` 取得結果，在 `log/` 查看日誌。

### Python 版（從原始碼執行）

需要 Windows 10/11 與 Python 3.9 以上。在 `python/` 目錄內執行：

```powershell
python -m venv ..\.venv
..\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python scripts\excel_password_remover.py
```

也可以直接執行 `python/main.bat` 或 `python/menu.ps1`，兩者會優先使用儲存庫根目錄的 `.venv/`，並在缺少套件時自動安裝。

## 密碼本格式

JSON 密碼本以 `platform_index` 依平台分組，鍵為報表密碼，值為對應的店家資料：

```json
{
  "platform_index": {
    "Shopee": {
      "<報表密碼>": {
        "shop_name": "<店家名稱>",
        "shop_id": "<店家 ID>",
        "shop_account": "<店家帳號>"
      }
    }
  }
}
```

網頁版另可匯入 CSV（UTF-8 或 Big5）與無密碼的 XLSX（讀取第一張工作表），欄名可用英文或繁中，也能逐欄混用：

| 英文 | 繁中 |
| --- | --- |
| `platform` | 平台 |
| `shop_name` | 店家名稱 |
| `shop_id` | 店家 ID |
| `shop_account` | 店家帳號 |
| `password` | 報表密碼 |

空白範本位於 [`docs/templates/`](docs/templates/)，也可以在密碼本設定頁直接下載。

## 輸出命名

| 版本 | 對象 | 檔名格式 |
| --- | --- | --- |
| 網頁版 | 一般報表 | `{shop_name}_{shop_id}_{shop_account}_{NN}_{YYYYMMDD}_{HHMM}_{識別碼}.{ext}` |
| 網頁版 | 東森報表 | `{shop_name}_訂單明細_{NN}_{YYYYMMDD}_{HHMM}_{識別碼}.{ext}` |
| Python 版 | 一般報表 | `{shop_name}_{shop_id}_{shop_account}_{YYYYMMDD_HHMMSS}_{NN}.{ext}` |
| Python 版 | MOMO 報表 | `{shop_name}_{shop_id}_{shop_account}_{momo_category}_{YYYYMMDD_HHMMSS}_{NN}.{ext}` |

網頁版的報表共用批次開始時的本機日期、時分與 7 碼十六進位雜湊識別碼。MOMO 報表會在流水號前加上分類碼。直接選取的無密碼 `.xls` 會轉成 `.xlsx`。ZIP 解壓後會逐份列出可下載的報表，保留包內的 `.xls` 或 `.xlsx` 格式。

## 專案結構

```text
excel_password_remover/
├── assets/                        # 三個版本共用的 Logo（SVG／ICO）與圖示產生工具
│   ├── Excel_Password_Remover_logo.svg
│   ├── Excel_Password_Remover_logo.ico
│   └── build-icons.mjs
├── docs/                          # 網頁／PWA 版（GitHub Pages 發布來源）
│   ├── index.html
│   ├── manifest.webmanifest
│   ├── sw.js                      # Service Worker 離線快取
│   ├── templates/                 # 英文與繁中的 CSV／XLSX 密碼本範本
│   └── src/
│       ├── core/                  # 平台規則、Excel 處理、ZIP 讀寫與命名
│       ├── settings/              # 密碼本驗證、匯入與 IndexedDB 存取
│       ├── ui/                    # 操作介面、密碼本設定頁、PWA 安裝
│       ├── vendor/                # 離線轉換舊版 Excel 所需的 SheetJS CE
│       └── report-worker.js       # 批次處理的 Web Worker
├── python/                        # Python／Windows 版
│   ├── input/<平台>_files/        # 各平台的待處理檔案
│   ├── scripts/
│   │   ├── excel_password_remover.py
│   │   └── password_remover/      # 批次流程、密碼本、壓縮檔、Excel 解密、輸出
│   ├── Excel密碼移除工具_v3.0.1.spec
│   ├── main.bat
│   ├── menu.ps1
│   └── requirements.txt
├── browser-extension/             # Chrome／Edge 擴充功能（開發規格與圖示）
└── LICENSE
```

## 開發

**本機預覽網頁版**（Service Worker 需在 `localhost` 或 `https://` 下才能運作）：

```bash
python -m http.server 8080 --directory docs
```

接著開啟 `http://localhost:8080/`。

**重新產生瀏覽器版圖示**（更新 `assets/` 的 Logo 後執行）：

```sh
cd assets
npm ci
npm run build:icons
```

**封裝 Python 版執行檔**（在 `python/` 目錄內執行，PyInstaller 會內嵌 `UnRAR.exe` 與共用 ICO）：

```powershell
..\.venv\Scripts\python.exe -m PyInstaller --noconfirm --clean --distpath dist --workpath build "Excel密碼移除工具_v3.0.1.spec"
```

架構與驗收規格請見 [網頁／PWA 架構](docs/ARCHITECTURE.md) 與 [擴充功能開發規格](browser-extension/ARCHITECTURE.md)。

## 安全提醒

密碼本（`shops_master.json` 或匯入的 CSV／XLSX）與解密後的報表都屬於敏感資料，請勿上傳到公開位置，也不要提交到 Git。`.gitignore` 已排除 `python/mapping/` 的密碼本以及 `input/`、`output/`、`log/` 等執行資料。

## 授權

本專案採用 [MIT License](LICENSE)。
