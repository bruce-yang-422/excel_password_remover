# Excel 密碼移除工具

<img src="../assets/Excel_Password_Remover_logo.svg" alt="Excel 密碼移除工具標誌" width="96">

![License](https://img.shields.io/badge/license-MIT-blue.svg)
![Python](https://img.shields.io/badge/python-3.9%2B-green.svg)
![Platform](https://img.shields.io/badge/platform-Windows%2010%2F11-lightgrey.svg)
![Version](https://img.shields.io/badge/version-v3.0.1-orange.svg)

Windows 批次處理工具：依 `mapping/shops_master.json` 的平台密碼，移除 `.xlsx` / `.xls` 開啟密碼，並支援 ZIP/RAR 解壓縮、店家識別、自動命名與日誌。

> 僅處理你有權存取的檔案。`shops_master.json` 含密碼，不可公開分享或提交到 Git。

## 功能

- 批次處理 Excel `.xlsx` / `.xls`
- 使用指定平台的密碼本移除開啟密碼
- 無密碼或已解密檔案也可複製為標準輸出
- 處理 ZIP/RAR 內的 Excel
- 依店家名稱、ID、帳號與時間重新命名
- MOMO 自動保留 `A1102_2`、`A1102_3`、`C1105` 等分類碼
- 輸出處理統計與錯誤日誌

## Release 版使用

Release 版支援 Windows 10/11，執行時不需 Python 或 WinRAR。

1. 開啟本機的 `dist/`，或先解壓縮 `Releases/Excel_Password_Remover_v3.0.1.rar`。
2. 確認密碼本位於執行檔同層的 `mapping/shops_master.json`，需要時向管理者取得。
3. 將檔案放到對應的 `input/<platform>_files/`。
4. 雙擊 `Excel密碼移除工具_v3.0.1.exe`。
5. 在 `output/` 取得結果，在 `log/` 查看本次日誌。

詳見 [操作說明.md](操作說明.md)。

## 輸入規則

```text
input/
├── Shopee_files/
├── MOMO_files/
├── PChome_files/
├── Yahoo_files/
├── ETMall_files/
├── mo_store_plus_files/
└── coupang_files/
```

- 支援 Excel：`.xlsx`、`.xls`。
- 支援壓縮檔：`.zip`、`.rar`。
- `Shopee_files/` 只處理檔名包含 `Order.all` 的檔案。
- 請使用平台子目錄；不建議放在 `input/` 根目錄，因為無法穩定判斷平台。
- 平台密碼從 JSON 的 `platform_index` 讀取。平台名稱的比對忽略大小寫。

## 輸出命名

```text
{shop_name}_{shop_id}_{shop_account}_{YYYYMMDD_HHMMSS}_{NN}.{ext}
```

MOMO 會多一個分類欄位：

```text
{shop_name}_{shop_id}_{shop_account}_{momo_category}_{YYYYMMDD_HHMMSS}_{NN}.{ext}
```

流水號從 `01` 開始，用來避免同名覆蓋。

## 專案結構

```text
python/
├── input/                              # 待處理檔案
├── mapping/
│   └── shops_master.json               # 敏感密碼本
├── scripts/
│   ├── excel_password_remover.py       # 命令列與 EXE 入口
│   ├── password_remover/               # 批次流程與各項處理模組
│   └── UnRAR.exe                       # RAR 工具
├── dist/                              # 可直接執行的發布版
├── Releases/                          # 分享壓縮包
├── Excel密碼移除工具_v3.0.1.spec
├── main.bat
├── menu.ps1
├── requirements.txt
├── 操作說明.md
└── README.md
```

`output/`、`temp/` 與 `log/` 會自動建立。

## 從原始碼執行

需要 Windows 10/11 與 Python 3.9 以上；目前 Release 使用 Python 3.13.5 封裝。

以下指令在 `python/` 內執行，虛擬環境放在儲存庫根目錄的 `.venv/`。

```powershell
python -m venv ..\.venv
..\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python scripts\excel_password_remover.py
```

也可執行 `python/main.bat` 或 `python/menu.ps1`。兩者優先使用儲存庫根目錄的 `.venv/`。

## 程式分工

| 檔案 | 職責 |
| --- | --- |
| `scripts/excel_password_remover.py` | 判斷原始碼或 EXE 的資料路徑，啟動批次處理 |
| `scripts/password_remover/batch.py` | 依平台掃描報表、安排處理順序、記錄結果 |
| `scripts/password_remover/password_book.py` | 讀取密碼本、比對店家資料 |
| `scripts/password_remover/archives.py` | 解開 ZIP／RAR，只取出其中的 Excel |
| `scripts/password_remover/workbooks.py` | 使用已知密碼解密 Excel，辨識無密碼工作簿 |
| `scripts/password_remover/output.py` | MOMO 分類、組成檔名、寫入結果 |

蝦皮的 `Order.all` 報表直接使用 Excel 開啟密碼。東森 ZIP 解開後，以成功解壓的密碼對應店家，將無密碼的 `.xls` 或 `.xlsx` 保留原格式並改名輸出。

## 更新密碼本

向管理者取得包含 `platform_index` 的新版 `shops_master.json`，關閉程式後替換執行版本的密碼本。從原始碼執行時使用 `python/mapping/shops_master.json`。從 `dist/` 或解壓後的分享包執行時，使用 EXE 同層的 `mapping/shops_master.json`。

## 封裝

在 `python/` 內執行以下指令。PyInstaller 會將 [共用 ICO](../assets/Excel_Password_Remover_logo.ico) 嵌入執行檔。

```powershell
..\.venv\Scripts\python.exe -m PyInstaller --noconfirm --clean --distpath dist --workpath build "Excel密碼移除工具_v3.0.1.spec"
Copy-Item -LiteralPath '操作說明.md' -Destination 'dist/操作說明.md'
```

`UnRAR.exe` 會內嵌到 EXE。可直接執行的發布版使用以下結構。

```text
dist/
├── Excel密碼移除工具_v3.0.1.exe
├── input/<平台目錄>/
├── log/
├── mapping/shops_master.json
├── output/
├── temp/
└── 操作說明.md
```

分享包放在 `Releases/Excel_Password_Remover_v3.0.1.rar`。打包時放入執行檔、操作說明和空的資料夾結構，密碼本由管理者另行提供。

## 執行行為與已知限制

- 原始輸入檔不會被修改或刪除。
- 成功結果寫入 `output/`。遇到同名檔時會使用下一個流水號。
- 本次建立的暫存檔會在該報表處理結束時清理。
- 每次執行將結果寫入新的 `log/` 日誌，完成後清理先前的批次日誌。
- 這不是暴力破解器；密碼必須已在密碼本。
- `.xlsb`、`.ods` 與雲端試算表連結不受支援。

## 授權

本專案採用 [MIT License](../LICENSE)。
