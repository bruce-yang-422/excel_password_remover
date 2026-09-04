# Excel 密碼移除工具

![License](https://img.shields.io/badge/license-MIT-blue.svg)
![Python](https://img.shields.io/badge/python-3.9%2B-green.svg)
![Platform](https://img.shields.io/badge/platform-Windows%2010%2F11-lightgrey.svg)
![Version](https://img.shields.io/badge/version-v3-orange.svg)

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

Release 版支援 Windows 10/11，不需 Python 或 WinRAR。

1. 保留完整 `Releases/` 結構。
2. 將檔案放到對應的 `input/<platform>_files/`。
3. 雙擊 `Excel密碼移除工具_v3.exe`。
4. 在 `output/` 取得結果，在 `log/` 查看本次日誌。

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
- 平台名必須與 JSON `platform_index` 鍵值一致，包含大小寫。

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
excel_password_remover/
├── input/                              # 待處理檔案
├── mapping/
│   ├── A02_Shops_Master - Shops_Master.csv
│   └── shops_master.json               # 敏感密碼本
├── scripts/
│   ├── batch_password_remover.py       # 主程式
│   ├── csv_to_json_converter.py        # 密碼本轉換器
│   ├── project_tree_structure_generator.py # 目錄樹工具
│   └── UnRAR.exe                       # RAR 工具
├── Releases/                          # 可交付版本
├── Excel密碼移除工具_v3.spec
├── main.bat
├── menu.ps1
├── requirements.txt
├── 操作說明.md
└── README.md
```

`output/`、`temp/` 與 `log/` 會自動建立。

## 從原始碼執行

需要 Windows 10/11 與 Python 3.9 以上；目前 Release 使用 Python 3.13.5 封裝。

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python scripts\batch_password_remover.py
```

也可在專案根目錄執行 `main.bat` 或 `.\menu.ps1`。`main.bat` 使用 `.venv`；`menu.ps1` 目前使用 PATH 中的 Python/pip。

## 更新密碼本

1. 編輯 `mapping/A02_Shops_Master - Shops_Master.csv`。
2. 在專案根目錄執行：

   ```powershell
   python scripts\csv_to_json_converter.py
   ```

3. 確認終端出現 `[SUCCESS]`。

轉換器只保留有 `Universal Password` 或 `Report Download Password` 的店家，會建立主程式需要的 `platform_index`，並直接覆寫 `shops_master.json`。

## 封裝

```powershell
.\.venv\Scripts\pyinstaller.exe --noconfirm --clean --distpath Releases --workpath build "Excel密碼移除工具_v3.spec"
```

`UnRAR.exe` 會內嵌到 EXE。`shops_master.json` 刻意保留為外部檔，封裝後必須維持：

```text
Releases/
├── Excel密碼移除工具_v3.exe
├── mapping/shops_master.json
├── input/<平台目錄>/
└── 操作說明.md
```

不可只交付 EXE，否則程式找不到密碼本。

## 執行行為與已知限制

- 原始輸入檔不會被修改或刪除。
- 成功結果寫入 `output/`；衝突的舊檔會移至 `output/backup/`。
- `temp/` 在執行結束時清理。
- 每次啟動會重建 `log/`，只保留最新一次日誌。
- 這不是暴力破解器；密碼必須已在密碼本。
- `.xlsb`、`.ods` 與雲端試算表連結不受支援。
- `coupang_files` 對應小寫 `coupang`；若 JSON 使用 `Coupang` 會因大小寫不一致而失敗。
- 控制台可能顯示密碼測試資訊，不要分享畫面或完整輸出。

## 授權

本專案採用 [MIT License](LICENSE)。
