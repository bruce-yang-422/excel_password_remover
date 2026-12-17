# Excel 密碼移除工具

<img src="assets/Excel_Password_Remover_logo.svg" alt="Excel 密碼移除工具標誌" width="96">

![License](https://img.shields.io/badge/license-MIT-blue.svg)
![Version](https://img.shields.io/badge/version-v3-orange.svg)

批次移除**你自己的** Excel 報表開啟密碼。電商賣家從後台下載的訂單、對帳報表通常會加上密碼，本工具依照你事先整理的密碼本，一次解開整批報表，依店家自動命名並打包。

**網頁版：<https://bruce-yang-422.github.io/excel_password_remover/>**

## 這個工具會做什麼、不會做什麼

- **只用你提供的密碼**：依密碼本逐一嘗試，不會破解或猜測未知密碼。
- **完全在本機處理**：網頁版在瀏覽器內解密，沒有後端伺服器，報表與密碼不會上傳；密碼本只存在你這台裝置的瀏覽器。
- **不需要登入**：不會要求你輸入任何電商平台或 Google 帳號。
- **與任何電商平台無關**：這是開源的個人專案，未獲任何平台授權或背書。

請只處理你有權存取的檔案。

## 版本

| 版本 | 適合 | 說明 |
| --- | --- | --- |
| [網頁／PWA 版](docs/README.md) | 大多數人 | 開網頁即可使用，可安裝成應用程式並離線執行 |
| [Python／Windows 版](python/README.md) | 需要處理 RAR 或大量檔案 | 原始碼、Windows 執行檔與分享壓縮包，[操作說明](python/操作說明.md) |
| [Chrome／Edge 擴充功能版](browser-extension/README.md) | 開發中 | 瀏覽器擴充功能的開發規格與素材 |

三個版本共用 [品牌素材與圖示產生工具](assets/README.md)。

## 支援的加密

| 檔案 | 加密方式 |
| --- | --- |
| `.xlsx` | Office 標準加密（ECMA-376 Agile／Standard，AES） |
| `.xls` | 舊版 RC4／XOR 加密（網頁版僅接受無密碼的 `.xls`） |
| `.zip` | ZipCrypto 加密的壓縮檔，內含 Excel；網頁版另支援 WinZip AES |
| `.rar` | RAR 加密壓縮檔（僅 Python 版） |

## 安全提醒

密碼本（`shops_master.json` 或匯入的 CSV／XLSX）與解密後的報表都是敏感資料，請勿上傳到公開位置或提交到 Git。

## 授權

採用 [MIT License](LICENSE)。
