# 共用品牌素材

[SVG](Excel_Password_Remover_logo.svg) 和 [ICO](Excel_Password_Remover_logo.ico) 是三個版本的共用來源。更新標誌時請在這裡替換原檔，再重新產生網頁和擴充功能的圖示。

| 版本 | 來源與封裝位置 |
| --- | --- |
| Python／Windows | [PyInstaller 設定](../python/Excel密碼移除工具_v3.0.1.spec) 直接讀取共用 ICO，打包時嵌入 EXE |
| GitHub Pages／PWA | `docs/assets/icons/` 包含畫面用的 `logo.svg` 及安裝圖示 `icon-192.png`、`icon-512.png`，隨 `/docs` 發布 |
| Chrome／Edge 擴充功能 | `browser-extension/assets/icons/` 包含 `logo.svg` 和 16、32、48、128 像素的 PNG，封裝時複製到安裝包相同的相對位置 |

在儲存庫根目錄執行下列指令。`npm ci` 按鎖定版本安裝圖示產生工具，`build:icons` 會更新兩個瀏覽器版本的圖示。Python 下次重新打包時會直接讀取這裡的 ICO。

```sh
cd assets
npm ci
npm run build:icons
```
