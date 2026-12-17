# Chrome／Edge 擴充功能版

這是 Chrome／Edge Manifest V3 擴充功能的開發目錄，目前包含開發規格與共用圖示。開始開發時，以 [擴充功能開發規格](ARCHITECTURE.md) 的程式分工、封裝路徑及驗收條件為準。

同一份擴充功能包須在 macOS 和 Windows 的 Chrome、Edge 全部通過驗收。工作頁、七平台處理流程與密碼本設定沿用 [網頁與 PWA 版](../docs/ARCHITECTURE.md) 的共用程式。開發完成後，`dist/` 供瀏覽器本機載入，`Releases/` 存放分享 ZIP。
