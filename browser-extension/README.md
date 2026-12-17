# Chrome／Edge 擴充功能版

這是 Chrome／Edge Manifest V3 擴充功能的開發目錄，目前包含開發規格與共用圖示。開始開發時，以 [擴充功能開發規格](ARCHITECTURE.md) 的程式分工、封裝路徑及驗收條件為準。

同一份擴充功能包須在 macOS 和 Windows 的 Chrome、Edge 全部通過驗收。工作頁、七平台處理流程與密碼本設定沿用 [網頁與 PWA 版](../docs/ARCHITECTURE.md) 的共用程式。開發完成後，`dist/` 供瀏覽器本機載入，`Releases/` 存放分享 ZIP。

擴充功能與網頁版一樣，只使用使用者自己提供的密碼，所有處理都在瀏覽器內完成，不需要登入任何平台帳號。工作頁沿用網頁版的使用聲明，Manifest 的名稱與描述不列出電商平台的品牌名稱，避免被誤認為假冒平台的工具，細節見 [Manifest 與本機資料](ARCHITECTURE.md#manifest-與本機資料)。
