---
title: 智慧沼液沼渣肥分管理平台
emoji: 🌱
colorFrom: green
colorTo: yellow
sdk: gradio
sdk_version: 6.5.1
app_file: app.py
pinned: false
---

# 智慧沼液沼渣肥分管理平台

本專案已整理為 Hugging Face Spaces（Gradio SDK）部署格式。

## 部署檔案

請將以下檔案放在 Space repository 根目錄：

- `app.py`：Spaces 啟動入口與網頁介面。
- `runtime_state.py`：原本 notebook 中的分析模組，已拆為一般 Python 模組。
- `requirements.txt`：Python 套件。
- `packages.txt`：Linux 系統中文字型及字型設定工具。

## 建立 Space

1. 在 Hugging Face 建立新的 Space。
2. SDK 選擇 **Gradio**。
3. 將上述四個檔案上傳至 repository 根目錄。
4. 等待 Space 建置完成後開啟網頁。

Space 會使用 `app.py` 啟動，監聽 `0.0.0.0`，連接埠讀取環境變數 `PORT`（預設 7860）。不會建立 Gradio `share=True` 公開轉址。

## 多人使用與資料隔離

需要讀寫分析命名空間的 Gradio 回呼會依 `request.session_hash` 切換伺服器端工作階段資料，並以鎖保護舊版分析函式所使用的共用命名空間。不同瀏覽器工作階段不會共用畜牧場、農地、檢測值、分析結果或快取。舊版程式中需動態執行的環境報告片段與 Gradio 動態介面仍保留必要的執行流程；主要六段靜態模組已拆至 `runtime_state.py`，不再以多段大型 `exec()` 字串載入。

## 中文字型

`packages.txt` 會安裝 Noto CJK 字型。Matplotlib 會優先使用系統中的 Noto CJK 字型，以避免圖表中文顯示為方框。Word / Excel 仍保留原始文件設計指定的中文字型名稱；實際字型外觀會依使用者開啟文件的系統而定。

## 注意事項

- 請勿將使用者上傳的畜牧場資料、檢測資料或輸出報告提交到公開 Git repository。
- Space 重啟後，伺服器端暫存資料會清除；請使用者下載並自行保存報告。
- 目前的工作階段隔離適用於單一 Space 執行個體。若未來啟用多副本／多容器部署，需改用 Redis 或資料庫等共享 session store，不能依賴單一程序記憶體。
- 完整報告產出仍須以實際格式的肥分計畫書 Word、農地 Excel 及監測 Excel 進行端到端驗證；本次未附這些測試資料，因此只完成程式載入、網頁啟動、工作階段隔離及範本輸出測試。
