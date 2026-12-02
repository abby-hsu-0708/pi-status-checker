# 人工 PI 狀態判斷工具（PI Status Checker）

依據 SAP Backlog Excel 報表自動判斷整張訂單是否已發送人工 PI 的工具，提供 Streamlit 網頁版、本機離線 HTML 版與 Python 命令列版。

## 判斷邏輯

1. 以訂單編號（預設 `Sales Doc.`）為單位分組，檢查整張訂單下的所有 Line item。
2. 全部 Line item 皆有確認交期（預設 `Con Deliv. dat`），且所有項次之 `Response Date` 均早於停止自動發送 PI 起始日（預設 `2026-12-01`，含當日視為已停發）：判定為「已發PI」。
3. 任一 Line item 缺少確認交期，或任一 Line item 的 `Response Date >= 2026-12-01`（含當日）：判定為「未發PI」，並細分為三類：
   * `全部無交期`
   * `部分有交期`
   * `停發日起回覆(全有交期)`
4. 自動排除 `Sales Doc.` 空白之合計列，並額外標記「有交期但 Fix 未鎖定」與「事後新增/拆單或跨日回覆」作為複核提醒。

## 本機開發與執行（使用 `uv`）

```powershell
# 安裝依賴
uv sync

# 啟動 Streamlit 網頁介面
uv run streamlit run app.py

# 或使用命令列批次處理（預設停發日為 2026-12-01，可透過 --stop-date 調整）
uv run python check_pi_status.py <Backlog檔案路徑.xlsx> --stop-date 2026-12-01
```

## 部署至 Streamlit Community Cloud

1. 前往 [Streamlit Community Cloud](https://share.streamlit.io/) 並登入 GitHub 帳號。
2. 選擇本 Repository，設定 Branch 為 `main`、Main file path 為 `app.py`。
3. 點擊 Deploy 即可完成部署。

## 資料安全說明

- 本 Repository 已透過 `.gitignore` 嚴格排除所有 `.xlsx`、`.xls`、`.csv` 資料檔案。
- Streamlit 網頁端上傳之檔案僅於記憶體串流（`BytesIO`）處理，不寫入伺服器硬碟。
- 若需 100% 不經過外部主機之離線運算，可直接開啟同目錄之 `PI狀態判斷工具.html`。
