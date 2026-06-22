# Excel Dashboard

這是一個 Flask dashboard，用來把 AstronX SQL API 的資料呈現成 Excel 風格頁面與 summary dashboard。

## 功能

- 透過 AstronX SQL API 讀取台股、期貨、選擇權與 Excel workbook 匯入資料。
- 預設支援兩份 workbook：
  - `大盤檢查表.xlsm`
  - `籌碼分析.xlsm`
- 提供兩種頁面模式：
  - Excel grid view：模擬 Excel 工作表畫面。
  - Summary view：顯示指標、表格與簡易圖表。

## 需求

- Python 3.9+
- 可連線到 `https://api2.astronx.ai/api`
- AstronX SQL API key

Python 套件：

```powershell
pip install flask requests python-dotenv
```

## 設定 API Key

不要把 API key 寫進程式碼或 commit 到 GitHub。請用環境變數設定：

```powershell
$env:ASTRONX_API_KEY = "your_api_key_here"
```

可選環境變數：

```powershell
$env:ASTRONX_API_BASE_URL = "https://api2.astronx.ai/api"
$env:ASTRONX_API_TIMEOUT = "30"
$env:EXCEL_DASHBOARD_PORT = "5062"
```

程式也會嘗試讀取 `../crawlers_v2/.env`。若使用 `.env`，請確認 `.env` 沒有被 commit。

## 啟動

在 repo 目錄執行：

```powershell
cd D:\excel_data
$env:ASTRONX_API_KEY = "your_api_key_here"
python .\excel_dashboard.py
```

啟動後開啟：

```text
http://127.0.0.1:5062
```

## 常用網址

Excel grid view：

```text
http://127.0.0.1:5062/?workbook=market
http://127.0.0.1:5062/?workbook=chip
```

Summary view：

```text
http://127.0.0.1:5062/?mode=summary&workbook=market
http://127.0.0.1:5062/?mode=summary&workbook=chip
```

指定 sheet：

```text
http://127.0.0.1:5062/?workbook=market&sheet=資料表勿動
```

指定 summary 日期：

```text
http://127.0.0.1:5062/?mode=summary&workbook=market&date=2026-06-18
```

## 資料來源

程式使用 PostgREST 風格的 SQL API endpoint：

```text
https://api2.astronx.ai/api/{table_name}
```

API 文件：

```text
https://api2.astronx.ai/api/doc
https://api2.astronx.ai/docs
```

程式目前會讀取下列類型資料：

- `tw_twse_market_statistics`
- `tw_twse_price_indices`
- `tw_stock_total_institutional_investors`
- `tw_stock_total_margin_purchase_short_sale`
- `tw_total_exchange_margin_maintenance`
- `tw_futures_*`
- `tw_option_*`
- `excel_workbook_*`

## 注意事項

- GitHub repo 若設為 public，請務必確認沒有 commit API key、`.env`、log 或其他敏感資料。
- `.gitignore` 已排除 `*.log`、`__pycache__/`、`.env`、虛擬環境資料夾。
- Flask 內建 server 只適合本機使用，不建議直接當 production server。
