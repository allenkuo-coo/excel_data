# Excel Dashboard

這是一套以 AstronX SQL API 為即時資料來源、在 Python 重建既有 Excel
計算與呈現邏輯的 Flask Dashboard。它支援「大盤檢查表」與「籌碼分析」
兩組頁面，不需要直接連 PostgreSQL，也不需要 Excel COM。

## 主要功能

- 以 15 個 Astron API endpoints 取得台股、期貨、選擇權、法人與融資券資料。
- 在 Python 重建 Excel 歷史欄位、23 日圖表、分月 OI 與 v6 因子模型。
- 提供 Excel 等效 summary 頁面及原始 XLSM 快照檢視。
- API 分頁、重試、HTTPS 限制、TTL/LRU cache、telemetry 與連線狀態頁。
- Basic Auth、失敗鎖定、rate limit、安全標頭與 Waitress loopback server。
- 可選 Cloudflare Quick Tunnel helper，讓本機 Dashboard 經 HTTPS 暫時對外提供。

## 執行需求

- Python 3.10+
- AstronX SQL API key
- 兩份本機歷史／版型基準：
  - `大盤檢查表.xlsm`
  - `籌碼分析.xlsm`

XLSM 可能包含使用者資料，因此不包含在這個 public repository。請放在 repo
根目錄，或用 `EXCEL_DASHBOARD_WORKBOOK_DIR` 指定其他目錄。

安裝套件：

```powershell
python -m pip install -r requirements.txt
```

## 設定

複製安全範例：

```powershell
Copy-Item .env.example .env
```

產生 Dashboard 密碼雜湊（輸入時不回顯）：

```powershell
python -c "from getpass import getpass; from werkzeug.security import generate_password_hash; print(generate_password_hash(getpass()))"
```

把輸出的雜湊填入 `.env` 的 `DASHBOARD_AUTH_PASSWORD_HASH`，並設定
`ASTRON_API_KEY`。`.env`、`.env.astron`、`.env.dashboard` 與登入憑證都已被
`.gitignore` 排除。

若沿用既有 crawler workspace，可用：

```powershell
$env:EXCEL_DASHBOARD_CONFIG_DIR = "D:\path\to\crawlers_v2"
$env:EXCEL_DASHBOARD_WORKBOOK_DIR = "D:\path\to\workbooks"
```

## 啟動

```powershell
python .\excel_dashboard.py
```

服務固定監聽 `127.0.0.1:5062`，開啟：

```text
http://127.0.0.1:5062/?mode=summary&workbook=market
http://127.0.0.1:5062/?mode=summary&workbook=chip
http://127.0.0.1:5062/api-status
```

瀏覽器會先要求 Basic Auth。API key 僅由後端送往 Astron API，不會傳入
HTML、JavaScript 或 URL。

## 驗證

完整 verifier 需要一個不納入 Git 的 `.dashboard_credentials`，格式可參考
`.dashboard_credentials.example`。它會驗證 15 個 endpoints、15 張 Dashboard
工作表、參考值、安全標頭、未登入阻擋與 secret 不外洩：

```powershell
python .\verify_dashboard_api.py --force
```

## 暫時外網入口

先從 Cloudflare 官方 release 下載 `cloudflared-windows-amd64.exe` 至
`tools\cloudflared.exe`，再執行：

```powershell
python .\dashboard_tunnel.py
```

目前網址會寫入 `dashboard_external_url.txt`。Quick Tunnel 僅供暫時使用且
重連後網址可能改變；固定網址與正式身分驗證應改用 Cloudflare Named Tunnel
加 Access。不要開放 Windows 5062 入站規則或路由器 port forwarding。

## 程式結構

- `excel_dashboard.py`：Flask routes、認證、安全標頭及 Waitress 啟動。
- `astron_dashboard_source.py`：Astron HTTP client 與 Dashboard repository。
- `live_excel_model.py`：Excel 欄位、公式及模型重建。
- `live_excel_views.py`：Excel 等效頁面與 SVG 圖表。
- `workbook_snapshot.py`：唯讀 OpenXML/XLSM 歷史與樣式 parser。
- `verify_dashboard_api.py`：本機端到端驗證。
- `dashboard_tunnel.py`、`verify_external_dashboard.py`：可選外網入口與驗證。

更完整的資料欄位與 lineage 請見 `EXCEL_DASHBOARD_DATA_LINEAGE.md`。
