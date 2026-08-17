# Excel Dashboard 資料來源與每日排程說明

> 本 repository 僅發布程式碼與文件，不包含兩份 XLSM。使用者需自行提供
> `大盤檢查表.xlsm`、`籌碼分析.xlsm`，或透過
> `EXCEL_DASHBOARD_WORKBOOK_DIR` 指向其保存位置。

更新日期：2026-08-16
時區：以下 cron 時間以排程服務所在主機時間為準，目前主機環境為 Asia/Taipei。

## 1. Dashboard 資料流

目前 dashboard 有兩種顯示模式；兩者在執行時都不直接連 PostgreSQL：

| 模式 | URL | 資料來源 | 說明 |
|---|---|---|---|
| Excel-like view | `http://127.0.0.1:5062/?mode=excel&workbook=market` / `?workbook=chip` | 本機唯讀 `.xlsm` | 由 OpenXML 快取值、公式及樣式重建原始工作表；不需要 Excel COM、openpyxl 或 DB。 |
| Summary view（預設） | `http://127.0.0.1:5062/?mode=summary&workbook=market` / `?mode=summary&workbook=chip` | Astron API `https://api2.astronx.ai/api` | 市場即時資料全部使用伺服器端 `X-API-Key` 呼叫 API，並在 Python 重建原 SQL join/pivot 與 Excel 公式。 |
| API 連線狀態 | `http://127.0.0.1:5062/api-status` | 15 個必要 Astron endpoints | 顯示逐 endpoint 連線、最新日期、基準日、延遲與錯誤；JSON 版為 `/api-status.json`。 |

Dashboard 執行流程：

1. `excel_dashboard.py` 從 `.env.astron` 讀取 API URL/key；key 只留在 Flask server，絕不送到 HTML/JavaScript。
2. `astron_dashboard_source.py` 透過 HTTP GET 取得原始列，負責重試、分頁、TTL cache 與 endpoint telemetry。
3. 原 SQL CTE 的日期 join、pivot、商品換算及最活躍契約選取改在 repository/model 層完成。
4. `live_excel_model.py` 依原 Excel 欄位與公式計算 A:AP、圖表序列及模型。
5. `workbook_snapshot.py` 只把本機 `.xlsm` 當 2026-06-18 以前的歷史／表頭基準及原始快照，沒有市場即時資料職責。

`excel_refresh_pipeline.py` 與 `excel_workbook_*` 匯入表保留給舊流程／稽核用途，不再是 Dashboard runtime dependency。Excel COM 是否可用不會影響 API 即時頁。

## 2. Dashboard runtime API endpoints

必要來源共 15 個：

| Endpoint | Dashboard 用途 |
|---|---|
| `tw_stock_trading_date` | 歷史交易日 join；探測時限制在市場基準日，避免預載未來日期。 |
| `tw_twse_price_indices`、`tw_twse_market_statistics`、`tw_twse_index_ohlc` | 加權指數、價格指數、成交統計與現貨 OHLC。 |
| `tw_stock_total_institutional_investors` | 現貨法人買賣超。 |
| `tw_stock_total_margin_purchase_short_sale`、`tw_total_exchange_margin_maintenance` | 融資券與大盤融資維持率。 |
| `tw_futures_daily_price` | TX/MTX/TMF/TE/TF 行情、分月 OI 與主力契約。 |
| `tw_futures_institutional_investors`、`tw_futures_institutional_investors_after_hours` | 期貨日／夜盤法人。 |
| `tw_futures_open_interest_large_traders` | 期貨前五／前十大交易人。 |
| `tw_option_daily` | TXO 行情。 |
| `tw_option_institutional_investors`、`tw_option_institutional_investors_after_hours` | 選擇權日／夜盤法人。 |
| `tw_option_open_interest_large_traders` | 選擇權前五／前十大交易人。 |

市場基準日取 `tw_twse_market_statistics` 最新實際資料日，不使用 `tw_stock_trading_date` 的最大日，因為交易日曆會預載未來日期。2026-08-16 驗證時，15/15 endpoint 均 HTTP 200、有資料且對齊 `2026-08-14`。

本機 XLSM parser 會保留 cached value、formula、style ID、底色、字色與粗體。它只供歷史基準、表頭及 `mode=excel` 使用；即時市場資料一律來自 API。

## 3. 目前已匯入的 Excel 歷史資料

已匯入兩份 `.xlsm` 的所有 sheet。`non_empty_count` 是有值或公式的格數；`db_cells` 是匯入 DB 的總格數，包含部分空白但有底色的樣式格。

| Workbook | Sheet | 欄數 | non_empty_count | db_cells | source_mtime |
|---|---:|---:|---:|---:|---|
| `大盤檢查表.xlsm` | `資料表勿動` | 91 | 18,796 | 22,465 | 2026-06-19 10:11:14 UTC |
| `大盤檢查表.xlsm` | `歷史資料區` | 26 | 34,388 | 34,388 | 2026-06-19 10:11:14 UTC |
| `大盤檢查表.xlsm` | `圖表區` | 9 | 216 | 216 | 2026-06-19 10:11:14 UTC |
| `大盤檢查表.xlsm` | `優化訊號模型` | 20 | 24,163 | 24,180 | 2026-06-19 10:11:14 UTC |
| `籌碼分析.xlsm` | `模型 v6 - 因子身份回測` | 8 | 245 | 280 | 2026-06-19 10:11:23 UTC |
| `籌碼分析.xlsm` | `外資空單性質` | 2 | 65 | 72 | 2026-06-19 10:11:23 UTC |
| `籌碼分析.xlsm` | `分月OI歷史` | 7 | 21 | 21 | 2026-06-19 10:11:23 UTC |
| `籌碼分析.xlsm` | `Data` | 70 | 17,729 | 22,190 | 2026-06-19 10:11:23 UTC |
| `籌碼分析.xlsm` | `期貨` | 38 | 135,009 | 135,116 | 2026-06-19 10:11:23 UTC |
| `籌碼分析.xlsm` | `外資` | 26 | 102,749 | 102,753 | 2026-06-19 10:11:23 UTC |
| `籌碼分析.xlsm` | `自營` | 26 | 102,729 | 102,772 | 2026-06-19 10:11:23 UTC |
| `籌碼分析.xlsm` | `法人` | 42 | 150,475 | 151,044 | 2026-06-19 10:11:23 UTC |
| `籌碼分析.xlsm` | `選擇權統計` | 13 | 93 | 130 | 2026-06-19 10:11:23 UTC |
| `籌碼分析.xlsm` | `OP 統計` | 19 | 39,984 | 39,996 | 2026-06-19 10:11:23 UTC |
| `籌碼分析.xlsm` | `夜盤` | 18 | 136 | 514 | 2026-06-19 10:11:23 UTC |

樣式匯入狀態：

| 指標 | 數量 |
|---|---:|
| `excel_workbook_cells` total | 636,137 |
| 有 `fill_color` | 231,862 |
| 有 `font_color` | 634,501 |
| `font_bold = true` | 21,004 |

結論：`excel_workbook_*` 仍可供舊資料稽核，但 Dashboard 已不讀這三表；Excel-like view 直接解析本機 `.xlsm`，live view 使用 Astron API。

## 4. Excel 額外補爬表

Excel 內部 web query / 歷史區需要 TWSE `MI_INDEX` 額外資料，因此新增兩張表：

| DB table | 來源 | 用途 |
|---|---|---|
| `tw_twse_market_statistics` | TWSE `MI_INDEX?type=MS` | 成交統計，例如一般股票成交金額、成交股數、成交筆數。 |
| `tw_twse_price_indices` | TWSE `MI_INDEX?type=IND`，必要時 fallback `type=ALL` | 發行量加權股價指數及其他指數的收盤、漲跌、漲跌百分比。 |

這兩張表由 `crawl_excel_sources.py` 建立與更新，並由 `excel_refresh_pipeline.py` 在每天 Excel dashboard refresh 前補缺。

## 5. Summary view 使用的主要原始資料表

Summary view 不是逐格還原 Excel，而是直接組合以下 DB table：

| Dashboard 區塊 | DB table |
|---|---|
| 大盤統計資訊 | `tw_twse_market_statistics` |
| 價格指數 / TAIEX 歷史走勢 | `tw_twse_price_indices` |
| 現貨三大法人 | `tw_stock_total_institutional_investors` |
| 整體市場融資融券 | `tw_stock_total_margin_purchase_short_sale` |
| 融資維持率 | `tw_total_exchange_margin_maintenance` |
| 期貨每日行情 | `tw_futures_daily_price` |
| 期貨三大法人 | `tw_futures_institutional_investors` |
| 期貨夜盤法人 | `tw_futures_institutional_investors_after_hours` |
| 期貨大額交易人 | `tw_futures_open_interest_large_traders` |
| 選擇權三大法人 | `tw_option_institutional_investors` |
| 選擇權夜盤法人 | `tw_option_institutional_investors_after_hours` |
| 選擇權大額交易人 | `tw_option_open_interest_large_traders` |
| TXO 成交量/未平倉 | `tw_option_daily` |

## 6. 官方/自爬表補充

目前官方財報與月營收自爬表位於 public schema：

| Crawler | DB table | 排程 |
|---|---|---|
| 官方財報 | `tw_official_financial_statement` | 每天 09:30 |
| 官方月營收 | `tw_official_month_revenue` | 每天 09:40 |

另外，系統內還有 `official.*` schema 供 FinMind 與自爬真值交叉驗證使用，例如 `official.compare_run` / mismatch 記錄。這一組主要用於驗證與比對，不是 Excel-like dashboard 預設逐格顯示的直接來源。

## 7. 每日爬蟲與系統任務排程

排程來源：crawler 專案的 `config/schedule_config.py`。

### 7.1 Excel dashboard 專用排程

| 任務 | cron | 時間解讀 | 說明 |
|---|---|---|---|
| `excel_dashboard_refresh` | `20 0 * * 2-6` | 週二到週六 00:20 | 補爬 Excel 額外 TWSE 來源、刷新/重算 xlsm、匯入 workbook sheet/cell/style 至 DB。 |
| `health_check` | `45 0 * * 2-6` | 週二到週六 00:45 | 在 Excel dashboard refresh 後執行資料新鮮度與近兩個月覆蓋率檢查。 |

### 7.2 日頻爬蟲排程

| ID | 名稱 | cron | 目標/說明 |
|---|---|---|---|
| `stock_daily_price` | 股票日K線 | `35 17 * * 1-5` | 每日股票K線資料 |
| `stock_daily_price_adj` | 還原股價 | `30 18 * * 6` | 週六更新還原除權息後股價 |
| `stock_per` | 本益比殖利率 | `45 17 * * 1-5` | 個股 PER / 殖利率 / PBR |
| `futures_daily_price` | 期貨日K線 | `45 15 * * 1-5` | 期貨日行情 |
| `institutional_investors` | 個股法人買賣超 | `5 20 * * 1-5` | 個股三大法人買賣超 |
| `total_institutional_investors` | 整體市場法人買賣 | `30 16 * * 1-5` | 整體三大法人買賣統計 |
| `securities_lending` | 借券成交明細 | `35 16 * * 1-5` | 借券成交明細 |
| `option_daily` | 選擇權日K線 | `40 15 * * 1-5` | 選擇權日行情 |
| `twse_index_ohlc` | 加權指數OHLC | `10 15 * * 1-5` | TWSE 加權指數開高低收 |
| `tpex_index_ohlc` | 櫃買指數OHLC | `15 15 * * 1-5` | TPEx 櫃買指數開高低收 |
| `option_institutional_investors` | 選擇權三大法人 | `0 16 * * 1-5` | 選擇權三大法人未平倉 |
| `convertible_bond_daily` | 可轉債日成交 | `5 16 * * 1-5` | 可轉債日成交 |
| `convertible_bond_daily_overview` | 可轉債每日總覽 | `30 19 * * 1-5` | 可轉債每日總覽 |
| `futures_open_interest_large_traders` | 期貨大額交易人未沖銷 | `35 16 * * 1-5` | 期貨大額交易人未沖銷 |
| `option_open_interest_large_traders` | 選擇權大額交易人未沖銷 | `40 16 * * 1-5` | 選擇權大額交易人未沖銷 |
| `convertible_bond_institutional_investors` | 可轉債法人交易 | `45 16 * * 1-5` | 可轉債法人交易 |
| `total_return_index` | 報酬指數 | `0 17 * * 1-5` | 報酬指數 |
| `futures_institutional_investors` | 期貨三大法人 | `0 20 * * 1-5` | 期貨三大法人未平倉 |
| `option_dealer_trading_volume_daily` | 選擇權券商每日交易 | `5 18 * * 1-5` | 選擇權券商每日交易量 |
| `stock_trading_date` | 交易日 | `30 18 * * 1-5` | 股票交易日 |
| `broker_trades` | 券商分點進出 | `45 21 * * 1-5` | 券商分點買賣 |
| `futures_dealer_trading_volume_daily` | 期貨券商每日交易 | `0 19 * * 1-5` | 期貨券商每日交易量 |
| `shareholding` | 外資持股 | `30 22 * * 1-5` | 外資及陸資持股比例 |
| `stock_10year` | 十年線 | `10 20 * * 1-5` | 十年線 |
| `margin_short_sale` | 個股融資融券 | `30 21 * * 1-5` | 個股融資融券 |
| `total_margin_short_sale` | 整體市場融資融券 | `35 21 * * 1-5` | 整體市場融資融券餘額 |
| `margin_maintenance_rate` | 大盤融資維持率 | `25 22 * * 1-5` | 大盤融資維持率 |
| `credit_balance` | 信用額度總量管制餘額 | `30 21 * * 1-5` | 信用交易額度管制餘額 |
| `short_sale_suspension` | 暫停融券賣出表 | `35 22 * * 1-5` | 暫停融券賣出清單 |
| `broker_trades_aggregated` | 券商分點聚合 | `0 23 * * 1-5` | `tw_stock_broker_trades` 的 SQL 聚合 |
| `stock_market_value` | 股票市值 | `50 23 * * 1-5` | 股票市值 |
| `government_bank_buy_sell` | 八大行庫買賣 | `0 0 * * 2-6` | 八大行庫買賣超 |
| `twse_daytrade_list` | 上市當沖標的清單 | `30 23 * * 1-5` | TWSE 可當沖標的 |
| `tpex_daytrade_list` | 上櫃當沖標的清單 | `30 23 * * 1-5` | TPEx 可當沖標的 |
| `warrant_trading_daily_report` | 股票總覽含權證 | `35 3 * * 2-6` | 股票總覽含權證 |
| `warrant_underlying_mapping` | 權證標的對照表 | `40 1 * * 2-6` | 權證標的股票對照 |
| `futures_institutional_investors_after_hours` | 期貨夜盤法人 | `0 5 * * 1-5` | 期貨夜盤三大法人 |
| `option_institutional_investors_after_hours` | 選擇權夜盤法人 | `5 5 * * 1-5` | 選擇權夜盤三大法人 |
| `stock_info` | 股票基本資料 | `0 6 * * 1-5` | 股票基本資料 |
| `exchange_rate` | 外幣對台幣匯率 | `0 9 * * 1-5` | 台銀牌告匯率 |
| `crude_oil_price` | 原油價格 | `0 8 * * 1-5` | WTI / Brent 原油 |
| `government_bond_yield` | 美國公債殖利率 | `0 8 * * 1-5` | 美國公債殖利率 |
| `gold_price` | 黃金價格 | `0 8 * * 1-5` | 黃金價格 |
| `interest_rate` | 各國央行利率 | `10 8 * * 1-5` | 各國央行利率 |
| `us_stock_price` | 美股股價 | `30 6 * * 2-6` | 美股 OHLCV + 還原 |
| `us_stock_info` | 美股總覽 | `40 6 * * 6` | 美股基本資料 |
| `intl_stock_price` | 英歐日韓股價 | `0 7 * * 2-6` | FTSE100 / EuroSTOXX50 / KOSPI200 / Nikkei |
| `intl_stock_info` | 英歐日韓總覽 | `20 7 * * 6` | 國際股基本資料 |
| `official_financials` | 官方財報 | `30 9 * * *` | 官方損益表與資產負債表 |
| `official_month_revenue` | 官方月營收 | `40 9 * * *` | 官方月營收 |

### 7.3 系統任務排程

| ID | 名稱 | cron | 說明 |
|---|---|---|---|
| `retry_failed` | 重試失敗任務 | `0 22 * * 1-5` | 自動重試當日失敗任務 |
| `excel_dashboard_refresh` | Excel-like dashboard 資料更新 | `20 0 * * 2-6` | 補爬 Excel 額外資料、刷新 xlsm、匯入 DB |
| `health_check` | 每日健康檢查 | `45 0 * * 2-6` | 資料新鮮度與覆蓋率檢查 |
| `daily_report` | 每日報告 | `30 23 * * *` | 發送每日爬蟲執行報告 |
| `gap_fill` | 假日補跑 | `0 7 * * 6,0` | 週末檢查並補跑本週一到週五缺漏 |
| `refresh_mv` | 刷新 Grafana 統計快取 | `0 2 * * 1-5` | 刷新 `mv_table_stats` |
| `refresh_coverage` | 更新資料完整性表 | `30 2 * * *` | 更新 `data_coverage` |
| `refresh_broker_summary` | 更新券商分點日摘要 | `0 3 * * *` | 預聚合 `broker_trades_daily_summary` |
| `update_ftse_taiwan_ric_index` | 更新富台RIC指數OHLC | `20 18 * * 1-5` | 從 KGI QuoteCom 查 SGX TWN 現貨指數 |

## 8. 營運檢查點

| 檢查項目 | 查法 |
|---|---|
| scheduler 是否載入 Excel refresh | `scheduler_YYYYMMDD.log` 內應看到 `Excel-like dashboard 資料更新 (20 0 * * 2-6)` |
| API 是否全部連通 | 開啟 `/api-status`，或執行 `python .\verify_dashboard_api.py --force`；必須為 15/15 connected + fresh。 |
| Dashboard 是否零 DB fallback | runtime 五個檔案不得 import/call `psycopg2`；驗證程式會自動檢查。 |
| 本機 Excel 歷史／表頭是否可讀 | 開啟 `?mode=excel&workbook=market` 與 `?mode=excel&workbook=chip`；來源標示應為 `local XLSM mtime`。 |
| Excel 色調是否可讀 | `workbook_snapshot.py` 解析 OpenXML `styles.xml` 的 fill/font/bold。 |
| Excel refresh 是否成功 | 檢查 `excel_refresh_pipeline.py` 執行 log；若 Excel COM 未註冊會失敗 |
| 是否有缺資料 | `daily_health_check.py --no-notify` 或 `tools/check_all_daily_tables.py` |
