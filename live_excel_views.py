"""Live, Astron-API-backed views that mirror the Steven Excel workbooks.

The local xlsm files define the sheet names, column order, formulas and the
historical seed; current rows are computed from Astron API responses by
:mod:`live_excel_model`.
"""

from __future__ import annotations

from datetime import date
from html import escape
from urllib.parse import urlencode

from live_excel_model import (
    CHIP_WORKBOOK,
    FUTURES_HISTORY_COLUMNS,
    LARGE_TRADER_COLUMNS,
    MARKET_HISTORY_COLUMNS,
    MARKET_WORKBOOK,
    PARTICIPANT_COLUMNS,
    futures_history,
    large_trader_history,
    market_history,
    monthly_oi_history,
    night_option_analysis,
    op_history,
    optimization_model,
    option_statistics,
    participant_history,
    reconstructed_model_v6,
    threshold_comparison,
)


MARKET_SHEETS = ("資料表勿動", "歷史資料區", "圖表區", "優化訊號模型")
CHIP_SHEETS = (
    "模型 v6 - 因子身份回測",
    "外資空單性質",
    "分月OI歷史",
    "Data",
    "期貨",
    "外資",
    "自營",
    "法人",
    "選擇權統計",
    "OP 統計",
    "夜盤",
)


def _num(value):
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _fmt(value, decimals=2, percent=False):
    if value is None:
        return ""
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, str):
        return value
    number = _num(value)
    if number is None:
        return str(value)
    suffix = "%" if percent else ""
    if decimals == 0:
        return f"{number:,.0f}{suffix}"
    return f"{number:,.{decimals}f}{suffix}"


def _number_class(value):
    number = _num(value)
    if number is None or number == 0:
        return ""
    return "positive" if number > 0 else "negative"


def _table(rows, columns=None, *, decimals=None, percent=None, empty="無資料", row_class=None):
    rows = list(rows)
    if columns is None:
        keys = []
        for row in rows:
            for key in row:
                if key not in keys:
                    keys.append(key)
        columns = [(key, key) for key in keys]
    decimals = decimals or {}
    percent = set(percent or ())
    header = "".join(f"<th>{escape(str(label))}</th>" for _, label in columns)
    body = []
    for row in rows:
        cells = []
        for key, _label in columns:
            value = row.get(key)
            shown = _fmt(value, decimals.get(key, 2), key in percent)
            cells.append(f'<td class="{_number_class(value)}">{escape(shown)}</td>')
        klass = f' class="{escape(row_class(row))}"' if row_class else ""
        body.append(f"<tr{klass}>{''.join(cells)}</tr>")
    if not body:
        body.append(f'<tr><td class="empty" colspan="{max(1, len(columns))}">{escape(empty)}</td></tr>')
    return (
        '<div class="table-scroll"><table><thead><tr>'
        + header
        + "</tr></thead><tbody>"
        + "".join(body)
        + "</tbody></table></div>"
    )


def _auto_table(rows):
    rows = list(rows)
    return _table(rows)


def _excel_headers(source, workbook, sheet, columns, header_rows=(1, 2)):
    return source.excel_headers(workbook, sheet, columns, header_rows)


def _column_number(column):
    result = 0
    for char in column:
        result = result * 26 + ord(char) - 64
    return result


def _column_letter(index):
    result = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        result = chr(65 + remainder) + result
    return result


def _metric(label, value, detail="", decimals=2):
    return (
        '<div class="metric">'
        f"<span>{escape(label)}</span>"
        f'<strong class="{_number_class(value)}">{escape(_fmt(value, decimals))}</strong>'
        f"<small>{escape(detail)}</small>"
        "</div>"
    )


def _notice(title, body, kind="info"):
    return f'<div class="notice {kind}"><strong>{escape(title)}</strong><span>{escape(body)}</span></div>'


def _combo_chart(title, rows, line_key, bar_series):
    rows = [row for row in rows if _num(row.get(line_key)) is not None]
    if len(rows) < 2:
        return _notice(title, "圖表資料不足", "warn")
    width, height = 820, 360
    left, right, top, bottom = 60, 56, 42, 58
    plot_w, plot_h = width - left - right, height - top - bottom
    line_values = [_num(row[line_key]) for row in rows]
    bar_values = [_num(row.get(key)) or 0 for row in rows for key, _label, _color in bar_series]
    line_lo, line_hi = min(line_values), max(line_values)
    line_pad = max((line_hi - line_lo) * .1, 1)
    line_lo, line_hi = line_lo - line_pad, line_hi + line_pad
    bar_lo, bar_hi = min([0] + bar_values), max([0] + bar_values)
    bar_pad = max((bar_hi - bar_lo) * .12, 1)
    bar_lo, bar_hi = bar_lo - bar_pad, bar_hi + bar_pad

    def x(index):
        return left + (index + .5) * plot_w / len(rows)

    def y_line(value):
        return top + (line_hi - value) * plot_h / (line_hi - line_lo or 1)

    def y_bar(value):
        return top + (bar_hi - value) * plot_h / (bar_hi - bar_lo or 1)

    zero = y_bar(0)
    slot = plot_w / len(rows)
    group_width = min(slot * .72, 34)
    bar_width = max(2, group_width / max(1, len(bar_series)))
    bars = []
    for index, row in enumerate(rows):
        for series_index, (key, _label, color) in enumerate(bar_series):
            value = _num(row.get(key)) or 0
            y_value = y_bar(value)
            bars.append(
                f'<rect x="{x(index)-group_width/2+series_index*bar_width:.1f}" '
                f'y="{min(zero,y_value):.1f}" width="{bar_width:.1f}" '
                f'height="{max(1,abs(zero-y_value)):.1f}" fill="{color}" opacity=".82"/>'
            )
    line = " ".join(f"{x(i):.1f},{y_line(value):.1f}" for i, value in enumerate(line_values))
    step = max(1, len(rows) // 6)
    labels = []
    for index, row in enumerate(rows):
        if index % step and index != len(rows) - 1:
            continue
        label = _fmt(row.get("A") or row.get("date"), 0)
        labels.append(f'<text x="{x(index):.1f}" y="{height-25}" text-anchor="middle">{escape(label[5:] if len(label)>5 else label)}</text>')
    legends = ['<span><i style="background:#4472c4"></i>加權指數</span>']
    legends.extend(f'<span><i style="background:{color}"></i>{escape(label)}</span>' for _key, label, color in bar_series)
    return f"""
      <div class="chart-card">
        <h3>{escape(title)}</h3>
        <svg viewBox="0 0 {width} {height}" role="img" aria-label="{escape(title)}">
          <rect x="{left}" y="{top}" width="{plot_w}" height="{plot_h}" fill="#fff" stroke="#d8ddd9"/>
          <line x1="{left}" y1="{zero:.1f}" x2="{width-right}" y2="{zero:.1f}" stroke="#88918b"/>
          {''.join(bars)}
          <polyline points="{line}" fill="none" stroke="#4472c4" stroke-width="2.5"/>
          {''.join(labels)}
        </svg>
        <div class="legend">{''.join(legends)}</div>
      </div>
    """


def _line_chart(title, rows, series):
    rows = list(rows)
    if len(rows) < 2:
        return _notice(title, "圖表資料不足", "warn")
    width, height = 1100, 390
    left, right, top, bottom = 62, 28, 42, 58
    plot_w, plot_h = width - left - right, height - top - bottom
    values = [_num(row.get(key)) for row in rows for key, _label, _color in series]
    values = [value for value in values if value is not None]
    if not values:
        return _notice(title, "圖表資料不足", "warn")
    low, high = min(values), max(values)
    padding = max((high - low) * .1, 1)
    low, high = low - padding, high + padding

    def x(index):
        return left + index * plot_w / max(1, len(rows) - 1)

    def y(value):
        return top + (high - value) * plot_h / (high - low or 1)

    paths = []
    for key, label, color in series:
        points = " ".join(
            f"{x(i):.1f},{y(_num(row.get(key))):.1f}"
            for i, row in enumerate(rows)
            if _num(row.get(key)) is not None
        )
        paths.append(f'<polyline points="{points}" fill="none" stroke="{color}" stroke-width="2" aria-label="{escape(label)}"/>')
    legends = "".join(f'<span><i style="background:{color}"></i>{escape(label)}</span>' for _key, label, color in series)
    return f"""
      <div class="chart-card wide"><h3>{escape(title)}</h3>
        <svg viewBox="0 0 {width} {height}" role="img" aria-label="{escape(title)}">
          <rect x="{left}" y="{top}" width="{plot_w}" height="{plot_h}" fill="#fff" stroke="#d8ddd9"/>
          <line x1="{left}" y1="{y(0):.1f}" x2="{width-right}" y2="{y(0):.1f}" stroke="#88918b"/>
          {''.join(paths)}
        </svg><div class="legend">{legends}</div>
      </div>
    """


def _raw_market(data):
    blocks = [
        ("期貨日行情", data["futures"], "最後最佳買／賣價、歷史最高／最低：目前來源 schema 未提供；其餘欄位為 TAIFEX 資料。"),
        ("期貨三大法人", data["fut_inst"], "成交與未平倉的口數、契約金額。"),
        ("選擇權三大法人", data["opt_inst"], "成交與未平倉的口數、契約金額。"),
        ("期貨大額交易人", data["fut_large"], "前五／前十大部位與比例。"),
        ("TWSE 三大法人", data["institutional"], "現貨買進、賣出與差額。"),
        ("融資融券", data["margin"], "餘額與增減的原始欄位。"),
        ("大盤融資維持率", data["maintenance"], "全市場融資維持率；由 Astron API 即時讀取。"),
        ("價格指數", data["price_indices"], "全部價格指數，不截斷為 20 筆。"),
        ("選擇權大額交易人", data["opt_large"], "前五／前十大部位與比例。"),
        ("大盤統計", data["market_stats"], "Excel 成交額公式採證券合計(1+6+14+15)。"),
    ]
    return "".join(
        f'<section class="panel"><h2>{escape(title)}</h2><p class="sub">{escape(note)}</p>{_auto_table(rows)}</section>'
        for title, rows, note in blocks
    )


def _raw_chip(data):
    blocks = [
        ("期貨日行情", data["futures"]),
        ("期貨法人（日盤）", data["fut_inst"]),
        ("期貨法人（夜盤）", data["fut_ah"]),
        ("期貨大額交易人", data["fut_large"]),
        ("選擇權法人（日盤）", data["opt_inst"]),
        ("選擇權法人（夜盤）", data["opt_ah"]),
        ("選擇權大額交易人", data["opt_large"]),
        ("TXO 行情", data["option_daily"]),
        ("現貨法人", data["institutional"]),
        ("融資融券", data["margin"]),
    ]
    return "".join(f'<section class="panel"><h2>{escape(title)}</h2>{_auto_table(rows)}</section>' for title, rows in blocks)


def _market_sheet(sheet, selected_date, data, source):
    if sheet == "資料表勿動":
        return _notice("即時資料表", f"查詢日期 {selected_date}；10 組原始資料均由 Astron API 讀取。", "ok") + _raw_market(data)

    history = market_history(source, selected_date)
    if sheet == "歷史資料區":
        columns = _excel_headers(source, MARKET_WORKBOOK, sheet, MARKET_HISTORY_COLUMNS, (1, 2))
        latest = history[-1] if history else {}
        return (
            '<div class="metrics">'
            + _metric("最新日期", latest.get("A"), "API 接續 Excel 歷史基底", 0)
            + _metric("加權收盤", latest.get("B"))
            + _metric("外資現貨（億）", latest.get("G"))
            + _metric("外資期貨淨部位", latest.get("P"))
            + "</div>"
            + _notice("Excel 等效歷史表", "2021-01-04～2026-06-18 使用本機 XLSM 快取值；其後逐日依相同公式由 Astron API 計算並去除重複日期。")
            + _table(history, columns)
        )

    if sheet == "圖表區":
        recent = [dict(row) for row in history[-23:]]
        for row in recent:
            row["M_chart"] = (_num(row.get("M")) or 0) / 1000
            row["S_chart"] = -(_num(row.get("S")) or 0)
        chart_rows = [
            {"A": row["A"], "B": row.get("B"), "C": row.get("G"), "D": row.get("K"), "E": row.get("M_chart"),
             "F": row.get("N"), "G": row.get("O"), "H": row.get("R"), "I": row.get("S_chart")}
            for row in recent
        ]
        return (
            _notice("最近 23 個交易日", "四張圖均由歷史資料區最新 23 列重算，不讀取舊 Excel 圖表快照。")
            + '<div class="charts">'
            + _combo_chart("外資買賣超", recent, "B", (("G", "外資現貨（億）", "#ed5151"),))
            + _combo_chart("資券變化", recent, "B", (("K", "融資增減（億）", "#ed5151"), ("M_chart", "融券增減（千張）", "#38a66b")))
            + _combo_chart("外資期貨部位", recent, "B", (("N", "外資多單", "#ed5151"), ("O", "外資空單", "#38a66b")))
            + _combo_chart("外資選擇權", recent, "B", (("R", "外資買權（億）", "#ed5151"), ("S_chart", "外資賣權反向（億）", "#38a66b")))
            + "</div>"
            + _table(chart_rows, [(key, label) for key, label in zip("ABCDEFGHI", ("日期", "加權", "外資", "資增減", "券增減/千", "期貨多", "期貨空", "買權", "賣權反向"))])
        )

    model = optimization_model(history)
    today = model["today"]
    factors = [
        {"factor": name, "column": column, "value": today.get(column), "score": today.get(column + "_score"), "direction": direction}
        for name, column, direction in (
            ("融資增減", "K", "反向"), ("外資期貨淨部位增減", "Q", "同向"), ("外資現貨", "G", "同向"),
            ("自營商賣權 OI 金額", "U", "同向"), ("外資買權 OI 金額", "R", "同向"), ("選擇權組合", "V", "同向")
        )
    ]
    sensitivity = threshold_comparison(history)
    detail_columns = [("date", "日期"), ("close", "收盤")]
    for column in ("K", "Q", "G", "U", "R", "V"):
        detail_columns.extend(((column, column), (column + "_score", column + "分")))
    detail_columns.extend((("bull", "多方分"), ("bear", "空方分"), ("total", "總分"), ("signal", "訊號"), ("return_1d", "未來1日%"), ("return_5d", "未來5日%")))
    return (
        '<div class="metrics">'
        + _metric("模型日期", today.get("date"), "最近完整交易日", 0)
        + _metric("總分", today.get("total"), today.get("signal") or "", 0)
        + _metric("多方分", today.get("bull"), "正分合計", 0)
        + _metric("空方分", today.get("bear"), "負分絕對值合計", 0)
        + "</div>"
        + _notice("Excel 六因子模型", "每個因子使用含當日最近 252 個交易日 PERCENTILE.INC；P90/P75/P25/P10 對應 +2/+1/-1/-2，融資增減 K 反向。")
        + '<section class="panel"><h2>今日因子拆解</h2>'
        + _table(factors, (("factor", "因子"), ("column", "Excel欄"), ("value", "值"), ("score", "分數"), ("direction", "方向")))
        + "</section>"
        + '<section class="panel two-col"><div><h2>訊號回測</h2>'
        + _table(model["summary"], (("signal", "訊號"), ("samples", "樣本"), ("avg_1d", "1日平均%"), ("win_1d", "1日勝率%"), ("avg_5d", "5日平均%"), ("win_5d", "5日勝率%")))
        + '</div><div><h2>門檻敏感度重算</h2><p class="sub">Excel 原表此區是靜態研究文字；下列為用同一逐日算法重新計算，並非沿用舊靜態數字。</p>'
        + _table(sensitivity, (("threshold", "門檻"), ("strong_bull_win", "強多5日勝率"), ("bull_win", "偏多5日勝率"), ("bear_win", "偏空5日勝率"), ("strong_bear_win", "強空5日勝率"), ("today_score", "今日分"), ("today", "今日訊號")))
        + "</div></section>"
        + _notice("驗證方式", "6/18 以前逐格比對本機 Excel 快照；6/19 起由 Astron API 欄位重算。未來報酬尚未發生時保持空值，回測範圍動態延伸。", "ok")
        + '<section class="panel"><h2>逐日因子明細</h2>'
        + _table(model["details"], detail_columns)
        + "</section>"
    )


def _chip_histories(selected_date, source):
    futures = futures_history(source, selected_date)
    foreign = participant_history(source, selected_date, "外資")
    dealer = participant_history(source, selected_date, "自營")
    large = large_trader_history(source, selected_date)
    return futures, foreign, dealer, large


def _chip_sheet(sheet, selected_date, data, source):
    if sheet == "Data":
        return _notice("即時 Data", f"查詢日期 {selected_date}；資料均由 Astron API 讀取，不依賴 PostgreSQL 或 Excel RefreshAll。", "ok") + _raw_chip(data)

    if sheet == "分月OI歷史":
        rows = monthly_oi_history(source, selected_date)
        return (
            _notice("分月 OI", "以 TX 一般交易時段、YYYYMM 月契約聚合；近月按當日最早有效月份判定，跨結算日依契約月份連續性處理。")
            + _table(rows, (("date", "日期"), ("near_month", "近月"), ("near_oi", "近月OI"), ("later_oi", "遠月OI"), ("monthly_oi", "全部月契約OI"), ("weekly_oi", "週契約OI"), ("all_oi", "全部OI"), ("near_change", "近月增減"), ("later_change", "遠月增減"), ("roll_ratio", "Roll Ratio"), ("source", "來源")))
        )

    if sheet == "選擇權統計":
        rows = option_statistics(data["opt_inst"], data["fut_inst"])
        return (
            _notice("Excel 選擇權換算", "平均成本=OI契約金額×1000/(OI口數×50)；價值(億)=契約金額/100000；約當大台=OI口數×平均成本/1000。")
            + _table(rows, (("participant", "身份"), ("call_put", "買賣權"), ("long_volume", "多方OI"), ("long_cost", "多方平均成本"), ("long_value", "多方價值(億)"), ("short_volume", "空方OI"), ("short_cost", "空方平均成本"), ("short_value", "空方價值(億)"), ("net_volume", "淨OI"), ("net_value", "淨價值(億)"), ("net_equiv", "約當大台"), ("futures_net", "期貨淨部位"), ("option_net_equiv", "選擇權淨約當"), ("total_position", "總部位")))
        )

    if sheet == "夜盤":
        rows = night_option_analysis(data["opt_ah"])
        return (
            _notice("夜盤法人", "官方夜盤資料的 OI 欄位為空；本頁只用成交口數與契約金額。平均權利金=成交金額×1000/(口數×50)。", "warn")
            + '<section class="panel"><h2>期貨夜盤</h2>'
            + _auto_table(data["fut_ah"])
            + '</section><section class="panel"><h2>選擇權夜盤近遠判讀</h2>'
            + _table(rows, (("product_name", "契約"), ("call_put", "買賣權"), ("investor_type", "身份"), ("long_volume", "多方成交"), ("long_amount", "多方金額"), ("long_cost", "多方平均權利金"), ("short_volume", "空方成交"), ("short_amount", "空方金額"), ("short_cost", "空方平均權利金"), ("net_volume", "淨口數"), ("classification", "近遠判讀")))
            + "</section>"
        )

    futures, foreign, dealer, large = _chip_histories(selected_date, source)

    if sheet == "期貨":
        columns = _excel_headers(source, CHIP_WORKBOOK, sheet, FUTURES_HISTORY_COLUMNS, (1,))
        return _notice("期貨 Excel 衍生欄", "價、量、OI 增減與八態分類均依上一交易日計算；跨結算不再盲目跨兩列引用。") + _table(futures, columns)

    if sheet in ("外資", "自營"):
        rows = foreign if sheet == "外資" else dealer
        columns = _excel_headers(source, CHIP_WORKBOOK, sheet, PARTICIPANT_COLUMNS, (1, 2))
        return _notice(f"{sheet}部位", "期貨部位=TX+MTX/4+TMF/20；選擇權 CALL/PUT 多空 OI 與逐日變化依 Excel 欄位順序重算。") + _table(rows, columns)

    if sheet == "法人":
        columns = _excel_headers(source, CHIP_WORKBOOK, sheet, LARGE_TRADER_COLUMNS, (1, 2))
        return _notice("大額交易人", "前五／前十大、多空比例、市場 OI、特殊法人與逐日變化均由 TAIFEX 大額交易人表重算。") + _table(large, columns)

    if sheet == "OP 統計":
        rows = op_history(source, selected_date, foreign, dealer)
        columns = (("A", "日期"), ("B", "期貨"), ("C", "自營總部位"), ("D", "外資總部位"), ("E", "BC"), ("F", "SC"), ("G", "CALL"), ("H", "BP"), ("I", "SP"), ("J", "PUT"), ("K", "NET"))
        series = (("B", "期貨", "#4472c4"), ("C", "自營總部位", "#8e44ad"), ("D", "外資總部位", "#e67e22"), ("E", "BC", "#e74c3c"), ("F", "SC", "#2ecc71"), ("G", "CALL", "#c0392b"), ("K", "NET", "#34495e"))
        return _notice("OP 統計", "外資／自營總部位=TX+MTX/4＋選擇權淨約當大台；圖表固定最近 23 個交易日。") + _line_chart("OP 最近 23 日七序列", rows[-23:], series) + _table(rows, columns)

    if sheet == "外資空單性質":
        current = foreign[-1] if foreign else {}
        prior = foreign[-2] if len(foreign) > 1 else {}
        oi_rows = monthly_oi_history(source, selected_date)
        oi = oi_rows[-1] if oi_rows else {}
        spot20 = sum((_num(row.get("V")) or 0) for row in futures[-20:])
        net = _num(current.get("K")) or 0
        net_change = _num(current.get("L")) or 0
        if net >= 0:
            nature = "非空單主導"
        elif spot20 > 0:
            nature = "現貨偏買、期貨偏空：較接近避險／套利"
        elif net_change < 0:
            nature = "現貨與期貨同步偏空：方向性空方風險較高"
        else:
            nature = "空單回補中"
        evidence = [
            {"item": "外資期貨淨部位", "value": net, "method": "TX+MTX/4"},
            {"item": "淨部位日增減", "value": net_change, "method": "今日淨部位-前日"},
            {"item": "期現貨基差", "value": current.get("F"), "method": "TX近月-加權指數"},
            {"item": "外資現貨20日累計(億)", "value": spot20, "method": "最近20交易日外資現貨買賣超"},
            {"item": "近月OI", "value": oi.get("near_oi"), "method": "TX近月月契約"},
            {"item": "換月比率", "value": oi.get("roll_ratio"), "method": "遠月增加/近月減少"},
            {"item": "前日外資淨部位", "value": prior.get("K"), "method": "交叉檢查日增減"},
        ]
        return (
            _notice("重建報告（非原始演算法）", "原 Excel 此頁只有硬編碼結論，沒有公式/VBA；以下用頁面可見欄位建立可稽核判讀，不能宣稱與原作者私有模型完全相同。", "warn")
            + '<div class="metrics">' + _metric("判讀", nature, "規則顯示於下方", 0) + _metric("外資淨部位", net, "TX+MTX/4", 0) + _metric("日增減", net_change, "負值=加空", 0) + _metric("現貨20日(億)", spot20, "正值=偏買") + "</div>"
            + '<section class="panel"><h2>驗證證據</h2>' + _table(evidence, (("item", "檢查項目"), ("value", "值"), ("method", "驗證方式"))) + "</section>"
        )

    model = reconstructed_model_v6(source, selected_date, futures, foreign, dealer, large)
    today = model["today"]
    factor_rows = [
        {"factor": key, "z": value, "trigger": abs(value) > 1.5 if value is not None else None}
        for key, value in today.get("factors", {}).items()
    ]
    return (
        _notice("依 Excel 可見因子定義重建", "原 Excel 本頁是硬編碼文字，沒有完整公式/VBA。此版明確採 f1/f28 20日Z、f5/f16/f18 60日Z、|Z|>1.5，結果可重算但不冒充原作者未提供的完整算法。", "warn")
        + '<div class="metrics">'
        + _metric("模型日期", today.get("date"), "最近完整交易日", 0)
        + _metric("因子身份", today.get("identity"), "觸發 |Z|>1.5", 0)
        + _metric("連續天數", model["stats"].get("streak"), "同一身份", 0)
        + _metric("歷史樣本", model["stats"].get("samples"), "同一身份", 0)
        + "</div>"
        + '<section class="panel two-col"><div><h2>今日因子</h2>'
        + _table(factor_rows, (("factor", "因子"), ("z", "Z分數"), ("trigger", "是否觸發")))
        + '</div><div><h2>同身份績效</h2>'
        + _table([model["stats"]], (("samples", "樣本"), ("avg_5", "5日平均%"), ("win_5", "5日勝率%"), ("worst_5", "5日最差%"), ("best_5", "5日最好%"), ("avg_10", "10日平均%"), ("avg_20", "20日平均%")))
        + "</div></section>"
        + '<section class="panel"><h2>因子身份排名</h2>'
        + _table(model["rankings"], (("identity", "因子身份"), ("samples", "樣本"), ("win_5", "5日勝率%"), ("avg_5", "5日平均%")))
        + "</section>"
    )


def _styles():
    return """
    :root{--green:#217346;--green2:#185c37;--bg:#f5f6f3;--line:#d8ddd9;--ink:#202621;--muted:#68736b;--red:#b23b34;--blue:#2d68a3;--amber:#9a6b16}
    *{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font-family:"Segoe UI","Microsoft JhengHei",Arial,sans-serif}
    header{position:sticky;top:0;z-index:20;background:#fff;border-bottom:1px solid var(--line);box-shadow:0 1px 5px #0001}
    .ribbon{background:var(--green);color:#fff;padding:10px 16px;display:flex;gap:14px;align-items:center;justify-content:space-between;flex-wrap:wrap}
    .title h1{font-size:18px;margin:0}.title p{margin:3px 0 0;font-size:12px;color:#dcece2}
    .controls,.workbooks,.sheet-tabs{display:flex;gap:5px;align-items:center;flex-wrap:wrap}.workbook,.legacy{color:#fff;border:1px solid #ffffff66;padding:6px 10px;border-radius:3px;text-decoration:none;font-size:13px}.workbook.active{background:#fff;color:var(--green2)}
    select,.controls button{padding:6px 8px;border:1px solid #ffffff88;border-radius:3px}.controls button{background:#fff;color:var(--green2);cursor:pointer}.sheet-tabs{padding:7px 14px 0;background:#e9ece9}.sheet-tab{padding:7px 10px;background:#f4f5f4;border:1px solid #cbd1cc;border-bottom:0;border-radius:3px 3px 0 0;text-decoration:none;color:#333;font-size:13px}.sheet-tab.active{background:#fff;box-shadow:inset 0 -3px 0 var(--green);font-weight:600}
    main{padding:16px;max-width:1800px;margin:auto}.metrics{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:10px;margin-bottom:12px}.metric{background:#fff;border:1px solid var(--line);border-radius:7px;padding:12px;min-height:88px}.metric span{display:block;font-size:12px;color:var(--muted)}.metric strong{display:block;font-size:22px;margin:7px 0 4px;overflow-wrap:anywhere}.metric small{font-size:12px;color:var(--muted)}
    .notice{display:flex;gap:12px;align-items:baseline;background:#edf4fa;border-left:4px solid var(--blue);padding:10px 12px;margin:0 0 12px}.notice span{font-size:13px;color:#4f5d66}.notice.warn{background:#fff5df;border-color:#d5982b}.notice.ok{background:#eaf6ee;border-color:var(--green)}
    .panel{background:#fff;border:1px solid var(--line);border-radius:7px;padding:12px;margin:0 0 14px}.panel h2,.chart-card h3{font-size:16px;margin:0 0 8px}.sub{font-size:12px;color:var(--muted);margin:0 0 9px}.two-col{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:14px}.two-col>div{min-width:0}.two-col .table-scroll{max-width:100%}
    .table-scroll{max-height:69vh;overflow:auto;border:1px solid var(--line)}table{border-collapse:collapse;width:max-content;min-width:100%;font-size:12px}th,td{border:1px solid #e2e6e3;padding:5px 7px;white-space:nowrap;text-align:right}th{position:sticky;top:0;z-index:2;background:#eef1ee;color:#303a33}th:first-child,td:first-child{text-align:left}tbody tr:hover td{background:#f3f8f4}.positive{color:var(--red)}.negative{color:var(--green2)}.empty{text-align:center!important;color:var(--muted);padding:25px}
    .charts{display:grid;grid-template-columns:1fr 1fr;gap:12px}.chart-card{background:#fff;border:1px solid var(--line);border-radius:7px;padding:10px}.chart-card.wide{margin-bottom:14px}.chart-card svg{width:100%;height:auto}.chart-card text{font-size:11px;fill:#536057}.legend{display:flex;justify-content:center;gap:14px;flex-wrap:wrap;font-size:12px}.legend i{display:inline-block;width:12px;height:4px;margin-right:4px;vertical-align:middle}
    @media(max-width:1000px){.metrics,.charts,.two-col{grid-template-columns:1fr}.ribbon{align-items:flex-start}.sheet-tabs{overflow-x:auto;flex-wrap:nowrap}.sheet-tab{white-space:nowrap}}
    """


def render_live_page(workbook, sheet, selected_date, dates, data, source):
    workbook = "chip" if workbook == "chip" else "market"
    sheets = CHIP_SHEETS if workbook == "chip" else MARKET_SHEETS
    sheet = sheet if sheet in sheets else sheets[0]
    label = "籌碼分析" if workbook == "chip" else "大盤檢查表"
    content = _chip_sheet(sheet, selected_date, data, source) if workbook == "chip" else _market_sheet(sheet, selected_date, data, source)
    workbook_links = "".join(
        f'<a class="workbook {"active" if key == workbook else ""}" href="/?{urlencode({"mode":"summary","workbook":key})}">{name}</a>'
        for key, name in (("market", "大盤檢查表"), ("chip", "籌碼分析"))
    )
    sheet_links = "".join(
        f'<a class="sheet-tab {"active" if name == sheet else ""}" href="/?{urlencode({"mode":"summary","workbook":workbook,"sheet":name,"date":selected_date})}">{escape(name)}</a>'
        for name in sheets
    )
    date_options = "".join(
        f'<option value="{row["date"]}" {"selected" if str(row["date"]) == str(selected_date) else ""}>{row["date"]}</option>'
        for row in dates
    )
    return f"""<!doctype html><html lang="zh-Hant"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{escape(label)} · {escape(sheet)}</title><style>{_styles()}</style></head>
    <body><header><div class="ribbon"><div class="title"><h1>{escape(label)} / {escape(sheet)}</h1><p>Excel 等效即時版 · Astron API · 資料基準日 {escape(str(selected_date))}</p></div><div class="controls"><div class="workbooks">{workbook_links}</div><form method="get"><input type="hidden" name="mode" value="summary"><input type="hidden" name="workbook" value="{workbook}"><input type="hidden" name="sheet" value="{escape(sheet)}"><select name="date">{date_options}</select><button type="submit">切換</button></form><a class="legacy" href="/api-status">API連線</a><a class="legacy" href="/?{urlencode({"mode":"excel","workbook":workbook,"sheet":sheet})}">原始 Excel 快照</a></div></div><nav class="sheet-tabs">{sheet_links}</nav></header><main>{content}</main></body></html>"""
