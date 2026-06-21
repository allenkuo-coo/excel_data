import os
import sys
from datetime import date
from pathlib import Path
from urllib.parse import urlencode

import requests
from dotenv import load_dotenv
from flask import Flask, request


BASE_DIR = Path(__file__).resolve().parent
PROJECT_DIR = BASE_DIR.parent / "crawlers_v2"
ENV_PATH = PROJECT_DIR / ".env"
DEFAULT_API_BASE_URL = "https://api2.astronx.ai/api"
API_PAGE_SIZE = 1000

_api_session = requests.Session()

app = Flask(__name__)

WORKBOOK_FILES = {
    "market": "大盤檢查表.xlsm",
    "chip": "籌碼分析.xlsm",
}

WORKBOOK_LABELS = {
    "market": "大盤檢查表",
    "chip": "籌碼分析",
}


def api_config():
    load_dotenv(ENV_PATH)
    return {
        "base_url": os.getenv("ASTRONX_API_BASE_URL", DEFAULT_API_BASE_URL).rstrip("/"),
        "api_key": os.getenv("ASTRONX_API_KEY") or os.getenv("SQL_API_KEY") or os.getenv("API_KEY"),
        "timeout": float(os.getenv("ASTRONX_API_TIMEOUT", "30")),
    }


def api_rows(table, select=None, filters=None, order=None, limit=None):
    cfg = api_config()
    if not cfg["api_key"]:
        raise RuntimeError(
            "Missing API key. Set ASTRONX_API_KEY in the environment or in "
            f"{ENV_PATH}."
        )

    params = {}
    if select:
        params["select"] = select
    if filters:
        params.update(filters)
    if order:
        params["order"] = order

    headers = {
        "Accept": "application/json",
        "X-API-Key": cfg["api_key"],
    }
    url = f"{cfg['base_url']}/{table.strip('/')}"

    rows = []
    offset = 0
    while True:
        page_limit = API_PAGE_SIZE if limit is None else min(API_PAGE_SIZE, limit - len(rows))
        if page_limit <= 0:
            break
        page_params = dict(params)
        page_params["limit"] = str(page_limit)
        if offset:
            page_params["offset"] = str(offset)

        resp = _api_session.get(url, params=page_params, headers=headers, timeout=cfg["timeout"])
        try:
            resp.raise_for_status()
        except requests.HTTPError as exc:
            raise RuntimeError(f"API request failed for {table}: {resp.text[:500]}") from exc

        page = resp.json()
        if not isinstance(page, list):
            raise RuntimeError(f"API returned non-list response for {table}: {page!r}")
        rows.extend(page)
        if len(page) < page_limit or (limit is not None and len(rows) >= limit):
            break
        offset += len(page)

    return rows


def eq(value):
    return f"eq.{value}"


def in_list(values):
    return "in.(" + ",".join(str(value) for value in values) + ")"


def fmt(value, decimals=0):
    if value is None:
        return ""
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, str):
        return value
    try:
        num = float(value)
    except (TypeError, ValueError):
        return str(value)
    if abs(num) >= 1000 or decimals == 0:
        return f"{num:,.0f}"
    return f"{num:,.{decimals}f}"


def cls_num(value):
    try:
        num = float(value)
    except (TypeError, ValueError):
        return ""
    if num > 0:
        return "pos"
    if num < 0:
        return "neg"
    return ""


def html_escape(value):
    if value is None:
        return ""
    return (
        str(value)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def cell_style_attr(cell):
    styles = []
    fill_color = cell.get("fill_color")
    font_color = cell.get("font_color")
    if fill_color:
        styles.append(f"background-color:{html_escape(fill_color)}")
    if font_color:
        styles.append(f"color:{html_escape(font_color)}")
    if cell.get("font_bold"):
        styles.append("font-weight:600")
    return f" style=\"{';'.join(styles)}\"" if styles else ""


def render_table(rows, columns=None, limit=None, numeric=None):
    rows = rows[:limit] if limit else rows
    if not columns:
        columns = list(rows[0].keys()) if rows else []
    numeric = set(numeric or [])
    head = "".join(f"<th>{html_escape(label)}</th>" for _, label in columns)
    body = []
    for row in rows:
        cells = []
        for key, _ in columns:
            value = row.get(key)
            klass = cls_num(value) if key in numeric else ""
            shown = fmt(value, 2) if key in numeric else fmt(value)
            cells.append(f"<td class=\"{klass}\">{html_escape(shown)}</td>")
        body.append("<tr>" + "".join(cells) + "</tr>")
    if not body:
        body.append(f"<tr><td colspan=\"{len(columns) or 1}\" class=\"muted\">No data</td></tr>")
    return f"<div class=\"tablewrap\"><table><thead><tr>{head}</tr></thead><tbody>{''.join(body)}</tbody></table></div>"


def sparkline(rows, value_key, label_key="date", color="#2f7d5f"):
    values = [float(r[value_key]) for r in rows if r.get(value_key) is not None]
    if len(values) < 2:
        return "<div class=\"empty-chart\">No chart data</div>"
    width, height, pad = 560, 120, 12
    lo, hi = min(values), max(values)
    span = hi - lo or 1
    points = []
    filtered = [r for r in rows if r.get(value_key) is not None]
    for i, row in enumerate(filtered):
        x = pad + i * ((width - pad * 2) / max(1, len(filtered) - 1))
        y = height - pad - ((float(row[value_key]) - lo) / span) * (height - pad * 2)
        points.append(f"{x:.1f},{y:.1f}")
    first = html_escape(filtered[0].get(label_key))
    last = html_escape(filtered[-1].get(label_key))
    return f"""
    <svg class="spark" viewBox="0 0 {width} {height}" role="img" aria-label="trend">
      <line x1="{pad}" y1="{height-pad}" x2="{width-pad}" y2="{height-pad}" class="axis"/>
      <polyline points="{' '.join(points)}" fill="none" stroke="{color}" stroke-width="3"/>
      <text x="{pad}" y="{height-2}" class="axis-label">{first}</text>
      <text x="{width-pad}" y="{height-2}" class="axis-label" text-anchor="end">{last}</text>
    </svg>
    """


def bar_chart(rows, label_key, value_key):
    vals = []
    for row in rows:
        try:
            vals.append((str(row.get(label_key)), float(row.get(value_key) or 0)))
        except ValueError:
            continue
    if not vals:
        return "<div class=\"empty-chart\">No chart data</div>"
    max_abs = max(abs(v) for _, v in vals) or 1
    bars = []
    for label, value in vals:
        width = abs(value) / max_abs * 100
        side = "pos" if value >= 0 else "neg"
        bars.append(
            f"<div class=\"barrow\"><span>{html_escape(label)}</span>"
            f"<div class=\"bartrack\"><i class=\"{side}\" style=\"width:{width:.1f}%\"></i></div>"
            f"<b class=\"{side}\">{fmt(value)}</b></div>"
        )
    return "<div class=\"bars\">" + "".join(bars) + "</div>"


def get_dates():
    return api_rows(
        "tw_twse_market_statistics",
        select="date",
        filters={"category": eq("1.一般股票")},
        order="date.desc",
        limit=90,
    )


def latest_date():
    rows = get_dates()
    return rows[0]["date"] if rows else None


def investor_sort_key(row):
    rank = {
        "Foreign_Investor": 0,
        "Investment_Trust": 1,
        "Dealer_self": 2,
        "Dealer_Hedging": 3,
        "total": 9,
    }
    investor_type = row.get("investor_type")
    return (rank.get(investor_type, 8), str(investor_type or ""))


def fill_diff_amount(rows):
    for row in rows:
        if row.get("diff_amount") is None:
            row["diff_amount"] = float(row.get("buy_amount") or 0) - float(row.get("sell_amount") or 0)
    return rows


def workbook_data(selected_date):
    d = selected_date
    price_indices = api_rows(
        "tw_twse_price_indices",
        select="index_name,close,change_sign,change,change_pct,note",
        filters={"date": eq(d)},
        order="index_name.asc",
    )
    price_indices.sort(key=lambda row: (row.get("index_name") != "發行量加權股價指數", str(row.get("index_name") or "")))

    market_stats = api_rows(
        "tw_twse_market_statistics",
        select="category,amount,volume,transactions",
        filters={"date": eq(d)},
        order="category.asc",
    )
    institutional = api_rows(
        "tw_stock_total_institutional_investors",
        select="investor_type,buy_amount,sell_amount,diff_amount",
        filters={"date": eq(d)},
    )
    institutional = sorted(fill_diff_amount(institutional), key=investor_sort_key)

    margin = api_rows(
        "tw_stock_total_margin_purchase_short_sale",
        select="margin_type,buy_volume,sell_volume,cash_repayment,prev_balance,balance",
        filters={"date": eq(d)},
        order="margin_type.asc",
    )
    maintenance = api_rows(
        "tw_total_exchange_margin_maintenance",
        select="margin_maintenance_ratio",
        filters={"date": eq(d)},
    )
    futures = api_rows(
        "tw_futures_daily_price",
        select="futures_id,contract_month,trading_session,open,high,low,close,spread,change_percent,volume,settlement_price,open_interest",
        filters={"date": eq(d), "futures_id": in_list(["TX", "MTX", "TMF", "TE", "TF"])},
        order="futures_id.asc,contract_month.asc,trading_session.asc",
        limit=80,
    )
    fut_inst = api_rows(
        "tw_futures_institutional_investors",
        select="product_name,investor_type,long_deal_volume,short_deal_volume,net_volume,long_oi_volume,short_oi_volume,net_oi",
        filters={"date": eq(d), "product_name": in_list(["TX", "MTX", "TE", "TF", "TMF"])},
        order="product_name.asc,investor_type.asc",
    )
    fut_ah = api_rows(
        "tw_futures_institutional_investors_after_hours",
        select="product_name,investor_type,long_deal_volume,short_deal_volume,net_volume,long_oi_volume,short_oi_volume,net_oi",
        filters={"date": eq(d)},
        order="product_name.asc,investor_type.asc",
    )
    fut_large = api_rows(
        "tw_futures_open_interest_large_traders",
        select="product_name,contract_type,buy_top5_oi,sell_top5_oi,buy_top10_oi,sell_top10_oi,market_oi",
        filters={"date": eq(d)},
        order="product_name.asc,contract_type.asc",
    )
    opt_inst = api_rows(
        "tw_option_institutional_investors",
        select="product_name,call_put,investor_type,long_deal_volume,short_deal_volume,net_volume,long_oi_volume,short_oi_volume,net_oi",
        filters={"date": eq(d)},
        order="product_name.asc,call_put.asc,investor_type.asc",
    )
    opt_ah = api_rows(
        "tw_option_institutional_investors_after_hours",
        select="product_name,call_put,investor_type,long_deal_volume,short_deal_volume,net_volume,long_oi_volume,short_oi_volume,net_oi",
        filters={"date": eq(d)},
        order="product_name.asc,call_put.asc,investor_type.asc",
    )
    opt_large = api_rows(
        "tw_option_open_interest_large_traders",
        select="product_name,call_put,contract_type,buy_top5_oi,sell_top5_oi,buy_top10_oi,sell_top10_oi,market_oi",
        filters={"date": eq(d)},
        order="product_name.asc,call_put.asc,contract_type.asc",
    )
    option_daily = api_rows(
        "tw_option_daily",
        select="option_id,contract_month,strike_price,call_put,trading_session,close,volume,settlement_price,open_interest",
        filters={"date": eq(d), "option_id": eq("TXO")},
        order="volume.desc.nullslast",
        limit=40,
    )
    history = api_rows(
        "tw_twse_price_indices",
        select="date,close,change_pct",
        filters={"index_name": eq("發行量加權股價指數")},
        order="date.desc",
        limit=45,
    )
    history_dates = [row["date"] for row in history]
    stock_amount_rows = api_rows(
        "tw_twse_market_statistics",
        select="date,amount",
        filters={"date": in_list(history_dates), "category": eq("1.一般股票")},
        order="date.desc",
        limit=len(history_dates),
    ) if history_dates else []
    stock_amount_by_date = {row["date"]: row.get("amount") for row in stock_amount_rows}
    for row in history:
        row["stock_amount"] = stock_amount_by_date.get(row["date"])
    history = list(reversed(history))
    oi_history = api_rows(
        "tw_futures_daily_price",
        select="date,contract_month,close,volume,open_interest",
        filters={"futures_id": eq("TX"), "trading_session": eq("position")},
        order="date.desc,contract_month.asc",
        limit=120,
    )
    return {
        "price_indices": price_indices,
        "market_stats": market_stats,
        "institutional": institutional,
        "margin": margin,
        "maintenance": maintenance,
        "futures": futures,
        "fut_inst": fut_inst,
        "fut_ah": fut_ah,
        "fut_large": fut_large,
        "opt_inst": opt_inst,
        "opt_ah": opt_ah,
        "opt_large": opt_large,
        "option_daily": option_daily,
        "history": history,
        "oi_history": oi_history,
    }


def first(rows, key=None, value=None):
    for row in rows:
        if key is None or value is None or row.get(key) == value:
            return row
    return {}


def is_foreign_futures(row):
    investor_type = str(row.get("investor_type") or "")
    return investor_type == "Foreign_Investor" or "外資" in investor_type


def build_signals(data):
    taiex = first(data["price_indices"], "index_name", "發行量加權股價指數")
    total_inst = first(data["institutional"], "investor_type", "total")
    foreign = first(data["institutional"], "investor_type", "Foreign_Investor")
    margin_balance = sum(float(r.get("balance") or 0) for r in data["margin"])
    tx_foreign = first(
        [r for r in data["fut_inst"] if r.get("product_name") == "TX" and is_foreign_futures(r)],
    )
    tx_large = first(data["fut_large"], "product_name", "臺股期貨")
    items = [
        {
            "factor": "TAIEX",
            "value": taiex.get("change_pct"),
            "state": "risk-on" if float(taiex.get("change_pct") or 0) > 0 else "risk-off",
        },
        {
            "factor": "三大法人合計",
            "value": total_inst.get("diff_amount"),
            "state": "buy" if float(total_inst.get("diff_amount") or 0) > 0 else "sell",
        },
        {
            "factor": "外資現貨",
            "value": foreign.get("diff_amount"),
            "state": "buy" if float(foreign.get("diff_amount") or 0) > 0 else "sell",
        },
        {
            "factor": "融資融券餘額合計",
            "value": margin_balance,
            "state": "leverage",
        },
        {
            "factor": "外資 TX 未平倉淨部位",
            "value": tx_foreign.get("net_oi"),
            "state": "long" if float(tx_foreign.get("net_oi") or 0) > 0 else "short",
        },
        {
            "factor": "TX 大額前十大買賣差",
            "value": (float(tx_large.get("buy_top10_oi") or 0) - float(tx_large.get("sell_top10_oi") or 0)),
            "state": "long" if (float(tx_large.get("buy_top10_oi") or 0) - float(tx_large.get("sell_top10_oi") or 0)) > 0 else "short",
        },
    ]
    return items


def metric(label, value, sub="", numeric=False):
    klass = cls_num(value) if numeric else ""
    shown = fmt(value, 2) if numeric else fmt(value)
    return f"<div class=\"metric\"><span>{html_escape(label)}</span><strong class=\"{klass}\">{html_escape(shown)}</strong><small>{html_escape(sub)}</small></div>"


def page(workbook, selected_date, dates, data):
    taiex = first(data["price_indices"], "index_name", "發行量加權股價指數")
    stock_amount = first(data["market_stats"], "category", "1.一般股票")
    total_inst = first(data["institutional"], "investor_type", "total")
    maintenance = data["maintenance"][0] if data["maintenance"] else {}
    signals = build_signals(data)
    foreign_fut_inst = [r for r in data["fut_inst"] if is_foreign_futures(r)]

    date_options = "".join(
        f"<option value=\"{row['date']}\" {'selected' if str(row['date']) == str(selected_date) else ''}>{row['date']}</option>"
        for row in dates
    )
    workbook_buttons = f"""
      <a class="wb {'active' if workbook == 'market' else ''}" href="/?workbook=market&date={selected_date}">大盤檢查表</a>
      <a class="wb {'active' if workbook == 'chip' else ''}" href="/?workbook=chip&date={selected_date}">籌碼分析</a>
    """

    common_raw = f"""
    <section id="raw" class="band">
      <h2>資料表勿動 / Data</h2>
      <div class="grid two">
        <div><h3>大盤統計資訊</h3>{render_table(data['market_stats'], [('category','成交統計'),('amount','成交金額'),('volume','成交股數'),('transactions','成交筆數')], numeric=['amount','volume','transactions'])}</div>
        <div><h3>價格指數</h3>{render_table(data['price_indices'], [('index_name','指數'),('close','收盤'),('change_sign','+/-'),('change','漲跌'),('change_pct','%'),('note','註記')], limit=20, numeric=['close','change','change_pct'])}</div>
      </div>
    </section>
    """

    market_sections = f"""
    {common_raw}
    <section id="history" class="band">
      <h2>歷史資料區</h2>
      <div class="grid two">
        <div><h3>TAIEX 收盤走勢</h3>{sparkline(data['history'], 'close')}</div>
        <div><h3>一般股票成交金額</h3>{sparkline(data['history'], 'stock_amount', color='#8a5a2b')}</div>
      </div>
      {render_table(data['history'], [('date','日期'),('close','加權收盤'),('change_pct','漲跌%'),('stock_amount','一般股票成交金額')], numeric=['close','change_pct','stock_amount'])}
    </section>
    <section id="charts" class="band">
      <h2>圖表區</h2>
      <div class="grid two">
        <div><h3>三大法人買賣差額</h3>{bar_chart(data['institutional'], 'investor_type', 'diff_amount')}</div>
        <div><h3>模型訊號</h3>{render_table(signals, [('factor','因子'),('value','值'),('state','狀態')], numeric=['value'])}</div>
      </div>
    </section>
    <section id="model" class="band">
      <h2>優化訊號模型</h2>
      <div class="grid two">
        <div><h3>期貨法人</h3>{render_table(data['fut_inst'], [('product_name','契約'),('investor_type','身份'),('net_volume','成交淨口'),('net_oi','未平倉淨口')], limit=30, numeric=['net_volume','net_oi'])}</div>
        <div><h3>選擇權法人</h3>{render_table(data['opt_inst'], [('product_name','契約'),('call_put','CP'),('investor_type','身份'),('net_volume','成交淨口'),('net_oi','未平倉淨口')], limit=30, numeric=['net_volume','net_oi'])}</div>
      </div>
    </section>
    """

    chip_sections = f"""
    <section id="modelv6" class="band">
      <h2>模型 v6 - 因子身份回測</h2>
      <div class="grid two">
        <div><h3>因子矩陣</h3>{render_table(signals, [('factor','因子'),('value','值'),('state','狀態')], numeric=['value'])}</div>
        <div><h3>TAIEX 近 45 日</h3>{sparkline(data['history'], 'close')}</div>
      </div>
    </section>
    <section id="foreign-short" class="band">
      <h2>外資空單性質</h2>
      {render_table(foreign_fut_inst, [('product_name','契約'),('long_oi_volume','多方未平倉'),('short_oi_volume','空方未平倉'),('net_oi','淨未平倉')], numeric=['long_oi_volume','short_oi_volume','net_oi'])}
    </section>
    <section id="oi-history" class="band">
      <h2>分月OI歷史</h2>
      {render_table(data['oi_history'], [('date','日期'),('contract_month','到期月份'),('close','收盤'),('volume','量'),('open_interest','OI')], limit=80, numeric=['close','volume','open_interest'])}
    </section>
    {common_raw}
    <section id="futures" class="band">
      <h2>期貨</h2>
      <div class="grid two">
        <div><h3>每日行情</h3>{render_table(data['futures'], [('futures_id','契約'),('contract_month','到期'),('trading_session','盤別'),('close','最後'),('volume','量'),('open_interest','OI')], numeric=['close','volume','open_interest'])}</div>
        <div><h3>大額交易人</h3>{render_table(data['fut_large'], [('product_name','契約'),('contract_type','類型'),('buy_top10_oi','前十大買方'),('sell_top10_oi','前十大賣方'),('market_oi','市場OI')], numeric=['buy_top10_oi','sell_top10_oi','market_oi'])}</div>
      </div>
    </section>
    <section id="identity" class="band">
      <h2>外資 / 自營 / 法人</h2>
      <div class="grid two">
        <div><h3>現貨法人</h3>{render_table(data['institutional'], [('investor_type','身份'),('buy_amount','買進'),('sell_amount','賣出'),('diff_amount','買賣差')], numeric=['buy_amount','sell_amount','diff_amount'])}</div>
        <div><h3>期貨法人</h3>{render_table(data['fut_inst'], [('product_name','契約'),('investor_type','身份'),('net_volume','成交淨口'),('net_oi','未平倉淨口')], limit=50, numeric=['net_volume','net_oi'])}</div>
      </div>
    </section>
    <section id="options" class="band">
      <h2>選擇權統計 / OP 統計</h2>
      <div class="grid two">
        <div><h3>選擇權法人</h3>{render_table(data['opt_inst'], [('product_name','契約'),('call_put','CP'),('investor_type','身份'),('net_volume','成交淨口'),('net_oi','未平倉淨口')], numeric=['net_volume','net_oi'])}</div>
        <div><h3>選擇權大額</h3>{render_table(data['opt_large'], [('product_name','契約'),('call_put','CP'),('contract_type','類型'),('buy_top10_oi','前十大買方'),('sell_top10_oi','前十大賣方'),('market_oi','市場OI')], numeric=['buy_top10_oi','sell_top10_oi','market_oi'])}</div>
      </div>
      <h3>TXO 成交量前 40</h3>
      {render_table(data['option_daily'], [('option_id','契約'),('contract_month','到期'),('strike_price','履約價'),('call_put','CP'),('trading_session','盤別'),('close','收盤'),('volume','量'),('open_interest','OI')], numeric=['strike_price','close','volume','open_interest'])}
    </section>
    <section id="night" class="band">
      <h2>夜盤</h2>
      <div class="grid two">
        <div><h3>期貨夜盤法人</h3>{render_table(data['fut_ah'], [('product_name','契約'),('investor_type','身份'),('net_volume','成交淨口'),('net_oi','未平倉淨口')], numeric=['net_volume','net_oi'])}</div>
        <div><h3>選擇權夜盤法人</h3>{render_table(data['opt_ah'], [('product_name','契約'),('call_put','CP'),('investor_type','身份'),('net_volume','成交淨口'),('net_oi','未平倉淨口')], numeric=['net_volume','net_oi'])}</div>
      </div>
    </section>
    """

    nav = (
        "<a href=\"#raw\">資料表勿動</a><a href=\"#history\">歷史資料區</a><a href=\"#charts\">圖表區</a><a href=\"#model\">優化訊號模型</a>"
        if workbook == "market"
        else "<a href=\"#modelv6\">模型 v6</a><a href=\"#foreign-short\">外資空單性質</a><a href=\"#oi-history\">分月OI歷史</a><a href=\"#raw\">Data</a><a href=\"#futures\">期貨</a><a href=\"#identity\">外資/自營/法人</a><a href=\"#options\">選擇權統計</a><a href=\"#night\">夜盤</a>"
    )

    return f"""<!doctype html>
<html lang="zh-Hant">
<head>
  <meta charset="utf-8"/>
  <meta name="viewport" content="width=device-width, initial-scale=1"/>
  <title>Excel Market Dashboard</title>
  <style>
    :root {{
      --bg:#f7f5ef; --ink:#23231f; --muted:#6d6a60; --line:#d9d3c3;
      --panel:#fffdf7; --green:#2f7d5f; --red:#a6423a; --gold:#8a6f2a; --blue:#2f657d;
    }}
    * {{ box-sizing:border-box; }}
    body {{ margin:0; font-family:"Segoe UI", Arial, sans-serif; background:var(--bg); color:var(--ink); }}
    header {{ position:sticky; top:0; z-index:5; border-bottom:1px solid var(--line); background:rgba(247,245,239,.96); backdrop-filter:blur(10px); }}
    .top {{ max-width:1500px; margin:0 auto; padding:14px 20px; display:flex; gap:16px; align-items:center; justify-content:space-between; flex-wrap:wrap; }}
    h1 {{ font-size:20px; margin:0; letter-spacing:0; }}
    .workbooks, .nav {{ display:flex; gap:8px; flex-wrap:wrap; align-items:center; }}
    .wb, .nav a, button {{ border:1px solid var(--line); border-radius:6px; padding:8px 10px; background:var(--panel); color:var(--ink); text-decoration:none; font-size:13px; }}
    .wb.active {{ background:var(--ink); color:white; border-color:var(--ink); }}
    select {{ border:1px solid var(--line); border-radius:6px; padding:8px 10px; background:white; color:var(--ink); }}
    main {{ max-width:1500px; margin:0 auto; padding:18px 20px 44px; }}
    .hero {{ display:grid; grid-template-columns:repeat(4, minmax(0,1fr)); gap:10px; margin-bottom:14px; }}
    .metric {{ background:var(--panel); border:1px solid var(--line); border-radius:8px; padding:12px; min-height:84px; }}
    .metric span {{ display:block; color:var(--muted); font-size:12px; }}
    .metric strong {{ display:block; font-size:24px; margin-top:8px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }}
    .metric small {{ display:block; color:var(--muted); margin-top:6px; }}
    .band {{ padding:18px 0 24px; border-top:1px solid var(--line); }}
    h2 {{ font-size:18px; margin:0 0 12px; }}
    h3 {{ font-size:14px; margin:0 0 8px; color:#3b3932; }}
    .grid.two {{ display:grid; grid-template-columns:1fr 1fr; gap:14px; align-items:start; }}
    .tablewrap {{ max-height:520px; overflow:auto; border:1px solid var(--line); border-radius:8px; background:white; }}
    table {{ width:100%; border-collapse:collapse; font-size:13px; }}
    th, td {{ border-bottom:1px solid #eee7d8; padding:8px 9px; text-align:right; white-space:nowrap; }}
    th:first-child, td:first-child {{ text-align:left; }}
    th {{ position:sticky; top:0; background:#f0eadb; z-index:1; color:#38352d; }}
    tr:hover td {{ background:#fbf6e8; }}
    .pos {{ color:var(--green); }}
    .neg {{ color:var(--red); }}
    .muted {{ color:var(--muted); text-align:left; }}
    .spark {{ width:100%; height:160px; background:white; border:1px solid var(--line); border-radius:8px; }}
    .axis {{ stroke:#d0c8b4; }}
    .axis-label {{ font-size:12px; fill:#6d6a60; }}
    .empty-chart {{ padding:48px; border:1px solid var(--line); border-radius:8px; background:white; color:var(--muted); }}
    .bars {{ border:1px solid var(--line); border-radius:8px; background:white; padding:10px; }}
    .barrow {{ display:grid; grid-template-columns:150px 1fr 110px; gap:10px; align-items:center; padding:7px 0; }}
    .bartrack {{ height:10px; background:#eee7d8; border-radius:999px; overflow:hidden; }}
    .bartrack i {{ display:block; height:100%; border-radius:999px; }}
    .bartrack i.pos {{ background:var(--green); }}
    .bartrack i.neg {{ background:var(--red); }}
    @media (max-width: 900px) {{
      .hero, .grid.two {{ grid-template-columns:1fr; }}
      .top {{ align-items:flex-start; }}
      .metric strong {{ font-size:20px; }}
      th, td {{ font-size:12px; padding:7px; }}
      .barrow {{ grid-template-columns:100px 1fr 86px; }}
    }}
  </style>
</head>
<body>
  <header>
    <div class="top">
      <div>
        <h1>{'大盤檢查表' if workbook == 'market' else '籌碼分析'} · {html_escape(selected_date)}</h1>
        <div class="nav">{nav}</div>
      </div>
      <div class="workbooks">
        {workbook_buttons}
        <form method="get">
          <input type="hidden" name="workbook" value="{html_escape(workbook)}"/>
          <select name="date" onchange="this.form.submit()">{date_options}</select>
        </form>
      </div>
    </div>
  </header>
  <main>
    <div class="hero">
      {metric('加權股價指數', taiex.get('close'), f"{taiex.get('change_sign') or ''} {fmt(taiex.get('change'), 2)} / {fmt(taiex.get('change_pct'), 2)}%", True)}
      {metric('一般股票成交金額', stock_amount.get('amount'))}
      {metric('三大法人合計買賣差', total_inst.get('diff_amount'), numeric=True)}
      {metric('融資維持率', maintenance.get('margin_maintenance_ratio'), '%', True)}
    </div>
    {market_sections if workbook == 'market' else chip_sections}
  </main>
</body>
</html>"""


def link_to(**params):
    return "/?" + urlencode(params)


def excel_serial_to_date(value):
    try:
        num = float(value)
    except (TypeError, ValueError):
        return None
    if not num.is_integer() or num < 20000 or num > 70000:
        return None
    # Excel's 1900 date system includes a leap-year bug; 1899-12-30 matches Excel serial display.
    from datetime import datetime, timedelta

    return (datetime(1899, 12, 30) + timedelta(days=int(num))).date().isoformat()


def excel_decimal_display(value):
    if value in (None, ""):
        return value
    text = str(value).strip()
    if not text or "." not in text:
        return value
    try:
        num = float(text)
    except ValueError:
        return value
    return f"{num:.2f}"


def to_float(value):
    try:
        return float(str(value).replace(",", ""))
    except (TypeError, ValueError):
        return None


def excel_display_value(row_index, col_index, value, formula, header_lookup):
    if value in (None, ""):
        return f"={formula}" if formula else ""
    header = " ".join(str(header_lookup.get((r, col_index), "")) for r in (1, 2)).strip()
    if "日期" in header:
        converted = excel_serial_to_date(value)
        if converted:
            return converted
    return excel_decimal_display(value)


def chart_axis_labels(rows):
    labels = []
    for row in rows:
        converted = excel_serial_to_date(row["date"])
        labels.append(converted[5:].replace("-", "/") if converted else str(row["date"]))
    return labels


def chart_series_rows(cell_map, row_start, row_end, bar_columns):
    chart_rows = []
    for row_index in range(max(row_start + 1, 2), min(row_end, 24) + 1):
        date_value = cell_map.get((row_index, 1), {}).get("value_text")
        index_value = to_float(cell_map.get((row_index, 2), {}).get("value_text"))
        bar_values = [to_float(cell_map.get((row_index, col_index), {}).get("value_text")) for col_index, _label, _color in bar_columns]
        if date_value and index_value is not None and all(value is not None for value in bar_values):
            chart_rows.append({"date": date_value, "index": index_value, "bars": bar_values})
    return chart_rows


def render_combo_chart(title, cell_map, row_start, row_end, bar_columns):
    chart_rows = chart_series_rows(cell_map, row_start, row_end, bar_columns)
    if len(chart_rows) < 2:
        return ""

    width, height = 920, 460
    left, right, top, bottom = 70, 70, 52, 72
    plot_w = width - left - right
    plot_h = height - top - bottom
    index_values = [row["index"] for row in chart_rows]
    bar_values = [value for row in chart_rows for value in row["bars"]]
    index_min, index_max = min(index_values), max(index_values)
    index_pad = max((index_max - index_min) * 0.12, 1)
    index_min -= index_pad
    index_max += index_pad
    bar_min = min(0, min(bar_values))
    bar_max = max(0, max(bar_values))
    bar_span = bar_max - bar_min or 1
    bar_min -= bar_span * 0.15
    bar_max += bar_span * 0.15

    def x_pos(i):
        return left + (i + 0.5) * (plot_w / max(1, len(chart_rows)))

    def y_index(value):
        return top + (index_max - value) / (index_max - index_min or 1) * plot_h

    def y_bar(value):
        return top + (bar_max - value) / (bar_max - bar_min or 1) * plot_h

    zero_y = y_bar(0)
    bar_slot = plot_w / max(1, len(chart_rows))
    group_w = min(bar_slot * 0.72, 46)
    bar_w = max(5, group_w / max(1, len(bar_columns)))
    bars = []
    for i, row in enumerate(chart_rows):
        for series_index, value in enumerate(row["bars"]):
            _col_index, _label, color = bar_columns[series_index]
            x = x_pos(i) - group_w / 2 + series_index * bar_w
            y = min(y_bar(value), zero_y)
            h = abs(y_bar(value) - zero_y)
            bars.append(f'<rect x="{x:.1f}" y="{y:.1f}" width="{bar_w:.1f}" height="{max(h, 1):.1f}" fill="{color}" opacity="0.86"/>')

    line_points = " ".join(f"{x_pos(i):.1f},{y_index(row['index']):.1f}" for i, row in enumerate(chart_rows))
    labels = chart_axis_labels(chart_rows)
    label_step = max(1, len(labels) // 8)
    x_labels = []
    for i, label in enumerate(labels):
        if i % label_step != 0 and i != len(labels) - 1:
            continue
        x_labels.append(
            f'<text x="{x_pos(i):.1f}" y="{height - 28}" text-anchor="end" transform="rotate(-35 {x_pos(i):.1f} {height - 28})">{html_escape(label)}</text>'
        )

    left_ticks = []
    for step in range(5):
        value = bar_min + (bar_max - bar_min) * step / 4
        y = y_bar(value)
        left_ticks.append(
            f'<line x1="{left}" y1="{y:.1f}" x2="{width-right}" y2="{y:.1f}" class="chart-grid"/>'
            f'<text x="{left - 8}" y="{y + 4:.1f}" text-anchor="end">{value:,.0f}</text>'
        )

    right_ticks = []
    for step in range(5):
        value = index_min + (index_max - index_min) * step / 4
        y = y_index(value)
        right_ticks.append(f'<text x="{width - right + 8}" y="{y + 4:.1f}">{value:,.0f}</text>')

    legend_items = [f'<text x="{left}" y="{height - 8}" class="chart-legend"><tspan fill="#4472C4">●</tspan> 加權指數</text>']
    legend_x = left + 120
    for _col_index, label, color in bar_columns:
        legend_items.append(f'<text x="{legend_x}" y="{height - 8}" class="chart-legend"><tspan fill="{color}">■</tspan> {html_escape(label)}</text>')
        legend_x += 118

    return f"""
    <section class="excel-chart-panel" aria-label="{html_escape(title)} chart">
      <svg class="excel-chart" viewBox="0 0 {width} {height}" role="img" aria-label="{html_escape(title)}">
        <rect x="0" y="0" width="{width}" height="{height}" fill="#ffffff"/>
        <text x="{width / 2:.1f}" y="28" text-anchor="middle" class="chart-title">{html_escape(title)}</text>
        <rect x="{left}" y="{top}" width="{plot_w}" height="{plot_h}" fill="#ffffff" stroke="#d9d9d9"/>
        {''.join(left_ticks)}
        <line x1="{left}" y1="{zero_y:.1f}" x2="{width-right}" y2="{zero_y:.1f}" class="chart-zero"/>
        {''.join(bars)}
        <polyline points="{line_points}" fill="none" stroke="#4472C4" stroke-width="2.5"/>
        {''.join(f'<circle cx="{x_pos(i):.1f}" cy="{y_index(row["index"]):.1f}" r="3" fill="#4472C4"/>' for i, row in enumerate(chart_rows))}
        <g class="chart-axis-labels">{''.join(x_labels)}</g>
        <g class="chart-axis-labels">{''.join(right_ticks)}</g>
        {''.join(legend_items)}
      </svg>
    </section>
    """


def render_market_chart_area(cell_map, row_start, row_end):
    chart_specs = [
        ("外資買賣超", [(3, "外資", "#FF0000")]),
        ("資券變化", [(4, "融資變化", "#FF0000"), (5, "融券變化", "#00B050")]),
        ("外資期貨部位", [(6, "外資多單", "#FF0000"), (7, "外資空單", "#00B050")]),
        ("外資選擇權", [(8, "外資買權", "#FF0000"), (9, "外資賣權", "#00B050")]),
    ]
    charts = [render_combo_chart(title, cell_map, row_start, row_end, columns) for title, columns in chart_specs]
    charts = [chart for chart in charts if chart]
    if not charts:
        return ""
    return f'<div class="excel-charts-grid">{"".join(charts)}</div>'


def excel_sheet_names(workbook_name):
    return api_rows(
        "excel_workbook_sheets",
        select="sheet_name,sheet_index,state,min_row,min_col,max_row,max_col,populated_col_count,non_empty_count,source_mtime",
        filters={"workbook_name": eq(workbook_name)},
        order="sheet_index.asc",
    )


def excel_columns(workbook_name, sheet_name):
    return api_rows(
        "excel_workbook_sheet_columns",
        select="col_index,col_letter,non_empty_count",
        filters={"workbook_name": eq(workbook_name), "sheet_name": eq(sheet_name)},
        order="col_index.asc",
    )


def excel_cells(workbook_name, sheet_name):
    return api_rows(
        "excel_workbook_cells",
        select="row_index,col_index,value_text,formula_text,style_id,fill_color,font_color,font_bold",
        filters={"workbook_name": eq(workbook_name), "sheet_name": eq(sheet_name)},
        order="row_index.asc,col_index.asc",
    )


def excel_grid_page(workbook_key, sheet_name):
    workbook_name = WORKBOOK_FILES.get(workbook_key, WORKBOOK_FILES["market"])
    workbook_key = "chip" if workbook_name == WORKBOOK_FILES["chip"] else "market"
    sheets = excel_sheet_names(workbook_name)
    if not sheets:
        return "<p>Excel workbook has not been imported into DB. Run import_excel_workbooks.py first.</p>", 500

    if not sheet_name or sheet_name not in {row["sheet_name"] for row in sheets}:
        sheet_name = sheets[0]["sheet_name"]
    sheet_meta = next(row for row in sheets if row["sheet_name"] == sheet_name)
    columns = excel_columns(workbook_name, sheet_name)
    cells = excel_cells(workbook_name, sheet_name)
    cell_map = {(row["row_index"], row["col_index"]): row for row in cells}
    header_lookup = {
        (row["row_index"], row["col_index"]): row.get("value_text")
        for row in cells
        if row["row_index"] in (1, 2)
    }

    row_start = sheet_meta["min_row"] or 1
    row_end = sheet_meta["max_row"] or row_start
    workbook_tabs = "".join(
        f"<a class=\"wb {'active' if key == workbook_key else ''}\" href=\"{html_escape(link_to(workbook=key))}\">{html_escape(label)}</a>"
        for key, label in WORKBOOK_LABELS.items()
    )
    sheet_tabs = "".join(
        f"<a class=\"sheet-tab {'active' if s['sheet_name'] == sheet_name else ''}\" href=\"{html_escape(link_to(workbook=workbook_key, sheet=s['sheet_name']))}\">{html_escape(s['sheet_name'])}</a>"
        for s in sheets
    )
    column_heads = "".join(f"<th>{html_escape(col['col_letter'])}</th>" for col in columns)
    rows_html = []
    for row_index in range(row_start, row_end + 1):
        cells_html = []
        for col in columns:
            cell = cell_map.get((row_index, col["col_index"]), {})
            shown = excel_display_value(
                row_index,
                col["col_index"],
                cell.get("value_text"),
                cell.get("formula_text"),
                header_lookup,
            )
            formula_attr = f" title=\"={html_escape(cell.get('formula_text'))}\"" if cell.get("formula_text") else ""
            style_attr = cell_style_attr(cell)
            cells_html.append(f"<td{formula_attr}{style_attr}>{html_escape(shown)}</td>")
        row_class = " class=\"freeze-row\"" if row_index == row_start else ""
        rows_html.append(f"<tr{row_class}><th class=\"row-head\">{row_index}</th>{''.join(cells_html)}</tr>")

    summary_url = link_to(mode="summary", workbook=workbook_key)
    theme_class = f"theme-{workbook_key}"
    chart_html = render_market_chart_area(cell_map, row_start, row_end) if workbook_key == "market" and sheet_name == "圖表區" else ""
    table_html = f"""
      <div class="grid-wrap">
        <table class="excel-grid">
          <thead><tr><th class="corner"></th>{column_heads}</tr></thead>
          <tbody>{''.join(rows_html)}</tbody>
        </table>
      </div>
    """
    main_html = f'<div class="chart-sheet-layout">{table_html}{chart_html}</div>' if chart_html else table_html
    return f"""<!doctype html>
<html lang="zh-Hant">
<head>
  <meta charset="utf-8"/>
  <meta name="viewport" content="width=device-width, initial-scale=1"/>
  <title>{html_escape(WORKBOOK_LABELS[workbook_key])} Excel Dashboard</title>
  <style>
    :root {{ --bg:#f3f2ee; --ink:#222; --line:#cfcfcf; --tab:#ffffff; --active:#217346; --head:#f3f3f3; --ribbon:#217346; --ribbon-dark:#185c37; --grid-bg:#ffffff; --gridline:#d9d9d9; --sheetbar:#e8e8e8; }}
    body.theme-market {{ --bg:#f3f2ee; --line:#cfcfcf; --head:#f3f3f3; --grid-bg:#ffffff; --gridline:#d9d9d9; --sheetbar:#e8e8e8; }}
    body.theme-chip {{ --bg:#f3f2ee; --line:#cfcfcf; --head:#f3f3f3; --grid-bg:#ffffff; --gridline:#d9d9d9; --sheetbar:#e8e8e8; }}
    * {{ box-sizing:border-box; }}
    body {{ margin:0; font-family:"Segoe UI", Arial, sans-serif; background:var(--bg); color:var(--ink); }}
    header {{ position:sticky; top:0; z-index:5; background:#fafafa; border-bottom:1px solid var(--line); box-shadow:0 1px 2px rgba(0,0,0,.08); }}
    .top {{ padding:10px 14px; display:flex; gap:12px; justify-content:space-between; align-items:center; flex-wrap:wrap; }}
    .top:first-child {{ background:var(--ribbon); color:#fff; }}
    h1 {{ margin:0; font-size:16px; font-weight:600; }}
    .meta {{ color:#e8f4ec; font-size:12px; margin-top:3px; }}
    .workbooks, .sheets {{ display:flex; gap:4px; flex-wrap:wrap; align-items:center; }}
    .wb, .summary {{ border:1px solid rgba(255,255,255,.35); background:rgba(255,255,255,.14); color:#fff; text-decoration:none; padding:6px 9px; border-radius:3px; font-size:13px; }}
    .wb.active, .summary:hover {{ background:#fff; border-color:#fff; color:var(--ribbon-dark); }}
    .sheet-tab {{ border:1px solid var(--line); border-bottom:0; background:#efefef; color:#222; text-decoration:none; padding:6px 10px; border-radius:3px 3px 0 0; font-size:13px; }}
    .sheet-tab.active {{ background:#fff; border-color:#bdbdbd; color:#111; box-shadow:inset 0 -3px 0 var(--active); }}
    .sheets {{ padding:7px 14px 0; background:var(--sheetbar); border-top:1px solid var(--line); }}
    main {{ padding:10px 14px 24px; }}
    .grid-wrap {{ border:1px solid var(--line); background:var(--grid-bg); overflow:auto; max-height:calc(100vh - 132px); }}
    .chart-sheet-layout {{ display:grid; grid-template-columns:minmax(620px, 0.45fr) minmax(760px, 0.55fr); gap:14px; align-items:start; }}
    .chart-sheet-layout .grid-wrap {{ max-height:calc(100vh - 132px); }}
    .excel-charts-grid {{ display:grid; grid-template-columns:1fr; gap:14px; }}
    .excel-chart-panel {{ border:1px solid var(--line); background:#fff; padding:8px; min-height:360px; }}
    .excel-chart {{ display:block; width:100%; height:auto; min-height:360px; }}
    .chart-title {{ font-size:21px; font-weight:600; fill:#333; }}
    .chart-grid {{ stroke:#e7e6e6; stroke-width:1; }}
    .chart-zero {{ stroke:#a6a6a6; stroke-width:1.2; }}
    .chart-axis-labels text, .chart-legend {{ font-size:13px; fill:#444; font-family:"Segoe UI", Arial, sans-serif; }}
    table.excel-grid {{ border-collapse:collapse; font-size:12px; white-space:nowrap; }}
    .excel-grid th, .excel-grid td {{ border:1px solid var(--gridline); padding:4px 7px; min-width:82px; height:24px; text-align:left; vertical-align:middle; background:var(--grid-bg); }}
    .excel-grid thead th {{ position:sticky; top:0; z-index:3; background:var(--head); text-align:center; font-weight:600; }}
    .corner, .row-head {{ position:sticky; left:0; z-index:4; background:var(--head); min-width:48px !important; text-align:right !important; color:#555; font-weight:600; }}
    .row-head {{ z-index:2; }}
    .freeze-row th, .freeze-row td {{ position:sticky; top:24px; z-index:2; box-shadow:0 1px 0 var(--gridline), 0 2px 4px rgba(0,0,0,.08); }}
    .freeze-row .row-head {{ z-index:5; }}
    .excel-grid td:hover {{ outline:2px solid #217346; outline-offset:-2px; }}
  </style>
</head>
<body class="{theme_class}">
  <header>
    <div class="top">
      <div>
        <h1>{html_escape(WORKBOOK_LABELS[workbook_key])} / {html_escape(sheet_name)}</h1>
        <div class="meta">rows {fmt(row_start)}-{fmt(row_end)} · populated columns {fmt(len(columns))} · cells {fmt(sheet_meta['non_empty_count'])} · imported source mtime {html_escape(sheet_meta['source_mtime'])}</div>
      </div>
      <div class="workbooks">{workbook_tabs}<a class="summary" href="{html_escape(summary_url)}">Summary view</a></div>
    </div>
    <div class="sheets">{sheet_tabs}</div>
  </header>
  <main>
    {main_html}
  </main>
</body>
</html>"""


@app.route("/")
def index():
    mode = request.args.get("mode") or "excel"
    workbook = request.args.get("workbook") or "market"
    if workbook not in {"market", "chip"}:
        workbook = "market"
    if mode != "summary":
        return excel_grid_page(workbook, request.args.get("sheet"))

    dates = get_dates()
    default_date = latest_date()
    selected_date = request.args.get("date") or str(default_date)
    data = workbook_data(selected_date)
    return page(workbook, selected_date, dates, data)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    app.run(host="127.0.0.1", port=int(os.getenv("EXCEL_DASHBOARD_PORT", "5062")), debug=False)
