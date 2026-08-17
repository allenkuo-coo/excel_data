"""API-backed calculations that reproduce the two Steven Excel workbooks.

The imported workbook cells are used as the historical baseline/template only.
Rows after the workbook's last date are calculated from the Astron HTTP API, so
the dashboard does not depend on PostgreSQL, Excel COM, RefreshAll, or workbook
recalculation at runtime.
"""

from __future__ import annotations

from collections import defaultdict
from datetime import date, datetime, timedelta
from math import sqrt
from statistics import fmean

import numpy as np
import pandas as pd


MARKET_WORKBOOK = "大盤檢查表.xlsm"
CHIP_WORKBOOK = "籌碼分析.xlsm"

MARKET_HISTORY_COLUMNS = tuple(chr(ord("A") + i) for i in range(26))
FUTURES_HISTORY_COLUMNS = tuple(
    [chr(ord("A") + i) for i in range(26)]
    + ["AA", "AB", "AC", "AD", "AE", "AF", "AG", "AH", "AI", "AJ", "AK", "AL", "AM"]
)
PARTICIPANT_COLUMNS = tuple([chr(ord("A") + i) for i in range(26)])
LARGE_TRADER_COLUMNS = tuple(
    [chr(ord("A") + i) for i in range(26)]
    + ["AA", "AB", "AC", "AD", "AE", "AF", "AG", "AH", "AI", "AJ", "AK", "AL", "AM", "AN", "AO", "AP"]
)

_BASELINE_CACHE: dict[tuple, list[dict]] = {}


def _num(value, default=None):
    if value in (None, "", "-", "--", "#REF!", "#N/A"):
        return default
    try:
        return float(str(value).replace(",", "").strip())
    except (TypeError, ValueError):
        return default


def _iso_date(value):
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    number = _num(value)
    if number is not None and 20000 <= number <= 70000:
        return date(1899, 12, 30) + timedelta(days=int(number))
    text = str(value).strip().replace("/", "-")
    try:
        return date.fromisoformat(text[:10])
    except ValueError:
        return None


def _column_letter(index):
    result = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        result = chr(65 + remainder) + result
    return result


def _baseline_rows(source, workbook, sheet, columns, start_row):
    cache_key = (workbook, sheet, columns, start_row)
    if cache_key in _BASELINE_CACHE:
        return [dict(row) for row in _BASELINE_CACHE[cache_key]]
    baseline = source.baseline_rows(workbook, sheet, columns, start_row)
    rows = []
    for raw in baseline:
        row_index = int(raw["row_index"])
        row_date = _iso_date(raw.get("A"))
        if row_date is None:
            continue
        row = {}
        for col in columns:
            value = raw.get(col)
            number = _num(value)
            # Keep Excel text cells (for example ">", "▼ -0.07%", and the
            # price/volume/OI state).  Numeric consumers consistently call
            # _num(), so retaining text does not change formula evaluation.
            row[col] = number if number is not None else value
        row["A"] = row_date
        row["row_index"] = row_index
        rows.append(row)
    _BASELINE_CACHE[cache_key] = [dict(row) for row in rows]
    return rows


def _column_number(column):
    value = 0
    for char in column:
        value = value * 26 + ord(char) - 64
    return value


def _percentile(values, quantile):
    clean = [float(value) for value in values if value is not None]
    if not clean:
        return None
    return float(np.percentile(clean, quantile * 100, method="linear"))


def _rolling_z(values, window):
    result = []
    for index, value in enumerate(values):
        if value is None or index + 1 < window:
            result.append(None)
            continue
        sample = [float(v) for v in values[index - window + 1 : index + 1] if v is not None]
        if len(sample) < window:
            result.append(None)
            continue
        mean = fmean(sample)
        variance = fmean([(item - mean) ** 2 for item in sample])
        result.append(0.0 if variance == 0 else (float(value) - mean) / sqrt(variance))
    return result


def market_history(source, end_date):
    """Return Excel 歷史資料區 A:Z, extended from the API through end_date."""
    end = _iso_date(end_date) or date.today()
    rows = [
        row
        for row in _baseline_rows(
            source, MARKET_WORKBOOK, "歷史資料區", MARKET_HISTORY_COLUMNS, 3
        )
        if row["A"] <= end
    ]
    baseline_last = rows[-1]["A"] if rows else date(2020, 1, 1)
    if baseline_last < end:
        recent = source.market_history_inputs(baseline_last, end)
        for source in recent:
            if source.get("close") is None:
                continue
            previous = rows[-1] if rows else {}
            row = {col: None for col in MARKET_HISTORY_COLUMNS}
            row.update(
                {
                    "A": _iso_date(source["date"]),
                    "B": _num(source.get("close")),
                    "D": (_num(source.get("turnover"), 0.0) / 100_000_000),
                    "G": (_num(source.get("foreign_spot"), 0.0) / 100_000_000),
                    "H": (_num(source.get("trust_spot"), 0.0) / 100_000_000),
                    "I": (_num(source.get("dealer_spot"), 0.0) / 100_000_000),
                    "J": (_num(source.get("margin_money"), 0.0) / 100_000_000),
                    "L": _num(source.get("short_balance"), 0.0),
                    "N": _num(source.get("foreign_long"), 0.0),
                    "O": _num(source.get("foreign_short"), 0.0),
                    "R": (_num(source.get("foreign_call"), 0.0) / 100_000),
                    "S": (_num(source.get("foreign_put"), 0.0) / 100_000),
                    "T": (_num(source.get("dealer_call"), 0.0) / 100_000),
                    "U": (_num(source.get("dealer_put"), 0.0) / 100_000),
                }
            )
            row["C"] = row["B"] - _num(previous.get("B"), row["B"])
            recent_turnover = [r.get("D") for r in rows[-4:]] + [row["D"]]
            row["F"] = fmean([value for value in recent_turnover if value is not None])
            row["E"] = ">" if row["D"] > row["F"] else "<"
            row["K"] = row["J"] - _num(previous.get("J"), row["J"])
            row["M"] = row["L"] - _num(previous.get("L"), row["L"])
            row["P"] = row["N"] - row["O"]
            row["Q"] = row["P"] - _num(previous.get("P"), row["P"])
            row["V"] = row["R"] - row["S"] + row["T"] - row["U"]
            row["W"] = row["V"] - _num(previous.get("V"), row["V"])
            row["X"] = _num(previous.get("X"), 0.0) + row["W"]
            rows.append(row)

    v90 = _percentile([row.get("V") for row in rows], 0.90)
    v10 = _percentile([row.get("V") for row in rows], 0.10)
    w90 = _percentile([row.get("W") for row in rows], 0.90)
    w10 = _percentile([row.get("W") for row in rows], 0.10)
    for row in rows:
        if row.get("D") is not None and row.get("F") is not None:
            # Column E is a text comparison in Excel and therefore is not
            # preserved by the numeric baseline loader; it is deterministic.
            row["E"] = ">" if row["D"] > row["F"] else "<"
        row["Y"] = int((_num(row.get("R"), 0) >= 1))
        row["Z"] = int((_num(row.get("S"), 0) >= 1))
        if v90 is not None:
            row["Y"] += int(_num(row.get("V"), float("-inf")) >= v90)
        if w90 is not None:
            row["Y"] += int(_num(row.get("W"), float("-inf")) >= w90)
        if v10 is not None:
            row["Z"] += int(_num(row.get("V"), float("inf")) <= v10)
        if w10 is not None:
            row["Z"] += int(_num(row.get("W"), float("inf")) <= w10)
    return rows


def _factor_score(value, sample, outer=0.10, inner=0.25, reverse=False):
    if value is None or len(sample) < 252:
        return None
    p_low_outer = _percentile(sample, outer)
    p_low_inner = _percentile(sample, inner)
    p_high_inner = _percentile(sample, 1 - inner)
    p_high_outer = _percentile(sample, 1 - outer)
    if value >= p_high_outer:
        score = 2
    elif value >= p_high_inner:
        score = 1
    elif value <= p_low_outer:
        score = -2
    elif value <= p_low_inner:
        score = -1
    else:
        score = 0
    return -score if reverse else score


def _signal(total):
    if total is None:
        return None
    if total >= 6:
        return "強多"
    if total >= 3:
        return "偏多"
    if total <= -6:
        return "強空"
    if total <= -3:
        return "偏空"
    return "中性"


def optimization_model(history, outer=0.10, inner=0.25):
    """Reproduce 優化訊號模型 rolling-252 scoring and backtest."""
    factor_columns = ("K", "Q", "G", "U", "R", "V")
    factor_scores = {}
    for column in factor_columns:
        series = pd.Series([row.get(column) for row in history], dtype="float64")
        rolling = series.rolling(252, min_periods=252)
        low_outer = rolling.quantile(outer)
        low_inner = rolling.quantile(inner)
        high_inner = rolling.quantile(1 - inner)
        high_outer = rolling.quantile(1 - outer)
        scores = np.select(
            [
                series >= high_outer,
                series >= high_inner,
                series <= low_outer,
                series <= low_inner,
            ],
            [2, 1, -2, -1],
            default=0,
        ).astype(float)
        scores[high_outer.isna().to_numpy()] = np.nan
        if column == "K":
            scores = -scores
        factor_scores[column] = scores

    details = []
    for index, row in enumerate(history):
        detail = {
            "date": row["A"],
            "close": row.get("B"),
            "K": row.get("K"),
            "Q": row.get("Q"),
            "G": row.get("G"),
            "U": row.get("U"),
            "R": row.get("R"),
            "V": row.get("V"),
        }
        scores = []
        for column in factor_columns:
            raw_score = factor_scores[column][index]
            score = None if np.isnan(raw_score) else int(raw_score)
            detail[column + "_score"] = score
            scores.append(score)
        if any(value is None for value in scores):
            detail.update(total=None, signal=None, bull=None, bear=None)
        else:
            total = sum(scores)
            detail.update(
                total=total,
                signal=_signal(total),
                bull=sum(max(0, value) for value in scores),
                bear=sum(max(0, -value) for value in scores),
            )
        detail["return_1d"] = (
            (history[index + 1]["B"] / row["B"] - 1) * 100
            if index + 1 < len(history) and row.get("B")
            else None
        )
        detail["return_5d"] = (
            (history[index + 5]["B"] / row["B"] - 1) * 100
            if index + 5 < len(history) and row.get("B")
            else None
        )
        details.append(detail)

    summary = []
    for signal in ("強多", "偏多", "中性", "偏空", "強空"):
        members = [row for row in details if row.get("signal") == signal]
        returns_1 = [row["return_1d"] for row in members if row.get("return_1d") is not None]
        returns_5 = [row["return_5d"] for row in members if row.get("return_5d") is not None]
        summary.append(
            {
                "signal": signal,
                "avg_1d": fmean(returns_1) if returns_1 else None,
                "win_1d": 100 * sum(value > 0 for value in returns_1) / len(returns_1) if returns_1 else None,
                "avg_5d": fmean(returns_5) if returns_5 else None,
                "win_5d": 100 * sum(value > 0 for value in returns_5) / len(returns_5) if returns_5 else None,
                "samples": len(members),
            }
        )
    return {"details": details, "today": details[-1] if details else {}, "summary": summary}


def threshold_comparison(history):
    definitions = [
        ("★ A 寬鬆 10/25 (Excel 現用)", 0.10, 0.25),
        ("B 中等 10/20", 0.10, 0.20),
        ("C 嚴格 5/15", 0.05, 0.15),
        ("D 平衡 15/30", 0.15, 0.30),
        ("E 極嚴 5/10", 0.05, 0.10),
    ]
    rows = []
    for label, outer, inner in definitions:
        model = optimization_model(history, outer=outer, inner=inner)
        by_signal = {row["signal"]: row for row in model["summary"]}
        rows.append(
            {
                "threshold": label,
                "strong_bull_win": by_signal["強多"]["win_5d"],
                "bull_win": by_signal["偏多"]["win_5d"],
                "bear_win": by_signal["偏空"]["win_5d"],
                "strong_bear_win": by_signal["強空"]["win_5d"],
                "today": model["today"].get("signal"),
                "today_score": model["today"].get("total"),
            }
        )
    return rows


def monthly_oi_history(source, end_date, limit=260):
    end = _iso_date(end_date) or date.today()
    rows = source.monthly_oi_inputs(end, limit)
    rows = list(reversed(rows))
    for index, row in enumerate(rows):
        row["all_oi"] = _num(row.get("monthly_oi"), 0) + _num(row.get("weekly_oi"), 0)
        row["source"] = "TAIFEX tw_futures_daily_price"
        if index:
            near_change = _num(row.get("near_oi"), 0) - _num(rows[index - 1].get("near_oi"), 0)
            later_change = _num(row.get("later_oi"), 0) - _num(rows[index - 1].get("later_oi"), 0)
            row["near_change"] = near_change
            row["later_change"] = later_change
            row["roll_ratio"] = (
                max(0.0, later_change) / abs(min(0.0, near_change))
                if near_change < 0
                else 0.0
            )
        else:
            row.update(near_change=None, later_change=None, roll_ratio=None)
    return rows


def option_statistics(option_rows, futures_rows):
    """Reproduce 選擇權統計 cost/value/equivalent-TX formulas."""
    details = []
    for participant in ("自營商", "外資"):
        participant_rows = [
            row
            for row in option_rows
            if row.get("product_name") == "TXO"
            and str(row.get("investor_type")) in (participant, "Foreign_Investor" if participant == "外資" else participant)
        ]
        values = {}
        for call_put, key in (("買權", "call"), ("賣權", "put")):
            row = next((item for item in participant_rows if item.get("call_put") in (call_put, "CALL" if call_put == "買權" else "PUT")), {})
            long_volume = _num(row.get("long_oi_volume"), 0)
            short_volume = _num(row.get("short_oi_volume"), 0)
            long_amount = _num(row.get("long_oi_amount"), 0)
            short_amount = _num(row.get("short_oi_amount"), 0)
            long_cost = long_amount * 1000 / (long_volume * 50) if long_volume else None
            short_cost = short_amount * 1000 / (short_volume * 50) if short_volume else None
            long_value = long_amount / 100_000
            short_value = short_amount / 100_000
            long_equiv = long_volume * long_cost / 1000 if long_cost is not None else 0.0
            short_equiv = short_volume * short_cost / 1000 if short_cost is not None else 0.0
            values[key] = {
                "long_volume": long_volume,
                "short_volume": short_volume,
                "long_cost": long_cost,
                "short_cost": short_cost,
                "long_value": long_value,
                "short_value": short_value,
                "net_volume": long_volume - short_volume,
                "net_value": long_value - short_value,
                "net_equiv": long_equiv - short_equiv,
            }
            details.append({"participant": participant, "call_put": call_put, **values[key]})
        option_net_equiv = values["call"]["net_equiv"] - values["put"]["net_equiv"]
        fut = [row for row in futures_rows if str(row.get("investor_type")) in (participant, "Foreign_Investor" if participant == "外資" else participant)]
        futures_net = sum(
            _num(row.get("net_oi"), 0)
            * (1.0 if row.get("product_name") == "TX" else 0.25 if row.get("product_name") == "MTX" else 0.0)
            for row in fut
        )
        for detail in details:
            if detail["participant"] == participant:
                detail["futures_net"] = futures_net
                detail["option_net_equiv"] = option_net_equiv
                detail["total_position"] = futures_net + option_net_equiv
    return details


def night_option_analysis(option_rows):
    rows = []
    for source in option_rows:
        long_volume = _num(source.get("long_deal_volume"), 0)
        short_volume = _num(source.get("short_deal_volume"), 0)
        long_amount = _num(source.get("long_deal_amount"), 0)
        short_amount = _num(source.get("short_deal_amount"), 0)
        long_cost = long_amount * 1000 / (long_volume * 50) if long_volume else None
        short_cost = short_amount * 1000 / (short_volume * 50) if short_volume else None
        if long_cost is None or short_cost is None:
            classification = "資料不足"
        elif long_volume > short_volume:
            classification = "買近賣遠" if long_cost > short_cost else "買遠賣近"
        else:
            classification = "賣近買遠" if long_cost > short_cost else "賣遠買近"
        rows.append(
            {
                "product_name": source.get("product_name"),
                "call_put": source.get("call_put"),
                "investor_type": source.get("investor_type"),
                "long_volume": long_volume,
                "long_amount": long_amount,
                "short_volume": short_volume,
                "short_amount": short_amount,
                "net_volume": long_volume - short_volume,
                "net_amount": long_amount - short_amount,
                "long_cost": long_cost,
                "short_cost": short_cost,
                "classification": classification,
            }
        )
    return rows


def _position_state(price_change, oi_change, volume_change):
    if price_change > 0:
        if oi_change > 0:
            return "多方主導-偏多" if volume_change > 0 else "多方優勢-短多"
        return "空方棄守-偏多" if volume_change > 0 else "空方觀望-短多"
    if oi_change < 0:
        return "多方觀望-短空" if volume_change < 0 else "多方棄守-偏空"
    return "空方優勢-短空" if volume_change < 0 else "空方主導-偏空"


def futures_history(source, end_date):
    """Reproduce 籌碼分析/期貨, including derived price-volume-OI fields."""
    end = _iso_date(end_date) or date.today()
    rows = [
        row
        for row in _baseline_rows(
            source, CHIP_WORKBOOK, "期貨", FUTURES_HISTORY_COLUMNS, 2
        )
        if row["A"] <= end
    ]
    baseline_last = rows[-1]["A"] if rows else date(2020, 1, 1)
    if baseline_last >= end:
        return rows
    recent = source.futures_history_inputs(baseline_last, end)
    for source in recent:
        previous = rows[-1] if rows else {}
        row = {column: None for column in FUTURES_HISTORY_COLUMNS}
        row.update(
            {
                "A": _iso_date(source["date"]),
                "B": _num(source.get("open")),
                "C": _num(source.get("high")),
                "D": _num(source.get("low")),
                "E": _num(source.get("close")),
                "F": (
                    ("▲" if _num(source.get("spread"), 0) > 0 else "▼" if _num(source.get("spread"), 0) < 0 else "")
                    + f"{_num(source.get('spread'), 0):g}"
                ),
                "G": (
                    ("▲ " if _num(source.get("change_percent"), 0) > 0 else "▼ " if _num(source.get("change_percent"), 0) < 0 else "")
                    + f"{_num(source.get('change_percent'), 0):.2f}%"
                ),
                "H": _num(source.get("volume"), 0),
                "J": _num(source.get("open_interest"), 0),
                "Q": _num(source.get("dealer"), 0),
                "R": _num(source.get("dealer"), 0) / 100_000_000,
                "S": _num(source.get("trust"), 0),
                "T": _num(source.get("trust"), 0) / 100_000_000,
                "U": _num(source.get("foreign"), 0),
                "V": _num(source.get("foreign"), 0) / 100_000_000,
                "X": _num(source.get("margin_volume"), 0),
                "Z": _num(source.get("short_volume"), 0),
                "AB": _num(source.get("margin_money"), 0) / 1000,
            }
        )
        row["K"] = row["B"] - _num(previous.get("E"), row["B"])
        row["L"] = row["E"] - _num(previous.get("E"), row["E"])
        row["M"] = row["H"] - _num(previous.get("H"), row["H"])
        row["I"] = row["M"]
        row["N"] = row["J"] - _num(previous.get("J"), row["J"])
        row["O"] = _position_state(row["L"], row["N"], row["M"])
        row["W"] = row["R"] + row["T"] + row["V"]
        row["Y"] = row["X"] - _num(previous.get("X"), row["X"])
        row["AA"] = row["Z"] - _num(previous.get("Z"), row["Z"])
        row["AC"] = (row["AB"] - _num(previous.get("AB"), row["AB"])) / 100_000
        row["AH"] = int(row["C"] > _num(previous.get("C"), row["C"]) and row["D"] > _num(previous.get("D"), row["D"]))
        row["AI"] = int(row["C"] < _num(previous.get("C"), row["C"]) and row["D"] < _num(previous.get("D"), row["D"]))
        row["AJ"] = int(row["C"] < _num(previous.get("C"), row["C"]) and row["D"] > _num(previous.get("D"), row["D"]))
        row["AK"] = int(row["C"] > _num(previous.get("C"), row["C"]) and row["D"] < _num(previous.get("D"), row["D"]))
        row["AL"] = 0 if row["AJ"] else -100 if row["AK"] else row["AH"] - row["AI"]
        previous_run = _num(previous.get("AM"), 0)
        row["AM"] = 0 if row["AL"] < -10 else row["AL"] if row["AL"] * previous_run < 0 else previous_run + row["AL"]
        rows.append(row)
    return rows


def participant_history(source, end_date, participant="外資"):
    """Reproduce 外資/自營 sheets A:Z using TX+MTX/4+TMF/20 and TXO OI."""
    is_foreign = participant in ("外資", "Foreign_Investor")
    sheet = "外資" if is_foreign else "自營"
    end = _iso_date(end_date) or date.today()
    rows = [
        row
        for row in _baseline_rows(
            source, CHIP_WORKBOOK, sheet, PARTICIPANT_COLUMNS, 3
        )
        if row["A"] <= end
    ]
    baseline_last = rows[-1]["A"] if rows else date(2020, 1, 1)
    if baseline_last >= end:
        return rows
    recent = source.participant_history_inputs(baseline_last, end, foreign=is_foreign)
    for source in recent:
        previous = rows[-1] if rows else {}
        row = {column: None for column in PARTICIPANT_COLUMNS}
        row.update(
            {
                "A": _iso_date(source["date"]),
                "B": _num(source.get("spot_close")),
                "D": _num(source.get("future_close")),
                "G": _num(source.get("long_oi"), 0),
                "I": _num(source.get("short_oi"), 0),
                "M": _num(source.get("call_long"), 0),
                "O": _num(source.get("call_short"), 0),
                "S": _num(source.get("put_long"), 0),
                "U": _num(source.get("put_short"), 0),
            }
        )
        row["C"] = row["B"] - _num(previous.get("B"), row["B"])
        row["E"] = row["D"] - _num(previous.get("D"), row["D"])
        row["F"] = row["D"] - row["B"]
        row["H"] = row["G"] - _num(previous.get("G"), row["G"])
        row["J"] = row["I"] - _num(previous.get("I"), row["I"])
        row["K"] = row["G"] - row["I"]
        row["L"] = row["K"] - _num(previous.get("K"), row["K"])
        row["N"] = row["M"] - _num(previous.get("M"), row["M"])
        row["P"] = row["O"] - _num(previous.get("O"), row["O"])
        row["Q"] = row["M"] - row["O"]
        row["R"] = row["Q"] - _num(previous.get("Q"), row["Q"])
        row["T"] = row["S"] - _num(previous.get("S"), row["S"])
        row["V"] = row["U"] - _num(previous.get("U"), row["U"])
        row["W"] = row["S"] - row["U"]
        row["X"] = row["W"] - _num(previous.get("W"), row["W"])
        row["Y"] = row["Q"] - row["W"]
        row["Z"] = row["Y"] - _num(previous.get("Y"), row["Y"])
        rows.append(row)
    return rows


def large_trader_history(source, end_date):
    """Reproduce 法人 sheet core Top5/Top10/all-market derived columns."""
    end = _iso_date(end_date) or date.today()
    rows = [
        row
        for row in _baseline_rows(
            source, CHIP_WORKBOOK, "法人", LARGE_TRADER_COLUMNS, 3
        )
        if row["A"] <= end
    ]
    baseline_last = rows[-1]["A"] if rows else date(2020, 1, 1)
    if baseline_last >= end:
        return rows
    recent = source.large_trader_inputs(baseline_last, end)
    for source in recent:
        previous = rows[-1] if rows else {}
        row = {column: None for column in LARGE_TRADER_COLUMNS}
        row.update(
            {
                "A": _iso_date(source["date"]),
                "B": _num(source.get("spot_close")),
                "D": _num(source.get("future_close")),
                "G": _num(source.get("buy_top5_oi"), 0),
                "I": _num(source.get("sell_top5_oi"), 0),
                "K": _num(source.get("buy_top10_oi"), 0),
                "M": _num(source.get("sell_top10_oi"), 0),
                "O": _num(source.get("buy_top10_oi_ratio"), 0) / 100,
                "P": _num(source.get("sell_top10_oi_ratio"), 0) / 100,
                "AA": _num(source.get("market_oi"), 0),
            }
        )
        row["C"] = row["B"] - _num(previous.get("B"), row["B"])
        row["E"] = row["D"] - _num(previous.get("D"), row["D"])
        row["F"] = row["D"] - row["B"]
        for value_col, diff_col in (("G", "H"), ("I", "J"), ("K", "L"), ("M", "N")):
            row[diff_col] = row[value_col] - _num(previous.get(value_col), row[value_col])
        row["Q"], row["S"], row["U"], row["W"] = -row["G"], -row["I"], -row["K"], -row["M"]
        for value_col, diff_col in (("Q", "R"), ("S", "T"), ("U", "V"), ("W", "X")):
            row[diff_col] = row[value_col] - _num(previous.get(value_col), row[value_col])
        row["Y"], row["Z"] = -row["O"], -row["P"]
        row["AB"] = row["AA"] - _num(previous.get("AA"), row["AA"])
        row["AL"] = row["AB"]
        row["AM"] = row["Q"] - row["S"]
        row["AN"] = row["AM"] - _num(previous.get("AM"), row["AM"])
        row["AO"] = row["U"] - row["W"]
        row["AP"] = row["AO"] - _num(previous.get("AO"), row["AO"])
        rows.append(row)
    return rows


def op_history(source, end_date, foreign_rows=None, dealer_rows=None):
    """Reproduce OP 統計 A:K and its recent-23 chart series."""
    end = _iso_date(end_date) or date.today()
    columns = tuple(chr(ord("A") + i) for i in range(11))
    rows = [
        row
        for row in _baseline_rows(source, CHIP_WORKBOOK, "OP 統計", columns, 2)
        if row["A"] <= end
    ]
    baseline_last = rows[-1]["A"] if rows else date(2020, 1, 1)
    if baseline_last >= end:
        return rows
    foreign_rows = foreign_rows or participant_history(source, end, "外資")
    dealer_rows = dealer_rows or participant_history(source, end, "自營")
    foreign_by_date = {row["A"]: row for row in foreign_rows}
    dealer_by_date = {row["A"]: row for row in dealer_rows}
    recent, futures_recent = source.op_history_inputs(baseline_last, end)
    grouped = defaultdict(list)
    for item in recent:
        grouped[_iso_date(item["date"])].append(item)
    futures_by_key = {
        (_iso_date(item["date"]), item["participant"]): _num(item.get("futures_net"), 0)
        for item in futures_recent
    }
    for row_date in sorted(grouped):
        by_key = {
            ("外資" if str(item["investor_type"]) in ("外資", "Foreign_Investor") else "自營商", item["call_put"]): item
            for item in grouped[row_date]
        }
        foreign = foreign_by_date.get(row_date, {})
        dealer = dealer_by_date.get(row_date, {})

        def values(participant):
            call = by_key.get((participant, "買權"), by_key.get((participant, "CALL"), {}))
            put = by_key.get((participant, "賣權"), by_key.get((participant, "PUT"), {}))
            bc = _num(call.get("long_oi_amount"), 0) / 100_000
            sc = _num(call.get("short_oi_amount"), 0) / 100_000
            bp = _num(put.get("long_oi_amount"), 0) / 100_000
            sp = _num(put.get("short_oi_amount"), 0) / 100_000
            call_net, put_net = bc - sc, bp - sp
            return bc, sc, bp, sp, call_net, put_net, call_net - put_net

        f_bc, f_sc, f_bp, f_sp, f_call, f_put, f_net = values("外資")
        d_bc, d_sc, d_bp, d_sp, d_call, d_put, d_net = values("自營商")
        rows.append(
            {
                "A": row_date,
                "B": foreign.get("D"),
                # Excel's option equivalent-TX formula is amount / 50.  The
                # values above are already expressed in 100M NTD
                # (amount / 100,000), therefore the conversion factor is 2,000.
                "C": futures_by_key.get((row_date, "自營商"), 0.0) + d_net * 2000,
                "D": futures_by_key.get((row_date, "外資"), 0.0) + f_net * 2000,
                "E": f_bc,
                "F": f_sc,
                "G": f_call,
                "H": f_bp,
                "I": f_sp,
                "J": f_put,
                "K": f_net,
            }
        )
    return rows


def reconstructed_model_v6(source, end_date, futures_rows=None, foreign_rows=None, dealer_rows=None, large_rows=None):
    """Reconstruct v6 from the definitions embedded in the workbook.

    The workbook stores its narrative as hard-coded text, not formulas.  The
    factor definitions and ±1.5 trigger are reproducible; this function makes
    the chosen windows explicit so the dashboard result is auditable.
    """
    end = _iso_date(end_date) or date.today()
    futures_rows = futures_rows or futures_history(source, end)
    foreign_rows = foreign_rows or participant_history(source, end, "外資")
    dealer_rows = dealer_rows or participant_history(source, end, "自營")
    large_rows = large_rows or large_trader_history(source, end)
    futures_by_date = {row["A"]: row for row in futures_rows}
    foreign_by_date = {row["A"]: row for row in foreign_rows}
    dealer_by_date = {row["A"]: row for row in dealer_rows}
    large_by_date = {row["A"]: row for row in large_rows}
    dates = sorted(set(futures_by_date) & set(foreign_by_date) & set(dealer_by_date) & set(large_by_date))
    rows = []
    for row_date in dates:
        fut = futures_by_date[row_date]
        foreign = foreign_by_date[row_date]
        dealer = dealer_by_date[row_date]
        large = large_by_date[row_date]
        rows.append(
            {
                "date": row_date,
                "close": fut.get("E"),
                "foreign_future": foreign.get("K"),
                "dealer_future": dealer.get("K"),
                "top5_special": large.get("AM"),
                "foreign_spot": fut.get("V"),
                "trust_spot": fut.get("T"),
            }
        )
    foreign_spot_20 = []
    trust_spot_20 = []
    for index in range(len(rows)):
        foreign_values = [row["foreign_spot"] for row in rows[max(0, index - 19) : index + 1] if row.get("foreign_spot") is not None]
        trust_values = [row["trust_spot"] for row in rows[max(0, index - 19) : index + 1] if row.get("trust_spot") is not None]
        foreign_spot_20.append(sum(foreign_values) if len(foreign_values) == 20 else None)
        trust_spot_20.append(sum(trust_values) if len(trust_values) == 20 else None)
    factor_series = {
        "f1": _rolling_z([row["foreign_future"] for row in rows], 20),
        "f5": _rolling_z([row["top5_special"] for row in rows], 60),
        "f16": _rolling_z(foreign_spot_20, 60),
        "f18": _rolling_z(trust_spot_20, 60),
        "f28": _rolling_z([
            _num(row["foreign_future"], 0) - _num(row["dealer_future"], 0) for row in rows
        ], 20),
    }
    for index, row in enumerate(rows):
        row["factors"] = {key: values[index] for key, values in factor_series.items()}
        tokens = []
        for key in ("f1", "f5", "f16", "f18", "f28"):
            value = row["factors"].get(key)
            if value is not None and abs(value) > 1.5:
                tokens.append(f"{key}{'+' if value > 0 else '-'}")
        row["tokens"] = tokens
        row["identity"] = "{" + ", ".join(tokens) + "}" if tokens else "{}"
        for horizon in (5, 10, 20):
            row[f"return_{horizon}"] = (
                (rows[index + horizon]["close"] / row["close"] - 1) * 100
                if index + horizon < len(rows) and row.get("close")
                else None
            )
    today = rows[-1] if rows else {}
    identity = today.get("identity")
    members = [row for row in rows if row.get("identity") == identity]
    stats = {"samples": len(members)}
    for horizon in (5, 10, 20):
        values = [row[f"return_{horizon}"] for row in members if row.get(f"return_{horizon}") is not None]
        stats[f"avg_{horizon}"] = fmean(values) if values else None
        stats[f"win_{horizon}"] = 100 * sum(value > 0 for value in values) / len(values) if values else None
        stats[f"worst_{horizon}"] = min(values) if values else None
        stats[f"best_{horizon}"] = max(values) if values else None
    streak = 0
    for row in reversed(rows):
        if row.get("identity") != identity:
            break
        streak += 1
    stats["streak"] = streak
    grouped = defaultdict(list)
    for row in rows:
        grouped[row["identity"]].append(row)
    rankings = []
    for name, members in grouped.items():
        returns = [row["return_5"] for row in members if row.get("return_5") is not None]
        if len(returns) < 20:
            continue
        rankings.append(
            {
                "identity": name,
                "samples": len(returns),
                "win_5": 100 * sum(value > 0 for value in returns) / len(returns),
                "avg_5": fmean(returns),
            }
        )
    rankings.sort(key=lambda row: row["win_5"], reverse=True)
    return {"rows": rows, "today": today, "stats": stats, "rankings": rankings[:12], "reconstructed": True}
