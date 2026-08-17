"""End-to-end verifier for the API-backed Excel Dashboard.

Run from either the repository root or this directory:
    python verify_dashboard_api.py --force
"""

from __future__ import annotations

import argparse
import base64
from datetime import date
import json
from pathlib import Path
import sys
import time
from urllib.parse import urlencode


BASE_DIR = Path(__file__).resolve().parent
if str(BASE_DIR) not in sys.path:
    sys.path.insert(0, str(BASE_DIR))

import excel_dashboard
from live_excel_model import (
    futures_history,
    large_trader_history,
    market_history,
    monthly_oi_history,
    op_history,
    optimization_model,
    participant_history,
)
from live_excel_views import CHIP_SHEETS, MARKET_SHEETS


def dashboard_auth_header():
    credential_path = excel_dashboard.PROJECT_DIR / ".dashboard_credentials"
    values = {}
    for line in credential_path.read_text(encoding="utf-8").splitlines():
        if ":" in line:
            key, value = line.split(":", 1)
            values[key.strip().lower()] = value.strip()
    username = values.get("username", "")
    password = values.get("password", "")
    check(username and password, "dashboard credential file is incomplete")
    token = base64.b64encode(f"{username}:{password}".encode()).decode("ascii")
    return {"Authorization": f"Basic {token}"}, (username, password)


def close(actual, expected, tolerance=1e-6):
    return actual is not None and abs(float(actual) - float(expected)) <= tolerance


def check(condition, message):
    if not condition:
        raise AssertionError(message)


def verify(selected_date=None, force=False):
    source = excel_dashboard.DATA_SOURCE
    selected_date = str(selected_date or source.latest_date())
    started = time.monotonic()

    endpoint_report = source.connection_report(latest=selected_date, force=force)
    check(len(endpoint_report) == len(source.REQUIRED_ENDPOINTS) == 15, "required endpoint count is not 15")
    check(all(row["state"] == "connected" for row in endpoint_report), "one or more API endpoints are not connected")
    check(all(row["fresh"] for row in endpoint_report), "one or more API endpoints lag the selected market date")

    bundle = source.daily_bundle(selected_date)
    required_groups = (
        "price_indices", "market_stats", "institutional", "margin", "maintenance", "futures",
        "fut_inst", "fut_ah", "fut_large", "opt_inst", "opt_ah", "opt_large",
        "option_daily", "history", "oi_history",
    )
    check(all(bundle.get(name) for name in required_groups), "one or more daily dashboard groups are empty")
    futures_ids = {row.get("futures_id") for row in bundle["futures"]}
    check({"TX", "MTX", "TMF", "TE", "TF"}.issubset(futures_ids), "daily futures bundle does not include all five required products")
    tx_rows = [row for row in bundle["futures"] if row.get("futures_id") == "TX"]
    check(tx_rows and any(row.get("close") is not None and row.get("volume") is not None and row.get("open_interest") is not None for row in tx_rows), "TX price/volume/OI did not connect")
    check(bundle["maintenance"][0].get("margin_maintenance_ratio") is not None, "margin maintenance ratio is missing")

    market = market_history(source, selected_date)
    futures = futures_history(source, selected_date)
    foreign = participant_history(source, selected_date, "外資")
    dealer = participant_history(source, selected_date, "自營")
    large = large_trader_history(source, selected_date)
    monthly = monthly_oi_history(source, selected_date)
    op = op_history(source, selected_date, foreign, dealer)
    check(all((market, futures, foreign, dealer, large, monthly, op)), "one or more derived histories are empty")
    check(str(market[-1]["A"]) == selected_date, "market history latest date mismatch")
    check(str(futures[-1]["A"]) == selected_date, "futures history latest date mismatch")

    reference = {}
    if selected_date == "2026-08-14":
        latest = market[-1]
        check(close(latest["B"], 45811.01), "TAIEX reference mismatch")
        check(close(latest["D"], 10271.53535), "turnover reference mismatch")
        check(close(latest["G"], 453.51330421), "foreign spot reference mismatch")
        check(close(latest["P"], -84795.55), "foreign futures reference mismatch")
        model = optimization_model(market)
        scores = [model["today"].get(column + "_score") for column in ("K", "Q", "G", "U", "R", "V")]
        check(scores == [1, 0, 2, 0, -2, 0], f"market model score mismatch: {scores}")
        check(model["today"].get("total") == 1, "market model total mismatch")
        check(futures[-1].get("F") == "▼-184" and futures[-1].get("O") == "多方棄守-偏空", "futures derived fields mismatch")
        check(close(foreign[-1]["K"], -84795.55), "foreign participant position mismatch")
        check(all(close(large[-1][key], value) for key, value in {"R": 1652, "T": 380, "V": 644, "X": 552}.items()), "large trader changes mismatch")
        check(close(monthly[-1]["near_oi"], 84339) and close(monthly[-1]["later_oi"], 30436), "monthly OI reference mismatch")
        check(close(op[-1]["C"], 3248.66) and close(op[-1]["D"], -89219.37), "OP statistics reference mismatch")
        reference = {
            "taiex": latest["B"], "turnover_100m": latest["D"], "foreign_spot_100m": latest["G"],
            "foreign_futures": latest["P"], "model_scores": scores, "model_total": model["today"]["total"],
            "near_oi": monthly[-1]["near_oi"], "later_oi": monthly[-1]["later_oi"],
            "op_dealer": op[-1]["C"], "op_foreign": op[-1]["D"],
        }

    runtime_files = ("excel_dashboard.py", "live_excel_model.py", "live_excel_views.py", "astron_dashboard_source.py")
    for filename in runtime_files:
        source_text = (BASE_DIR / filename).read_text(encoding="utf-8").lower()
        check("import psycopg2" not in source_text and "psycopg2.connect" not in source_text, f"direct PostgreSQL import remains in {filename}")

    browser = excel_dashboard.app.test_client()
    auth_headers, dashboard_credentials = dashboard_auth_header()

    calls_before = sum(row.get("calls", 0) for row in source.client.telemetry())
    unauthorized = browser.get("/")
    check(unauthorized.status_code == 401, "dashboard is accessible without authentication")
    check("WWW-Authenticate" in unauthorized.headers, "Basic authentication challenge is missing")
    health = browser.get("/healthz")
    check(health.status_code == 200 and health.get_json() == {"status": "ok"}, "anonymous health check failed")
    calls_after = sum(row.get("calls", 0) for row in source.client.telemetry())
    check(calls_after == calls_before, "unauthenticated/health requests reached Astron API")

    route_report = []
    for workbook, sheets in (("market", MARKET_SHEETS), ("chip", CHIP_SHEETS)):
        for sheet in sheets:
            params = urlencode({"mode": "summary", "workbook": workbook, "sheet": sheet, "date": selected_date})
            route_started = time.monotonic()
            response = browser.get(f"/?{params}", headers=auth_headers)
            elapsed_ms = round((time.monotonic() - route_started) * 1000, 1)
            html = response.get_data(as_text=True)
            check(response.status_code == 200, f"{workbook}/{sheet} returned {response.status_code}")
            check(selected_date in html and sheet in html, f"{workbook}/{sheet} did not render the selected date/sheet")
            check("Traceback" not in html and "Astron API 連線失敗" not in html, f"{workbook}/{sheet} rendered an error")
            check(source.client.api_key not in html, f"API key leaked in {workbook}/{sheet}")
            check(all(secret not in html for secret in dashboard_credentials), f"dashboard credential leaked in {workbook}/{sheet}")
            route_report.append({"workbook": workbook, "sheet": sheet, "status": response.status_code, "elapsed_ms": elapsed_ms})

    status_response = browser.get("/api-status.json", headers=auth_headers)
    status_payload = status_response.get_json()
    check(status_response.status_code == 200 and status_payload["connected"] == 15, "API status endpoint is not all green")
    check(status_payload["api_key_exposed"] is False, "API status claims the key is exposed")
    check(source.client.api_key.encode() not in status_response.data, "API key leaked in API status JSON")
    check(all(secret.encode() not in status_response.data for secret in dashboard_credentials), "dashboard credential leaked in API status JSON")

    for path in ("/?mode=invalid", "/?workbook=invalid", "/?date=1900-01-01"):
        invalid = browser.get(path, headers=auth_headers)
        check(invalid.status_code == 400, f"invalid input did not return 400: {path}")

    required_headers = {
        "Cache-Control", "Content-Security-Policy", "X-Content-Type-Options",
        "X-Frame-Options", "Referrer-Policy", "Permissions-Policy", "X-Robots-Tag",
    }
    check(required_headers.issubset(unauthorized.headers.keys()), "security headers are missing on 401 response")
    check(required_headers.issubset(health.headers.keys()), "security headers are missing on health response")

    # The legacy workbook views must also be independent from PostgreSQL. They
    # are rendered from the local immutable XLSM templates.
    for workbook in ("market", "chip"):
        response = browser.get(f"/?mode=excel&workbook={workbook}", headers=auth_headers)
        check(response.status_code == 200 and b"local XLSM mtime" in response.data, f"local XLSM view failed for {workbook}")

    return {
        "verified_at": datetime_now(),
        "source": "Astron API",
        "market_date": selected_date,
        "api_base_url": source.client.public_origin,
        "api_key_exposed": False,
        "endpoints": {"required": 15, "connected": 15, "fresh": 15},
        "daily_group_counts": {name: len(bundle[name]) for name in required_groups},
        "futures_ids": sorted(futures_ids),
        "reference": reference,
        "routes": route_report,
        "runtime_postgresql_dependency": False,
        "legacy_snapshot_source": "local XLSM",
        "authentication": "required",
        "anonymous_health_check": True,
        "elapsed_seconds": round(time.monotonic() - started, 2),
    }


def datetime_now():
    from datetime import datetime, timezone

    return datetime.now(timezone.utc).isoformat()


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--date")
    parser.add_argument("--force", action="store_true", help="clear cache and probe every API endpoint")
    args = parser.parse_args()
    try:
        result = verify(args.date, args.force)
    except Exception as exc:
        print(json.dumps({"status": "failed", "error": f"{type(exc).__name__}: {exc}"}, ensure_ascii=False, indent=2))
        raise
    print(json.dumps({"status": "passed", **result}, ensure_ascii=False, indent=2, default=str))


if __name__ == "__main__":
    main()
