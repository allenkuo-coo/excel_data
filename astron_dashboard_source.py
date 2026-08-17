"""Astron HTTP API data source for the Excel-equivalent dashboard."""

from __future__ import annotations

from collections import OrderedDict, defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from copy import deepcopy
from dataclasses import dataclass, asdict
from datetime import date, datetime, timezone
import os
from pathlib import Path
import re
import threading
import time
from urllib.parse import urlparse

import requests
from dotenv import load_dotenv

from workbook_snapshot import WorkbookSnapshotStore


ENDPOINT_RE = re.compile(r"^[a-z][a-z0-9_]*$")


class AstronAPIError(RuntimeError):
    pass


@dataclass
class EndpointTelemetry:
    endpoint: str
    state: str = "not_checked"
    calls: int = 0
    rows: int = 0
    status_code: int | None = None
    elapsed_ms: float | None = None
    checked_at: str | None = None
    error: str | None = None


class AstronAPIClient:
    """Small PostgREST client with retries, pagination, caching and telemetry."""

    def __init__(
        self,
        base_url: str,
        api_key: str,
        *,
        timeout: float = 15.0,
        cache_ttl: float = 300.0,
        max_cache_entries: int = 128,
        max_outbound_requests: int = 8,
    ):
        if not api_key:
            raise AstronAPIError("ASTRON_API_KEY is not configured")
        parsed = urlparse(base_url)
        if (
            parsed.scheme.lower() != "https"
            or not parsed.hostname
            or parsed.username is not None
            or parsed.password is not None
            or parsed.query
            or parsed.fragment
        ):
            raise AstronAPIError("ASTRON_API_BASE_URL must be a plain HTTPS URL")
        self.base_url = base_url.rstrip("/")
        self.api_key = api_key
        self.timeout = float(timeout)
        self.cache_ttl = float(cache_ttl)
        self.max_cache_entries = max(1, int(max_cache_entries))
        self._cache: OrderedDict[tuple, tuple[float, list[dict]]] = OrderedDict()
        self._telemetry: dict[str, EndpointTelemetry] = {}
        self._lock = threading.RLock()
        self._local = threading.local()
        self._outbound_slots = threading.BoundedSemaphore(max(1, int(max_outbound_requests)))

    @property
    def public_origin(self) -> str:
        parsed = urlparse(self.base_url)
        return f"{parsed.scheme}://{parsed.netloc}{parsed.path}"

    def _session(self) -> requests.Session:
        session = getattr(self._local, "session", None)
        if session is None:
            session = requests.Session()
            session.headers.update({"X-API-Key": self.api_key, "Accept": "application/json"})
            self._local.session = session
        return session

    @staticmethod
    def _string(value) -> str:
        if isinstance(value, (date, datetime)):
            return value.isoformat()[:10]
        return str(value)

    def _record(self, endpoint: str, *, state: str, status_code=None, rows=0, elapsed_ms=None, error=None):
        with self._lock:
            item = self._telemetry.setdefault(endpoint, EndpointTelemetry(endpoint=endpoint))
            item.calls += 1
            item.state = state
            item.status_code = status_code
            item.rows = int(rows)
            item.elapsed_ms = elapsed_ms
            item.checked_at = datetime.now(timezone.utc).isoformat()
            item.error = error

    def telemetry(self) -> list[dict]:
        with self._lock:
            return [asdict(self._telemetry[name]) for name in sorted(self._telemetry)]

    def clear_cache(self):
        with self._lock:
            self._cache.clear()

    def _prune_cache(self, now: float):
        expired = [key for key, (created, _rows) in self._cache.items() if now - created > self.cache_ttl]
        for key in expired:
            self._cache.pop(key, None)
        while len(self._cache) > self.max_cache_entries:
            self._cache.popitem(last=False)

    def get_rows(
        self,
        endpoint: str,
        *,
        filters=(),
        select: str | None = None,
        order: str | None = None,
        limit: int | None = None,
        page_size: int = 5000,
        cache_ttl: float | None = None,
    ) -> list[dict]:
        if not ENDPOINT_RE.fullmatch(endpoint):
            raise ValueError(f"Invalid Astron endpoint: {endpoint!r}")
        normalized_filters = tuple((str(key), self._string(value)) for key, value in filters)
        cache_key = (endpoint, normalized_filters, select, order, limit, page_size)
        ttl = self.cache_ttl if cache_ttl is None else float(cache_ttl)
        now = time.monotonic()
        with self._lock:
            self._prune_cache(now)
            cached = self._cache.get(cache_key)
            if cached and now - cached[0] <= ttl:
                self._cache.move_to_end(cache_key)
                return deepcopy(cached[1])

        output: list[dict] = []
        offset = 0
        total = None
        while True:
            wanted = min(page_size, limit - len(output)) if limit is not None else page_size
            if wanted <= 0:
                break
            params = list(normalized_filters)
            if select:
                params.append(("select", select))
            if order:
                params.append(("order", order))
            params.extend((("offset", str(offset)), ("limit", str(wanted))))
            started = time.monotonic()
            response = None
            last_error = None
            for attempt in range(3):
                try:
                    with self._outbound_slots:
                        response = self._session().get(
                            f"{self.base_url}/{endpoint}",
                            params=params,
                            headers={"Prefer": "count=exact"},
                            timeout=self.timeout,
                        )
                    if response.status_code in (200, 206):
                        break
                    last_error = f"HTTP {response.status_code}"
                    if response.status_code not in (408, 425, 429, 500, 502, 503, 504):
                        break
                except requests.RequestException as exc:
                    last_error = type(exc).__name__
                if attempt < 2:
                    time.sleep(0.35 * (2**attempt))
            elapsed = (time.monotonic() - started) * 1000
            if response is None or response.status_code not in (200, 206):
                message = last_error or "Astron API request failed without a response"
                self._record(endpoint, state="error", status_code=getattr(response, "status_code", None), elapsed_ms=elapsed, error=message)
                raise AstronAPIError(f"{endpoint}: {message}")
            try:
                page = response.json()
            except ValueError as exc:
                self._record(endpoint, state="error", status_code=response.status_code, elapsed_ms=elapsed, error="invalid JSON")
                raise AstronAPIError(f"{endpoint}: invalid JSON response") from exc
            if not isinstance(page, list):
                self._record(endpoint, state="error", status_code=response.status_code, elapsed_ms=elapsed, error="response is not an array")
                raise AstronAPIError(f"{endpoint}: expected a JSON array")
            output.extend(page)
            content_range = response.headers.get("Content-Range", "")
            if "/" in content_range and content_range.rsplit("/", 1)[1].isdigit():
                total = int(content_range.rsplit("/", 1)[1])
            offset += len(page)
            if not page or (limit is not None and len(output) >= limit) or (total is not None and offset >= total):
                break
            if total is None and len(page) < wanted:
                break
            if offset > 5_000_000:
                raise AstronAPIError(f"{endpoint}: pagination safety limit exceeded")

        if limit is not None:
            output = output[:limit]
        state = "data" if output else "empty"
        self._record(endpoint, state=state, status_code=response.status_code if response is not None else None, rows=len(output), elapsed_ms=elapsed)
        with self._lock:
            self._cache[cache_key] = (time.monotonic(), deepcopy(output))
            self._cache.move_to_end(cache_key)
            self._prune_cache(time.monotonic())
        return output


class AstronDashboardSource:
    """Repository that recreates the dashboard's former SQL joins in Python."""

    REQUIRED_ENDPOINTS = (
        "tw_stock_trading_date",
        "tw_twse_price_indices",
        "tw_twse_market_statistics",
        "tw_stock_total_institutional_investors",
        "tw_stock_total_margin_purchase_short_sale",
        "tw_total_exchange_margin_maintenance",
        "tw_futures_daily_price",
        "tw_futures_institutional_investors",
        "tw_futures_institutional_investors_after_hours",
        "tw_futures_open_interest_large_traders",
        "tw_option_institutional_investors",
        "tw_option_institutional_investors_after_hours",
        "tw_option_open_interest_large_traders",
        "tw_option_daily",
        "tw_twse_index_ohlc",
    )

    DATE_COLUMNS = {endpoint: "date" for endpoint in REQUIRED_ENDPOINTS}

    def __init__(self, client: AstronAPIClient, snapshots: WorkbookSnapshotStore):
        self.client = client
        self.snapshots = snapshots

    @classmethod
    def from_environment(cls, base_dir: Path, project_dir: Path, workbook_files: dict[str, str]):
        load_dotenv(project_dir / ".env")
        load_dotenv(project_dir / ".env.astron", override=True)
        client = AstronAPIClient(
            os.getenv("ASTRON_API_BASE_URL", "https://api2.astronx.ai/api"),
            os.getenv("ASTRON_API_KEY", ""),
            timeout=float(os.getenv("ASTRON_API_TIMEOUT_SECONDS", "15")),
            max_cache_entries=int(os.getenv("ASTRON_API_CACHE_MAX_ENTRIES", "128")),
            max_outbound_requests=int(os.getenv("ASTRON_API_MAX_OUTBOUND_REQUESTS", "8")),
        )
        aliases = dict(workbook_files)
        aliases.update({filename: filename for filename in workbook_files.values()})
        return cls(client, WorkbookSnapshotStore(base_dir, aliases))

    @staticmethod
    def _date(value) -> str:
        return value.isoformat()[:10] if isinstance(value, (date, datetime)) else str(value)[:10]

    @staticmethod
    def _num(value, default=0.0):
        if value in (None, ""):
            return default
        try:
            return float(value)
        except (TypeError, ValueError):
            return default

    @staticmethod
    def _range(start, end):
        return (("date", f"gt.{AstronDashboardSource._date(start)}"), ("date", f"lte.{AstronDashboardSource._date(end)}"))

    def latest_date(self) -> str:
        rows = self.client.get_rows("tw_twse_market_statistics", select="date", order="date.desc", limit=1, cache_ttl=60)
        if not rows:
            raise AstronAPIError("tw_twse_market_statistics has no dates")
        return self._date(rows[0]["date"])

    def available_dates(self, limit=90) -> list[dict]:
        # Market statistics has multiple categories per day; fetch enough raw
        # rows and de-duplicate. Unlike the calendar, it never includes future
        # scheduled trading dates.
        raw = self.client.get_rows(
            "tw_twse_market_statistics", select="date", order="date.desc", limit=max(limit * 64, 2000), cache_ttl=60
        )
        seen = []
        for row in raw:
            value = self._date(row.get("date"))
            if value and value not in seen:
                seen.append(value)
                if len(seen) == limit:
                    break
        return [{"date": value} for value in seen]

    def _parallel(self, specifications: dict[str, dict]) -> dict[str, list[dict]]:
        output = {}
        with ThreadPoolExecutor(max_workers=min(8, len(specifications))) as pool:
            pending = {
                pool.submit(self.client.get_rows, endpoint, **options): key
                for key, (endpoint, options) in specifications.items()
            }
            for future in as_completed(pending):
                output[pending[future]] = future.result()
        return output

    def daily_bundle(self, selected_date) -> dict:
        day = self._date(selected_date)
        same_day = (("date", f"eq.{day}"),)
        specs = {
            "price_indices": ("tw_twse_price_indices", {"filters": same_day}),
            "market_stats": ("tw_twse_market_statistics", {"filters": same_day}),
            "institutional": ("tw_stock_total_institutional_investors", {"filters": same_day}),
            "margin": ("tw_stock_total_margin_purchase_short_sale", {"filters": same_day}),
            "maintenance": ("tw_total_exchange_margin_maintenance", {"filters": same_day}),
            "futures": ("tw_futures_daily_price", {"filters": same_day + (("futures_id", "in.(TX,MTX,TMF,TE,TF)"),)}),
            "fut_inst": ("tw_futures_institutional_investors", {"filters": same_day}),
            "fut_ah": ("tw_futures_institutional_investors_after_hours", {"filters": same_day}),
            "fut_large": ("tw_futures_open_interest_large_traders", {"filters": same_day}),
            "opt_inst": ("tw_option_institutional_investors", {"filters": same_day}),
            "opt_ah": ("tw_option_institutional_investors_after_hours", {"filters": same_day}),
            "opt_large": ("tw_option_open_interest_large_traders", {"filters": same_day}),
            "option_daily": ("tw_option_daily", {"filters": same_day + (("option_id", "eq.TXO"),)}),
            "history_price": (
                "tw_twse_price_indices",
                {"filters": (("date", f"lte.{day}"), ("index_name", "eq.發行量加權股價指數")), "order": "date.desc", "limit": 45},
            ),
            "history_stats": (
                "tw_twse_market_statistics",
                {"filters": (("date", f"lte.{day}"), ("category", "eq.1.一般股票")), "order": "date.desc", "limit": 45},
            ),
            "oi_history": (
                "tw_futures_daily_price",
                {"filters": (("date", f"lte.{day}"), ("futures_id", "eq.TX"), ("trading_session", "eq.position")), "order": "date.desc,contract_month.asc", "limit": 120},
            ),
        }
        data = self._parallel(specs)
        data["price_indices"].sort(key=lambda row: (0 if row.get("index_name") == "發行量加權股價指數" else 1, str(row.get("index_name") or "")))
        data["market_stats"].sort(key=lambda row: str(row.get("category") or ""))
        investor_order = {"Foreign_Investor": 0, "Investment_Trust": 1, "Dealer_self": 2, "Dealer_Hedging": 3, "total": 9}
        for row in data["institutional"]:
            if row.get("diff_amount") is None:
                row["diff_amount"] = self._num(row.get("buy_amount")) - self._num(row.get("sell_amount"))
        data["institutional"].sort(key=lambda row: (investor_order.get(row.get("investor_type"), 8), str(row.get("investor_type") or "")))
        data["margin"].sort(key=lambda row: str(row.get("margin_type") or ""))
        data["futures"].sort(key=lambda row: (str(row.get("futures_id") or ""), str(row.get("contract_month") or ""), str(row.get("trading_session") or "")))
        for key, fields in (
            ("fut_inst", ("product_name", "investor_type")), ("fut_ah", ("product_name", "investor_type")),
            ("fut_large", ("product_name", "contract_type")), ("opt_inst", ("product_name", "call_put", "investor_type")),
            ("opt_ah", ("product_name", "call_put", "investor_type")), ("opt_large", ("product_name", "call_put", "contract_type")),
        ):
            data[key].sort(key=lambda row: tuple(str(row.get(field) or "") for field in fields))
        data["option_daily"].sort(key=lambda row: (row.get("volume") is None, -self._num(row.get("volume")), str(row.get("contract_month") or "")))
        data["option_daily"] = data["option_daily"][:40]
        amounts = {self._date(row["date"]): row.get("amount") for row in data.pop("history_stats")}
        history = [
            {"date": self._date(row["date"]), "close": row.get("close"), "change_pct": row.get("change_pct"), "stock_amount": amounts.get(self._date(row["date"]))}
            for row in data.pop("history_price")
        ]
        data["history"] = list(reversed(history))
        return data

    def market_history_inputs(self, start, end) -> list[dict]:
        period = self._range(start, end)
        data = self._parallel(
            {
                "calendar": ("tw_stock_trading_date", {"filters": period, "order": "date.asc"}),
                "price": ("tw_twse_price_indices", {"filters": period + (("index_name", "eq.發行量加權股價指數"),), "order": "date.asc"}),
                "stats": ("tw_twse_market_statistics", {"filters": period, "order": "date.asc"}),
                "spot": ("tw_stock_total_institutional_investors", {"filters": period, "order": "date.asc"}),
                "margin": ("tw_stock_total_margin_purchase_short_sale", {"filters": period, "order": "date.asc"}),
                "futures": ("tw_futures_institutional_investors", {"filters": period + (("product_name", "in.(TX,MTX,TMF)"),), "order": "date.asc"}),
                "options": ("tw_option_institutional_investors", {"filters": period + (("product_name", "eq.TXO"),), "order": "date.asc"}),
            }
        )
        by_price = {self._date(row["date"]): row.get("close") for row in data["price"]}
        by_stats = {}
        for row in data["stats"]:
            if str(row.get("category") or "").startswith("證券合計"):
                by_stats[self._date(row["date"])] = row.get("amount")
        by_spot = defaultdict(dict)
        for row in data["spot"]:
            diff = row.get("diff_amount")
            if diff is None:
                diff = self._num(row.get("buy_amount")) - self._num(row.get("sell_amount"))
            by_spot[self._date(row["date"])][row.get("investor_type")] = diff
        by_margin = defaultdict(dict)
        for row in data["margin"]:
            by_margin[self._date(row["date"])][row.get("margin_type")] = row.get("balance")
        by_futures = defaultdict(lambda: {"foreign_long": 0.0, "foreign_short": 0.0})
        weights = {"TX": 1.0, "MTX": 0.25, "TMF": 0.05}
        for row in data["futures"]:
            if str(row.get("investor_type")) not in ("外資", "Foreign_Investor"):
                continue
            weight = weights.get(row.get("product_name"), 0.0)
            target = by_futures[self._date(row["date"])]
            target["foreign_long"] += self._num(row.get("long_oi_volume")) * weight
            target["foreign_short"] += self._num(row.get("short_oi_volume")) * weight
        by_options = defaultdict(dict)
        for row in data["options"]:
            participant = "foreign" if str(row.get("investor_type")) in ("外資", "Foreign_Investor") else "dealer" if str(row.get("investor_type")) in ("自營商", "Dealer") else None
            call_put = "call" if str(row.get("call_put")) in ("買權", "CALL") else "put" if str(row.get("call_put")) in ("賣權", "PUT") else None
            if participant and call_put:
                by_options[self._date(row["date"])][f"{participant}_{call_put}"] = row.get("net_oi_amount")
        result = []
        for item in data["calendar"]:
            day = self._date(item["date"])
            spot = by_spot[day]
            margin = by_margin[day]
            result.append(
                {
                    "date": day, "close": by_price.get(day), "turnover": by_stats.get(day),
                    "foreign_spot": spot.get("Foreign_Investor"), "trust_spot": spot.get("Investment_Trust"), "dealer_spot": spot.get("Dealer_self"),
                    "margin_money": margin.get("MarginPurchaseMoney"), "short_balance": margin.get("ShortSale"),
                    **by_futures[day], **by_options[day],
                }
            )
        return result

    def monthly_oi_inputs(self, end, limit=260) -> list[dict]:
        raw = self.client.get_rows(
            "tw_futures_daily_price",
            filters=(("date", f"lte.{self._date(end)}"), ("futures_id", "eq.TX"), ("trading_session", "eq.position")),
            order="date.desc,contract_month.asc",
            limit=max(5000, limit * 16),
        )
        grouped = defaultdict(list)
        for row in raw:
            month = str(row.get("contract_month") or "")
            if "/" not in month:
                grouped[self._date(row["date"])].append(row)
        result = []
        for day in sorted(grouped, reverse=True)[:limit]:
            contracts = grouped[day]
            monthly = [row for row in contracts if re.fullmatch(r"[0-9]{6}", str(row.get("contract_month") or ""))]
            valid = [row for row in monthly if self._num(row.get("open_interest")) > 0]
            if not valid:
                continue
            near_month = min(str(row["contract_month"]) for row in valid)
            result.append(
                {
                    "date": day, "near_month": near_month,
                    "near_oi": sum(self._num(row.get("open_interest")) for row in monthly if str(row.get("contract_month")) == near_month),
                    "later_oi": sum(self._num(row.get("open_interest")) for row in monthly if str(row.get("contract_month")) > near_month),
                    "monthly_oi": sum(self._num(row.get("open_interest")) for row in monthly),
                    "weekly_oi": sum(self._num(row.get("open_interest")) for row in contracts if not re.fullmatch(r"[0-9]{6}", str(row.get("contract_month") or ""))),
                }
            )
        return result

    @staticmethod
    def _active_tx_by_date(rows) -> dict[str, dict]:
        grouped = defaultdict(list)
        for row in rows:
            month = str(row.get("contract_month") or "")
            if re.fullmatch(r"[0-9]{6}", month):
                grouped[AstronDashboardSource._date(row["date"])].append(row)
        result = {}
        for day, candidates in grouped.items():
            result[day] = sorted(candidates, key=lambda row: (-AstronDashboardSource._num(row.get("volume"), -1), str(row.get("contract_month") or "")))[0]
        return result

    def futures_history_inputs(self, start, end) -> list[dict]:
        period = self._range(start, end)
        data = self._parallel(
            {
                "futures": ("tw_futures_daily_price", {"filters": period + (("futures_id", "eq.TX"), ("trading_session", "eq.position")), "order": "date.asc"}),
                "spot": ("tw_stock_total_institutional_investors", {"filters": period, "order": "date.asc"}),
                "margin": ("tw_stock_total_margin_purchase_short_sale", {"filters": period, "order": "date.asc"}),
            }
        )
        front = self._active_tx_by_date(data["futures"])
        spot = defaultdict(dict)
        for row in data["spot"]:
            diff = row.get("diff_amount")
            if diff is None:
                diff = self._num(row.get("buy_amount")) - self._num(row.get("sell_amount"))
            spot[self._date(row["date"])][row.get("investor_type")] = diff
        margin = defaultdict(dict)
        for row in data["margin"]:
            margin[self._date(row["date"])][row.get("margin_type")] = row.get("balance")
        result = []
        for day in sorted(front):
            row = dict(front[day])
            row.update(
                date=day, dealer=spot[day].get("Dealer_self"), trust=spot[day].get("Investment_Trust"), foreign=spot[day].get("Foreign_Investor"),
                margin_volume=margin[day].get("MarginPurchase"), short_volume=margin[day].get("ShortSale"), margin_money=margin[day].get("MarginPurchaseMoney"),
            )
            result.append(row)
        return result

    def participant_history_inputs(self, start, end, *, foreign=True) -> list[dict]:
        period = self._range(start, end)
        investors = ("外資", "Foreign_Investor") if foreign else ("自營商",)
        data = self._parallel(
            {
                "index": ("tw_twse_index_ohlc", {"filters": period, "order": "date.asc"}),
                "futures_price": ("tw_futures_daily_price", {"filters": period + (("futures_id", "eq.TX"), ("trading_session", "eq.position")), "order": "date.asc"}),
                "futures_inst": ("tw_futures_institutional_investors", {"filters": period + (("product_name", "in.(TX,MTX,TMF)"),), "order": "date.asc"}),
                "options": ("tw_option_institutional_investors", {"filters": period + (("product_name", "eq.TXO"),), "order": "date.asc"}),
            }
        )
        front = self._active_tx_by_date(data["futures_price"])
        futures = defaultdict(lambda: {"long_oi": 0.0, "short_oi": 0.0})
        weights = {"TX": 1.0, "MTX": 0.25, "TMF": 0.05}
        for row in data["futures_inst"]:
            if str(row.get("investor_type")) not in investors:
                continue
            weight = weights.get(row.get("product_name"), 0.0)
            target = futures[self._date(row["date"])]
            target["long_oi"] += self._num(row.get("long_oi_volume")) * weight
            target["short_oi"] += self._num(row.get("short_oi_volume")) * weight
        options = defaultdict(dict)
        for row in data["options"]:
            if str(row.get("investor_type")) not in investors:
                continue
            prefix = "call" if str(row.get("call_put")) in ("買權", "CALL") else "put" if str(row.get("call_put")) in ("賣權", "PUT") else None
            if prefix:
                options[self._date(row["date"])][f"{prefix}_long"] = row.get("long_oi_volume")
                options[self._date(row["date"])][f"{prefix}_short"] = row.get("short_oi_volume")
        result = []
        for row in data["index"]:
            day = self._date(row["date"])
            result.append(
                {
                    "date": day, "spot_close": row.get("close"), "future_close": front.get(day, {}).get("close"),
                    **futures[day], **options[day],
                }
            )
        return result

    def large_trader_inputs(self, start, end) -> list[dict]:
        period = self._range(start, end)
        data = self._parallel(
            {
                "index": ("tw_twse_index_ohlc", {"filters": period, "order": "date.asc"}),
                "futures_price": ("tw_futures_daily_price", {"filters": period + (("futures_id", "eq.TX"), ("trading_session", "eq.position")), "order": "date.asc"}),
                "large": ("tw_futures_open_interest_large_traders", {"filters": period + (("futures_id", "eq.TX"), ("contract_type", "eq.all")), "order": "date.asc"}),
            }
        )
        front = self._active_tx_by_date(data["futures_price"])
        large = {self._date(row["date"]): row for row in data["large"]}
        result = []
        for row in data["index"]:
            day = self._date(row["date"])
            result.append({"date": day, "spot_close": row.get("close"), "future_close": front.get(day, {}).get("close"), **large.get(day, {})})
        return result

    def op_history_inputs(self, start, end) -> tuple[list[dict], list[dict]]:
        period = self._range(start, end)
        data = self._parallel(
            {
                "options": ("tw_option_institutional_investors", {"filters": period + (("product_name", "eq.TXO"),), "order": "date.asc"}),
                "futures": ("tw_futures_institutional_investors", {"filters": period + (("product_name", "in.(TX,MTX)"),), "order": "date.asc"}),
            }
        )
        options = [row for row in data["options"] if str(row.get("investor_type")) in ("外資", "Foreign_Investor", "自營商")]
        grouped = defaultdict(float)
        for row in data["futures"]:
            investor = str(row.get("investor_type"))
            if investor not in ("外資", "Foreign_Investor", "自營商"):
                continue
            participant = "外資" if investor in ("外資", "Foreign_Investor") else "自營商"
            weight = 1.0 if row.get("product_name") == "TX" else 0.25
            grouped[(self._date(row["date"]), participant)] += self._num(row.get("net_oi")) * weight
        futures = [{"date": key[0], "participant": key[1], "futures_net": value} for key, value in sorted(grouped.items())]
        return options, futures

    def baseline_rows(self, workbook, sheet, columns, start_row):
        return self.snapshots.baseline_rows(workbook, sheet, columns, start_row)

    def excel_headers(self, workbook, sheet, columns, header_rows=(1, 2)):
        return self.snapshots.headers(workbook, sheet, columns, header_rows)

    def excel_sheet_names(self, workbook):
        return self.snapshots.sheet_names(workbook)

    def excel_sheet_metadata(self, workbook, sheet):
        return self.snapshots.sheet_metadata(workbook, sheet)

    def excel_columns(self, workbook, sheet):
        return self.snapshots.columns(workbook, sheet)

    def excel_cells(self, workbook, sheet):
        return self.snapshots.cells(workbook, sheet)

    def connection_report(self, *, latest=None, force=False) -> list[dict]:
        if force:
            self.client.clear_cache()
        market_day = self._date(latest or self.latest_date())
        report = []
        for endpoint in self.REQUIRED_ENDPOINTS:
            filters = (("date", f"lte.{market_day}"),)
            started = time.monotonic()
            try:
                rows = self.client.get_rows(endpoint, filters=filters, order="date.desc", limit=1, cache_ttl=0 if force else 60)
                newest = self._date(rows[0]["date"]) if rows else None
                report.append(
                    {
                        "endpoint": endpoint, "http": 200, "state": "connected" if rows else "empty",
                        "rows": len(rows), "latest_date": newest, "market_date": market_day,
                        "fresh": bool(newest and newest >= market_day), "elapsed_ms": round((time.monotonic() - started) * 1000, 1), "error": None,
                    }
                )
            except Exception as exc:
                report.append(
                    {
                        "endpoint": endpoint, "http": None, "state": "error", "rows": 0,
                        "latest_date": None, "market_date": market_day, "fresh": False,
                        "elapsed_ms": round((time.monotonic() - started) * 1000, 1), "error": str(exc)[:300],
                    }
                )
        return report
