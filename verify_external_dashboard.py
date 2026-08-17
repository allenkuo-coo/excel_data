"""Verify the public tunnel as the owning Windows user without exposing secrets."""

from __future__ import annotations

from datetime import datetime, timezone
import json
import os
from pathlib import Path
from urllib.parse import urlsplit, urlunsplit

import requests


BASE_DIR = Path(__file__).resolve().parent
_LEGACY_CONFIG_DIR = BASE_DIR.parent / "crawlers_v2"
CONFIG_DIR = Path(
    os.getenv("EXCEL_DASHBOARD_CONFIG_DIR")
    or (_LEGACY_CONFIG_DIR if _LEGACY_CONFIG_DIR.is_dir() else BASE_DIR)
).expanduser().resolve()
CREDENTIALS = CONFIG_DIR / ".dashboard_credentials"
URL_FILE = BASE_DIR / "dashboard_external_url.txt"
RESULT_FILE = BASE_DIR / "dashboard_external_security_result.json"


def _credentials() -> tuple[str, str]:
    values = {}
    for line in CREDENTIALS.read_text(encoding="utf-8").splitlines():
        if ":" in line:
            key, value = line.split(":", 1)
            values[key.strip().lower()] = value.strip()
    return values["username"], values["password"]


def main() -> int:
    public_url = URL_FILE.read_text(encoding="utf-8").splitlines()[0].strip().rstrip("/")
    parts = urlsplit(public_url)
    plain_url = urlunsplit(("http", parts.netloc, "/", "", ""))
    username, password = _credentials()
    session = requests.Session()

    health = session.get(f"{public_url}/healthz", timeout=30)
    plain = session.get(plain_url, timeout=30, allow_redirects=False)
    anonymous = session.get(f"{public_url}/", timeout=30, allow_redirects=False)
    status = session.get(f"{public_url}/api-status.json", auth=(username, password), timeout=90)
    payload = status.json() if status.ok else {}
    market_date = str(payload.get("market_date") or "")
    page = session.get(
        f"{public_url}/",
        params={"mode": "summary", "workbook": "market", "sheet": "圖表區", "date": market_date},
        auth=(username, password),
        timeout=90,
    )
    response_text = page.text + status.text

    checks = {
        "health_200": health.status_code == 200 and health.json() == {"status": "ok"},
        "plain_http_rejected_without_challenge": plain.status_code == 426 and "WWW-Authenticate" not in plain.headers,
        "https_requires_auth": anonymous.status_code == 401 and "WWW-Authenticate" in anonymous.headers,
        "authenticated_page_200": page.status_code == 200 and bool(market_date) and market_date in page.text,
        "api_status_15_of_15": status.status_code == 200 and payload.get("connected") == 15 and payload.get("fresh") == 15,
        "security_headers": all(
            header in page.headers
            for header in (
                "Strict-Transport-Security",
                "Content-Security-Policy",
                "X-Content-Type-Options",
                "X-Frame-Options",
                "Referrer-Policy",
            )
        ),
        "credentials_not_in_response": username not in response_text and password not in response_text,
    }
    result = {
        "checked_at": datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds"),
        "public_url": public_url,
        "passed": all(checks.values()),
        "checks": checks,
        "status_codes": {
            "health": health.status_code,
            "plain_http": plain.status_code,
            "anonymous_https": anonymous.status_code,
            "authenticated_page": page.status_code,
            "api_status": status.status_code,
        },
    }
    RESULT_FILE.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return 0 if result["passed"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
