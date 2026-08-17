"""Keep a Cloudflare Quick Tunnel attached to the loopback-only dashboard.

This is the zero-account temporary external entry point.  The public hostname
changes whenever Cloudflare creates a new tunnel, so the current URL is always
written to ``dashboard_external_url.txt``.
"""

from __future__ import annotations

from datetime import datetime, timezone
import os
from pathlib import Path
import re
import socket
import subprocess
import time
from urllib.request import urlopen


BASE_DIR = Path(__file__).resolve().parent
CLOUDFLARED = BASE_DIR / "tools" / "cloudflared.exe"
URL_FILE = BASE_DIR / "dashboard_external_url.txt"
LOG_FILE = BASE_DIR / "dashboard_tunnel.log"
ORIGIN = os.getenv("EXCEL_DASHBOARD_ORIGIN", "http://127.0.0.1:5062")
HEALTH_URL = f"{ORIGIN.rstrip('/')}/healthz"
URL_RE = re.compile(r"https://[a-z0-9-]+\.trycloudflare\.com", re.IGNORECASE)
CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


def _timestamp() -> str:
    return datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds")


def _append_log(line: str) -> None:
    if LOG_FILE.exists() and LOG_FILE.stat().st_size > 5 * 1024 * 1024:
        rotated = LOG_FILE.with_suffix(".log.1")
        rotated.unlink(missing_ok=True)
        LOG_FILE.replace(rotated)
    with LOG_FILE.open("a", encoding="utf-8") as stream:
        stream.write(f"{_timestamp()} {line.rstrip()}\n")


def _write_status(status: str, url: str = "") -> None:
    body = [url or "UNAVAILABLE", f"status={status}", f"updated_at={_timestamp()}"]
    temporary = URL_FILE.with_suffix(".tmp")
    temporary.write_text("\n".join(body) + "\n", encoding="utf-8")
    temporary.replace(URL_FILE)


def _origin_ready() -> bool:
    try:
        with urlopen(HEALTH_URL, timeout=3) as response:
            return response.status == 200 and b'"ok"' in response.read(256)
    except Exception:
        return False


def main() -> int:
    if not CLOUDFLARED.is_file():
        _write_status("cloudflared_missing")
        return 2

    # Holding this loopback socket prevents two scheduled instances from
    # creating competing public hostnames.
    singleton = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        singleton.bind(("127.0.0.1", 5063))
        singleton.listen(1)
    except OSError:
        return 0

    backoff = 5
    while True:
        while not _origin_ready():
            _write_status("waiting_for_dashboard")
            time.sleep(5)

        _write_status("connecting")
        command = [
            str(CLOUDFLARED),
            "tunnel",
            "--no-autoupdate",
            "--protocol",
            "http2",
            "--url",
            ORIGIN,
        ]
        _append_log("starting Cloudflare Quick Tunnel")
        process = subprocess.Popen(
            command,
            cwd=BASE_DIR,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=CREATE_NO_WINDOW,
        )
        published_url = ""
        assert process.stdout is not None
        for line in process.stdout:
            _append_log(line)
            match = URL_RE.search(line)
            if match:
                published_url = match.group(0).lower()
                _write_status("connected", published_url)
                backoff = 5
        return_code = process.wait()
        _append_log(f"cloudflared exited code={return_code}")
        _write_status("reconnecting", published_url)
        time.sleep(backoff)
        backoff = min(backoff * 2, 60)


if __name__ == "__main__":
    raise SystemExit(main())
