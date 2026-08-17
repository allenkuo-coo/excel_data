# cloudflared

`dashboard_tunnel.py` expects the Windows connector at:

```text
tools/cloudflared.exe
```

Download `cloudflared-windows-amd64.exe` from the official Cloudflare release
page, verify its published SHA-256 digest, rename it to `cloudflared.exe`, and
keep it untracked. The binary is intentionally excluded from this repository.

https://github.com/cloudflare/cloudflared/releases/latest
