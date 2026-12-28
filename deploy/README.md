# Production (qalamly.uz)

Runs on the same VPS as qalamai.uz, behind its Caddy (`/opt/qalamai/deploy/Caddyfile`), on the
`qalamai_default` network.

| Host | Served by |
|---|---|
| `qalamly.uz` (`www` redirects) | `web` nginx → `landing/` (+ generated `manifest.xml`) |
| `addin.qalamly.uz` | `web` nginx → add-in `dist/` (built with `VITE_API_BASE_URL=https://api.qalamly.uz`) |
| `api.qalamly.uz` | `api` (backend, SQLite in the `data` volume) |

- First time: `git clone` to `/opt/qalamly`, `cp deploy/server.env.example deploy/server.env`, fill it in,
  `cd deploy && docker compose up -d --build`.
- Update: `bash /opt/qalamly/deploy/update.sh`.
- Backup: `deploy/backup.sh` (cron 03:30) → `/root/backups/qalamly`, 14 days.
- Site watch: `deploy/uptime.sh` (cron every 2 min, log `/var/log/qalamly-uptime.log`) checks qalamly and qalamai from the outside in and the disk; 🔴/🟢 to the team's Telegram chat. It cannot see the whole server go off: an outside monitor (UptimeRobot on `https://api.qalamly.uz/health`) covers that.
