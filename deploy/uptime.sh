#!/usr/bin/env bash
# Site watch, run by cron every 2 minutes on the server:
#   */2 * * * * bash /opt/qalamly/deploy/uptime.sh >> /var/log/qalamly-uptime.log 2>&1
# Checks the public addresses of qalamly and qalamai the way a user reaches them (DNS, Caddy, TLS,
# the containers), and the disk. Two failed checks in a row send 🔴 to the team's Telegram chat (the
# one the admin panel set for payments, else PAYMENTS_CHAT_ID), the first good one after sends 🟢;
# a site still down is reminded every 3 hours. It runs on the same machine: when the whole server
# is off, nothing here can say so — an outside monitor (UptimeRobot) covers that.
set -uo pipefail

ENV=${UPTIME_ENV:-/opt/qalamly/deploy/server.env}
STATE=${UPTIME_STATE:-/var/lib/qalamly-uptime}
REMIND_S=$((3 * 3600))
DISK_MAX=90 # % used on / before an alarm

CHECKS=(
  "qalamly.uz sayti|https://qalamly.uz/|"
  "qalamly API|https://api.qalamly.uz/health|\"status\":\"ok\""
  "qalamly add-in|https://addin.qalamly.uz/taskpane.html|"
  "qalamai.uz sayti|https://qalamai.uz/|"
  "qalamai API|https://qalamai.uz/api/v1/plans|"
)

mkdir -p "$STATE"
token=$(grep -m1 '^TELEGRAM_BOT_TOKEN=' "$ENV" | cut -d= -f2- | tr -d '"'"'")
[ -n "$token" ] || { echo "$(date -u +%FT%TZ) no TELEGRAM_BOT_TOKEN"; exit 1; }

# The chat the admin panel saved; kept, so alarms still go out while the API container is down.
chat=$(docker exec qalamly-api-1 node -e '
  const d = new (require("node:sqlite").DatabaseSync)("/data/qalam.db", { readOnly: true });
  const r = d.prepare("SELECT value FROM app_settings WHERE key = ?").get("payments_chat");
  const v = r ? JSON.parse(r.value) : null;
  process.stdout.write(v && v.chatId ? String(v.chatId) : "");
' 2>/dev/null) && [ -n "$chat" ] && echo "$chat" > "$STATE/chat"
[ -n "${chat:-}" ] || chat=$(cat "$STATE/chat" 2>/dev/null)
[ -n "${chat:-}" ] || chat=$(grep -m1 '^PAYMENTS_CHAT_ID=' "$ENV" | cut -d= -f2- | tr -d '"'"'")
[ -n "$chat" ] || { echo "$(date -u +%FT%TZ) no chat to tell"; exit 1; }

tell() {
  curl -sS -m 20 -o /dev/null "https://api.telegram.org/bot${token}/sendMessage" \
    --data-urlencode "chat_id=${chat}" --data-urlencode "text=$1" --data-urlencode "parse_mode=HTML" \
    || echo "$(date -u +%FT%TZ) telegram send failed"
}

now=$(date +%s)
# One check's result: up, or down after two failures in a row; tells only on a change (and reminders).
judge() { # id, name, ok(0/1), detail
  local id=$1 name=$2 ok=$3 detail=$4 f="$STATE/$1"
  local fails=0 down=0 since=0 told=0
  [ -f "$f" ] && read -r fails down since told < "$f"
  if [ "$ok" = 1 ]; then
    if [ "$down" = 1 ]; then
      tell "🟢 <b>${name}</b> yana ishlayapti ($(( (now - since + 59) / 60 )) daqiqa ishlamadi)."
      echo "$(date -u +%FT%TZ) up: $name"
    fi
    echo "0 0 0 0" > "$f"
    return
  fi
  fails=$((fails + 1))
  if [ "$down" = 0 ] && [ "$fails" -ge 2 ]; then
    down=1; since=$now; told=$now
    tell "🔴 <b>${name}</b> ishlamayapti: ${detail}"
    echo "$(date -u +%FT%TZ) down: $name ($detail)"
  elif [ "$down" = 1 ] && [ $((now - told)) -ge $REMIND_S ]; then
    told=$now
    tell "🔴 <b>${name}</b> hali ham ishlamayapti ($(( (now - since) / 60 )) daqiqa): ${detail}"
  fi
  echo "$fails $down $since $told" > "$f"
}

i=0
for c in "${CHECKS[@]}"; do
  IFS='|' read -r name url want <<< "$c"
  i=$((i + 1))
  body=$(curl -sS -m 20 -w '\n%{http_code}' "$url" 2>&1)
  code=${body##*$'\n'}
  body=${body%$'\n'*}
  if [ "$code" = 200 ] && { [ -z "$want" ] || grep -qF "$want" <<< "$body"; }; then
    judge "site$i" "$name" 1 ""
  elif [ "$code" = 200 ]; then
    judge "site$i" "$name" 0 "javob kutilganidek emas ($url)"
  else
    judge "site$i" "$name" 0 "HTTP ${code:-yoʻq} — $url"
  fi
done

used=$(df -P / | awk 'NR==2 { gsub("%", "", $5); print $5 }')
if [ "${used:-0}" -lt "$DISK_MAX" ]; then judge disk "Server diski" 1 ""
else judge disk "Server diski" 0 "${used}% toʻldi — eski backup va Docker obrazlarini tozalang"; fi
