#!/usr/bin/env bash
# Daily SQLite copy (14 days kept) → /root/backups/qalamly
set -euo pipefail
dir=/root/backups/qalamly; mkdir -p "$dir"
# Date and time in the name: a manual copy before a deploy never replaces the night's one, or another.
f="$dir/qalam-$(date +%F-%H%M%S).db"
dc="docker compose -f /opt/qalamly/deploy/docker-compose.yml"
$dc exec -T api rm -f /data/backup.db
$dc exec -T api node -e "new (require(\"node:sqlite\").DatabaseSync)(\"/data/qalam.db\").exec(\"VACUUM INTO '/data/backup.db'\")"
$dc cp api:/data/backup.db "$f"
$dc exec -T api rm -f /data/backup.db
gzip -f "$f"
find "$dir" -name "qalam-*.db.gz" -mtime +14 -delete
