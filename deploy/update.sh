#!/usr/bin/env bash
# Pull the latest qalamly and rebuild. Run: bash /opt/qalamly/deploy/update.sh
set -euo pipefail
cd /opt/qalamly
git pull --ff-only
cd deploy
docker compose build
docker compose up -d
docker compose ps
echo "deployed $(git rev-parse --short HEAD)"
