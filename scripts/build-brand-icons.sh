#!/bin/sh
# Rebuild ribbon icons and header logo assets from the brand sources in assets-src/brand/.
# Uses macOS `sips` (no extra dependencies). Sources are transparent PNG crops of the
# official "qalam ai" logo (assets-src/brand/qalam-logo-original.png).
set -eu
cd "$(dirname "$0")/.."
SRC=assets-src/brand
OUT=public/assets
mkdir -p "$OUT/brand"
for s in 16 32 64 80 128; do
  sips -z "$s" "$s" "$SRC/qalam-mark-square@full.png" --out "$OUT/icon-$s.png" >/dev/null
done
sips --resampleHeight 132 "$SRC/qalam-mark@full.png" --out "$OUT/brand/qalam-mark.png" >/dev/null
sips --resampleHeight 84 "$SRC/qalam-wordmark@full.png" --out "$OUT/brand/qalam-wordmark.png" >/dev/null
echo "Brand assets rebuilt in $OUT"
