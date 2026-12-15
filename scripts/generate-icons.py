"""Generate OfficeAI PNG icons (lime gradient rounded square with white sparkles).

Pure standard library (zlib/struct), so no image dependencies are needed.
Usage: python3 -I scripts/generate-icons.py public/assets
"""
import math, struct, sys, zlib
from pathlib import Path

LIME_A = (200, 245, 122)  # #C8F57A
LIME_B = (134, 214, 58)   # #86D63A

def star(u, v, cx, cy, r):
    dx, dy = abs(u - cx) / r, abs(v - cy) / r
    return dx ** 0.5 + dy ** 0.5 <= 1.0

def pixel(x, y, s):
    # supersample 4x4 for anti-aliasing
    acc = [0.0, 0.0, 0.0, 0.0]
    for sy in range(4):
        for sx in range(4):
            u = (x + (sx + 0.5) / 4) / s
            v = (y + (sy + 0.5) / 4) / s
            r = 0.22  # corner radius
            dx = max(r - u, 0, u - (1 - r)); dy = max(r - v, 0, v - (1 - r))
            if dx * dx + dy * dy > r * r:
                continue
            white = star(u, v, 0.44, 0.56, 0.36) or star(u, v, 0.70, 0.28, 0.15)
            k = (u + v) / 2
            bg = tuple(int(LIME_A[i] + (LIME_B[i] - LIME_A[i]) * k) for i in range(3))
            c = (255, 255, 255) if white else bg
            acc[0] += c[0]; acc[1] += c[1]; acc[2] += c[2]; acc[3] += 255
    n = 16
    return tuple(int(a / n) if i == 3 else (int(a / max(acc[3] / 255, 1e-9)) if acc[3] else 0) for i, a in enumerate(acc))

def png(size):
    rows = b"".join(b"\x00" + b"".join(bytes(pixel(x, y, size)) for x in range(size)) for y in range(size))
    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", size, size, 8, 6, 0, 0, 0)) + chunk(b"IDAT", zlib.compress(rows, 9)) + chunk(b"IEND", b"")

out = Path(sys.argv[1])
out.mkdir(parents=True, exist_ok=True)
for s in (16, 32, 64, 80, 128):
    (out / f"icon-{s}.png").write_bytes(png(s))
    print("wrote", out / f"icon-{s}.png")
