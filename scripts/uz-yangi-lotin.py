"""Convert Uzbek Latin UI strings to the qalam ai orthography (oʻ→ö, gʻ→ğ, sh→ş, ch→ç).

Used for the add-in's own interface texts, so they match the qalam ai web app.
(The document transliteration engine — stage 4 — is a separate, tested TypeScript module.)
Usage: python3 -I scripts/uz-yangi-lotin.py <file> --mode locale|catalog|manifest
"""
import re, sys

PROTECT = ["AI Chat", "Word", "Times New Roman", "Microsoft", "DOCX", "Office", "PDF"]
APOS = "‘ʻ'`’"  # ‘ ʻ ' ` ’  (the tutuq belgisi ʼ U+02BC is left alone)

def convert(text: str) -> str:
    keep = {}
    for i, w in enumerate(PROTECT):
        token = f"\x00{i}\x00"
        if w in text:
            keep[token] = w
            text = text.replace(w, token)
    text = re.sub(f"O[{APOS}]", "Ö", text)
    text = re.sub(f"o[{APOS}]", "ö", text)
    text = re.sub(f"G[{APOS}]", "Ğ", text)
    text = re.sub(f"g[{APOS}]", "ğ", text)
    for a, b in (("SH", "Ş"), ("Sh", "Ş"), ("sh", "ş"), ("CH", "Ç"), ("Ch", "Ç"), ("ch", "ç")):
        text = text.replace(a, b)
    for token, w in keep.items():
        text = text.replace(token, w)
    return text

path, mode = sys.argv[1], sys.argv[2].removeprefix("--mode=") if "=" in sys.argv[2] else sys.argv[3]
src = open(path, encoding="utf-8").read()
if mode == "locale":      # every "key": "value" line
    out = re.sub(r'^(  "[\w.]+": ")(.*)(",)$', lambda m: m.group(1) + convert(m.group(2)) + m.group(3), src, flags=re.M)
elif mode == "catalog":   # uz: "value"
    out = re.sub(r'(\buz: ")([^"]*)(")', lambda m: m.group(1) + convert(m.group(2)) + m.group(3), src)
elif mode == "manifest":  # Locale="uz-Latn-UZ" Value="..."
    out = re.sub(r'(Locale="uz-Latn-UZ" Value=")([^"]*)(")', lambda m: m.group(1) + convert(m.group(2)) + m.group(3), src)
else:
    raise SystemExit(f"unknown mode {mode}")
open(path, "w", encoding="utf-8").write(out)
print(f"{path}: converted")
