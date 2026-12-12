#!/bin/sh
# Usage: tests/regress.sh OUTDIR [SOFFICE]
# Converts every test deck with conversion_ppt.py and prints the check lines.
# SOFFICE = the LibreOffice binary to test with (soffice, soffice73, soffice64 ...).
HERE=$(cd "$(dirname "$0")" && pwd)
OUT=$1; S=${2:-soffice}
rm -rf "$OUT"; mkdir -p "$OUT"
cp "$HERE"/decks/*.odp "$OUT"/
CONVERSION_PPT_SOFFICE=$S python3 "$HERE/../conversion_ppt.py" "$OUT" -y > "$OUT/log.txt" 2>&1
echo "exit=$?"
grep -E "^/|✖|⚠|=>" "$OUT/log.txt" | sed "s#$OUT/##g" | cut -c1-210
