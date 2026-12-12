#!/bin/sh
# Usage: tests/regress_all.sh OUTROOT
# Runs tests/regress.sh once per LibreOffice version, in parallel, each inside its own Ubuntu root
# (see tests/setup_lo_versions.sh): R64 = 20.04/LO 6.4/Python 3.8, R73 = 22.04/LO 7.3,
# R24 = this machine's LibreOffice, R268 = 26.10/LO 26.8/newest Python.  Results: OUTROOT/R*.txt
HERE=$(cd "$(dirname "$0")" && pwd)
OUT=$1
mkdir -p "$OUT"
for v in 64 73 24 268; do
    if [ $v = 24 ]; then py=python3; else py=py$v; fi
    command -v $py >/dev/null 2>&1 || { echo "R$v: $py not installed - skipped"; continue; }
    ( PY=$py "$HERE/regress.sh" "$OUT/R$v" soffice > "$OUT/R$v.txt" 2>&1 ) &
done
wait
for v in 64 73 24 268; do
    [ -f "$OUT/R$v.txt" ] || continue
    echo "=== R$v: $(head -1 "$OUT/R$v.txt"), $(grep -c '✖' "$OUT/R$v.txt") problem line(s), $(grep -c '⚠' "$OUT/R$v.txt") warning line(s)"
done
