#!/bin/sh
# Usage: [PY=python3] tests/regress.sh OUTDIR [SOFFICE]
# Converts every test deck with conversion_ppt.py and prints the check lines.
# SOFFICE = the LibreOffice binary to test with (soffice, soffice73, soffice64 ...).
# PY      = the Python that runs the converter, e.g. py64 to run everything inside the
#           Ubuntu 20.04 test root made by tests/setup_lo_versions.sh (its own LibreOffice,
#           Python 3.8 and fonts; OUTDIR must then be under /tmp or /home).
# DECKS   = optional list of .odp files to use instead of tests/decks/*.odp
HERE=$(cd "$(dirname "$0")" && pwd)
OUT=$1; S=${2:-soffice}; PY=${PY:-python3}
rm -rf "$OUT"; mkdir -p "$OUT"
# converted in place (results go to OUTDIR), so links to tests/assets keep working
CONVERSION_PPT_SOFFICE=$S $PY "$HERE/../conversion_ppt.py" ${DECKS:-"$HERE"/decks/*.odp} -o "$OUT" -y > "$OUT/log.txt" 2>&1
echo "exit=$?"
grep -E "^/|✖|⚠|=>" "$OUT/log.txt" | sed -e "s#$OUT/##g" -e "s#$HERE/decks/##g" | cut -c1-210
