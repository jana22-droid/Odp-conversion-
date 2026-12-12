#!/bin/sh
# Usage: tests/validate.sh FOLDER_OR_PPTX...
# Validates converted presentations three ways (each one is skipped if its tool is missing):
#   1. tests/package_check.py   - package rules (content types, relationships, ids)   [python3]
#   2. tests/ooxml_check        - Microsoft's Open XML SDK validator (Office 365 schema) [dotnet 8 SDK]
#   3. XSD schemas              - set OOXML_XSD_VALIDATOR to a validate.py that takes one .pptx
#                                  (for example the office/validate.py of Anthropic's pptx skill)
# Exit code: number of validators that reported a problem.
HERE=$(cd "$(dirname "$0")" && pwd)
FILES=$(for a in "$@"; do if [ -d "$a" ]; then find "$a" -name '*.pptx' | sort; else echo "$a"; fi; done)
[ -n "$FILES" ] || { echo "no .pptx files given"; exit 1; }
fail=0

echo "== package rules"
# shellcheck disable=SC2086
python3 "$HERE/package_check.py" $FILES | tail -1 | grep -q ' 0 with problems' || { python3 "$HERE/package_check.py" $FILES | grep -v ': OK$'; fail=$((fail+1)); }

echo "== Open XML SDK"
if command -v dotnet >/dev/null 2>&1; then
    DLL="$HERE/ooxml_check/bin/Release/net8.0/OoxmlCheck.dll"
    [ -f "$DLL" ] || dotnet build -c Release "$HERE/ooxml_check" >/dev/null 2>&1
    if [ -f "$DLL" ]; then
        # shellcheck disable=SC2086
        out=$(dotnet "$DLL" $FILES)
        echo "$out" | grep -v ': 0 error(s)$'
        echo "$(echo "$out" | grep -c ': 0 error(s)$') of $(echo "$FILES" | wc -l) file(s) without errors"
        echo "$out" | grep -qv ': 0 error(s)$' && fail=$((fail+1))
    else
        echo "   could not build tests/ooxml_check (needs the .NET 8 SDK and nuget.org) - skipped"
    fi
else
    echo "   dotnet not installed - skipped"
fi

echo "== XSD schemas"
if [ -n "$OOXML_XSD_VALIDATOR" ] && [ -f "$OOXML_XSD_VALIDATOR" ]; then
    n=0; bad=0
    for f in $FILES; do
        n=$((n+1))
        r=$(python3 "$OOXML_XSD_VALIDATOR" "$f" 2>&1)
        echo "$r" | grep -qi "error\|fail" && { bad=$((bad+1)); echo "$f:"; echo "$r" | head -20; }
    done
    echo "$((n-bad)) of $n file(s) schema-valid"
    [ $bad -eq 0 ] || fail=$((fail+1))
else
    echo "   OOXML_XSD_VALIDATOR not set - skipped"
fi
exit $fail
