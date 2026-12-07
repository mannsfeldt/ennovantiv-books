#!/bin/sh
# Print the invoice fixture to PDF with headless Chrome and report how many pages it made.
# A one-page invoice must print as exactly one page. Needs the test server running
# (python3 tests/serve.py) and Google Chrome installed.
#   sh tests/print/check.sh            -> "pages: 1"
CHROME="/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
OUT="${TMPDIR:-/tmp}/ennovantiv-print-check.pdf"
# invoice-fixture-tallscreen.html is the same page as a browser that measures 100vh from a
# tall screen window sees it (Safari does); that used to add an empty second page.
STATUS=0
for f in invoice-fixture invoice-fixture-tallscreen; do
  "$CHROME" --headless=new --disable-gpu --no-pdf-header-footer --virtual-time-budget=4000 \
    --print-to-pdf="$OUT" "http://localhost:8766/tests/print/$f.html" 2>/dev/null
  python3 - "$OUT" "$f" <<'PY' || STATUS=1
import re, sys
pages = len(re.findall(rb'/Type\s*/Page(?![a-z])', open(sys.argv[1], 'rb').read()))
print(f'{sys.argv[2]}: {pages} page(s)')
sys.exit(0 if pages == 1 else 1)
PY
done
exit $STATUS
