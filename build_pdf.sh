#!/usr/bin/env bash
# Regenerate the .docx + .html files, then render each .html to PDF with
# headless Google Chrome (LibreOffice headless convert is broken on this box).
set -euo pipefail
cd "$(dirname "$0")/.."

.venv/bin/python proposal/generate_proposal.py

CHROME="$(command -v google-chrome || command -v google-chrome-stable || command -v chromium || true)"
if [ -z "$CHROME" ]; then
  echo "No Chrome/Chromium found; skipping PDF. .docx and .html are still generated." >&2
  exit 0
fi

cd proposal/dist
for f in proposal_master proposal_OVCSA proposal_OSH; do
  "$CHROME" --headless --no-sandbox --disable-gpu --no-pdf-header-footer \
    --print-to-pdf="$f.pdf" "$f.html" >/dev/null 2>&1
  echo "pdf: $f.pdf"
done
