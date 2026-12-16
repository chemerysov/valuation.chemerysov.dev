#!/bin/bash
# Usage: pdf_to_text.sh <folder>  -> writes <folder>/_text/<name>.txt (layout mode, page breaks as form feeds)
d="$1"; mkdir -p "$d/_text"
for f in "$d"/*.pdf; do b=$(basename "$f" .pdf); o="$d/_text/$b.txt"; [ -s "$o" ] && continue; pdftotext -layout "$f" "$o" 2>/dev/null || echo "FAIL $f"; done
