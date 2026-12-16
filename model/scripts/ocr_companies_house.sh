#!/bin/bash
# OCR Companies House image-only PDFs into per-document text files (page markers included).
# usage: ocr_companies_house.sh <list_file_of_pdf_paths_relative_to_companies_house_dir>
BASE="$(cd "$(dirname "$0")/.." && pwd)/company_documents/companies_house"
OUT="$BASE/_ocr_text"; mkdir -p "$OUT"
LOG="$OUT/_ocr_log.txt"
while read -r rel; do
  [ -z "$rel" ] && continue
  pdf="$BASE/$rel"; name=$(basename "$rel" .pdf); sub=$(dirname "$rel")
  mkdir -p "$OUT/$sub"; txt="$OUT/$sub/$name.txt"
  [ -s "$txt" ] && continue
  tmp=$(mktemp -d /tmp/ocrXXXX)
  pdftoppm -r 150 -gray "$pdf" "$tmp/p" 2>/dev/null
  ls "$tmp"/p-*.pgm | OMP_THREAD_LIMIT=1 xargs -P 4 -I{} sh -c 'tesseract "{}" "{}" >/dev/null 2>&1'
  : > "$txt.part"
  for f in $(ls "$tmp"/p-*.pgm | sort -t- -k2 -n); do pg=$(basename "$f" .pgm | sed 's/p-0*//'); echo "===== PAGE $pg =====" >> "$txt.part"; cat "$f.txt" >> "$txt.part" 2>/dev/null; done
  mv "$txt.part" "$txt"; rm -rf "$tmp"
  echo "$(date +%H:%M:%S) done $rel $(grep -c 'PAGE' "$txt") pages" >> "$LOG"
done < "$1"
echo "$(date +%H:%M:%S) ALL DONE $1" >> "$LOG"
