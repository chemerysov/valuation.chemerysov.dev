#!/bin/bash
# OCR every PDF under $1 (recursively) into $2/<subdir>/<name>.txt, skipping ones already done.
SRC="$1"; OUT="$2"; mkdir -p "$OUT"; LOG="$OUT/_ocr_log.txt"
find "$SRC" -name "*.pdf" | sort | while read -r pdf; do
  rel="${pdf#$SRC/}"; sub=$(dirname "$rel"); name=$(basename "$rel" .pdf)
  mkdir -p "$OUT/$sub"; txt="$OUT/$sub/$name.txt"
  [ -s "$txt" ] && continue
  tmp=$(mktemp -d /tmp/ocrXXXX)
  pdftoppm -r 150 -gray "$pdf" "$tmp/p" 2>/dev/null
  ls "$tmp"/p-*.pgm | OMP_THREAD_LIMIT=1 xargs -P 2 -I{} sh -c 'tesseract "{}" "{}" >/dev/null 2>&1'
  : > "$txt.part"
  for f in $(ls "$tmp"/p-*.pgm | sort -t- -k2 -n); do pg=$(basename "$f" .pgm | sed 's/p-0*//'); echo "===== PAGE $pg =====" >> "$txt.part"; cat "$f.txt" >> "$txt.part" 2>/dev/null; done
  mv "$txt.part" "$txt"; rm -rf "$tmp"
  echo "$(date +%H:%M:%S) done $rel" >> "$LOG"
done
echo "$(date +%H:%M:%S) ALL DONE" >> "$LOG"
