"""
Download the full text of every key Rightmove regulatory announcement (results, half-years,
trading updates, offer-period statements, board changes) from Investegate and save each one
as a readable text file, tables kept as pipe-separated rows.

Usage:

    pip install requests beautifulsoup4
    python scripts/fetch_full_reports.py

Input : data/events/rns_key_announcements_2006_2026.csv  (date, source, headline, url)
Output: reports/text/YYYY-MM-DD_<headline-slug>.txt and reports/text/index.csv

Investegate renders each announcement inside a declarative shadow root
(<template shadowrootmode="open">), so the parser reads that template's contents.
Gap: the FY2015 final results (26 Feb 2016) are not on Investegate's Rightmove page;
the FY2016 results include 2015 comparatives, or use the PDF on plc.rightmove.co.uk.
"""
import csv
import os
import re
import sys
import time
from datetime import datetime

import requests
from bs4 import BeautifulSoup

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
IN_CSV = os.path.join(ROOT, "data", "events", "rns_key_announcements_2006_2026.csv")
OUT_DIR = os.path.join(ROOT, "reports", "full_text_refetch")
HEADERS = {"User-Agent": "Mozilla/5.0 (research project; contact: you@example.com)"}


def html_to_text(html: str) -> str:
    soup = BeautifulSoup(html, "html.parser")
    tpl = soup.find("template", attrs={"shadowrootmode": True})
    root = BeautifulSoup(tpl.decode_contents(), "html.parser") if tpl else soup.body or soup
    for bad in root(["script", "style"]):
        bad.decompose()
    for tr in root.find_all("tr"):
        cells = [re.sub(r"\s+", " ", c.get_text(" ", strip=True)) for c in tr.find_all(["td", "th"])]
        cells = [c for c in cells if c]
        tr.replace_with("\n" + " | ".join(cells) + "\n")
    for tag in root.find_all(["p", "div", "h1", "h2", "h3", "h4", "h5", "li", "br"]):
        tag.append("\n")
    text = root.get_text()
    text = re.sub(r"[ \t ]+", " ", text)
    text = re.sub(r"\n\s*\n+", "\n", text)
    return text.strip() + "\n"


def slug(s: str) -> str:
    return re.sub(r"[^a-z0-9]+", "-", s.lower()).strip("-")[:60]


def main():
    os.makedirs(OUT_DIR, exist_ok=True)
    rows = list(csv.DictReader(open(IN_CSV, encoding="utf-8")))
    index = []
    for i, r in enumerate(rows, 1):
        d = datetime.strptime(r["date"], "%d %b %Y").strftime("%Y-%m-%d")
        name = f"{d}_{slug(r['headline'])}.txt"
        path = os.path.join(OUT_DIR, name)
        if not os.path.exists(path):
            try:
                resp = requests.get(r["url"], headers=HEADERS, timeout=60)
                resp.raise_for_status()
                text = html_to_text(resp.text)
                with open(path, "w", encoding="utf-8") as f:
                    f.write(f"{r['headline']}\n{r['date']} | {r['source']} | {r['url']}\n\n{text}")
                time.sleep(0.5)
            except Exception as e:  # keep going; report at the end
                print(f"FAILED {r['date']} {r['headline']}: {e}", file=sys.stderr)
                continue
        index.append([d, r["source"], r["headline"], name, os.path.getsize(path), r["url"]])
        print(f"[{i}/{len(rows)}] {name}")
    with open(os.path.join(OUT_DIR, "index.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["date", "source", "headline", "file", "bytes", "url"])
        w.writerows(index)


if __name__ == "__main__":
    main()
