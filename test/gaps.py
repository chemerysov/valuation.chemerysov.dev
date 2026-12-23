# /// script
# requires-python = ">=3.12"
# dependencies = ["pymupdf"]
# ///
# The empty space at the foot of each page of the report's PDF, as a share of
# the page's text area, with the pages that end a section marked: a figure or
# table too tall for what is left of a page moves whole to the next and leaves
# a gap.   uv run test/gaps.py [dist/files/rightmove-valuation.pdf] [least share]
import sys

import pymupdf

path = sys.argv[1] if len(sys.argv) > 1 else "dist/files/rightmove-valuation.pdf"
least = float(sys.argv[2]) if len(sys.argv) > 2 else 0.25
doc = pymupdf.open(path)
pages = []
for page in doc:
    height = page.rect.height
    # The running foot stands in the bottom margin.
    foot = height - 60
    blocks = [b for b in page.get_text("blocks") if b[3] < foot and b[4].strip()]
    marks = [d["rect"] for d in page.get_drawings() if d["rect"].y1 < foot and d["rect"].height + d["rect"].width > 2]
    bottom = max([b[3] for b in blocks] + [r.y1 for r in marks] + [0])
    top = 45
    text = page.get_text()
    pages.append({"gap": max(0.0, (foot - bottom) / (foot - top)), "opens": "SECTION " in text.upper() and " OF 10" in text.upper()})
total = 0.0
for i, p in enumerate(pages):
    last = i + 1 == len(pages) or pages[i + 1]["opens"]
    total += p["gap"]
    if p["gap"] >= least:
        print(f"page {i + 1:>2}: {p['gap']:.0%} empty{'  (end of a section)' if last else ''}")
inside = [p["gap"] for i, p in enumerate(pages) if not (i + 1 == len(pages) or pages[i + 1]["opens"])]
print(f"{len(pages)} pages; {sum(1 for g in inside if g >= least)} pages inside a section at least {least:.0%} empty; mean inside a section {sum(inside) / len(inside):.0%}")
