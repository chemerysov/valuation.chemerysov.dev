import pdfplumber, json, sys, re
pdf = pdfplumber.open(sys.argv[1])
rows = []
for pi, page in enumerate(pdf.pages):
    tables = page.extract_tables()
    for t in tables:
        for r in t:
            rows.append([pi+1] + [(c or '').replace('\n', ' ').strip() for c in r])
json.dump(rows, open(sys.argv[2], 'w'), indent=0)
print(len(rows))
from collections import Counter
print(Counter(len(r) for r in rows))
for r in rows[:12]: print([x[:60] if isinstance(x,str) else x for x in r])
