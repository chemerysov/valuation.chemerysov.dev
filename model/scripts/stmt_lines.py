"""Print key lines of the consolidated income statement and cash flow statement for each report given.
Usage: python3 stmt_lines.py '<label regex>' files..."""
import sys, re
rx = re.compile(sys.argv[1], re.I)
for f in sys.argv[2:]:
    t = open(f, encoding='utf-8', errors='ignore').read().split('\f')
    n = len(t); start = int(n * 0.2)
    def dens(p): return len(re.findall(r'\d[\d,.]{2,}', p))
    isp = [i for i in range(start, n) if re.search(r'(income statement|statements? of (comprehensive )?(income|profit or loss|operations)|profit (and|or) loss)', '\n'.join(t[i].splitlines()[:15]).lower()) and dens(t[i]) > 15 and re.search(r'per share|eps', t[i].lower())]
    cfp = [i for i in range(start, n) if 'operating activities' in t[i].lower() and 'investing activities' in t[i].lower() and dens(t[i]) > 20 and re.search(r'cash ?flows?', '\n'.join(t[i].splitlines()[:15]).lower())]
    pages = (isp[:1] + cfp[:1] + ([cfp[0] + 1] if cfp and 'financing activities' not in t[cfp[0]].lower() else []))
    print(f'#### {f.split("/")[-1]}  pages {[p + 1 for p in pages]}')
    for i in pages:
        lines = [re.sub(r'\s{3,}', '   ', x.strip()) for x in t[i].splitlines() if x.strip()]
        for j, s in enumerate(lines):
            if rx.search(s):
                nxt = lines[j + 1] if j + 1 < len(lines) and not re.search(r'[A-Za-z]{3}', lines[j + 1]) else ''
                print(f'  p{i + 1}| {s[:140]}' + (f'  ||{nxt[:60]}' if nxt and not re.search(r'\d[\d,]{2,}', s) else ''))
