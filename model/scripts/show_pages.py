"""Find and print statement pages in an annual-report text.
Usage: python3 show_pages.py <txt> find            -> list candidate statement pages
       python3 show_pages.py <txt> <p1,p2,...> [rx] -> print those pages (lines with digits; optional regex filter)"""
import sys, re
t = open(sys.argv[1], encoding='utf-8', errors='ignore').read().split('\f')
if sys.argv[2] == 'find':
    pats = {'IS': r'(consolidated|group)?\s*(income statement|statements? of (comprehensive )?(income|profit or loss|operations)|profit and loss)',
            'CF': r'(consolidated|group)?\s*(statements? of cash ?flows?|cash ?flow statement)',
            'BS': r'(consolidated|group)?\s*(balance sheet|statements? of financial position)'}
    for k, rx in pats.items():
        hits = []
        for i, p in enumerate(t):
            head = '\n'.join([l for l in p.splitlines() if l.strip()][:8]).lower()
            if re.search(rx, head) and len(re.findall(r'\d[\d,.]{2,}', p)) > 25:
                hits.append(str(i + 1))
        print(k, ' '.join(hits[:12]))
else:
    rx = re.compile(sys.argv[3], re.I) if len(sys.argv) > 3 else None
    for p in sys.argv[2].split(','):
        i = int(p) - 1
        print(f'===== page {p}')
        for l in t[i].splitlines():
            if re.search(r'\d', l) and (rx is None or rx.search(l)):
                print(re.sub(r'\s{3,}', '   ', l.strip())[:175])
