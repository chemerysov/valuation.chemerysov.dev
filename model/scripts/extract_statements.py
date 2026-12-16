"""Print key lines from the consolidated income statement and cash flow statement of an annual-report text
(made by pdftotext -layout). Usage: python3 extract_statements.py <txt> [--all]
Each line printed as  p<page>| <line>  so figures can be traced back to the PDF page."""
import sys, re
KEYS = re.compile(r"(^\s*(total )?revenue|^\s*sales|operating (profit|income|result)|^\s*EBIT\b|depreciation|amortisation|amortization|impairment|share[- ]based|"
                  r"cash generated (from|by) operations|net cash (generated |inflow |flows? )?(from|by|used in) operating|cash flows? from operating activities|"
                  r"purchases? of (property|tangible|intangible|software)|acquisition of (property|tangible|intangible)|capitali[sz]ed|investments? in (property|intangible|tangible)|payments? for (property|intangible|tangible)|"
                  r"lease|interest paid|income tax(es)? paid|tax paid|dividends? paid|purchase of own shares|repurchase|profit for the (year|period)|net income|"
                  r"basic earnings per share|diluted earnings per share|weighted average)", re.I)
def pages(path):
    t = open(path, encoding='utf-8', errors='ignore').read()
    return t.split('\f')
def has_num(s):
    return re.search(r"\(?\d[\d,\.]*\)?\s*$", s.rstrip()) is not None or re.search(r"\d{2,}", s) is not None
def find(pgs, must, avoid=None, maxn=2):
    hits = []
    for i, p in enumerate(pgs):
        low = p.lower()
        if all(re.search(m, low) for m in must) and not (avoid and re.search(avoid, low)):
            hits.append(i)
    return hits[:maxn]
def main():
    path = sys.argv[1]; full = '--all' in sys.argv
    pgs = pages(path)
    cf = find(pgs, [r"operating activities", r"investing activities", r"financing activities"], maxn=3)
    inc = find(pgs, [r"revenue|sales|net revenues", r"operating (profit|income)|ebit", r"per share"], avoid=r"five[- ]year|ten[- ]year", maxn=3)
    for label, idx in (("INCOME", inc), ("CASHFLOW", cf)):
        for i in idx:
            print(f"== {label} page {i+1}")
            for ln in pgs[i].splitlines():
                if not ln.strip() or not has_num(ln): continue
                if full or KEYS.search(ln):
                    print(f"p{i+1}| " + re.sub(r"\s{3,}", "   ", ln.strip())[:170])
main()
