"""Pull key line items (current year and prior year columns) from the consolidated income statement,
cash flow statement and the cash-flow reconciliation note of annual-report texts (pdftotext -layout).
Usage: python3 extract_long.py <out.csv> <txt files...>
Output: long CSV with file, page, statement, field, label text, current value, prior value.
Every row keeps the PDF page number so it can be checked by hand."""
import sys, re, csv, os
F = [
 ('revenue',   r'^(total )?(net )?(revenues?|sales|operating revenues?|turnover)\b(?! (growth|per|from))'),
 ('op_profit', r'^(group )?(operating (profit|income|result)|ebit\b|earnings before interest and tax|income from operations|profit from operations|results? from operating)'),
 ('pbt',       r'^(profit|income|result|earnings) before (income )?tax'),
 ('net_income',r'^(profit|income|net (profit|income)|result|earnings) (for|of) the (year|period)|^net (income|profit)\b|^earnings (from continuing operations )?after tax|^profit after tax'),
 ('eps_basic', r'^basic (earnings|eps)|^earnings per share.*basic|^basic\b.*\(?(pence|eur|sek|aud|chf|nok|usd|kr|p|cents)'),
 ('eps_diluted',r'^diluted (earnings|eps)|^earnings per share.*diluted|^diluted\b'),
 ('cash_gen_ops',r'^cash (generated|flows?) (from|by) operations'),
 ('ocf',       r'^net cash (flows? )?(generated |provided |inflow |from|by)*(from|by|provided by)? ?operating activities|^cash flows? from operating activities( of continuing operations)?$|^net cash from operating|^cash flows? from operating activities\s+[\(\d]|^net cash inflow from operating|^total cash flows? from operating'),
 ('tax_paid',  r'^(income )?tax(es)? paid|^income taxes? paid'),
 ('interest_paid', r'^interest paid|^payment of interest|^interest and other finance costs paid'),
 ('capex_ppe', r'^(purchases?|acquisitions?|investments?|payments?|expenditure) (of|in|for|on) (property|tangible|plant|fixed assets|equipment)|^capital expenditure'),
 ('capex_int', r'^(purchases?|acquisitions?|investments?|payments?|expenditure|additions?) (of|in|for|to|on) (other )?(intangible|software|capitali[sz]ed|internally)|^capitali[sz]ed (development|software|own work)|^development costs capitali[sz]ed|^internally (generated|developed)'),
 ('lease_principal', r'^(payments?|repayments?|principal)( of| on)? (the )?(principal )?(portion |element |elements |part )?(of )?(lease|finance lease)|^(lease|leasing) (liabilit(y|ies) )?(payments?|repayments?)|^repayment of lease|^amortisation of lease liabilities|^principal (elements|portion|payments) of lease'),
 ('da',        r'^depreciation(,| and| &)? ?(and )?(amortisation|amortization)?|^amortisation and depreciation|^depreciation, amortisation'),
 ('amort',     r'^amortisation|^amortization'),
 ('impairment',r'^impairment'),
 ('sbc',       r'^(equity[- ]settled )?share[- ]based (payment|compensation|incentive|remuneration)|^long[- ]term incentive|^stock[- ]based comp|^expense (related|relating) to share'),
 ('dividends_paid', r'^dividends? paid'),
 ('buybacks',  r'^(purchase|repurchase|buy[- ]?back)s? of (own|treasury|ordinary)? ?shares|^share (buyback|repurchase)'),
]
NUM = re.compile(r'\(?-?\d[\d,]*(?:\.\d+)?\)?|(?<!\w)[–—-](?!\w)')
def tonum(s):
    s = s.strip()
    if s in ('–','—','-'): return 0.0
    s = s.replace('–','-').replace('—','-')
    neg = s.startswith('(') or s.startswith('-')
    v = float(s.strip('()').replace(',','').lstrip('-'))
    return -v if neg else v
def dens(p):
    return len(re.findall(r'\d[\d,.]{2,}', p))
BAD = r'five[- ]year|ten[- ]year|multi[- ]year|at a glance|key figures|highlights|alternative performance|historical summary|segment information|quarterly'
def find_is(pgs, start):
    c = []
    for i in range(start, len(pgs)):
        l = pgs[i].lower()
        if re.search(r'\brevenues?\b|\bsales\b|net revenue|operating revenue|turnover', l) and re.search(r'per share|eps', l) and re.search(r'ebit|operating (profit|income|result)|(profit|income|earnings|result) before', l) and dens(pgs[i]) > 20 and not re.search(BAD, l):
            c.append(i)
    if not c: return []
    def sc(i):
        l = pgs[i].lower(); head = '\n'.join([x for x in pgs[i].splitlines() if x.strip()][:12]).lower()
        k = sum(1 for w in ['tax', 'diluted', 'basic', 'finance', 'attributable'] if w in l)
        return (3 if re.search(r'income statement|statements? of (comprehensive )?(income|profit|operations)|profit (and|or) loss', head) else 0) + k
    return [max(c, key=lambda i: (sc(i), -i))]
def find_cf(pgs, start):
    c = [i for i in range(start, len(pgs)) if 'operating activities' in pgs[i].lower() and 'investing activities' in pgs[i].lower() and dens(pgs[i]) > 20 and not re.search(BAD, pgs[i].lower())]
    if not c: return []
    def sc(i):
        l = pgs[i].lower(); head = '\n'.join([x for x in pgs[i].splitlines() if x.strip()][:12]).lower()
        k = sum(1 for w in ['taxes paid', 'tax paid', 'interest paid', 'dividends paid', 'depreciation', 'property, plant', 'intangible', 'lease'] if w in l)
        return (3 if re.search(r'statements? of cash ?flows?|cash ?flow statement', head) else 0) + k
    best = max(c, key=lambda i: (sc(i), -i))
    out = [best]
    if 'financing activities' not in pgs[best].lower() and best + 1 < len(pgs): out.append(best + 1)
    return out
NUMTOK = r'(?:\(?[-–]?\d[\d,]*(?:\.\d+)?\)?|[–—-])'
def lines_from(pg):
    raw = [re.sub(r'\s{2,}', '  ', l.strip()) for l in pg.splitlines() if l.strip()]
    out = []; last_label = None
    for t in raw:
        t = t.replace('–', '-').replace('—', '-') if re.fullmatch(r'[\s\d.,;()\-–—]+', t.split('  ')[-1] or '') else t
        if re.fullmatch(r'(?:\d{1,2}(?:\.\d{1,2})*\.?(?:;\s*\d(?:\.\d)*\.?)*\s+)?' + NUMTOK + r'(?:\s+' + NUMTOK + r')+', t):
            if last_label: out.append(last_label + '  ' + t); last_label = None
            continue
        if not re.search(r'\d', t) or re.fullmatch(r'.*[A-Za-z].*\s\d{1,2}(\.\d{1,2})*\.?', t):
            if re.search(r'[A-Za-z]{3}', t): last_label = t
            continue
        last_label = None
        out.append(t)
    return out
def parse(line):
    # label = text before first number-like token that is followed only by numbers
    # remove note references such as 3.1.  or  4.4.; 4.5.; 4.6.  or  4.5, 4.6  that sit between the label and the figures
    line = re.sub(r'\s{2,}\d{1,2}(?:\.\d{1,2})+\.?(?:[;,]\s*\d{1,2}(?:\.\d{1,2})*\.?)*(?=\s{2,})', '', line)
    line = re.sub(r'\s{2,}\d{1,2}[a-z]?(?:[;,]\s*\d{1,2}[a-z]?)+(?=\s{2,})', '', line)
    m = re.match(r'^(.*?[A-Za-z\)][^\d\(]*?)\s{2,}((?:\(?[-–]?\d[\d,]*(?:\.\d+)?\)?|[–—-])(?:\s+(?:\(?[-–]?\d[\d,]*(?:\.\d+)?\)?|[–—-]))*)\s*$', line)
    if not m: return None
    label, nums = m.group(1).strip(), m.group(2).split()
    vals = [tonum(x) for x in nums]
    # drop a leading note reference (small integer, no decimals/commas) when 3+ numbers present
    if len(vals) >= 3 and re.fullmatch(r'\d{1,2}(\.\d{1,2})*\.?', nums[0]): vals = vals[1:]
    return label, vals
def main():
    out = sys.argv[1]; files = sys.argv[2:]
    rows = []
    for f in files:
        pgs = open(f, encoding='utf-8', errors='ignore').read().split('\f')
        n = len(pgs); start = int(n * 0.25)
        cand_is = find_is(pgs, start)
        cf = find_cf(pgs, start)
        # reconciliation note with D&A and share-based payments
        rec = [i for i in range((cf[0] if cf else start), min(n, (cf[0] if cf else start) + 80)) if re.search(r'depreciation', pgs[i], re.I) and re.search(r'share[- ]based|equity[- ]settled|stock[- ]based', pgs[i], re.I)
               and re.search(r'cash (generated|flows?) (from|by) operations|operating activities|adjustments? for', pgs[i], re.I)][:2]
        for st, idx in (('IS', cand_is), ('CF', cf), ('REC', rec)):
            for i in idx:
                for li, line in enumerate(lines_from(pgs[i])):
                    p = parse(line)
                    if not p: continue
                    label, vals = p
                    lab = re.sub(r'^[\-•\s]+', '', label)
                    for field, rx in F:
                        if re.search(rx, lab, re.I):
                            rows.append([os.path.basename(f), i + 1, li, st, field, lab[:90], vals[0] if vals else '', vals[1] if len(vals) > 1 else '', ' '.join(map(str, vals[2:6]))])
                            break
    with open(out, 'w', newline='') as g:
        w = csv.writer(g); w.writerow(['file', 'page', 'line', 'statement', 'field', 'label', 'current', 'prior', 'extra'])
        w.writerows(rows)
    print(out, len(rows))
main()
