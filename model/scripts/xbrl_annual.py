import os
"""Annual and year-to-date series from SEC XBRL company facts (10-K / 10-Q), USD millions.
For each fiscal year the most recently filed value is kept, so restatements win."""
import json, datetime as dt, sys
TAGS = {
 'rev': ['Revenues', 'RevenueFromContractWithCustomerExcludingAssessedTax', 'SalesRevenueServicesNet', 'SalesRevenueNet'],
 'op': ['OperatingIncomeLoss'],
 'ni': ['NetIncomeLoss'],
 'ocf': ['NetCashProvidedByUsedInOperatingActivities'],
 'ppe': ['PaymentsToAcquirePropertyPlantAndEquipment', 'PaymentsToAcquireProductiveAssets'],
 'sw': ['PaymentsToDevelopSoftware'],
 'intang': ['PaymentsToAcquireIntangibleAssets'],
 'sbc': ['ShareBasedCompensation', 'AllocatedShareBasedCompensationExpense'],
 'finlease': ['FinanceLeasePrincipalPayments'],
 'intpaid': ['InterestPaidNet', 'InterestPaid'],
}
def load(path):
    return json.load(open(path))['facts'].get('us-gaap', {})
def days(f):
    if 'start' not in f: return None
    return (dt.date.fromisoformat(f['end']) - dt.date.fromisoformat(f['start'])).days
def series(g, key, kind='FY'):
    """kind FY: 10-K annual facts keyed by end date. kind YTD: 10-Q facts of ~9 months keyed by end date."""
    out = {}; src = {}
    for tag in TAGS[key]:
        if tag not in g: continue
        for unit, facts in g[tag]['units'].items():
            if unit != 'USD': continue
            for f in facts:
                d = days(f)
                if d is None: continue
                if kind == 'FY' and not (350 <= d <= 380 and f.get('form', '').startswith('10-K')): continue
                if kind == 'YTD' and not (260 <= d <= 285 and f.get('form', '').startswith('10-Q')): continue
                k = f['end']
                if k in src and src[k][0] != tag:
                    if key == 'ppe' and f['val'] / 1e6 > out[k]:          # capex: larger of the two tags (CoStar switched tags)
                        out[k] = f['val'] / 1e6; src[k] = (tag, f['filed'], f.get('accn'))
                    continue
                if k not in src or f['filed'] >= src[k][1]:
                    out[k] = f['val'] / 1e6; src[k] = (tag, f['filed'], f.get('accn'))
    return out, src
if __name__ == '__main__':
    for tk in sys.argv[1:]:
        g = load(os.path.join(os.environ.get('VAL_DIR', os.path.dirname(os.path.dirname(os.path.abspath(__file__)))), 'company_documents', 'peers', 'US_SEC_filings', 'xbrl_companyfacts', f'{tk}_companyfacts_xbrl.json'))
        print('=====', tk)
        cols = list(TAGS)
        data = {k: series(g, k)[0] for k in cols}
        ends = sorted(set().union(*[set(v) for v in data.values()]))
        print('end'.ljust(11) + ''.join(c.rjust(9) for c in cols))
        for e in ends:
            if e < '2005': continue
            print(e.ljust(11) + ''.join((f"{data[c][e]:9.1f}" if e in data[c] else ' ' * 9) for c in cols))
        ytd = {k: series(g, k, 'YTD')[0] for k in cols}
        for e in sorted(set().union(*[set(v) for v in ytd.values()]))[-3:]:
            print(('9M ' + e).ljust(11) + ''.join((f"{ytd[c][e]:9.1f}" if e in ytd[c] else ' ' * 9) for c in cols))

def same_filing_prior(g, key='rev'):
    """For each fiscal year end, the prior-year value shown in that year's own 10-K (like-for-like growth)."""
    out = {}
    for tag in TAGS[key]:
        if tag not in g: continue
        facts = [f for f in g[tag]['units'].get('USD', []) if f.get('form', '').startswith('10-K') and days(f) and 350 <= days(f) <= 380]
        by_acc = {}
        for f in facts: by_acc.setdefault(f['accn'], {})[f['end']] = f['val'] / 1e6
        for acc, d in by_acc.items():
            ends = sorted(d)
            cur = ends[-1]
            prev = [e for e in ends if e < cur]
            if prev and cur not in out:
                out[cur] = (d[cur], d[prev[-1]], tag)
    return out
