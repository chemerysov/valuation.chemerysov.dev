"""Changes inputs of a rebuilt workbook and recalculates it with xlcalc, to see that it still ties.
   flex_test.py <xlsx>
After each change no formula may give an error, and the checks that are identities (free cash flow two ways, the
balance sheet, the simulation at zero draws, the sensitivity grid, the market-implied values) must still pass."""
import sys
from xlcalc import Book, Err

IDENTITIES = ('Free cash flow to equity before', 'Free cash flow to equity 2015A', 'Free cash flow to the firm: the first calculation', 'Comps: Rightmove FCF', 'Balance sheet:', 'Monte_Carlo: value with all draws', 'Monte_Carlo: change in value in a technology shift', ': centre cell of the sensitivity table',
              'market-implied', 'Litigation: the probabilities', 'DCF value per share of Bear below Base', 'Revenue 2015A-2025A', 'Operating profit 2015A-2025A')
# (sheet, start of the label in column A, column of the figure, new figure); an input typed on several sheets is changed on each
CHANGES = {
    'tax rate 30%': [(sh, 'UK corporation tax rate', c, 0.30) for sh, c in (('Valuation', 3), ('Bear_and_Bull', 3), ('Assumptions', 3), ('Litigation', 6), ('Takeover', 6), ('Monte_Carlo', 7))],
    'gilt yield +1pp': [('Assumptions', 'Yield of 10-year gilts, 27 November 2026 (par yield)', 3, 0.06156)],
    'ARPA guidance for 2027 halved': [('Assumptions', 'Rise in average revenue per advertiser (ARPA) over 2027, guidance: lower end', 3, 50), ('Assumptions', 'Rise in average revenue per advertiser (ARPA) over 2027, guidance: higher end', 3, 55)],
    'inflation target 3%': [('Assumptions', 'Bank of England inflation target', 3, 0.03)],
    'legal costs of 2026 trebled': [(sh, 'Legal costs in 2026: lower end', 3, 12.0) for sh in ('Valuation', 'Bear_and_Bull')] + [(sh, 'Legal costs in 2026: higher end', 3, 21.0) for sh in ('Valuation', 'Bear_and_Bull')]
                                   + [('Litigation', 'Legal costs in 2026: lower end', 6, 12.0), ('Litigation', 'Legal costs in 2026: higher end', 6, 21.0)],
    'no Digital Services Tax': [(sh, 'Digital Services Tax (DST) applies', 3, 0) for sh in ('Valuation', 'Bear_and_Bull')],
    'capitalised development of 2026 +GBP20m': [('Assumptions', 'Capitalised development in 2026 above the 2025 amount', 3, 20.0)],
    'December buybacks GBP100m': [('Assumptions', 'Share buybacks still to be made in December 2026', 3, 100.0)],
    'net interest of 2027 doubled': [('Assumptions', 'Net interest cost of 2027: lower end', 3, 12.0), ('Assumptions', 'Net interest cost of 2027: higher end', 3, 20.0)],
    'claim of GBP3bn': [('Litigation', 'Amount claimed, with interest', 6, 3000.0)],
    'ordinary margin 25%': [(sh, 'Operating margin of an ordinary company', 3, 0.25) for sh in ('Valuation', 'Bear_and_Bull')],
    'four of five earlier changes moved the lead': [('Assumptions', 'Earlier changes in where a search for a home or a car starts that moved the lead', 3, 4)],
    'technology shift from 2030 to 2045': [('Assumptions', 'First year of the shift in the forecast', 3, 2030), ('Assumptions', 'Last year of the shift', 3, 2045)],
}

def rows(b, sh, label):
    ws = b.wb[sh]
    found = [r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.strip().startswith(label)]
    if not found: raise SystemExit(f'{sh}: no row starting with {label!r}')
    return found

def state(b):
    b.all()
    errors = sum(isinstance(v, Err) for v in b.memo.values())
    ck = b.wb['Checks']; failed = []
    for r in range(1, ck.max_row + 1):
        if isinstance(ck.cell(r, 5).value, str) and ck.cell(r, 5).value.startswith('=IF') and b.get('Checks', r, 5) != 'OK':
            failed.append(ck.cell(r, 1).value)
    res = b.wb['Results']
    value = next(b.get('Results', r, 6) for r in range(1, res.max_row + 1) if str(res.cell(r, 1).value).startswith('Expected value considering'))
    return errors, failed, value

path = sys.argv[1]
base = Book(path); e0, f0, v0 = state(base)
print(f'as built: {e0} errors, {len(f0)} checks fail, expected value {v0:.1f}p')
bad = e0 + len(f0)
for name, changes in {**CHANGES, 'all of them together': [c for cs in CHANGES.values() for c in cs]}.items():
    b = Book(path)
    for sh, label, col, new in changes:
        for r in rows(b, sh, label):
            assert not (isinstance(b.cells.get((sh, r, col)), str)), (sh, label, 'is a formula')
            b.cells[sh, r, col] = new
    errors, failed, value = state(b)
    broken = [f for f in failed if any(k in f for k in IDENTITIES) or f.startswith('Inputs typed on more than one sheet')]
    bad += errors + len(broken)
    print(f'{name}: {errors} errors, identities broken {len(broken)}, other checks outside their limits {len(failed) - len(broken)}, expected value {value:.1f}p')
    for f in broken: print('   ', f[:140])
print('PASS' if not bad else 'FAIL')
