# Rightmove PLC valuation model builder (openpyxl). Every number the model computes is an Excel formula.
# A fill says what a cell holds: F_SRC a figure typed in from a source, F_KEY one set by judgement, F_LINK a formula that takes figures from other sheets
# (set by `links` at the end); a formula on figures of its own sheet has none. Sources are written next to inputs.
import csv, datetime as dt, functools, json, math, re
from copy import copy
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L, column_index_from_string, range_boundaries
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.worksheet.hyperlink import Hyperlink

import os
_HERE = os.path.dirname(os.path.abspath(__file__))
VAL = os.environ.get('VAL_DIR', os.path.dirname(_HERE))          # the project folder
os.environ['VAL_DIR'] = VAL
OUT = os.path.join(VAL, 'rightmove_valuation.xlsx')
DATA_OUT = os.path.join(VAL, 'data', 'model_inputs')
FUND = os.path.join(VAL, 'data', 'fundamentals')
PEER_PY = os.path.join(VAL, 'scripts', 'peer_reports')
FONT = 'Arial'
BLACK, GREY, WHITE, LINK = '000000', '808080', 'FFFFFF', '0563C1'
F_HDR = PatternFill('solid', fgColor='1F3864')
F_SUB = PatternFill('solid', fgColor='D9E1F2')
F_SRC = PatternFill('solid', fgColor='E2EFDA')
F_KEY = PatternFill('solid', fgColor='FFFF00')
F_LINK = PatternFill('solid', fgColor='FCE4D6')
F_HIST = PatternFill('solid', fgColor='F2F2F2')
THIN = Side(style='thin', color='BFBFBF')
TOTAL = Border(top=Side(style='thin', color='808080'))    # the line above a total

NUM = '#,##0.0;(#,##0.0);"-"'
NUM0 = '#,##0;(#,##0);"-"'
NUM2 = '#,##0.00;(#,##0.00);"-"'
NUM3 = '0.000'
PCT = '0.0%;(0.0%);"-"'
PCT2 = '0.00%;(0.00%);"-"'
MULT = '0.0"x";(0.0"x");"-"'
DATE = 'yyyy-mm-dd'

wb = Workbook()
wb.remove(wb.active)


def font(color=BLACK, bold=False, italic=False, size=10):
    return Font(name=FONT, color=color, bold=bold, italic=italic, size=size)


def lit(x):
    """A number as Excel writes it inside a formula (274.0 is 274), so that a copy saved by Excel holds the same formula text."""
    s = repr(float(x))
    return s[:-2] if s.endswith('.0') else s
def put(ws, ref, v, color=None, fmt=None, bold=False, fill=None, italic=False, size=10, wrap=False, align=None):
    c = ws[ref]
    c.value = v
    if color is None and fill is None and isinstance(v, (int, float, dt.date)) and not isinstance(v, bool): fill = F_SRC    # a colour given, even black, says the number is a label, such as a year
    c.font = font(color or BLACK, bold, italic, size)
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    if wrap or align:
        c.alignment = Alignment(wrap_text=wrap, horizontal=align)
    return c


# The colour legend: on Background, and under the title of every sheet that has a filled figure. Each entry names a fill and
# what it means; a sheet whose green cells have a closer meaning gives its own words.
LEGEND = {'src': ('Green fill', 'figure typed in from a source', F_SRC), 'key': ('Yellow fill', 'figure set by judgement', F_KEY),
          'link': ('Orange fill', 'formula that takes figures from other sheets', F_LINK), 'formula': ('No fill', 'formula on figures of this sheet only', None)}
FILLS = {'Valuation': {'src': 'figure typed in from a source, named in the notes under its heading or beside it', 'key': '', 'link': ''},
         'Assumptions': {'src': 'figure typed in from a source, named in the row under it or above its table', 'key': '', 'link': ''},
         'Bear_and_Bull': {'src': 'figure typed in from a source, named in the notes under its heading or beside it', 'key': '', 'link': ''},
         'Monte_Carlo': {'src': 'figure typed in from a source named beside it, or a random draw, generated once and stored as a value', 'link': ''},
         'Comps': {'src': 'figure typed in from market data or a company report (section 5)', 'key': '', 'link': ''},
         'Market_History': {'src': 'figure typed in from a source, named beside it or under its table', 'link': ''},
         'Peer_History': {'src': 'figure typed in from a source, named beside it or in the note of its table', 'key': '', 'link': ''},
         'Takeover': {'src': 'figure typed in from a source, named beside it', 'key': '', 'link': ''},
         'Litigation': {'src': 'figure typed in from a source, named beside it', 'key': '', 'link': ''},
         'Price_Data': {'src': 'price, index level or interest rate, typed in from the sources named above', 'link': ''},
         'Checks': {'src': 'limit of a check, or an analyst forecast, typed in from the source named in its label or note', 'link': ''},
         'Results': {'src': 'figure typed in from a source, named beside it', 'link': ''}}
def top(name):
    """The first row of a sheet under its title, its note and its colour legend, with an empty row between."""
    return 3 + len(FILLS[name]) + 2
def title(ws, text, sub=None):
    put(ws, 'A1', text, bold=True, size=14)
    if sub: put(ws, 'A2', sub, italic=True, color=GREY)
    fills = FILLS.get(ws.title, {})
    for i, k in enumerate([*fills, 'formula'] if fills else []):
        name, what, look = LEGEND[k]
        what = fills.get(k) or what
        if ws.title in ONE_CELL:
            put(ws, f'A{3 + i}', f'{name}: {what}', fill=look)
            if ONE_CELL[ws.title] != 'A': ws.merge_cells(f'A{3 + i}:{ONE_CELL[ws.title]}{3 + i}')
        else: put(ws, f'A{3 + i}', name, fill=look); put(ws, f'B{3 + i}', what)
# Sheets whose first column is wide: each line of the legend is one filled cell, as wide as the labels of the sheet, from A to this column.
ONE_CELL = {'Valuation': 'A', 'Assumptions': 'A', 'Bear_and_Bull': 'A', 'Checks': 'A', 'Takeover': 'D', 'Litigation': 'D', 'Results': 'E'}


def band(ws, row, text, ncols=16):
    for c in range(1, ncols + 1):
        ws.cell(row=row, column=c).fill = F_HDR
    put(ws, f'A{row}', text, color=WHITE, bold=True)


def subband(ws, row, text, ncols=16):
    for c in range(1, ncols + 1):
        ws.cell(row=row, column=c).fill = F_SUB
    put(ws, f'A{row}', text, bold=True)


def section(ws, row, text, note='', ncols=16):
    """A section heading: a short name, and any explanation in the row under it. Returns the last row used."""
    subband(ws, row, text, ncols)
    if note:
        row += 1; put(ws, f'A{row}', note, color=GREY, italic=True)
    return row


def part(ws, t, first=False):
    """A named subsection: an empty row, unless it opens its section, then its name in bold."""
    global r
    r += 1 if first else 2
    put(ws, f'A{r}', t, bold=True)


def gridlines():
    return ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill='D9D9D9', w=9525)))
def widths(ws, w):
    for i, x in enumerate(w, 1):
        ws.column_dimensions[L(i)].width = x


def arrf(ws, ref, formula, fmt=None, bold=False, fill=None, color=BLACK):
    ws[ref] = ArrayFormula(ref, formula)
    c = ws[ref]; c.font = font(color, bold)
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    return c


def fnum(x):
    try: return float(x)
    except: return None

# ------------------------------------------------------------------ data
H = {}
with open(FUND + '/rmv_annual_financials_2006_2025.csv') as f:
    for row in csv.DictReader(f):
        H[row['item']] = {y: row[str(y)] for y in range(2006, 2026)}


def hv(item, y, scale=1000.0):
    v = H[item][y]
    if v in ('', None, 'nan'): return None
    return float(v) / scale

HC = {}
with open(FUND + '/rmv_headcount_costs_2005_2025.csv') as f:
    for row in csv.DictReader(f):
        HC[int(row['year'])] = row
KPI = {}
with open(FUND + '/rmv_operating_kpis_2006_2026.csv') as f:
    for row in csv.DictReader(f):
        KPI[row['period']] = row

RULE_END = 2036                          # last year of the forecast rules calculated from the evidence
FC_END = 2056                            # last forecast year; from RULE_END + 1 each driver moves in a straight line to the steady state the terminal value assumes
YEARS = list(range(2015, FC_END + 1))    # the years of the model: columns C..M hold 2015A-2025A, N..AR 2026E-2056E
YCOL = {y: L(3 + i) for i, y in enumerate(YEARS)}
YL = YCOL[FC_END]                        # its last forecast column
FC = [y for y in YEARS if y >= 2026]     # forecast years (2026E..2056E)
EXPL = [y for y in YEARS if y >= 2027]   # discounted years
RULE = [y for y in EXPL if y <= RULE_END]
FADE = [y for y in EXPL if y > RULE_END]
FADE_YRS = f'{RULE_END + 1}E-{FC_END}E'   # the FADE years as the sheets write them
def left(y):
    """In a year of FADE, the share of the way from the RULE_END value to the steady state still to go, as a formula (above 1 in the years before)."""
    return f'{FC_END - y}/{FC_END - RULE_END}'
def ylab(y): return f'{y}A' if y <= 2025 else f'{y}E'
SCEN = ['Bear', 'Base', 'Bull']

# ================================================================== REPORTED FIGURES of Rightmove: the Valuation sheet shows the years, the Assumptions sheet the half-years
HY = [y for y in YEARS if y <= 2025]
H25, H26 = 'H1 2025', 'H1 2026'
REP = {}                                 # line -> {year or half-year: figure as typed}
def rep(key, years, h25=None, h26=None):
    years = {y: years(y) if callable(years) else years.get(y) for y in HY}
    REP[key] = {k: v for k, v in {**years, H25: h25, H26: h26}.items() if v is not None}
def kp(p, k):
    v = KPI.get(p, {}).get(k)
    try: return float(v)
    except: return None
SEG = {2015: (147.102, 30.475, 14.552), 2016: (168.311, 33.893, 17.789), 2017: (185.217, 39.478, 18.578), 2018: (201.022, 46.167, 20.632),
       2019: (209.268, 55.482, 24.570), 2020: (141.636, 40.656, 23.425), 2021: (224.490, 50.026, 30.370), 2022: (247.3, 52.6, 32.7),
       2023: (262.0, 66.4, 35.9), 2024: (280.0, 69.2, 40.7), 2025: (304.7, 75.3, 45.1)}
rep('rev_ea', lambda y: SEG[y][0], 150.8, 163.9)
rep('rev_nh', lambda y: SEG[y][1], 37.5, 38.2)
rep('rev_oth', lambda y: SEG[y][2], 23.4, 23.7)
rep('rev', lambda y: hv('revenue', y), 211.730, 225.848)
rep('rental', {2024: 5.2, 2025: 7.1}, 3.3, 5.6)
rep('comm', {2024: 13.5, 2025: 15.3}, 7.4, 8.4)
rep('mort', {2024: 4.7, 2025: 6.8}, 4.5, 3.4)
rep('arpa_tot', lambda y: kp(f'FY{y}', 'arpa_gbp_per_month'), 1609, 1726)
rep('arpa_ea', {2023: 1356, 2024: 1440, 2025: 1530}, 1520, 1636)
rep('nh_arpa', {2023: 1825, 2024: 1987, 2025: 2135}, 2093, 2247)
rep('mem', lambda y: kp(f'FY{y}', 'total_membership'), 19323, 19357)
rep('br', lambda y: kp(f'FY{y}', 'agency_branches'), 16382, 16591)
rep('dev', lambda y: kp(f'FY{y}', 'new_homes_developments'), 2941, 2766)
rep('heads', lambda y: float(HC[y]['avg_employees']), 898, 935)
rep('payroll', lambda y: float(HC[y]['total_payroll_gbp000']) / 1000, 35.984, 41.397)
rep('dep', lambda y: hv('depreciation', y), 1.894, 2.541)
rep('amort', lambda y: hv('amortisation', y), 1.920, 3.038)
rep('uop', lambda y: hv('op_profit_pre_sbp', y), 151.276, 155.124)
rep('sbp', lambda y: -hv('sbp_charge', y), 5.891, 4.635)
rep('sbp_ni', lambda y: -hv('ni_on_sbp', y) if y <= 2019 else None)
rep('oneoff', {2024: 9.230}, 0.0, 2.321)
rep('ebit', lambda y: hv('op_profit', y), 145.385, 148.168)
rep('pbt', lambda y: hv('pbt', y), 146.538, 149.107)
rep('tax', lambda y: -hv('tax_expense', y), 36.630, 37.894)
rep('ni', lambda y: hv('net_income', y), 109.908, 111.213)
rep('eps', lambda y: round(hv('eps_basic_p', y, 1) / (10 if y < 2018 else 1), 3), 14.1, 14.8)
rep('avg_sh', {2015: 960.147530, 2016: 939.603530, 2017: 919.292010, 2018: 901.276350, 2019: 884.363137, 2020: 871.183559, 2021: 858.770021, 2022: 835.319862, 2023: 813.336856, 2024: 790.217466, 2025: 772.382123},
    777.149375, 753.445230)
rep('pre_wc', lambda y: hv('cfo_before_wc', y), 153.740, 158.340)
rep('cgo', lambda y: hv('cash_generated_ops', y), 155.682, 160.713)
rep('fin_paid', lambda y: -hv('fin_expenses_paid', y), 0.303, 0.272)
rep('taxpaid', lambda y: -hv('tax_paid', y), 35.331, 37.386)
rep('cfo', lambda y: hv('cfo', y), 120.048, 123.055)
rep('int_rec', lambda y: hv('interest_received', y), 1.357, 1.116)
rep('capex_ppe', lambda y: -hv('capex_ppe', y), 0.387, 0.464)
rep('capdev', lambda y: -hv('capex_intangibles', y), 4.033, 6.248)
rep('lease', lambda y: -hv('lease_principal_paid', y) if hv('lease_principal_paid', y) else None, 1.539, 1.974)
rep('n_sbc', lambda y: hv('sbp_noncash', y), 4.541, 4.593)
rep('n_oth', {2016: 0.042, 2017: 0.223, 2018: 0.007, 2019: 0.283, 2020: -0.020, 2021: -0.084, 2024: 3.000, 2025: 0.852}, 0, 0)
rep('div', lambda y: -hv('dividends_paid', y), 47.390, 49.649)
rep('bb', lambda y: -hv('buyback_cancellation', y), 65.000, 73.604)
rep('cash', lambda y: (hv('cash', y) or 0) + (hv('money_market_deposits', y) or 0), 42.405, 34.345)
rep('ebt', lambda y: None if hv('buyback_sip_ebt', y) is None else round(-hv('buyback_sip_ebt', y), 3))
rep('opt', lambda y: None if hv('option_proceeds', y) is None else round(hv('option_proceeds', y), 3))
rep('acq', lambda y: round(-hv('acquisitions', y), 3) if hv('acquisitions', y) else None)
rep('recv', lambda y: (hv('trade_receivables', y) or 0) + (hv('contract_assets', y) or 0))
rep('pay', lambda y: -((hv('trade_payables', y) or 0) + (hv('contract_liabilities', y) or 0)))
rep('ppe', lambda y: hv('ppe', y))
rep('intang', lambda y: hv('intangibles', y))
rep('lease_liab', lambda y: -hv('lease_liabilities_SUM', y) if hv('lease_liabilities_SUM', y) else None)
rep('net_assets', lambda y: hv('net_assets', y))

# ================================================================== THE MODEL: one operating model and valuation for each scenario
# Base is the Valuation sheet, with the actual years and the reported detail; Bear and Bull are two blocks of Bear_and_Bull. The
# layout runs twice: first without a sheet, which gives every line its row (MR), so that any sheet may refer to it; then, once
# every figure it refers to has its cell, to write the sheets (write_models).
MS = {'Base': 'Valuation', 'Bear': 'Bear_and_Bull', 'Bull': 'Bear_and_Bull'}
MR = {s: {} for s in SCEN}               # scenario -> line -> row
ACT = {}                                 # line -> the figure or formula template of an actual year, or None where nothing was reported
GI, DR, EV, W = {}, {}, {}, {}           # the cells of the Assumptions sheet: single figures, forecast drivers, evidence, cost of capital
ELSE = {}                                # cells of the other sheets that the Valuation sheet shows
XREF = re.compile(r'\[(=?)(\w+)(<|@\w+(?::\w+)?)?\]|\{(w\.|x\.)?(\w+)\}|~(\w+)~')
def expand(s, text, y=None):
    """The formula a template stands for in scenario s and year y. [line] is the line in this year, [line<] in the year before,
    [line@2027] in that year, [line@2027:END] in those years, [=line] a single figure, in column C; ~driver~ is a forecast driver of
    the Assumptions sheet, {name} a single figure there, {w.name} one of its cost of capital section, {x.name} a cell of another sheet."""
    def ref(m):
        single, line, when, kind, name, driver = m.groups()
        if driver: return f'Assumptions!{ICOL[y]}{DR[(driver, s)]}'
        if name: return ELSE[name] if kind == 'x.' else f'Assumptions!{(W if kind else GI)[name]}'
        row = MR[s][line]
        if single: return f'$C${row}' if y else f'C{row}'
        if not when: return f'{YCOL[y]}{row}'
        if when == '<': return f'{YCOL[y - 1]}{row}'
        return ':'.join(f'{YCOL[FC_END if e == "END" else int(e)]}{row}' for e in when[1:].split(':'))
    return '=' + XREF.sub(ref, text)
def mv(line, y0=None, y1=None, s='Base'):
    """A cell of the model of scenario s for a formula on another sheet: a single figure, a year, or a range of years."""
    row = MR[s][line]
    return f'{MS[s]}!' + (f'C{row}' if y0 is None else f'{YCOL[y0]}{row}' + (f':{YCOL[y1]}{row}' if y1 else ''))
HALF, HT = {H25: 'C', H26: 'D'}, {}       # the half-year table of the Assumptions sheet: its columns and its rows
def rmv(line, p):
    """The reported figure of a line in an actual year (on the Valuation sheet) or a half-year (on the Assumptions sheet)."""
    return mv(line, p) if p in HY else f'Assumptions!{HALF[p]}{HT[line]}'
def known(line, y, v):
    """A reported figure for another table, typed as the Valuation sheet types it (v where Valuation has none); a figure that
    Valuation calculates is a link to it."""
    if not has(line, y): return v
    a = ACT[line](y)
    return a if isinstance(a, (int, float)) else f'={mv(line, y)}'
def has(line, y):
    """Whether the Valuation sheet shows a figure for the line in the actual year y."""
    return y in HY and ACT[line] is not None and ACT[line](y) is not None
def typed(line): return lambda y: REP[line].get(y)
def rv(line, p):
    """The reported figure of a line in a year or half-year as a number (0 where none is reported), for a sheet that types its own copy."""
    return REP[line].get(p) or 0
def from_year(y0, text): return lambda y: text if y >= y0 else None

exec(open(PEER_PY + '/peer_report_data.py').read())      # the figures of the peers, from their own reports

# ================================================================== INPUTS that more than one sheet uses
# A figure typed in from a source, or set by judgement, is typed with its source on every sheet that uses it; a formula refers to
# another sheet only for a figure calculated there. Each is defined here once, so that every copy is the same figure.
INP = {}
SRC_DECAY = ('Exponential decay towards a long-run rate: Fama and French (Journal of Business, 2000) for profitability; Chan, Karceski and Lakonishok (Journal of Finance, 2003) for growth')
SRC_HALF = 'half-life of a series that keeps a fixed share of its gap each year (Rogoff, Journal of Economic Literature, 1996)'
def inp(key, label, val, unit='', fmt=NUM, src='', fill=None):
    INP[key] = dict(label=label, val=val, unit=unit, fmt=fmt, src=src, fill=fill)
def inpv(key): return INP[key]['val']
INP_AT = {}                              # input -> every cell it is typed in, which Checks compares
def placed(key, ws, ref): INP_AT.setdefault(key, []).append(f'{ws.title}!{ref}')
inp('val_date', 'Valuation date', dt.date(2026, 12, 4), '', DATE, 'a Friday')
inp('price', 'Rightmove closing share price on the valuation date', 547.2, 'pence', NUM, 'LSE close 4 Dec 2026, after the closing auction (Stooq shows the same; Yahoo\'s daily bar shows 550.0, a price traded before the auction)')
inp('price_undist', 'Undisturbed price, 2026: the share price on 10 Sep 2026, the last trading day before the activist investor Sachem Head Capital Management disclosed its stake', 464.1, 'pence', NUM, "Yahoo daily close. Sachem Head's TR-1 (the UK form that discloses a holding of 3% or more of the votes, derivatives included) was published on 11 Sep 2026")
inp('price_reapre', "Undisturbed price, 2024: the share price on 30 Aug 2024, the last trading day before REA Group's takeover approach became public", 555.6, 'pence', NUM, 'Yahoo daily close; REA\'s proposal of 23 Sep 2024 gives 556p')
inp('hi52', '52-week closing high', 582.2, 'pence', NUM, 'closing high 13 Nov 2026, the day Reuters reported that Sachem Head held about 9% and was pressing for a sale; intraday 52-week range 391.4-612.4p per Yahoo')
inp('lo52', '52-week closing low', 404.0, 'pence', NUM, 'closing low 15 May 2026')
inp('sh_vr', 'Total voting rights at 30 Nov 2026 (shares in issue less treasury shares)', 713.694918, 'm', NUM, 'Total Voting Rights announcement on the Regulatory News Service (RNS) of the London Stock Exchange, 1 Dec 2026')
inp('tax', 'UK corporation tax rate', 0.25, '%', PCT, "main rate since Apr 2023; in 2025 Rightmove's tax was 25.1% of its profit")
inp('dst_on', 'DST applies (1 = yes, 0 = the tax has been abolished)', 1, '1 or 0', '0', 'the company expects to pay DST once its eligible revenue passes GBP500m (Nov 2025 investor update; H1 2026 presentation p35)')
inp('dst_rate', 'DST rate, as % of eligible revenue', 0.02, '%', PCT, 'Finance Act 2020 Part 2')
inp('dst_thr', 'DST threshold: the tax is due only in years in which eligible revenue passes this amount', 500.0, 'GBP m', NUM, 'H1 2026 presentation p35: "payable once annual eligible revenues exceed GBP500m"; eligible revenue = listing fees (Agency, New Homes, Commercial Property)')
inp('dst_allow', 'DST allowance: the part of eligible revenue on which no tax is due', 25.0, 'GBP m', NUM, 'first GBP25m of UK digital revenue is exempt')
inp('exc26_lo', 'Legal costs in 2026: lower end of the guided GBP4-7m, used in Bull (Base uses the middle)', 4.0, 'GBP m', NUM, 'H1 2026 results: "exceptional costs of c.GBP4m to GBP7m in 2026 related to the ongoing proposed claim" (GBP2.3m in H1)')
inp('exc26_hi', 'Legal costs in 2026: higher end of the guided GBP4-7m, used in Bear', 7.0, 'GBP m', NUM, 'H1 2026 results')
inp('exc27', 'Legal costs a year from 2027E', 0.0, 'GBP m', NUM, 'judgement: none, because the Litigation sheet values the claim separately, the costs of the defence from 2027E included', F_KEY)
inp('m_ord', 'Operating margin of an ordinary company: listed US companies outside finance, after share-based payments', 0.1314, '%', PCT2, 'Damodaran, Margins by sector (US), January 2026: total market without financial firms, pre-tax unadjusted operating margin (4,822 companies)')
inp('g10', 'Yield of 10-year gilts, 27 Nov 2026 (par yield)', 0.05156, '%', PCT2, src='Bank of England IUDMNPY (last full day in the downloaded series)')
inp('sonia', 'SONIA, 27 Nov 2026', 0.039859, '%', PCT2, src='Bank of England IUDSOIA (Bank Rate 4.00% after the 5 Nov 2026 increase)')

GRID_G, GRID_W = [-0.010, -0.005, 0.0, 0.005, 0.010], [-0.015, -0.010, -0.005, 0.0, 0.005, 0.010, 0.015]
RV_TRIALS = 10                           # the secant method reaches the share price to GBP0.000001m by trial 8 in every scenario
def build_model(s, ws, rr):
    R = MR[s]; base = s == 'Base'; edge = len(YEARS) + 2
    def write(ref, v, **k):
        if ws is not None: put(ws, ref, v, **k)
    def cell(text, y=None): return expand(s, text, y) if ws is not None else None
    def head(text, *notes, years=YEARS):
        """A section heading with the years its lines show, and what it needs explained in the rows under it."""
        nonlocal rr
        rr += 2
        if ws is not None:
            subband(ws, rr, text, edge)
            year_heads(years)
        for t in notes:
            rr += 1; write(f'A{rr}', t, color=GREY, italic=True)
    def year_heads(years):
        for y in years: write(f'{YCOL[y]}{rr}', ylab(y), bold=True, align='right', fill=F_HIST if y <= 2025 else F_SUB)
    def row(line, label, unit, act=None, fc=None, fmt=NUM, bold=False, fill=None):
        """A line of the model: its actual years and its estimated years, each a template, a figure as reported, or a function of the year that gives one."""
        nonlocal rr
        rr += 1; R[line] = rr
        if base: ACT[line] = act if act is None or callable(act) else from_year(HY[0], act)
        if ws is None: return
        put(ws, f'A{rr}', label, bold=bold); put(ws, f'B{rr}', unit, color=GREY)
        for y in YEARS:
            if y <= 2025:
                v = ACT[line](y) if ACT.get(line) else None
                if v is not None and not base: v = own(line, y)
            else: v = fc(y) if callable(fc) else fc
            if v is None: continue
            if isinstance(v, str) and not v.startswith('='): v = expand(s, v, y)
            put(ws, f'{YCOL[y]}{rr}', v, fmt=fmt, bold=bold, fill=fill if isinstance(v, str) else None)
        if bold:
            for k in range(1, edge + 1): ws.cell(rr, k).border = TOTAL
    def own(line, y):
        """An actual year of Bear or Bull: the reported figure itself, or a link to the figure Valuation calculates."""
        v = ACT[line](y)
        m = re.fullmatch(r'\[(\w+)\]', v) if isinstance(v, str) else None
        if m and isinstance(ACT.get(m[1]) and ACT[m[1]](y), (int, float)): v = ACT[m[1]](y)     # a line that only repeats a reported one
        return v if isinstance(v, (int, float)) else f'={mv(line, y)}'
    def growth(line, of, first=2016, label='  growth'):
        row(line, label, '%', from_year(first, f'[{of}]/[{of}<]-1'), f'[{of}]/[{of}<]-1', PCT)
    def one(line, label, text, fmt=NUM, unit='GBP m', src='', bold=False, fill=None):
        """A single figure: its unit in column B, the figure in column C and what it needs explained in column D."""
        nonlocal rr
        rr += 1; R[line] = rr
        if ws is None: return
        put(ws, f'A{rr}', label, bold=bold)
        if unit: put(ws, f'B{rr}', unit, color=GREY)
        put(ws, f'C{rr}', expand(s, text) if isinstance(text, str) else text, fmt=fmt, bold=bold, fill=fill)
        if src: put(ws, f'D{rr}', src, color=GREY, italic=True)
    def inp_(key, line=None, bold=False):
        """An input of INP, typed on this sheet because its formulas use it."""
        d = INP[key]; one(line or key, d['label'], d['val'], d['fmt'], d['unit'], d['src'], bold, d['fill'])
        if ws is not None: placed(key, ws, f'$C${rr}')
    def text(t, bold=False, gap=0):
        nonlocal rr
        rr += 1 + gap
        if bold: write(f'A{rr}', t, bold=True)
        else: write(f'A{rr}', t, color=GREY, italic=True)
    def sub(t):
        """A named subsection, after an empty row."""
        text(t, bold=True, gap=1)
    until = lambda y0, t: (lambda y: t if y >= y0 else None)      # estimated years from y0 on

    rr -= 2
    head('Revenue',
         'Revenue = advertisers x ARPA x 12 for Agency and New Homes, an advertiser being a paying branch or development; every other line has a growth rate (Assumptions sections 3 to 6).',
         'Actual years: annual results. The ARPA of Agency and of New Homes is published from 2023; Rental Services, Commercial Property and Mortgages revenue from 2024. Fees were cut by 75% from April to July 2020 (COVID-19).',
         'Reported Agency ARPA includes Rental Services, which is forecast as its own line and taken out of ARPA here.',
         'The average number of advertisers is revenue / (ARPA x 12); for Agency it is 1-2% above the reported branch counts, because some Agency revenue is outside ARPA.')
    sub('Agency')
    row('ea_adv', 'Agency advertisers (branches), average over the year', '#', from_year(2023, '[rev_ea]*1000000/([arpa_ea]*12)'), '[ea_adv<]*(1+~ea_adv_g~)', NUM0)
    growth('ea_adv_g', 'ea_adv', 2024)
    row('ea_arpa', 'Agency ARPA without Rental Services (GBP a month)', 'GBP', from_year(2024, '([rev_ea]-[rental])*1000000/([ea_adv]*12)'), '[ea_arpa<]*(1+~ea_arpa_g~)', NUM0)
    growth('ea_arpa_g', 'ea_arpa', 2025)
    row('ea_core', 'Agency revenue from listing homes = advertisers x ARPA x 12', 'GBP m', from_year(2024, '[ea_adv]*[ea_arpa]*12/1000000'), '[ea_adv]*[ea_arpa]*12/1000000')
    row('rental', 'Rental Services revenue (checks on prospective tenants and rent guarantee insurance, sold mainly to letting agents)', 'GBP m', typed('rental'), '[rental<]*(1+~rental_g~)')
    growth('rental_g', 'rental', 2025)
    row('rev_ea', 'Agency revenue (estate agents and letting agents)', 'GBP m', typed('rev_ea'), '[ea_core]+[rental]', bold=True)
    row('arpa_ea', '  Agency ARPA as the company reports it, with Rental Services (GBP a month)', 'GBP', typed('arpa_ea'), '[rev_ea]*1000000/([ea_adv]*12)', NUM0)
    growth('arpa_ea_g', 'arpa_ea', 2024, '    growth')
    sub('New Homes')
    row('nh_dev', 'New Homes advertisers (developments), average over the year', '#', from_year(2023, '[rev_nh]*1000000/([nh_arpa]*12)'), '[nh_dev<]*(1+~nh_dev_g~)', NUM0)
    growth('nh_dev_g', 'nh_dev', 2024)
    row('nh_arpa', 'New Homes ARPA per development (GBP a month)', 'GBP', typed('nh_arpa'), '[nh_arpa<]*(1+~nh_arpa_g~)', NUM0)
    growth('nh_arpa_g', 'nh_arpa', 2024)
    row('rev_nh', 'New Homes revenue (housebuilders) = developments x ARPA x 12', 'GBP m', typed('rev_nh'), '[nh_dev]*[nh_arpa]*12/1000000', bold=True)
    growth('rev_nh_g', 'rev_nh', label='  growth (guidance: a fall in 2026)')
    sub('Other revenue')
    row('comm', 'Commercial Property revenue (listings of offices, shops and other business premises)', 'GBP m', typed('comm'), '[comm<]*(1+~comm_g~)')
    growth('comm_g', 'comm', 2025)
    row('mort', 'Mortgages revenue (fees from a partner lender for mortgages in principle that buyers obtain on Rightmove)', 'GBP m', typed('mort'), '[mort<]*(1+~mort_g~)')
    growth('mort_g', 'mort', 2025)
    row('data', 'Revenue from property data, listings of homes abroad and advertising sold to other companies', 'GBP m', from_year(2024, '[rev_oth]-[comm]-[mort]'), '[data<]*(1+~data_g~)')
    growth('data_g', 'data', 2025)
    row('newg', 'New Growth initiatives revenue (new businesses the company plans to announce in 2027 and 2028)', 'GBP m', None, '~newg~')
    row('rev_oth', 'Other revenue (the four lines above)', 'GBP m', typed('rev_oth'), '[comm]+[mort]+[data]+[newg]', bold=True)
    rr += 1
    row('rev', 'Total revenue', 'GBP m', typed('rev'), '[rev_ea]+[rev_nh]+[rev_oth]', bold=True)
    growth('rev_g', 'rev')
    if base: row('rev_chk', '  check: Agency, New Homes and Other revenue added up, less total revenue (reported to GBP0.1m from 2022)', 'GBP m', '[rev_ea]+[rev_nh]+[rev_oth]-[rev]', fmt=NUM2)
    sub('Measures that the company guides on')
    row('arpa_tot', 'For comparison: ARPA of agents and housebuilders together, with Rental Services (GBP a month)', 'GBP', typed('arpa_tot'), '([rev_ea]+[rev_nh])*1000000/(12*([ea_adv]+[nh_dev]))', NUM0)
    growth('arpa_tot_g', 'arpa_tot')
    row('arpa_chg', '  change over the year in GBP (guidance: +GBP100-110 in 2026 and again in 2027)', 'GBP', from_year(2016, '[arpa_tot]-[arpa_tot<]'), '[arpa_tot]-[arpa_tot<]', NUM0)
    row('sga', 'For comparison: Strategic Growth Areas (Rental Services, Commercial Property and Mortgages)', 'GBP m', from_year(2024, '[comm]+[mort]+[rental]'), '[comm]+[mort]+[rental]')
    growth('sga_g', 'sga', 2025, '  growth (guidance: 20-30% in 2026 and again in 2027)')

    head('Tax rates, legal costs and the fade of the excess margin',
         'Corporation tax, the DST (a UK tax of 2% on the UK revenue of large online marketplaces above an allowance of GBP25m), the legal costs of the Newman claim and the fade of the excess operating margin (Assumptions section 11).', years=())
    inp_('tax', 'tax_rate')
    for k in ('dst_on', 'dst_rate', 'dst_thr', 'dst_allow', 'exc26_lo', 'exc26_hi', 'exc27', 'm_ord'): inp_(k)
    one('fade_f', 'Fade of the excess operating margin a year, from 2028E', '{fade_%s}' % s, PCT2, '%', 'Assumptions section 11: the yearly rate at which leaders of online property and car classifieds lost the lead')

    head('Operating costs and operating profit',
         "Underlying operating profit is the company's headline measure, before share-based payments, the DST and one-off costs; operating profit is after them.",
         'Actual years: income statement and notes. Payroll excludes capitalised development; other operating costs are the rest of underlying operating costs.',
         'Estimated years: Assumptions section 8. Amortisation is a quarter of the capitalised development of the four years before, plus that of acquired intangibles.')
    sub('Employees and payroll')
    row('heads', 'Average number of employees', '#', typed('heads'), '[heads<]*(1+~heads_g~)', NUM0)
    growth('heads_g', 'heads')
    row('cph', 'Payroll per employee (GBP 000 a year)', 'GBP 000', '[payroll]/[heads]*1000', '[cph<]*(1+~cph_g~)')
    growth('cph_g', 'cph')
    row('payroll', 'Payroll: wages, employer national insurance (UK payroll tax) and pensions, without share-based payments', 'GBP m', typed('payroll'), '[heads]*[cph]/1000')
    sub('Depreciation, amortisation and other operating costs')
    row('dep', 'Depreciation, right-of-use assets (leased offices) included', 'GBP m', typed('dep'), '~dep~')
    row('amort', 'Amortisation of capitalised development and acquired intangibles', 'GBP m', typed('amort'), lambda y: f'([capdev@{y - 1}]+[capdev@{y - 2}]+[capdev@{y - 3}]+[capdev@{y - 4}])/4+~amort_acq~')
    row('oth', 'Other operating costs (marketing, cloud and technology, offices, professional fees)', 'GBP m', '[rev]-[uop]-[payroll]-[dep]-[amort]', '[rev]*~oth_pct~')
    row('oth_pct', '  as % of revenue', '%', '[oth]/[rev]', '[oth]/[rev]', PCT)
    sub('Underlying operating costs and profit')
    row('costs', 'Underlying operating costs = payroll + other operating costs + depreciation + amortisation', 'GBP m', '[payroll]+[oth]+[dep]+[amort]', '[payroll]+[oth]+[dep]+[amort]')
    row('uop', 'Underlying operating profit = revenue - underlying operating costs', 'GBP m', typed('uop'), '[rev]-[costs]', bold=True)
    row('uop_m', '  as % of revenue (guidance: at least 67% in 2027)', '%', '[uop]/[rev]', '[uop]/[rev]', PCT)
    growth('uop_g', 'uop', 2016, '  growth (guidance: at least 3% in 2026 and 4-7% in 2027)')
    sub('From underlying operating profit to operating profit')
    row('sbp', 'Share-based payments', 'GBP m', typed('sbp'), '[rev]*~sbp_pct~')
    row('sbp_pct', '  as % of revenue', '%', '[sbp]/[rev]', '[sbp]/[rev]', PCT2)
    if base: row('sbp_ni', 'Employer national insurance on share-based payments (a separate line to 2019; from 2020 in the row above)', 'GBP m', typed('sbp_ni'))
    row('dst_base', 'Revenue subject to the DST: Agency listings, New Homes and Commercial Property', 'GBP m', from_year(2024, '[ea_core]+[rev_nh]+[comm]'), '[ea_core]+[rev_nh]+[comm]')
    row('dst', 'DST: 2% of that revenue above GBP25m, due in years in which that revenue passes GBP500m', 'GBP m', None, 'IF(AND([=dst_on]=1,[dst_base]>[=dst_thr]),[=dst_rate]*([dst_base]-[=dst_allow]),0)')
    EXC26 = {'Bear': '[=exc26_hi]', 'Base': 'AVERAGE([=exc26_lo],[=exc26_hi])', 'Bull': '[=exc26_lo]'}      # the ends of the guided range, the midpoint in Base
    row('oneoff', "One-off costs (2024: costs related to REA Group's takeover approach; 2026E: legal costs of the Newman claim, GBP4-7m guided)", 'GBP m', typed('oneoff'), lambda y: EXC26[s] if y == 2026 else '[=exc27]')
    row('m_pre', 'Operating margin before the fade = (underlying operating profit - share-based payments - DST - one-off costs) / revenue', '%', None, '([uop]-[sbp]-[dst]-[oneoff])/[rev]', PCT)
    row('xs', '  excess over the margin of an ordinary company = margin before the fade - that margin, at least zero', '%', None, 'MAX(0,[m_pre]-[=m_ord])', PCT)
    row('fade_left', '  part of the excess over the margin of an ordinary company still left = (1 - fade) ^ years after 2027', '%', None, lambda y: f'(1-[=fade_f])^{max(0, y - 2027)}', PCT)
    row('erosion', 'Excess margin lost = revenue x that excess x (1 - the part still left)', 'GBP m', None, '[rev]*[xs]*(1-[fade_left])')
    row('ebit', 'Operating profit = underlying operating profit - share-based payments - DST - one-off costs - excess margin lost', 'GBP m', typed('ebit'), '[uop]-[sbp]-[dst]-[oneoff]-[erosion]', bold=True)
    row('ebit_m', '  as % of revenue', '%', '[ebit]/[rev]', '[ebit]/[rev]', PCT)
    if base: row('ebit_chk', '  check: underlying operating profit less those costs less reported operating profit', 'GBP m', '[uop]-[sbp]-N([sbp_ni])-N([oneoff])-[ebit]', fmt=NUM2)

    head('Profit after tax and earnings per share',
         'From operating profit to earnings per share.',
         'Actual years: income statement and EPS note; 2015 to 2017 are restated for the 10-for-1 share split of 2018.',
         "Estimated years: Assumptions section 7. The DCF does not use these lines.")
    row('pbt', 'Profit before tax = operating profit + net finance income', 'GBP m', typed('pbt'), '[ebit]+~net_fin~')
    row('net_fin', 'Net finance income / (cost) = profit before tax - operating profit', 'GBP m', '[pbt]-[ebit]', '[pbt]-[ebit]')
    row('tax', 'Income tax', 'GBP m', typed('tax'), '[pbt]*[=tax_rate]')
    row('etr', '  effective tax rate', '%', '[tax]/[pbt]', '[tax]/[pbt]', PCT)
    row('ni', 'Profit after tax', 'GBP m', typed('ni'), '[pbt]-[tax]', bold=True)
    row('avg_sh', 'Weighted average number of shares, basic (m)', 'm', typed('avg_sh'), '~avg_sh~')
    row('eps', 'Basic EPS (pence)', 'p', typed('eps'), '[ni]/[avg_sh]*100', NUM2)
    row('ueps', 'Underlying basic EPS (pence): before share-based payments, the DST and one-off costs, taxed at the 25% UK corporation tax rate', 'p',
        from_year(2024, '([uop]+[net_fin])*(1-[=tax_rate])/[avg_sh]*100'), '([uop]+[net_fin])*(1-[=tax_rate])/[avg_sh]*100', NUM2)
    growth('ueps_g', 'ueps', 2025, '  growth (guidance: at least 7% in 2026 and at least 10% in 2027)')

    head('Capital expenditure and lease payments',
         'Capital expenditure on property, plant and equipment, capitalised development and lease payments.',
         'Actual years: cash flow statement; leases under IFRS 16 from 2018. Estimated years: Assumptions section 8.')
    row('capex_ppe', 'PPE capex: equipment and office fit-out', 'GBP m', typed('capex_ppe'), '[rev]*~capex_pct~')
    row('capex_pct', '  as % of revenue', '%', '[capex_ppe]/[rev]', '[capex_ppe]/[rev]', PCT2)
    row('capdev', 'Capitalised development (software staff costs; actual years: all purchases of intangible assets)', 'GBP m', typed('capdev'), '[payroll]*~cap_rate~')
    row('cap_rate', '  as % of payroll', '%', '[capdev]/[payroll]', '[capdev]/[payroll]', PCT)
    row('capex_all', 'PPE capex and capitalised development together as % of revenue (guidance: at most 4%)', '%', '([capex_ppe]+[capdev])/[rev]', '([capex_ppe]+[capdev])/[rev]', PCT)
    row('lease', 'Lease payments (principal, leased offices)', 'GBP m', typed('lease'), '~lease~')

    if base:
        head('Cash flow statement, 2015A-2025A', "The lines of the cash flow statement, and of its note on the cash generated from operations, that the free cash flow below is calculated from; capex and lease payments are in the section above.", years=HY)
        row('n_sbc', 'Share-based payments, added back to profit (non-cash)', 'GBP m', typed('n_sbc'))
        row('n_oth', 'Other non-cash items, added back to profit', 'GBP m', typed('n_oth'))
        row('pre_wc', 'Cash from operations before changes in working capital', 'GBP m', typed('pre_wc'))
        row('cgo', 'Cash generated from operating activities (after those changes, before interest and tax)', 'GBP m', typed('cgo'))
        row('fin_paid', 'Interest and bank charges paid (financial expenses)', 'GBP m', typed('fin_paid'))
        row('taxpaid', 'Income taxes paid', 'GBP m', typed('taxpaid'))
        row('cfo', 'Net cash from operating activities = cash generated - interest and bank charges - income taxes', 'GBP m', typed('cfo'), bold=True)
        row('int_rec', 'Interest received on cash (the company reports it under investing activities)', 'GBP m', typed('int_rec'))

    head('Free cash flow to the firm',
         'Unlevered, after lease payments and after share-based payments, which are treated as a cost since they dilute shareholders (Koller, Goedhart and Wessels, Valuation).',
         'Actual years: from the cash flow statement, with the tax paid less the tax on interest received. Estimated years: tax at the UK rate on operating profit; working capital as % of the increase in revenue (Assumptions section 8).')
    row('f_ebit', 'Operating profit', 'GBP m', '[ebit]', '[ebit]')
    row('f_tax', 'less: tax on operating profit', 'GBP m', '-([taxpaid]-[int_rec]*[etr])', '-[f_ebit]*[=tax_rate]')
    row('f_da', 'add: depreciation and amortisation', 'GBP m', '[dep]+[amort]', '[dep]+[amort]')
    row('f_capex', 'less: PPE capex', 'GBP m', '-[capex_ppe]', '-[capex_ppe]')
    row('f_capdev', 'less: capitalised development', 'GBP m', '-[capdev]', '-[capdev]')
    row('f_nwc', 'add / (less): change in working capital', 'GBP m', '[cgo]-[pre_wc]', '-{nwc_pct}*([rev]-[rev<])')
    row('f_lease', 'less: lease payments', 'GBP m', '-N([lease])-[fin_paid]', '-[lease]')
    row('f_oth', 'add: other non-cash items', 'GBP m', '[n_oth]', None)
    row('fcff_op', 'First calculation, from operating profit: the sum of the rows above', 'GBP m', 'SUM([f_ebit]:[f_oth])', 'SUM([f_ebit]:[f_oth])')
    row('fcff_2', 'Second calculation (actual years: from the cash generated by operations; estimated years: from profit after tax)', 'GBP m',
        '[cgo]-[n_sbc]+[f_tax]+[f_capex]+[f_capdev]+[f_lease]', '[ni]-[net_fin]*(1-[=tax_rate])+[f_da]+[f_capex]+[f_capdev]+[f_nwc]+[f_lease]')
    row('fcff', 'Free cash flow to the firm = the mean of the two calculations', 'GBP m', '([fcff_op]+[fcff_2])/2', '([fcff_op]+[fcff_2])/2', bold=True)
    row('fcff_chk', '  check: the first calculation less the second', 'GBP m', '[fcff_op]-[fcff_2]', '[fcff_op]-[fcff_2]', NUM3)
    row('fcff_m', '  as % of revenue', '%', '[fcff]/[rev]', '[fcff]/[rev]', PCT)
    row('fcff_conv', '  cash conversion: as % of operating profit', '%', '[fcff]/[ebit]', '[fcff]/[ebit]', PCT)
    row('fcfe', 'Free cash flow to equity = free cash flow to the firm + net interest after tax, before new borrowing', 'GBP m', '[fcff]+[int_rec]*(1-[etr])', '[fcff]+[net_fin]*(1-[=tax_rate])')

    head('Discounted cash flow',
         'Mid-year discounting at the WACC (Assumptions section 10).',
         'Cash flows from 2027E are taken to arrive on 1 July. 2026E is not discounted: its cash is already in the net cash at 31 Dec 2026E (Assumptions sheet).', years=())
    one('wacc', 'WACC', '{w.wacc}', PCT2, '%', 'Assumptions section 10')
    one('g', f'Terminal growth rate (g) of free cash flow after {FC_END}', '{g_%s}' % s, PCT, '%', 'Assumptions section 2')
    inp_('val_date')
    rr += 1; year_heads(YEARS[HY[-1] - HY[0] + 1:])
    row('mid', "Date on which the year's cash flow is taken to arrive", 'date', None, lambda y: f'DATE({y},7,1)' if y >= 2027 else None, DATE)
    row('t', 'Years from the valuation date to that date', 'years', None, until(2027, '([mid]-[=val_date])/365.25'), NUM2)
    row('df', 'Discount factor = 1 / (1 + WACC) ^ years', 'x', None, until(2027, '1/(1+[=wacc])^[t]'), NUM3)
    row('pv', 'Present value of free cash flow to the firm', 'GBP m', None, until(2027, '[fcff]*[df]'))
    head('Enterprise value and equity value',
         f'Enterprise value = present value of the free cash flow of 2027E-{FC_END}E + present value of a growing-perpetuity terminal value; equity value = enterprise value + net cash at 31 Dec 2026E.', years=())
    sub('Enterprise value')
    one('sum_pv', f'Present value of the free cash flow of 2027E-{FC_END}E, added up', 'SUM([pv@2027:END])')
    one('fcf_exc', f'Part of {FC_END}E free cash flow that comes from the excess margin still left = revenue x excess x part still left x (1 - tax rate)',
        '[rev@END]*[xs@END]*[fade_left@END]*(1-[=tax_rate])')
    one('g_exc', f'Growth a year of that part after {FC_END} = (1 + g) x (1 - fade) - 1', '(1+[=g])*(1-[=fade_f])-1', PCT2, '%')
    one('fcf_tv', f'Free cash flow in {FC_END + 1} = the rest of {FC_END}E free cash flow x (1 + g) + that part x (1 + its growth)', '([fcff@END]-[=fcf_exc])*(1+[=g])+[=fcf_exc]*(1+[=g_exc])')
    one('tv', f'Terminal value at 31 Dec {FC_END} = the rest x (1 + g) / (WACC - g) + that part x (1 + its growth) / (WACC - its growth)',
        '([fcff@END]-[=fcf_exc])*(1+[=g])/([=wacc]-[=g])+[=fcf_exc]*(1+[=g_exc])/([=wacc]-[=g_exc])')
    one('t_tv', f'Years from the valuation date to 31 Dec {FC_END}', f'(DATE({FC_END},12,31)-[=val_date])/365.25', NUM2, 'years')
    one('pv_tv', 'PV of the terminal value', '[=tv]/(1+[=wacc])^[=t_tv]')
    one('ev', 'Enterprise value = the two present values', '[=sum_pv]+[=pv_tv]', bold=True)
    sub('Equity value and value per share')
    if base: one('netcash', 'Net cash / (net debt) at 31 Dec 2026E', '{netcash}', src='Assumptions sheet, share count and net cash at 31 Dec 2026E')
    else: one('netcash', "Net cash / (net debt) at 31 Dec 2026E = Base + this scenario's 2026E free cash flow - Base's (they differ only by the legal costs of the Newman claim)", f'{{netcash}}+[fcff@2026]-{mv("fcff", 2026)}')
    one('eqv', 'Equity value = enterprise value + net cash', '[=ev]+[=netcash]', bold=True)
    one('shares', 'Diluted shares at 31 Dec 2026E', '{sh_dil_ye}', unit='m')
    one('vps', 'DCF value per share = equity value / diluted shares, before the Newman claim', '[=eqv]/[=shares]*100', NUM, 'pence', bold=True)
    inp_('price')
    one('updown', '  versus the share price', '[=vps]/[=price]-1', PCT, '%')
    sub('Terminal value and implied multiples')
    one('tv_share', 'Terminal value as % of enterprise value', '[=pv_tv]/[=ev]', PCT, '%')
    one('exit_mult', f'Terminal value as a multiple of {FC_END + 1} free cash flow = 1 / (WACC - g)', '[=tv]/[=fcf_tv]', MULT, 'x')
    one('ev_fcf27', 'Enterprise value as a multiple of 2027E free cash flow to the firm', '[=ev]/[fcff@2027]', MULT, 'x')
    one('p_fcf27', 'Equity value as a multiple of 2027E free cash flow to equity', '[=eqv]/[fcfe@2027]', MULT, 'x')
    one('pe27', 'DCF value per share as a multiple of 2027E underlying EPS', '[=vps]/[ueps@2027]', MULT, 'x')

    if base:
        head('A technology shift',
             'The DCF value if AI assistants became the place where a search for a home starts: over the years of the shift Rightmove loses the lead, and its excess margin, with the chance of Assumptions section 12. The scenarios leave the shift out; the value per share below counts it with its probability.', years=())
        one('tr_p', 'Chance of the shift', '{tr_p}', PCT, '%', 'Assumptions section 12')
        one('tr_loss', 'Chance that Rightmove loses the lead if it comes', '{tr_loss}', PCT, '%', 'Assumptions section 12')
        one('tr_b4', 'Last year before the shift', '{tr_b4}', '0', '', 'Assumptions section 12')
        one('tr_ny', 'Years of the shift', '{tr_ny}', '0', 'years', 'Assumptions section 12')
        rr += 1; year_heads(YEARS[HY[-1] - HY[0] + 1:])
        row('tr_m', 'Part of the shift completed by the end of the year', '%', None, lambda y: f'MIN(1,MAX(0,{y}-[=tr_b4])/[=tr_ny])', PCT)
        row('tr_left', '  part of the excess margin kept through the shift = 1 - chance of losing the lead x that part', '%', None, '1-[=tr_loss]*[tr_m]', PCT)
        row('tr_cost', 'Free cash flow lost to the shift = revenue x excess margin x part still left after the fade x (1 - part kept) x (1 - tax rate)', 'GBP m', None, until(2027, '[rev]*[xs]*[fade_left]*(1-[tr_left])*(1-[=tax_rate])'))
        row('tr_pv', '  present value', 'GBP m', None, until(2027, '[tr_cost]*[df]'))
        one('tr_sum', f'Present value of the free cash flow lost in 2027E-{FC_END}E, added up', 'SUM([tr_pv@2027:END])')
        one('tr_tv', 'Present value of the terminal value lost = PV of the terminal value of the excess margin x chance of losing the lead',
            '[=fcf_exc]*(1+[=g_exc])/([=wacc]-[=g_exc])/(1+[=wacc])^[=t_tv]*[=tr_loss]')
        one('v_tr', 'DCF value per share in the shift = (enterprise value - the two present values + net cash) / diluted shares', '([=ev]-[=tr_sum]-[=tr_tv]+[=netcash])/[=shares]*100', NUM, 'pence', bold=True)
        one('tr_d', '  less the DCF value per share', '[=v_tr]-[=vps]', NUM, 'pence')

        head('Value per share', 'The expected DCF value, less the expected cost of the Newman claim (Litigation), then with the chance of a takeover bid (Takeover).', years=())
        rr += 1
        for c, h in zip('ACDE', ('Value', 'Value (pence)', 'Versus share price', 'Simulated values below it')): write(f'{c}{rr}', h, bold=True, wrap=c != 'A', align=None if c == 'A' else 'right')
        one('px', 'Share price (close on the valuation date)', '[=price]', unit='')
        for s_ in SCEN:
            one(f'v_{s_}', f'DCF value per share: {s_}', mv('vps', s=s_).removeprefix('Valuation!') if ws is not None else '', unit='')
            write(f'E{rr}', f'=COUNTIF({MC_V},"<"&C{rr})/{NSIM}' if ws is not None else '', fmt=PCT)
        one('v_Shift', 'DCF value per share: Base in a technology shift', '[=v_tr]', unit='')
        if ws is not None: write(f'E{rr}', 'with the chance of losing the lead of Assumptions section 12', color=GREY, italic=True)
        one('v_pw0', 'Mean of the 1,000 simulated values without a technology shift (Monte_Carlo)', '{x.mc_mean0}', unit='')
        one('v_skew', '  that mean less the Base value', '[=v_pw0]-[=v_Base]', unit='')
        if ws is not None: write(f'E{rr}', 'outcomes above Base add more value than those below it take away', color=GREY, italic=True)
        one('v_pw', 'Expected DCF value: the mean of the 1,000 simulated values, with a technology shift in the runs that draw one (Monte_Carlo)', '{x.mc_mean}', unit='', bold=True)
        one('v_ai', '  what the chance of a technology shift takes off = expected DCF value less the mean without a shift', '[=v_pw]-[=v_pw0]', unit='')
        one('v_claim', '  less: expected cost of the Newman claim, after tax', '{x.claim}', unit='')
        one('v_sa', 'Standalone value (without a takeover)', '[=v_pw]-[=v_claim]', unit='', bold=True)
        one('p_bid', '  probability of a binding takeover offer within two years', '{x.p_bid}', PCT, unit='')
        one('v_bid', '  assumed price of a takeover offer', '{x.bid}', unit='')
        one('v_exp', 'Expected value considering a chance of a takeover bid', '{x.ev_bid}', unit='', bold=True)
        for line in ['v_Bear', 'v_Base', 'v_Bull', 'v_Shift', 'v_pw0', 'v_pw', 'v_sa', 'v_bid', 'v_exp']: write(f'D{R[line]}', cell(f'[={line}]/[=px]-1'), fmt=PCT)
        if ws is not None: write(f'E{R["v_exp"]}', 'the standalone value, raised by the chance of a bid above it', color=GREY, italic=True)

    head('Sensitivity: DCF value per share by WACC and terminal growth rate (pence)', 'Each cell recalculates the DCF value per share at the WACC of its row and the terminal growth rate of its column; the centre cell, in bold, is the value above.', years=())
    rr += 1; hdr = R['grid'] = rr
    write(f'A{hdr}', 'WACC (down the side) and terminal growth rate (along the top)', bold=True)
    for j, gs in enumerate(GRID_G): write(f'{L(3 + j)}{hdr}', cell(f'$C${R["g"]}+({lit(gs)})'), fmt=PCT, bold=True)
    for i, st in enumerate(GRID_W):
        rr += 1
        write(f'B{rr}', cell(f'$C${R["wacc"]}+({lit(st)})'), fmt=PCT2, bold=True)
        for j in range(len(GRID_G)):
            gc, wc = f'{L(3 + j)}${hdr}', f'$B{rr}'
            if ws is None: continue
            cf, yrs, last = (re.sub(r'([A-Z]+)(\d+)', r'$\1$\2', expand(s, t)[1:]) for t in ('[fcff@2027:END]', '[t@2027:END]', '[fcff@END]'))
            put(ws, f'{L(3 + j)}{rr}', f'=(SUMPRODUCT({cf},(1+{wc})^(-{yrs}))+(({last}-$C${R["fcf_exc"]})*(1+{gc})/({wc}-{gc})+$C${R["fcf_exc"]}*(1+{gc})*(1-$C${R["fade_f"]})/({wc}-((1+{gc})*(1-$C${R["fade_f"]})-1)))/(1+{wc})^$C${R["t_tv"]}+$C${R["netcash"]})/$C${R["shares"]}*100',
                fmt=NUM0, bold=(i, j) == (GRID_W.index(0.0), GRID_G.index(0.0)))

    head('Market-implied expectations',
         'The DCF value that the share price implies, and the revenue growth, discount rate or fade of the excess margin at which the DCF value of this scenario would equal it, one at a time.', years=())
    absolute = lambda t: re.sub(r'([A-Z]+)(\d+)', r'$\1$\2', expand(s, t)[1:])        # a template as a formula with fixed cells
    secant = lambda: f'=IF(D{rr - 1}=D{rr - 2},C{rr - 1},C{rr - 1}-(D{rr - 1}-$C${R["mkt_ev"]})*(C{rr - 1}-C{rr - 2})/(D{rr - 1}-D{rr - 2}))'
    if base: one('px_dcf', 'DCF value per share that the share price implies = share price + expected cost of the Newman claim - what the chance of a bid adds - expected DCF value less the Base value',
                 '[=price]+[=v_claim]-([=v_exp]-[=v_sa])-([=v_pw]-[=v_Base])', unit='pence', src='the share price stands against the expected value, so what separates that value from the Base DCF value is taken out')
    else: one('px_dcf', 'DCF value per share that the share price implies (Valuation)', mv('px_dcf'), unit='pence')
    one('mkt_ev', 'Enterprise value at that value = value per share x diluted shares - net cash', '[=px_dcf]/100*[=shares]-[=netcash]')
    sub('1. Revenue growth')
    text(f'Every year\'s revenue growth changes by the same number of percentage points to {RULE_END}E, a change that shrinks to none by {FC_END}E; free cash flow keeps its % of revenue. Solved by the secant method, from no change and 1pp less.')
    one('rv_tvk', f'PV of the terminal value for each GBP1 of {FC_END}E revenue', '[=pv_tv]/[rev@END]', NUM3, 'x')
    rr += 1; year_heads(YEARS[HY[-1] - HY[0] + 1:])
    row('rv_af', f'Part of the change that applies in the year: all to {RULE_END}E, then falling to none in {FC_END}E', '%', None, until(2027, None) if ws is None else (lambda y: f'MIN(1,{left(y)})' if y >= 2027 else None), PCT)
    row('rv_w', "PV of GBP1 of the year's revenue = free cash flow / revenue x discount factor", 'x', None, until(2027, '[fcff_m]*[df]'), NUM3)
    row('rv_n', 'Years after 2027, in which the excess margin fades', 'years', None, lambda y: f'{y}-2027' if y >= 2027 else None, '0')
    rr += 1
    write(f'A{rr}', 'For each trial: the change in growth (pp), the enterprise value at that change, then revenue by year', bold=True)
    write(f'C{rr}', 'Change', bold=True, align='right'); write(f'D{rr}', 'Value', bold=True, align='right')
    for k in range(1, RV_TRIALS + 1):
        rr += 1
        if ws is None: continue
        put(ws, f'A{rr}', f'Trial {k}: revenue'); put(ws, f'B{rr}', 'GBP m', color=GREY)
        c0 = YCOL[2027]
        put(ws, f'C{rr}', '=0' if k == 1 else f'=C{rr - 1}-1' if k == 2 else secant(), fmt=NUM2)
        put(ws, f'D{rr}', f'=SUMPRODUCT({c0}{rr}:{YL}{rr},{c0}${R["rv_w"]}:{YL}${R["rv_w"]})+{YL}{rr}*$C${R["rv_tvk"]}', fmt=NUM)
        for y in EXPL:
            c = YCOL[y]
            prev = f'${YCOL[2026]}${R["rev"]}' if y == EXPL[0] else f'{YCOL[y - 1]}{rr}'
            put(ws, f'{c}{rr}', f'={prev}*(1+{c}${R["rev_g"]}+$C{rr}/100*{c}${R["rv_af"]})', fmt=NUM)
    last = rr
    one('rv_chg', f'Answer: change in revenue growth each year to {RULE_END}E at which the DCF value equals the value the share price implies', f'C{last}', NUM2, 'pp', f'trial {RV_TRIALS}', bold=True)
    one('rv_cagr10', f'Revenue growth a year 2026E-{RULE_END}E (CAGR) at that change', f'({YCOL[RULE_END]}{last}/[rev@2026])^(1/{RULE_END - 2026})-1', PCT, '%', bold=True)
    one('rv_cagr10_s', f'Revenue growth a year 2026E-{RULE_END}E (CAGR) in this scenario', f'([rev@{RULE_END}]/[rev@2026])^(1/{RULE_END - 2026})-1', PCT, '%')
    one('rv_cagr', f'Revenue growth a year 2025A-{FC_END}E (CAGR) at that change', f'({YL}{last}/[rev@2025])^(1/{FC_END - 2025})-1', PCT, '%')
    one('rv_cagr_s', f'Revenue growth a year 2025A-{FC_END}E (CAGR) in this scenario', f'([rev@END]/[rev@2025])^(1/{FC_END - 2025})-1', PCT, '%')
    one('rv_gap', '  check: enterprise value at that change less the enterprise value that the share price implies', f'D{last}-[=mkt_ev]', NUM2)
    if base:
        cf, yrs, lastcf, rev_, xs_, left_, df_, n_ = (absolute(t) for t in ('[fcff@2027:END]', '[t@2027:END]', '[fcff@END]', '[rev@2027:END]', '[xs@2027:END]', '[fade_left@2027:END]', '[df@2027:END]', '[rv_n@2027:END]'))
        C = lambda line: f'$C${R[line]}'
        sub('2. Discount rate')
        text('Solved by the secant method, from the WACC used and 0.5pp more.')
        rr += 1
        write(f'A{rr}', 'For each trial: the WACC and the enterprise value at it', bold=True); write(f'C{rr}', 'WACC', bold=True, align='right'); write(f'D{rr}', 'Value', bold=True, align='right')
        for k in range(1, RV_TRIALS + 1):
            rr += 1
            if ws is None: continue
            put(ws, f'A{rr}', f'Trial {k}')
            put(ws, f'C{rr}', f'={C("wacc")}' if k == 1 else f'=C{rr - 1}+0.005' if k == 2 else secant(), fmt=PCT2)
            put(ws, f'D{rr}', f'=SUMPRODUCT({cf},(1+C{rr})^(-{yrs}))+(({lastcf}-{C("fcf_exc")})*(1+{C("g")})/(C{rr}-{C("g")})+{C("fcf_exc")}*(1+{C("g_exc")})/(C{rr}-{C("g_exc")}))/(1+C{rr})^{C("t_tv")}', fmt=NUM)
        last = rr
        one('iw', 'Answer: WACC at which the DCF value equals the value the share price implies', f'C{last}', PCT2, '%', f'trial {RV_TRIALS}', bold=True)
        one('iw_ke', '  cost of equity at that WACC = (WACC - debt % x cost of debt after tax) / (1 - debt %)', '([=iw]-{w.dv}*{w.kd_at})/(1-{w.dv})', PCT2, '%')
        one('iw_erp', '  equity risk premium at that cost of equity = (cost of equity - risk-free rate) / beta', '([=iw_ke]-{w.rf})/{w.beta}', PCT2, '%', 'Assumptions section 10 uses the premium of Damodaran for the UK')
        one('iw_gap', '  check: enterprise value at that WACC less the enterprise value that the share price implies', f'D{last}-[=mkt_ev]', NUM2)
        sub('3. Loss of the excess margin')
        text('Solved by the secant method, from the fade used (Assumptions section 11) and 0.5pp more. A negative answer would mean a growing excess margin.')
        rr += 1
        write(f'A{rr}', 'For each trial: the fade a year and the enterprise value at it', bold=True); write(f'C{rr}', 'Fade', bold=True, align='right'); write(f'D{rr}', 'Value', bold=True, align='right')
        tx = f'(1-{C("tax_rate")})'
        for k in range(1, RV_TRIALS + 1):
            rr += 1
            if ws is None: continue
            f_ = f'C{rr}'
            last_n = FC_END - 2027
            fe = f'{absolute("[rev@END]")}*{absolute("[xs@END]")}*(1-{f_})^{last_n}*{tx}'                                  # the excess left in the last year at this fade, after tax
            fl = f'({lastcf}+{absolute("[rev@END]")}*{absolute("[xs@END]")}*((1-{f_})^{last_n}-{absolute("[fade_left@END]")})*{tx})'   # free cash flow of the last year at this fade
            put(ws, f'A{rr}', f'Trial {k}')
            put(ws, f_, f'={C("fade_f")}' if k == 1 else f'=C{rr - 1}+0.005' if k == 2 else secant(), fmt=PCT2)
            put(ws, f'D{rr}', f'=SUMPRODUCT(({cf}+{rev_}*{xs_}*((1-{f_})^{n_}-{left_})*{tx})*{df_})'
                              f'+(({fl}-{fe})*(1+{C("g")})/({C("wacc")}-{C("g")})+{fe}*(1+{C("g")})*(1-{f_})/({C("wacc")}-((1+{C("g")})*(1-{f_})-1)))/(1+{C("wacc")})^{C("t_tv")}', fmt=NUM)
        last = rr
        one('if', 'Answer: fade of the excess margin a year at which the DCF value equals the value the share price implies', f'C{last}', PCT2, '%', f'trial {RV_TRIALS}; the scenario uses the rate at which leaders of online classifieds lost the lead in 2010-2025', bold=True)
        one('if_left', f'  part of the excess margin still left in {FC_END}E at that fade', f'(1-[=if])^{FC_END - 2027}', PCT, '%')
        one('if_gap', '  check: enterprise value at that fade less the enterprise value that the share price implies', f'D{last}-[=mkt_ev]', NUM2)
        sub('4. Chance of a technology shift')
        text('The expected value falls in proportion to the chance of the shift, so the chance at which it equals the share price follows directly. The three answers above keep the chance of Assumptions section 12.')
        one('ip', 'Answer: chance of a technology shift at which the expected value equals the share price', 'IF([=v_ai]=0,[=tr_p],[=tr_p]+([=price]-[=v_exp])/((1-[=p_bid])*[=v_ai]/[=tr_p]))', PCT, '%',
            'a penny of standalone value is (1 - probability of a takeover offer) of a penny of expected value, since a bid replaces the standalone value', bold=True)
        one('ip_joint', '  chance at that answer that Rightmove loses the lead to the shift', '[=ip]*[=tr_loss]', PCT, '%')

    head('Cross-checks on the DCF value',
         'The value per share by other methods.', years=())
    text(f'1. Terminal value: return on new investment implied by growth after {FC_END}', bold=True, gap=1)
    one('tv_nopat', f'Operating profit after tax (NOPAT) {FC_END}E', '[f_ebit@END]+[f_tax@END]', src='after depreciation of right-of-use assets (leased offices)')
    one('tv_ni', f'Net investment {FC_END}E = NOPAT - free cash flow', '[=tv_nopat]-[fcff@END]', src='capex + capitalised development + working capital + lease payments - D&A')
    one('tv_rr', '  as % of NOPAT', '[=tv_ni]/[=tv_nopat]', PCT, '%')
    one('tv_ronic', 'Implied return on new invested capital = terminal growth rate / (net investment / NOPAT)', 'IF([=tv_rr]>0,[=g]/[=tv_rr],"no net investment")', PCT, '%',
        f'far above the WACC, since little net investment is needed')
    one('tv_alt_vps', f'Value per share if new investment after {FC_END} earned only the WACC', '([=sum_pv]+(([=tv_nopat]-[=fcf_exc])*(1+[=g])/[=wacc]+[=fcf_exc]*(1+[=g_exc])/([=wacc]-[=g_exc]))/(1+[=wacc])^[=t_tv]+[=netcash])/[=shares]*100', NUM, 'pence',
        f'terminal value = NOPAT at an ordinary margin / WACC (the value-driver formula of Koller, Goedhart and Wessels with a return on new investment equal to the WACC), plus the excess margin still left')
    text('2. Adjusted present value (APV; Myers, Journal of Finance, 1974): unlevered value plus the present value of interest tax shields', bold=True, gap=1)
    one('apv_bu', 'Unlevered beta = beta / (1 + (1 - tax) x debt / equity)', '{w.beta}/(1+(1-[=tax_rate])*{w.dv}/(1-{w.dv}))', NUM2, 'x')
    one('apv_ku', 'Unlevered cost of capital = risk-free rate + unlevered beta x equity risk premium', '{w.rf}+[=apv_bu]*{w.erp}', PCT2, '%')
    one('apv_vu', 'Unlevered value: free cash flow to the firm discounted at that rate', 'SUMPRODUCT([fcff@2027:END],(1+[=apv_ku])^(-[t@2027:END]))+(([fcff@END]-[=fcf_exc])*(1+[=g])/([=apv_ku]-[=g])+[=fcf_exc]*(1+[=g_exc])/([=apv_ku]-[=g_exc]))/(1+[=apv_ku])^[=t_tv]')
    one('apv_ts', 'PV of interest tax shields = tax rate x planned borrowing', '[=tax_rate]*{w.d_amt}', src='if the planned borrowing stays the same for ever')
    one('apv_vps', 'Value per share by this method', '([=apv_vu]+[=apv_ts]+[=netcash])/[=shares]*100', NUM, 'pence', bold=True)
    one('apv_diff', '  versus the DCF value per share', '[=apv_vps]/[=vps]-1', PCT, '%')
    text('3. Free cash flow to equity, discounted at the cost of equity', bold=True, gap=1)
    one('fe_d', 'Planned borrowing from 2027', '{w.d_amt}', src='Assumptions section 10')
    one('fe_int', 'Interest after tax each year = planned borrowing x cost of debt before tax x (1 - tax rate)', '[=fe_d]*{w.kd}*(1-[=tax_rate])')
    one('fe_bor', 'New borrowing in 2027 = planned borrowing - net debt at 31 Dec 2026E', '[=fe_d]+[=netcash]', src='assumed paid out to shareholders')
    one('fe_pv', f'PV of free cash flow to equity 2027E-{FC_END}E at the cost of equity', 'SUMPRODUCT([fcff@2027:END]-[=fe_int],(1+{w.ke})^(-[t@2027:END]))+[=fe_bor]/(1+{w.ke})^[t@2027]')
    one('fe_tv', f'PV of the equity value after {FC_END}', '((([fcff@END]-[=fcf_exc])*(1+[=g])-[=fe_int]+[=g]*[=fe_d])/({w.ke}-[=g])+[=fcf_exc]*(1+[=g_exc])/({w.ke}-[=g_exc]))/(1+{w.ke})^[=t_tv]', src='if borrowing grows at the terminal growth rate; the excess margin left keeps fading')
    one('fe_vps', 'Value per share by this method', '([=fe_pv]+[=fe_tv])/[=shares]*100', NUM, 'pence', bold=True)
    one('fe_diff', '  versus the DCF value per share', '[=fe_vps]/[=vps]-1', PCT, '%',
        'the WACC method assumes a constant ratio of debt to value; methods 2 and 3 fix the amount of debt')
    head('Balance sheet',
         "Net assets from the forecast above against shareholders' equity rolled forward from profit and cash returned: the check row is zero when the income statement, the cash flow and the balance sheet tie.",
         'Estimated years: PPE and intangible assets move with capex, new leases (equal to the lease payments), depreciation and amortisation; working capital with revenue; net debt is the 2026E estimate, then the planned borrowing (Assumptions section 10); all other cash is returned. Net assets turn negative because buybacks are partly paid from borrowing.')
    row('ppe', 'PPE, right-of-use assets (leased offices) included', 'GBP m', typed('ppe'), '[ppe<]+[capex_ppe]+[lease]-[dep]')
    row('intang', 'Intangible assets, goodwill included', 'GBP m', typed('intang'), '[intang<]+[capdev]-[amort]')
    row('bs_other', 'Working capital and other items, net (actual years: the rest of net assets)', 'GBP m', '[net_assets]-[ppe]-[intang]+N([lease_liab])-[bs_cash]', '[bs_other<]-[f_nwc]')
    row('lease_liab', 'Lease liabilities', 'GBP m', typed('lease_liab'), '[lease_liab<]')
    row('bs_cash', 'Net cash / (net debt): cash and deposits less borrowings', 'GBP m', typed('cash'), lambda y: '[=netcash]' if y == 2026 else '-{w.d_amt}')
    row('net_assets', 'Net assets = PPE + intangible assets + working capital and other items - lease liabilities + net cash', 'GBP m', typed('net_assets'), '[ppe]+[intang]+[bs_other]-[lease_liab]+[bs_cash]', bold=True)
    sub("Shareholders' equity")
    row('dist', 'Cash returned to shareholders = free cash flow to equity + share-based payments (not paid in cash) - increase in net cash', 'GBP m', None, '[fcfe]+[sbp]-([bs_cash]-[bs_cash<])')
    row('equity', "Shareholders' equity = that of the year before + profit after tax + share-based payments - cash returned", 'GBP m', typed('net_assets'), '[equity<]+[ni]+[sbp]-[dist]', bold=True)
    row('bs_chk', "  check: net assets less shareholders' equity", 'GBP m', None, '[net_assets]-[equity]', NUM3)
    row('nd_uop', 'Net debt as a multiple of underlying operating profit', 'x', None, '-[bs_cash]/[uop]', MULT)
    if not base: return rr

    head('Free cash flow to equity before share-based payments, 2015A-2025A',
         'The measure behind the peer multiples on Comps, calculated from the cash flow statement and, as a check, from profit after tax.',
         'Share-based payments are the charge settled in shares. Other non-cash items are losses on disposals, lease remeasurements, provisions and a fair value loss on an investment.', years=HY)
    row('fcf_cfo', 'First calculation, from the cash flow statement = net cash from operating activities + interest received - capex - lease payments', 'GBP m', '[cfo]+[int_rec]-[capex_ppe]-[capdev]-N([lease])')
    row('n_ni', 'Profit after tax', 'GBP m', '[ni]')
    row('n_da', 'add: depreciation and amortisation', 'GBP m', '[dep]+[amort]')
    row('fn_sbc', 'add: share-based payments (non-cash)', 'GBP m', '[n_sbc]')
    row('n_tax', 'add: income tax charged for the year less income tax paid in it', 'GBP m', '[tax]-[taxpaid]')
    row('n_int', 'add: interest received and paid in cash less the interest counted in profit', 'GBP m', '[int_rec]-[fin_paid]-[net_fin]')
    row('fn_oth', 'add: other non-cash items', 'GBP m', '[n_oth]')
    row('n_wc', 'add: change in working capital', 'GBP m', '[cgo]-[pre_wc]')
    row('n_capex', 'less: PPE capex and capitalised development', 'GBP m', '-[capex_ppe]-[capdev]')
    row('n_lease', 'less: lease payments (principal)', 'GBP m', '-N([lease])')
    row('fcf_ni', 'Second calculation, from profit after tax: the sum of the nine rows above', 'GBP m', 'SUM([n_ni]:[n_lease])')
    row('fcf', 'Free cash flow to equity before share-based payments = the mean of the two calculations', 'GBP m', '([fcf_cfo]+[fcf_ni])/2', bold=True)
    row('fcf_chk', '  check: the first calculation less the second', 'GBP m', '[fcf_cfo]-[fcf_ni]', fmt=NUM3)
    row('fcfe_chk', '  check: free cash flow to equity in the free cash flow section above, with share-based payments added back, less this figure', 'GBP m', '[fcfe]+[n_sbc]-[fcf]', fmt=NUM3)

    head('Money returned to shareholders, 2015A-2025A', 'Rightmove returns nearly all of its free cash flow as dividends and buybacks; bought-back shares are cancelled.', years=HY)
    row('div', 'Dividends paid', 'GBP m', typed('div'))
    row('bb', 'Share buybacks (shares cancelled)', 'GBP m', typed('bb'))
    row('payout', '  dividends and buybacks as % of free cash flow to equity before share-based payments', '%', '([div]+[bb])/[fcf]', fmt=PCT)
    row('ebt', 'Purchase of own shares for employee share plans', 'GBP m', typed('ebt'))
    row('opt', 'Proceeds from employee share plans', 'GBP m', typed('opt'))
    row('acq', 'Acquisitions, net of cash acquired (outside free cash flow)', 'GBP m', typed('acq'))

    head('Working capital and invested capital, 2015A-2025A', 'Balance sheets at 31 December; PPE and intangible assets are in the balance sheet section above.', years=HY)
    row('recv', 'Trade and other receivables, contract assets included', 'GBP m', typed('recv'))
    row('pay', 'Trade and other payables, contract liabilities included', 'GBP m', typed('pay'))
    row('nwc', 'Net working capital = receivables - payables', 'GBP m', '[recv]-[pay]')
    row('nwc_bs', '  as % of revenue', '%', '[nwc]/[rev]', fmt=PCT)
    row('ic', 'Invested capital = PPE + intangible assets + net working capital', 'GBP m', '[ppe]+[intang]+[nwc]')
    row('roic', 'Return on invested capital = underlying operating profit x (1 - effective tax rate) / invested capital (blank where invested capital is negative)', 'x', 'IF([ic]>0,[uop]*(1-[etr])/[ic],"")', fmt=MULT)

    head('Advertisers at 31 December, 2015A-2025A', 'Branches and developments advertising at each year-end (annual results); the 2015 split was not disclosed in full.', years=HY)
    row('mem', 'All advertisers', '#', typed('mem'), fmt=NUM0)
    row('br', 'Agency: branches of estate agents and letting agents', '#', typed('br'), fmt=NUM0)
    row('dev', "New Homes: housebuilders' developments", '#', typed('dev'), fmt=NUM0)

    head('Cash flow ratios, 2015A-2025A', 'Ratios of sums over 2015-2025, which set or check the forecast; summing lets the dip of 2020 and the rebound of 2021 offset.', years=())
    every = lambda line: f'SUM([{line}@2015:2025])'
    one('k_tax', 'Income taxes paid as % of income tax charged', f'{every("taxpaid")}/{every("tax")}', PCT, '%', 'a "very large" company (HMRC\'s term) pays corporation tax in four instalments within its accounting period, so the model deducts tax in the year the profit is earned')
    one('k_wc', 'Cash tied up in working capital as % of the increase in revenue, 2014-2025', f'-{every("f_nwc")}/([rev@2025]-{round(hv("revenue", 2014), 3)})', PCT2, '%', f'revenue was GBP{hv("revenue", 2014):.1f}m in 2014; used for the estimated years (Assumptions section 8)', bold=True)
    one('k_wc_bs', '  for comparison: net working capital as % of revenue at year-ends, mean of 2016-2025 without 2020', 'AVERAGE(' + ','.join(f'[nwc_bs@{y}]' for y in range(2016, 2026) if y != 2020) + ')', PCT2, '%', 'a year-end balance, shown for comparison')
    one('k_capex', 'PPE capex and capitalised development as % of revenue, 2023-2025', 'SUM([capex_ppe@2023:2025],[capdev@2023:2025])/SUM([rev@2023:2025])', PCT, '%', 'the years since the company replaced contractors with permanent staff, as its 2023 annual report states; guidance: at most 4% of revenue in any year (H1 2026 presentation p35)')
    one('k_sbc_cash', 'Net cash spent on shares for employees as % of share-based payments', f'({every("ebt")}-{every("opt")})/{every("n_sbc")}', PCT, '%', 'low because most awards are met from shares that the company or its trusts already hold; the model deducts the whole charge, the value of the awards when they were given, as the measure of the cost')
    one('k_conv', 'Free cash flow to the firm as % of operating profit (cash conversion)', f'{every("fcff")}/{every("ebit")}', PCT, '%', 'compare with the estimated years in the free cash flow section')
    one('k_payout', 'Dividends and buybacks as % of free cash flow to equity before share-based payments', f'({every("div")}+{every("bb")})/{every("fcf")}', PCT, '%', '33% in 2020, when dividends and buybacks were paused, and 124% in 2021')
    one('k_acq', 'Acquisitions as % of free cash flow to the firm', f'{every("acq")}/{every("fcff")}', PCT, '%', 'paid in three of the eleven years (2016, 2019, 2024); the forecast includes no acquisitions and no growth from them')
    head('Items outside free cash flow',
         'Debt-like items and where each is counted.', years=())
    for t in (
        'Pensions: defined contribution only (GBP3.7m in 2025, inside payroll), so there is no deficit.',
        'Leases: payments are deducted in free cash flow, so lease liabilities (GBP5.4m at 30 Jun 2026) are not debt.',
        'Employee share awards: future awards are deducted as share-based payments; awards outstanding are in the diluted share count.',
        'Debt: a GBP200m revolving credit facility signed 21 Jul 2026 (SONIA + 1%, to July 2029), used for buybacks; net debt at 31 Dec 2026E is on Assumptions.',
        "Litigation: the Newman claim is valued on Litigation; the legal costs of 2026 are in 2026E operating profit.",
        'Deferred tax (GBP1.0m) and provisions (GBP1.7m) at the end of 2025 are left in working capital.'):
        rr += 1; write(f'A{rr}', t, color=BLACK)
    return rr

MODEL_TOP = {'Base': top('Valuation'), 'Bear': top('Bear_and_Bull') + 1}       # the first row of each block; the Bull block follows the Bear block
for s in ('Base', 'Bear', 'Bull'):
    end = build_model(s, None, MODEL_TOP[s])
    if s == 'Bear': MODEL_TOP['Bull'] = end + 4

# ================================================================== PEER HISTORY: 1. the UK property portals
pl = wb.create_sheet('Peer_History')
title(pl, 'Peer history', 'Rightmove against its UK rivals since 2013, long-run growth and cash conversion of 11 listed peers, and ARPA growth against Auto Trader.')
NPL = 33                                 # columns of the widest table, the long run
r = section(pl, top('Peer_History'), '1. UK property portals: Rightmove, Zoopla and OnTheMarket (GBP m)',
      'The three UK property portals. Zoopla has been owned by Silver Lake since 2018 (its group is now called Houseful) and OnTheMarket by CoStar Group, a US property data company, since Dec 2023. Zoopla and OnTheMarket: Companies House accounts; Rightmove: annual reports. Each financial year is shown in the calendar year in which most of it falls.', NPL) + 1
heads = ['Year', 'Rightmove revenue', 'Rightmove operating profit', 'Rightmove operating profit as % of revenue', 'Zoopla revenue', 'Zoopla operating profit', 'Zoopla operating profit as % of revenue', 'OnTheMarket revenue', 'OnTheMarket operating profit', 'OnTheMarket operating profit as % of revenue', 'OnTheMarket spending on advertising', 'Rightmove revenue as % of the revenue of all three', "Rightmove revenue as a multiple of Zoopla's", 'Rightmove employees', 'Zoopla employees', 'OnTheMarket employees', 'Notes']
for j, h in enumerate(heads): put(pl, f'{L(j + 1)}{r}', h, bold=True, wrap=True)
r += 1
# Zoopla Ltd (entity: Zoopla and PrimeLocation portals); OTM PLC / Ltd group; annualised where the period was not 12 months
ZO = {2013: (64.498, 27.962, 170), 2014: (79.825, 28.479, 213), 2015: (79.899, 37.075, 240), 2016: (79.497, 29.372, 243), 2017: (86.685, 35.789, 319), 2018: (90.769, 36.556, 276),
      2019: (89.664, 17.285, 292), 2020: ('=86.999*12/15', '=6.293*12/15', 369), 2021: (73.296, -5.979, 456), 2022: (87.294, 2.197, 483), 2023: (90.450, 18.477, 388),
      2024: (84.167, 15.679, 356), 2025: (83.185, 13.365, 240)}
OT = {2015: (17.851, -1.729, None, None), 2016: (17.8, 2.324, None, None), 2017: (16.0, 3.887, 2.199, 61), 2018: (14.2, -13.639, 14.905, 105), 2019: (18.8, -9.179, 11.985, 146),
      2020: (23.0, 2.4, 5.898, 141), 2021: (30.4, 2.7, 10.6, 171), 2022: (34.428, 0.124, 8.624, 198), 2023: ('=30.537*12/11', '=-15.739*12/11', '=8.806*12/11', 203),
      2024: (32.59, -46.46, 45.965, 177), 2025: (34.594, -23.592, 33.295, 111)}
UKN = {2013: 'Zoopla year to Sep (2013-2019)', 2015: 'OnTheMarket launched Jan 2015 by Agents\' Mutual, a company set up by estate agents (year to Jan 2016)', 2016: 'OnTheMarket years to January; adjusted operating profit to Jan 2022',
       2018: 'OnTheMarket was listed on the stock market in Feb 2018 and cut its ARPA to GBP130 to win agents', 2020: 'Zoopla 15 months to Dec 2020 scaled to 12; COVID discounts at all three',
       2022: 'OnTheMarket statutory operating profit for the year to Jan 2023', 2023: 'OnTheMarket bought by CoStar Dec 2023; 11 months scaled to 12',
       2024: 'CoStar spent GBP46m on OnTheMarket advertising on GBP33m of revenue', 2025: "part of Zoopla's staff moved to other companies of its group (Houseful) in 2025"}
UK0 = r
for y in range(2013, 2026):
    put(pl, f'A{r}', str(y)); put(pl, f'B{r}', known('rev', y, hv('revenue', y)), fmt=NUM); put(pl, f'C{r}', known('ebit', y, hv('op_profit', y)), fmt=NUM); put(pl, f'D{r}', f'=C{r}/B{r}', fmt=PCT)
    zr, zo, ze = ZO[y]
    put(pl, f'E{r}', zr, fmt=NUM); put(pl, f'F{r}', zo, fmt=NUM); put(pl, f'G{r}', f'=F{r}/E{r}', fmt=PCT); put(pl, f'O{r}', ze, fmt=NUM0)
    if y in OT:
        orv, oop, oad, oem = OT[y]
        put(pl, f'H{r}', orv, fmt=NUM); put(pl, f'I{r}', oop, fmt=NUM); put(pl, f'J{r}', f'=I{r}/H{r}', fmt=PCT)
        if oad is not None: put(pl, f'K{r}', oad, fmt=NUM)
        if oem is not None: put(pl, f'P{r}', oem, fmt=NUM0)
    put(pl, f'L{r}', f'=B{r}/(B{r}+E{r}+N(H{r}))', fmt=PCT); put(pl, f'M{r}', f'=B{r}/E{r}', fmt=MULT)
    put(pl, f'N{r}', known('heads', y, float(HC[y]['avg_employees'])), fmt=NUM0)
    if y in UKN: put(pl, f'Q{r}', UKN[y], color=GREY, italic=True)
    r += 1
UK1 = r - 1
r += 1
UKV = {}
def ukl(key, label, fx, fmt=PCT, bold=False):
    global r
    put(pl, f'A{r}', label, bold=bold); put(pl, f'E{r}', fx, fmt=fmt, bold=bold); UKV[key] = f'$E${r}'; r += 1
ukl('share25', 'Rightmove revenue as % of the revenue of all three, 2025', f'=L{UK1}', bold=True)
ukl('share15', 'The same, 2015', f'=L{UK0 + 2}')
ukl('rel25', "Rightmove revenue as a multiple of Zoopla's, 2025", f'=M{UK1}', MULT)
ukl('rel15', 'The same, 2015', f'=M{UK0 + 2}', MULT)
ukl('mgap', 'Operating profit as % of revenue: Rightmove less Zoopla, mean of 2021-2025', f'=AVERAGE(D{UK1 - 4}:D{UK1})-AVERAGE(G{UK1 - 4}:G{UK1})')
ukl('otm_loss', 'OnTheMarket operating profit / (loss), sum of 2023-2025 (GBP m; CoStar bought it in Dec 2023)', f'=SUM(I{UK1 - 2}:I{UK1})', NUM)
ukl('rmv_cagr', 'Rightmove revenue: growth a year, 2015-2025 (CAGR)', f'=(B{UK1}/B{UK0 + 2})^(1/10)-1')
ukl('zo_cagr', 'Zoopla revenue: growth a year, 2015-2025 (CAGR)', f'=(E{UK1}/E{UK0 + 2})^(1/10)-1')
r += 1
put(pl, f'A{r}', 'ARPA (GBP a month)', bold=True); r += 1
for j, h in enumerate(['Year', 'Rightmove ARPA', 'Zoopla ARPA (UK agents)', 'OnTheMarket ARPA', 'Rightmove as a multiple of Zoopla', 'Rightmove as a multiple of OnTheMarket']):
    put(pl, f'{L(j + 1)}{r}', h, bold=True, wrap=True)
r += 1
for y, z, o in [(2014, 323, None), (2015, 357, None), (2016, 365, 235), (2017, None, 235), (2018, None, 130), (2019, None, 122), (2020, None, 142), (2021, None, 188), (2022, None, 210)]:
    put(pl, f'A{r}', str(y)); put(pl, f'B{r}', known('arpa_tot', y, kp(f'FY{y}', 'arpa_gbp_per_month')), fmt=NUM0)
    if z: put(pl, f'C{r}', z, fmt=NUM0); put(pl, f'E{r}', f'=B{r}/C{r}', fmt=MULT)
    if o: put(pl, f'D{r}', o, fmt=NUM0); put(pl, f'F{r}', f'=B{r}/D{r}', fmt=MULT)
    r += 1
put(pl, f'A{r}', 'Zoopla ARPA: ZPG PLC annual reports (UK agents, years to Sep). OnTheMarket ARPA: its annual reports (years to Jan). Neither has published ARPA since.', color=GREY, italic=True); r += 1
put(pl, f'A{r}', 'Audience: of the time people in the UK spend on property portals, 90% is spent on Rightmove as measured by Comscore (reported by Rightmove, Sep 2026) and 76% as measured by SimilarWeb and Sensor Tower (trading statement, 6 Nov 2026).', color=GREY, italic=True); r += 1
r -= 1

# ================================================================== PEER HISTORY: 2. the long run (annual reports of 11 listed classifieds, plus Rightmove)
PLH = list(csv.DictReader(open(f'{DATA_OUT}/peer_long_run_history.csv')))
PLN = {r['code']: r for r in csv.DictReader(open(f'{DATA_OUT}/peer_long_run_notes.csv'))}
# each cash flow statement's lines from profit down to operating cash flow, as printed; Rightmove from FY2015 is linked to the Valuation sheet instead
PLR = {}
for x in csv.DictReader(open(os.path.join(VAL, 'data', 'peers', 'long_run_history_cash_flow_lines.csv'))):
    d = PLR.setdefault((x['code'], int(x['fy'])), {'profit': 0.0, 'da': 0.0, 'sbc': 0.0, 'other': 0.0, 'lab': {'profit': [], 'da': [], 'sbc': []}, 'doc': x['document'], 'page': x['page']})
    d[x['kind']] += float(x['value'])
    if x['kind'] != 'other': d['lab'][x['kind']].append(x['label'])
for rw in PLH:
    key = (rw['code'], int(rw['fy'])); d = PLR.get(key)
    if rw['ocf'] and not d and not (rw['code'] == 'RMV' and key[1] in HY): raise SystemExit(f'Peer_History: no reconciliation of profit to operating cash flow for {key}')
    if d and abs(d['profit'] + d['da'] + d['sbc'] + d['other'] - float(rw['ocf'])) > 0.0003 * abs(float(rw['ocf'])) + 0.0011:
        raise SystemExit(f'Peer_History: the printed lines for {key} do not add up to operating cash flow')
def rmv_recon(p):
    """Rightmove's reconciliation of profit to net cash from operating activities in a year or half-year, added up from the lines its
    cash flow statement prints, as for the peers; interest received is in investing, outside it"""
    g = lambda k: rv(k, p)
    net_fin = g('pbt') - g('ebit')
    adj = (g('tax') - g('taxpaid')) + (g('int_rec') - g('fin_paid') - net_fin) - g('int_rec') + g('n_oth') + (g('cgo') - g('pre_wc'))
    return {'p0': g('ni'), 'da_cf': round(g('dep') + g('amort'), 6), 'sbc_cf': g('n_sbc'), 'adj': round(adj, 6)}
PLC = {}
PLT = r + 2                              # the first row of this section
plcols = [('co', 'Company', 26), ('code', 'Code', 10), ('ccy', 'Currency', 8), ('fy', 'Financial year', 7), ('rev', 'Revenue', 10), ('revp', 'Revenue of the year before, in the same report', 10),
          ('g', 'Revenue growth', 8), ('op', 'Operating profit (EBIT)', 10), ('opm', 'EBIT as % of revenue', 8), ('ocf', 'Operating cash flow', 10), ('capex', 'Capex (PPE + intangibles)', 9),
          ('lease', 'Lease principal', 8), ('intf', 'Interest paid in financing', 8), ('sbc', 'Share-based payments', 8),
          ('fcf_cfo', 'Free cash flow to equity calculated from operating cash flow', 10),
          ('p0', 'Profit the cash flow statement starts from', 10), ('da_cf', 'Depreciation and amortisation as the cash flow statement adds it back', 10),
          ('sbc_cf', 'Share-based payments as the cash flow statement adds them back (zero where it has no such line)', 10),
          ('adj', 'Other items between that profit and operating cash flow (working capital, tax and interest charged less paid, other non-cash items)', 10),
          ('fcf_ni', 'Free cash flow to equity calculated from profit', 10),
          ('fcf_dif', 'Difference between the two calculations, as % of the first', 9),
          ('fcf', 'Free cash flow to equity: the mean of the two calculations', 10), ('fcfm', 'FCF as % of revenue', 8),
          ('conv', 'FCF as % of EBIT', 8), ('capm', 'Capex as % of revenue', 8), ('sbcm', 'Share-based payments as % of revenue', 8), ('inc', 'Used in the growth statistics (1 = yes)', 8),
          ('why', 'Reason the year is left out of the growth statistics', 30), ('mat', 'Long-established market leader that year (1 = yes)', 8), ('gp', 'Revenue growth of the year before', 8), ('pair', 'This year and the year before are used in table A (1 = yes)', 7),
          ('rec_src', 'Reconciliation of profit to operating cash flow: document and page', 50), ('src', 'Source in the report', 60)]
for j, (k, h, w) in enumerate(plcols):
    PLC[k] = L(j + 1); put(pl, f'{L(j + 1)}{PLT + 2}', h, bold=True, wrap=True); pl.column_dimensions[L(j + 1)].width = w
assert len(plcols) == NPL
section(pl, PLT, '2. Long-run history of similar companies (millions of the currency of the reports)',
      f'Growth and cash conversion of similar companies, year by year, from each company\'s annual report or 10-K (column {PLC["src"]}). Growth uses the prior-year figure of the same report. Free cash flow to equity = operating cash flow - capex - lease principal - interest paid in financing, calculated a second time from the profit the cash flow statement starts from (column {PLC["rec_src"]}); the mean of the two is used.', NPL)
PL0 = PLT + 3
for i, rw in enumerate(PLH):
    rr = PL0 + i
    c = {k: f'{PLC[k]}{rr}' for k in PLC}
    put(pl, c['code'], rw['code']); put(pl, c['co'], rw['company']); put(pl, c['ccy'], rw['ccy']); put(pl, c['fy'], int(rw['fy']), fmt='0', color=BLACK)
    for k, src_k in [('rev', 'revenue'), ('revp', 'revenue_prior_same_report'), ('op', 'ebit'), ('ocf', 'ocf'), ('capex', 'capex'), ('lease', 'lease_principal'), ('intf', 'interest_paid_financing'), ('sbc', 'sbc')]:
        v = fnum(rw[src_k])
        if v is not None: put(pl, c[k], round(v, 3), fmt=NUM)
    put(pl, c['g'], f'=IF(AND(N({c["revp"]})>0,N({c["rev"]})>0),{c["rev"]}/{c["revp"]}-1,"")', fmt=PCT)
    put(pl, c['opm'], f'=IF(AND(ISNUMBER({c["op"]}),N({c["rev"]})>0),{c["op"]}/{c["rev"]},"")', fmt=PCT)
    put(pl, c['fcf_cfo'], f'=IF(AND(ISNUMBER({c["ocf"]}),ISNUMBER({c["capex"]})),{c["ocf"]}-{c["capex"]}-N({c["lease"]})-N({c["intf"]}),"")', fmt=NUM)
    d = PLR.get((rw['code'], int(rw['fy'])))
    if d:
        for k, v in (('p0', d['profit']), ('da_cf', d['da']), ('sbc_cf', d['sbc']), ('adj', d['other'])): put(pl, c[k], round(v, 6), fmt=NUM)
        y_doc = re.search(r'\d{4}', d['doc']).group(0)
        put(pl, c['rec_src'], d['doc'] + (' p' + d['page'].replace(' and ', ' and p') if d['page'] else ', cash flow statement') + ('' if y_doc == rw['fy'] else f', column for {rw["fy"]}'), color=GREY)
    elif rw['code'] == 'RMV' and int(rw['fy']) in HY:
        for k, v in rmv_recon(int(rw['fy'])).items(): put(pl, c[k], v, fmt=NUM)
        put(pl, c['rec_src'], 'Valuation sheet', color=GREY)
    put(pl, c['fcf_ni'], f'=IF(AND(ISNUMBER({c["p0"]}),ISNUMBER({c["capex"]})),{c["p0"]}+{c["da_cf"]}+N({c["sbc_cf"]})+{c["adj"]}-{c["capex"]}-N({c["lease"]})-N({c["intf"]}),"")', fmt=NUM)
    put(pl, c['fcf_dif'], f'=IF(ISNUMBER({c["fcf_ni"]}),({c["fcf_cfo"]}-{c["fcf_ni"]})/{c["fcf_cfo"]},"")', fmt=PCT)
    put(pl, c['fcf'], f'=IF(ISNUMBER({c["fcf_ni"]}),({c["fcf_cfo"]}+{c["fcf_ni"]})/2,{c["fcf_cfo"]})', fmt=NUM)
    put(pl, c['fcfm'], f'=IF(ISNUMBER({c["fcf"]}),{c["fcf"]}/{c["rev"]},"")', fmt=PCT)
    put(pl, c['conv'], f'=IF(AND(ISNUMBER({c["fcf"]}),N({c["op"]})>0),{c["fcf"]}/{c["op"]},"")', fmt=PCT)
    put(pl, c['capm'], f'=IF(ISNUMBER({c["capex"]}),{c["capex"]}/{c["rev"]},"")', fmt=PCT)
    put(pl, c['sbcm'], f'=IF(ISNUMBER({c["sbc"]}),{c["sbc"]}/{c["rev"]},"")', fmt=PCT)
    put(pl, c['inc'], int(rw['include_growth']), fmt='0', fill=F_KEY); put(pl, c['why'], rw['exclusion_reason'], color=GREY)
    put(pl, c['mat'], int(rw['mature_leader']), fmt='0', fill=F_KEY); put(pl, c['src'], rw['source'], color=GREY)
    pv = rr - 1                          # the row above: the same company's year before, if it has one
    put(pl, c['gp'], f'=IF(AND({PLC["code"]}{pv}={c["code"]},{PLC["fy"]}{pv}={c["fy"]}-1),{PLC["g"]}{pv},"")', fmt=PCT)
    put(pl, c['pair'], f'=IF(AND(ISNUMBER({c["g"]}),ISNUMBER({c["gp"]})),{c["inc"]}*N({PLC["inc"]}{pv}),0)', fmt='0')
PL1 = PL0 + len(PLH) - 1
PR = lambda k: f'${PLC[k]}${PL0}:${PLC[k]}${PL1}'
r = PL1 + 2
PLS = {}
r = section(pl, r, 'A. Persistence of revenue growth', f'Regression of each year\'s revenue growth on that of the year before, pooled over all the companies, on the pairs of consecutive years marked 1 in column {PLC["pair"]}; the forecast uses its result (Assumptions section 4).', NPL) + 1
def pls(key, label, fx, fmt=NUM3, note_=''):
    global r
    put(pl, f'A{r}', label); put(pl, f'E{r}', fx, fmt=fmt); PLS[key] = f'Peer_History!$E${r}'
    if note_: put(pl, f'G{r}', note_, color=GREY, italic=True)
    r += 1
f_, x_, y_ = PR('pair'), PR('gp'), PR('g')
n_ = f'SUM({f_})'
pls('n', 'number of pairs of consecutive years', f'={n_}', '0')
pls('mx', "mean of the growth of the year before", f'=SUMPRODUCT({f_},IF(ISNUMBER({x_}),{x_},0))/{n_}', PCT)
pls('my', "mean of the growth of the year", f'=SUMPRODUCT({f_},IF(ISNUMBER({y_}),{y_},0))/{n_}', PCT)
r0 = r
pls('sxy', 'covariance of the two', f'=SUMPRODUCT({f_},IF(ISNUMBER({x_}),{x_},0),IF(ISNUMBER({y_}),{y_},0))/{n_}-$E${r0 - 2}*$E${r0 - 1}', '0.00000')
pls('sxx', 'variance of the growth of the year before', f'=SUMPRODUCT({f_},IF(ISNUMBER({x_}),{x_},0)^2)/{n_}-$E${r0 - 2}^2', '0.00000')
pls('b', "slope b: change in a year's growth for each 1pp of the growth of the year before = covariance / variance", f'={PLS["sxy"].split("!")[1]}/{PLS["sxx"].split("!")[1]}', NUM3,
    'below 1: growth moves from year to year towards the rate two rows below')
pls('a', "intercept a: a year's growth if that of the year before were zero = mean of the growth of the year - b x mean of the growth of the year before", f'={PLS["my"].split("!")[1]}-{PLS["b"].split("!")[1]}*{PLS["mx"].split("!")[1]}', PCT)
pls('mu', 'rate towards which growth moves = a / (1 - b)', f'={PLS["a"].split("!")[1]}/(1-{PLS["b"].split("!")[1]})', PCT,
    'raised by the early, faster years of the younger companies; not used as a terminal growth rate anywhere in the model')
pls('sd', 'standard error of the regression (n - 2 degrees of freedom)', f'=SQRT(SUMPRODUCT({f_},(IF(ISNUMBER({y_}),{y_},0)-{PLS["a"].split("!")[1]}-{PLS["b"].split("!")[1]}*IF(ISNUMBER({x_}),{x_},0))^2)/({n_}-2))', PCT)
pls('k', 'decay rate k = -ln(b)', f'=-LN({PLS["b"].split("!")[1]})', NUM3, "growth above that rate shrinks by the factor b = exp(-k) a year. " + SRC_DECAY)
pls('half', 'years in which growth above that rate halves (half-life) = ln(2) / k', f'=LN(2)/{PLS["k"].split("!")[1]}', NUM2, SRC_HALF)
# the SUMPRODUCT terms above use IF over ranges: write them as array formulas
for key in ('mx', 'my', 'sxy', 'sxx', 'sd'):
    ref = PLS[key].split('!')[1].replace('$', '')
    fx = pl[ref].value
    pl[ref] = ArrayFormula(ref, fx); pl[ref].font = font(); pl[ref].number_format = PCT if key in ('mx', 'my', 'sd') else '0.00000'
r += 1
r = section(pl, r, 'B. Medians by company', f'The middle value of each company\'s years. The growth medians use only the years marked 1 in column {PLC["inc"]}.', NPL) + 1
for j, h in enumerate(['Company', 'Code', 'Years of data', 'First year', 'Last year', 'Revenue growth', 'Revenue CAGR, last 5 reported years', 'EBIT as % of revenue', 'FCF as % of revenue', 'FCF as % of EBIT', 'Capex as % of revenue', 'Share-based payments as % of revenue', 'Note']):
    put(pl, f'{L(j + 1)}{r}', h, bold=True, wrap=True)
r += 1
codes = []
for rw in PLH:
    if rw['code'] not in codes: codes.append(rw['code'])
for code in codes:
    cond = f'({PR("code")}="{code}")'
    put(pl, f'A{r}', PLN[code]['company']); put(pl, f'B{r}', code)
    put(pl, f'C{r}', f'=COUNTIF({PR("code")},"{code}")', fmt='0')
    arrf(pl, f'D{r}', f'=MIN(IF({cond},{PR("fy")}))', '0'); arrf(pl, f'E{r}', f'=MAX(IF({cond},{PR("fy")}))', '0')
    arrf(pl, f'F{r}', f'=MEDIAN(IF({cond}*({PR("inc")}=1)*ISNUMBER({PR("g")}),{PR("g")}))', PCT)
    arrf(pl, f'G{r}', f'=IFERROR((INDEX({PR("rev")},MATCH(1,{cond}*({PR("fy")}=E{r}),0))/INDEX({PR("rev")},MATCH(1,{cond}*({PR("fy")}=E{r}-5),0)))^(1/5)-1,"")', PCT)
    for col, k in [('H', 'opm'), ('I', 'fcfm'), ('J', 'conv'), ('K', 'capm'), ('L', 'sbcm')]:
        arrf(pl, f'{col}{r}', f'=IFERROR(MEDIAN(IF({cond}*ISNUMBER({PR(k)}),{PR(k)})),"")', PCT)
    put(pl, f'M{r}', PLN[code]['note'], color=GREY)
    r += 1
r += 1
r = section(pl, r, 'C. Medians of long-established market leaders', f'The years in which a company already led its market and was past its early growth, as Rightmove is (marked 1 in column {PLC["mat"]}); the growth figures also need a 1 in column {PLC["inc"]}.', NPL) + 1
mcond = f'({PR("mat")}=1)*({PR("inc")}=1)'
for key, lab, fx, fm in [('mat_n', 'number of years used (company-years)', f'=SUMPRODUCT({mcond}*ISNUMBER({PR("g")}))', '0'),
                         ('mat_g', 'revenue growth, median', f'=MEDIAN(IF({mcond}*ISNUMBER({PR("g")}),{PR("g")}))', PCT),
                         ('mat_g25', '  25th percentile', f'=QUARTILE(IF({mcond}*ISNUMBER({PR("g")}),{PR("g")}),1)', PCT),
                         ('mat_g75', '  75th percentile', f'=QUARTILE(IF({mcond}*ISNUMBER({PR("g")}),{PR("g")}),3)', PCT),
                         ('mat_fcfm', 'FCF as % of revenue, median', f'=MEDIAN(IF(({PR("mat")}=1)*ISNUMBER({PR("fcfm")}),{PR("fcfm")}))', PCT),
                         ('mat_conv', 'FCF as % of EBIT, median', f'=MEDIAN(IF(({PR("mat")}=1)*ISNUMBER({PR("conv")}),{PR("conv")}))', PCT),
                         ('mat_capm', 'capex as % of revenue, median', f'=MEDIAN(IF(({PR("mat")}=1)*ISNUMBER({PR("capm")}),{PR("capm")}))', PCT),
                         ('mat_sbcm', 'share-based payments as % of revenue, median', f'=MEDIAN(IF(({PR("mat")}=1)*ISNUMBER({PR("sbcm")}),{PR("sbcm")}))', PCT)]:
    put(pl, f'A{r}', lab)
    if fx.startswith('=SUMPRODUCT'): put(pl, f'E{r}', fx, fmt=fm)
    else: arrf(pl, f'E{r}', fx, fm)
    PLS[key] = f'Peer_History!$E${r}'; r += 1
r += 1
PLEND = r - 1

# ================================================================== ASSUMPTIONS
ins = wb.create_sheet('Assumptions')
title(ins, 'Assumptions and the evidence behind them', 'Where every estimate comes from: figures typed in from documents, calculations on them and judgements.')
IY = list(range(2006, FC_END + 1))              # the years of this sheet, columns D to BB: actual to 2025, estimated from 2026
ICOL = {y: L(4 + i) for i, y in enumerate(IY)}
NI = 3 + len(IY)                                # columns in use; the layout step gives every column its width (UNMERGED)
r = top('Assumptions') - 2
def gi(key, label, val, unit='', fmt=NUM, src=''):
    global r
    r += 1; GI[key] = f'$C${r}'
    put(ins, f'A{r}', label); put(ins, f'D{r}', unit, color=GREY)
    put(ins, f'C{r}', val, fmt=fmt)
    if src: under(src)
def gi_inp(key):
    """An input of INP, typed here because a formula of this sheet uses it."""
    d = INP[key]; gi(key, d['label'], d['val'], d['unit'], d['fmt'], d['src']); placed(key, ins, GI[key])
def under(text):
    """The source or reasoning of the figure in row r, in the row under it."""
    global r
    r += 1; put(ins, f'A{r}', text, color=GREY, italic=True)
def gsub(text, note=''):
    global r
    r = section(ins, r + 2, text, note, NI)

gsub('Share price and valuation date', 'The date of the valuation and the share price that the value is compared with.')
gi_inp('val_date')
gi_inp('price')

# ---------------------------------------------------------------- the half-years, the evidence for 2026E
gsub('Half-year results: H1 2025, H1 2026 and the full year 2025', 'Reported first halves of 2025 and 2026 and the full year 2025, from which the sections below estimate 2026E; the earlier full years are on Valuation. Sources: the half-year results of 31 Jul 2026 and the presentation of the same day.')
r += 1
put(ins, f'B{r}', 'Unit', bold=True)
for p in HALF: put(ins, f'{HALF[p]}{r}', p, bold=True, align='right', wrap=True)
put(ins, f'E{r}', 'Change', bold=True, align='right')
FYC = 'F'                                 # the column of the full year 2025 in the half-year table
put(ins, f'{FYC}{r}', 'Full year 2025', bold=True, align='right', wrap=True)
def half(line, label, unit, text=None, fmt=NUM, change=True, bold=False, note_='', fy=True):
    """A line of the half-years: the figures as reported, or the formula a template stands for, in which [line] is that line in the same half-year."""
    global r
    r += 1; HT[line] = r
    put(ins, f'A{r}', label, bold=bold); put(ins, f'B{r}', unit, color=GREY)
    for p, c in HALF.items():
        put(ins, f'{c}{r}', f'={text.replace("{M}", "6")}' if text else REP[line][p], fmt=fmt, bold=bold)
    v = f'={text.replace("{M}", "12")}' if text else REP[line].get(2025)
    if fy and v is not None: put(ins, f'{FYC}{r}', v, fmt=fmt, bold=bold)
    if change: put(ins, f'E{r}', f'=D{r}/C{r}-1', fmt=PCT)
    if note_: under(note_)
part(ins, 'Revenue', first=True)
half('rev_ea', 'Agency revenue (from estate agents and letting agents)', 'GBP m')
half('rental', '  of which Rental Services', 'GBP m')
half('rev_nh', 'New Homes revenue (from housebuilders)', 'GBP m')
half('rev_oth', 'Other revenue', 'GBP m')
half('comm', '  of which Commercial Property (listings of business premises)', 'GBP m')
half('mort', '  of which Mortgages', 'GBP m')
half('data', '  of which property data, listings of homes abroad and advertising sold to other companies', 'GBP m', '[rev_oth]-[comm]-[mort]')
half('rev', 'Total revenue', 'GBP m', bold=True)
half('sga', 'Strategic Growth Areas (Rental Services, Commercial Property and Mortgages together)', 'GBP m', '[rental]+[comm]+[mort]')
part(ins, 'Average revenue per advertiser (ARPA)')
half('arpa_tot', 'ARPA of agents and housebuilders together, with Rental Services (GBP a month)', 'GBP', fmt=NUM0)
half('arpa_ea', 'Agency ARPA as the company reports it, with Rental Services (GBP a month)', 'GBP', fmt=NUM0)
half('ea_arpa', 'Agency ARPA without Rental Services = Agency ARPA x (Agency revenue - Rental Services) / Agency revenue (GBP a month)', 'GBP', '[arpa_ea]*([rev_ea]-[rental])/[rev_ea]', NUM0)
half('nh_arpa', 'New Homes ARPA (GBP a month)', 'GBP', fmt=NUM0)
part(ins, 'Advertisers')
half('ea_adv', 'Agency advertisers (branches), average over the half-year', '#', '[rev_ea]*1000000/([arpa_ea]*{M})', NUM0, note_='Agency revenue / (Agency ARPA x 6 months); the company reports that the average number of branches rose by 173, or 1%')
half('nh_dev', 'New Homes developments, average over the half-year', '#', '[rev_nh]*1000000/([nh_arpa]*{M})', NUM0, note_='New Homes revenue / (New Homes ARPA x 6 months); the company reports that the average number fell by 157, or 5%')
half('mem', 'All advertisers at 30 June', '#', fmt=NUM0, fy=False)
half('br', 'Agency branches at 30 June', '#', fmt=NUM0, fy=False)
half('dev', 'New Homes developments at 30 June', '#', fmt=NUM0, fy=False)
part(ins, 'Underlying operating profit')
half('uop', 'Underlying operating profit', 'GBP m', bold=True)
half('uop_m', '  as % of revenue', '%', '[uop]/[rev]', PCT, change=False)
part(ins, 'Employees and operating costs')
half('heads', 'Average number of employees', '#', fmt=NUM0, note_='the company reports a rise of 37 to 935')
half('payroll', 'Payroll: wages, employer national insurance (UK payroll tax) and pensions, without share-based payments', 'GBP m')
half('dep', 'Depreciation, leased offices included', 'GBP m')
half('amort', 'Amortisation', 'GBP m')
half('oth', 'Other operating costs = revenue - underlying operating profit - payroll - depreciation - amortisation', 'GBP m', '[rev]-[uop]-[payroll]-[dep]-[amort]')
half('oth_pct', '  as % of revenue', '%', '[oth]/[rev]', PCT, change=False)
part(ins, 'From underlying operating profit to profit after tax')
half('sbp', 'Share-based payments', 'GBP m')
half('oneoff', 'One-off costs (H1 2026: legal costs, those of the Newman claim included)', 'GBP m', change=False)
half('ebit', 'Operating profit', 'GBP m', bold=True)
half('pbt', 'Profit before tax', 'GBP m')
half('net_fin', 'Net finance income / (cost) = profit before tax - operating profit', 'GBP m', '[pbt]-[ebit]', change=False)
half('tax', 'Income tax', 'GBP m')
half('etr', '  as % of profit before tax', '%', '[tax]/[pbt]', PCT, change=False)
half('ni', 'Profit after tax', 'GBP m', bold=True)
part(ins, 'Shares and earnings per share')
half('avg_sh', 'Weighted average number of shares, basic (m)', 'm')
half('eps', 'Basic EPS (pence)', 'p', fmt=NUM2)
part(ins, 'Cash flow')
half('pre_wc', 'Cash from operations before changes in working capital', 'GBP m')
half('cgo', 'Cash generated from operating activities (after those changes, before interest and tax)', 'GBP m')
half('fin_paid', 'Interest and bank charges paid (financial expenses)', 'GBP m', change=False)
half('taxpaid', 'Income taxes paid', 'GBP m')
half('cfo', 'Net cash from operating activities', 'GBP m', bold=True)
half('int_rec', 'Interest received on cash', 'GBP m', change=False)
half('capex_ppe', 'PPE capex: equipment and office fit-out', 'GBP m')
half('capdev', 'Capitalised development (all purchases of intangible assets)', 'GBP m')
half('cap_rate', '  as % of payroll', '%', '[capdev]/[payroll]', PCT, change=False)
half('capex_all', 'PPE capex and capitalised development as % of revenue', '%', '([capex_ppe]+[capdev])/[rev]', PCT, change=False)
half('lease', 'Lease payments (principal, leased offices)', 'GBP m')
part(ins, 'Free cash flow to equity, calculated two ways')
half('fcf_cfo', 'Free cash flow to equity before share-based payments, first calculation: from the cash flow statement', 'GBP m', '[cfo]+[int_rec]-[capex_ppe]-[capdev]-[lease]', change=False)
half('n_ni', '  profit after tax', 'GBP m', '[ni]', change=False)
half('n_da', '  add: depreciation and amortisation', 'GBP m', '[dep]+[amort]', change=False)
half('n_sbc', '  add: share-based payments (non-cash)', 'GBP m', change=False)
half('n_tax', '  add: income tax charged less income tax paid', 'GBP m', '[tax]-[taxpaid]', change=False)
half('n_int', '  add: interest received and paid in cash less the interest counted in profit', 'GBP m', '[int_rec]-[fin_paid]-[net_fin]', change=False)
half('n_oth', '  add: other non-cash items', 'GBP m', change=False)
half('n_wc', '  add: change in working capital', 'GBP m', '[cgo]-[pre_wc]', change=False)
half('n_capex', '  less: PPE capex and capitalised development', 'GBP m', '-[capex_ppe]-[capdev]', change=False)
half('n_lease', '  less: lease payments', 'GBP m', '-[lease]', change=False)
half('fcf_ni', 'Second calculation, from profit after tax: the sum of the nine rows above', 'GBP m', 'SUM([n_ni]:[n_lease])', change=False)
half('fcf', 'Free cash flow to equity before share-based payments = the mean of the two calculations', 'GBP m', '([fcf_cfo]+[fcf_ni])/2', bold=True)
half('fcf_chk', '  check: the first calculation less the second', 'GBP m', '[fcf_cfo]-[fcf_ni]', NUM3, change=False)
part(ins, 'Dividends, share buybacks and cash')
half('div', 'Dividends paid', 'GBP m')
half('bb', 'Share buybacks', 'GBP m')
half('cash', 'Cash and deposits at 30 June', 'GBP m', change=False, fy=False)
for row_ in HT.values():                  # the templates become formulas once every line has its row
    for c in [*HALF.values(), FYC]:
        v = ins[f'{c}{row_}'].value
        if isinstance(v, str): ins[f'{c}{row_}'].value = re.sub(r'\[(\w+)\]', lambda m: f'{c}{HT[m[1]]}', v)

gsub('Share count and net cash at 31 Dec 2026E', 'The DCF values the cash flows from 2027E at 31 Dec 2026, so net cash and the share count are rolled forward to that date from the latest reported figures, with the cash flows and buybacks since.')
part(ins, 'Diluted shares', first=True)
gi_inp('sh_vr')
gi('bb_dec', 'Share buybacks still to be made in December 2026', 31.5, 'GBP m', NUM, 'Trading statement 6 Nov 2026: further GBP80m by year-end; GBP48.5m done in November')
gi('sh_ebt', "Shares held by the two employee benefit trusts (excluded from the share count, as in the company's EPS)", 3.17668, 'm', NUM, 'H1 2026 note on EPS: shares in issue at 1 Jan 2026 773,281,827 less 770,105,147 after the shares the two trusts hold')
gi('sh_dil', "Dilutive effect of employee share awards, as in the company's diluted EPS", 2.58671, 'm', NUM, 'H1 2026 note on EPS: 2,586,710, the company\'s own calculation (5,587,198 awards were outstanding at 31 Dec 2025)')
r += 1; put(ins, f'A{r}', 'Diluted shares at 31 Dec 2026E'); GI['sh_dil_ye'] = f'$C${r}'
put(ins, f'C{r}', f'={GI["sh_vr"]}-{GI["sh_ebt"]}-{GI["bb_dec"]}/({GI["price"]}/100)+{GI["sh_dil"]}', fmt=NUM, bold=True); put(ins, f'D{r}', 'm', color=GREY)
under('total voting rights less trust holdings, less the shares that the December buybacks cancel at the valuation-date price, plus the dilutive effect')
gi('mcap_chk', 'For comparison: number of shares that Yahoo shows on 4 Dec 2026', 710.518238, 'm', NUM, 'to compare with the diluted shares above')
r += 1; put(ins, f'A{r}', '  diluted shares above versus this number'); GI['mcap_vs'] = f'$C${r}'
put(ins, f'C{r}', f'={GI["sh_dil_ye"]}/{GI["mcap_chk"]}-1', fmt=PCT2); put(ins, f'D{r}', '%', color=GREY)
part(ins, 'Net cash')
gi('cash_jun', 'Cash at 30 Jun 2026 (the company reports no deposits and no borrowings at that date; its GBP200m revolving credit facility was signed on 21 Jul 2026)', 34.345, 'GBP m', NUM, 'H1 2026 balance sheet')
r += 1; put(ins, f'A{r}', 'H1 2026 free cash flow: the mean of its calculation from the cash flow statement and its calculation from profit'); GI['fcf_h1'] = f'$C${r}'
put(ins, f'C{r}', f'=D{HT["fcf"]}', fmt=NUM)
put(ins, f'D{r}', 'GBP m', color=GREY)
under("from the half-year results above. Both calculations include interest received, as the model's 2026E free cash flow does, so that the interest already in the June cash is not counted again in the second half of the year")
r += 1; put(ins, f'A{r}', 'H2 2026E free cash flow: the estimate for the year (Valuation) less H1 2026'); GI['fcf_h2'] = f'$C${r}'
under('2026E free cash flow to equity before share-based payments, less H1 2026')
gi('div_h2', 'Dividend paid in Oct 2026 (the interim dividend for the first half of the year, 4.17p a share)', 30.0, 'GBP m', NUM, 'trading statement 6 Nov 2026: GBP30m interim dividend')
gi('bb_jul', 'Share buybacks in July 2026', 15.0, 'GBP m', NUM, 'sum of the Transaction in Own Shares announcements on RNS in July')
gi('bb_aug_nov', 'Share buybacks in August-November 2026', 143.103, 'GBP m', NUM, 'Aug 39.8 + Sep 27.4 + Oct 27.4 + Nov 48.5 (Transaction in Own Shares announcements on RNS)')
gi('bb_h1', 'Share buybacks in January-June 2026: cost of the shares, without UK stamp duty (0.5% of the cost) and broker expenses', 75.0, 'GBP m', NUM, 'H1 2026 results: 17.4m shares bought and cancelled at a cost of GBP75.0m excluding expenses')
gi('bb_h1_paid', 'Share buybacks in January-June 2026: cash paid by 30 June', 73.604, 'GBP m', NUM, 'H1 2026 cash flow statement; trades of the last days of June settled in July')
r += 1; put(ins, f'A{r}', 'Share buybacks of late June 2026, paid for in July'); GI['bb_jun_paid_jul'] = f'$C${r}'
put(ins, f'C{r}', f'={GI["bb_h1"]}-{GI["bb_h1_paid"]}', fmt=NUM); put(ins, f'D{r}', 'GBP m', color=GREY)
under('the cost of the January-June buybacks less the cash paid for them by 30 June')
gi('sh_exp_h1', 'Stamp duty and broker expenses paid in January-June 2026 (share-related expenses in the cash flow statement)', 0.484, 'GBP m', NUM, 'H1 2026 cash flow statement; the stamp duty is 0.5% of the cost of the shares (2025 annual results, note on own shares)')
r += 1; put(ins, f'A{r}', 'Stamp duty and broker expenses as % of the cost of buybacks'); GI['bb_cost'] = f'$C${r}'
put(ins, f'C{r}', f'={GI["sh_exp_h1"]}/{GI["bb_h1"]}', fmt=PCT2); put(ins, f'D{r}', '%', color=GREY)
under('both of January-June 2026; applied to the buybacks of July-December')
r += 1; put(ins, f'A{r}', 'Net cash / (net debt) at 31 Dec 2026E, leases excluded', bold=True); GI['netcash'] = f'$C${r}'
put(ins, f'C{r}', f'={GI["cash_jun"]}+{GI["fcf_h2"]}-{GI["div_h2"]}-{GI["bb_jun_paid_jul"]}-({GI["bb_jul"]}+{GI["bb_aug_nov"]}+{GI["bb_dec"]})*(1+{GI["bb_cost"]})', fmt=NUM, bold=True)
put(ins, f'D{r}', 'GBP m', color=GREY); under('net debt, drawn on the GBP200m revolving credit facility. Base figure, with the midpoint of the guided legal costs; Bear_and_Bull adjusts it for the legal costs of those two scenarios')
r += 1; put(ins, f'A{r}', 'For comparison: dividends and buybacks of 2026, paid or announced, with stamp duty and broker expenses'); GI['dist26'] = f'$C${r}'
put(ins, f'C{r}', f'=D{HT["div"]}+{GI["bb_h1_paid"]}+{GI["sh_exp_h1"]}+{GI["div_h2"]}+{GI["bb_jun_paid_jul"]}+({GI["bb_jul"]}+{GI["bb_aug_nov"]}+{GI["bb_dec"]})*(1+{GI["bb_cost"]})', fmt=NUM); put(ins, f'D{r}', 'GBP m', color=GREY)
under('H1 2026 as paid, then the interim dividend and the buybacks of July to December; Checks compares it with the cash returned in 2026E on the balance sheet of Valuation')

gsub('Corporation tax', 'The UK rate of tax on company profits, which gives the cost of debt after tax (section 10).')
gi_inp('tax')


# ---------------------------------------------------------------- forecast drivers and the evidence behind them, by theme
DFMT = {}   # key -> number format of its rows
INPUT_DRIVERS = []

DLIST, PENDING = [], []                  # the drivers of the section being written, and their figures not yet put in
def rows_of(key, label, unit, fmt, src, common=False):
    """The rows of one driver: its name on a band with the years, its basis, then a row for each scenario (one row for
    all three when common)."""
    global r
    r += 1; subband(ins, r, label, ncols=NI)
    for y in IY: put(ins, f'{ICOL[y]}{r}', ylab(y), bold=True, align='right', fill=F_HIST if y <= 2025 else F_SUB)
    r += 1; put(ins, f'A{r}', src, color=GREY, italic=True)
    for s in (['All'] if common else SCEN):
        r += 1; put(ins, f'B{r}', s); put(ins, f'C{r}', unit, color=GREY)
        for s2 in (SCEN if common else [s]): DR[(key, s2)] = r
def dref(key, s, y):
    """The cell of a driver in a year. The build stops if its rows are not written yet: a formula may take figures only
    from the rows above it."""
    if (key, s) not in DR: raise SystemExit(f'Assumptions: {key} is used above its rows')
    return f'{ICOL[y]}{DR[(key, s)]}'
def dput(key, s, y, v):
    """Puts a figure in a driver's row, or keeps it until the rows are written at the end of the section."""
    if (key, s) in DR: put(ins, dref(key, s, y), v, fmt=DFMT[key])
    else: PENDING.append((key, s, y, v))
def drv(key, label, unit, fmt=PCT, src='', common=False):
    """A forecast driver. Its rows hold formulas only: the actual years link to the reported figures, the estimated years
    to the supporting data of its section, above them. Figures typed in from a document belong there, with their source.
    The rows are written at the end of the section, by drivers()."""
    DFMT[key] = fmt; DLIST.append(lambda: rows_of(key, label, unit, fmt, src, common))
    INPUT_DRIVERS.append(key)
def memo(key, label, unit='%', fmt=PCT):
    """A row of actual years under the driver before it: a reported series that its estimates are based on."""
    def write():
        global r
        r += 1; put(ins, f'A{r}', label); put(ins, f'C{r}', unit, color=GREY)
        for s in SCEN: DR[(key, s)] = r
    DFMT[key] = fmt; DLIST.append(write)
def drivers():
    """The forecast drivers of a section, after the data and calculations they take figures from."""
    global r
    r += 1
    put(ins, f'A{r}', 'Forecast drivers', bold=True); put(ins, f'B{r}', 'Scenario', bold=True); put(ins, f'C{r}', 'Unit', bold=True)
    for write in DLIST: write()
    DLIST.clear()
    for k in [p_ for p_ in PENDING if (p_[0], p_[1]) in DR]:
        PENDING.remove(k); dput(*k)
    r += 1
def decay(key, start_key, k_key, first_key):
    """A driver whose growth is guided for 2027E and then decays from its starting rate towards the scenario's terminal growth rate."""
    for s in SCEN:
        st_, kk, fl = one(EV[start_key], s), one(EV[k_key], s), one(EV['g_T'], s)
        dput(key, s, 2027, f'={one(EV[first_key], s)}')
        for y in EXPL[1:]: dput(key, s, y, f'={fl}+({st_}-{fl})*EXP(-{kk}*{y - 2027})' + (f'*{left(y)}' if y in FADE else ''))
def est26(key, f):
    """The 2026E figure of a driver, one for all scenarios."""
    for s in SCEN: dput(key, s, 2026, f)
def actuals(key, fx):
    """The actual years of a driver: fx(y) is the formula of year y, or None where nothing was reported. Every scenario
    has the same, as in 2026E."""
    for y in IY:
        f = fx(y) if y <= 2025 else None
        if f is not None:
            for s in SCEN: dput(key, s, y, f)
def esub(t, note=''):
    global r
    r = section(ins, r + 1, t, note, NI) + 1
def erow(key, label, vals, fmt=PCT, note_='', bold=False, fill=None, unit=''):
    """A figure of the evidence. One value goes in column C with its unit beside it, like the single figures at the top
    of the sheet; a tuple of three (Bear, Base, Bull) goes in C, D and E. Its note goes in the row under it."""
    global r
    put(ins, f'A{r}', label, bold=bold)
    if isinstance(vals, tuple):
        for col, v in zip('CDE', vals):
            if v is not None: put(ins, f'{col}{r}', v, fmt=fmt, bold=bold, fill=fill)
        EV[key] = {s: f'Assumptions!${col}${r}' for s, col in zip(SCEN, 'CDE')}
    else:
        put(ins, f'C{r}', vals, fmt=fmt, bold=bold, fill=fill); EV[key] = f'Assumptions!$C${r}'
        if unit: put(ins, f'D{r}', unit, color=GREY)
    r += 1
    if note_: enote(note_)
def loc(ref): return ref.split('!')[1]
def at(key): return loc(EV[key]).replace('$', '')
def hc(line, p):
    """A reported figure of a half-year or of the full year 2025, in the half-year table of this sheet."""
    if p in HALF: return f'{HALF[p]}{HT[line]}'
    assert p == 2025 and ins[f'{FYC}{HT[line]}'].value is not None, (line, p)
    return f'{FYC}{HT[line]}'
def h1g(line): return f'E{HT[line]}'                                  # its growth from H1 2025 to H1 2026
def sect(text):
    """A bold line that opens a block of the supporting data."""
    global r
    put(ins, f'A{r}', text, bold=True); r += 1
def one(ref, s):
    """The cell, on this sheet, of a figure of the evidence in scenario s: the figure may be one for all three."""
    return loc(ref[s] if isinstance(ref, dict) else ref)
def hdr3():
    global r
    put(ins, f'C{r}', 'Bear', bold=True, align='right'); put(ins, f'D{r}', 'Base', bold=True, align='right'); put(ins, f'E{r}', 'Bull', bold=True, align='right'); r += 1
def enote(text):
    global r
    put(ins, f'A{r}', text, color=GREY, italic=True); r += 1
def years_row(years, cols=ICOL, label='Year'):
    """The header of a table of reported data: the years as numbers, which the formulas below it calculate with.
    Returns the row."""
    global r
    put(ins, f'A{r}', label, bold=True)
    for y in years: put(ins, f'{cols[y]}{r}', y, color=BLACK, fmt='0', bold=True)
    r += 1
    return r - 1
def trow(label, cells, fmt, fill=None):
    """A row of such a table: cells maps the column of a year to its figure or formula. Returns the row."""
    global r
    put(ins, f'A{r}', label)
    for c, v in cells.items():
        if v is not None: put(ins, f'{c}{r}', v, fmt=fmt, fill=fill)
    r += 1
    return r - 1
def span(row, y0, y1):
    return f'{ICOL[y0]}{row}:{ICOL[y1]}{row}'
def ein(key, label, val, unit, fmt, src):
    """A single figure inside a section, which the other sheets read through GI."""
    erow(key, label, val, fmt, src, unit=unit); GI[key] = loc(EV[key])

r += 2; band(ins, r, 'Operating forecast', ncols=NI)
r += 1
put(ins, f'A{r}', f'Each section gives the data and calculations behind its forecast drivers, then the drivers, each one line from the actual years to {FC_END}E. 2026E is the same in every scenario, from the H1 2026 results and the guidance of 6 Nov 2026.', color=GREY, italic=True)
r += 1

# ---------------------------------------------------------------- 1. the scenarios
esub('1. Scenarios', 'Base sets every driver at its central estimate; Bear and Bull set every driver at its 10th or 90th percentile at the same time. The expected value is the mean of the simulation on Monte_Carlo, which draws the drivers independently.')
erow('z', 'z-score of the 90th percentile of a normal distribution', '=NORMSINV(0.9)', NUM3, 'the distance of Bear and Bull from Base, in standard errors of each driver')

# ---------------------------------------------------------------- 2. terminal growth rate
esub('2. Terminal growth rate', f'Perpetual growth of free cash flow after {FC_END} (g), set from UK inflation and UK GDP growth, since no business can outgrow the economy indefinitely.')
ONS = list(csv.DictReader(open(f'{DATA_OUT}/ons_long_run.csv')))
enote('Office for National Statistics time series YBHA, ABMI (quarterly national accounts), D7BT (consumer prices), KAB9 (labour market), fetched from ons.gov.uk 4 Dec 2026; annual values')
OY = [int(row['year']) for row in ONS if int(row['year']) >= 1997]
OCOL = {y: L(4 + i) for i, y in enumerate(OY)}    # this table has its own years, since no other starts before 2006
years_row(OY, OCOL, 'Year (this table starts in 1997; in every other table of the sheet column D is 2006)')
GDP_N, GDP_R, CPI, AWE = (trow(lab, {OCOL[int(row['year'])]: fnum(row[k]) for row in ONS if int(row['year']) in OCOL}, fm)
                          for k, lab, fm in [('nominal_gdp_gbp_m_YBHA', 'UK nominal GDP (GBP m, YBHA)', NUM0), ('real_gdp_cvm_gbp_m_ABMI', 'UK real GDP (GBP m, 2024 prices, ABMI)', NUM0),
                                             ('cpi_index_2015_100_D7BT', 'UK CPI, 2015 = 100 (D7BT)', NUM), ('awe_whole_economy_gbp_week_KAB9', 'UK average weekly earnings (GBP, KAB9)', NUM)])
r += 1
def cagr(row, y0, y1): return f'=({OCOL[y1]}{row}/{OCOL[y0]}{row})^(1/{y1 - y0})-1'
erow('nom_97', 'UK nominal GDP: growth a year, 1997-2025 (since the Bank of England sets interest rates independently)', cagr(GDP_N, 1997, 2025))
erow('real_97', 'UK real GDP: growth a year, 1997-2025', cagr(GDP_R, 1997, 2025))
erow('real_10', 'UK real GDP: growth a year, 2010-2025', cagr(GDP_R, 2010, 2025))
erow('cpi_97', 'UK CPI inflation a year, 1997-2025', cagr(CPI, 1997, 2025))
erow('awe_00', 'UK average weekly earnings: growth a year, 2000-2025', cagr(AWE, 2000, 2025))
erow('awe_15', 'UK average weekly earnings: growth a year, 2015-2025', cagr(AWE, 2015, 2025))
erow('target', 'Bank of England inflation target', 0.02, PCT, 'CPI 2%, set by the government for the Monetary Policy Committee')
erow('obr', "Long-run UK productivity growth a year expected by the OBR (the UK's official fiscal forecaster)", 0.014, PCT, 'OBR Fiscal risks and sustainability, July 2026: central scenario productivity growth "about 1.4%" (David Miles of the OBR to the Lords Economic Affairs Committee, 21 Jul 2026)')
hdr3()
erow('g_T', f'Terminal growth rate (g) of free cash flow after {FC_END}', (f'={loc(EV["target"])}', f'={loc(EV["target"])}+{loc(EV["obr"])}', f'={loc(EV["target"])}+{loc(EV["real_97"])}'), PCT,
     f'Bear: the inflation target; Base: the target + the productivity growth the OBR expects in the long run; Bull: the target + UK real GDP growth 1997-2025. Revenue and every cost grow at this rate by {FC_END}E (section 9)', bold=True)
for s in SCEN: GI[f'g_{s}'] = loc(EV['g_T'][s])     # the terminal growth rate each scenario uses

# ---------------------------------------------------------------- 3. advertisers and developments
esub('3. Advertiser numbers', 'Agency branches and New Homes developments advertising on Rightmove.')
drv('ea_adv_g', 'Agency advertisers: growth of the average number over the year', '%',
    src=f'2026E: H1 2026 and the guided growth in branches. 2027E-{RULE_END}E: growth of branches 2013-2025, in line with the "broadly flat Core membership" guided for 2027. {FADE_YRS}: section 9.')
memo('m_br', 'For comparison: growth of the number of Agency branches at 31 December. It differs from the row above when branches join early or late in the year: in 2025 most joined by June')
drv('nh_dev_g', 'New Homes developments: growth of the average number over the year', '%',
    src=f'2026E: H1 2026 and the guided fall. 2027E: mean of the 2026E and 2028E rates. 2028E-{RULE_END}E: growth of developments 2013-2025. {FADE_YRS}: section 9.')
memo('m_dev', 'For comparison: growth of the number of New Homes developments at 31 December')
KB = {y: (known('br', y, kp(f'FY{y}', 'agency_branches')), known('dev', y, kp(f'FY{y}', 'new_homes_developments'))) for y in range(2013, 2026)}
NOMIS_LU = {2010: 22020, 2011: 21590, 2012: 22125, 2013: 22410, 2014: 23795, 2015: 25485, 2016: 26265, 2017: 26785, 2018: 27120, 2019: 27495, 2020: 26995, 2021: 27960, 2022: 30225, 2023: 30560, 2024: 30530, 2025: 30885, 2026: 31430}
enote("Rightmove: annual results (2015 branch count not disclosed). All UK agents: NOMIS, UK Business Counts, local units in SIC 68310 (real estate agencies), March each year.")
BY = sorted(KB)
by_yr = years_row(BY)
def a_year(row, y, back):
    """Growth a year of a table row over the `back` years to year y."""
    c, p = ICOL[y], ICOL[y - back]
    return f'AND(ISNUMBER({c}{row}),ISNUMBER({p}{row})),({c}{row}/{p}{row})^(1/({c}{by_yr}-{p}{by_yr}))-1'
BR = trow("Rightmove's Agency branches at 31 December", {ICOL[y]: KB[y][0] for y in BY}, NUM0)
BR_G = trow('  growth', {ICOL[y]: f'=IF({a_year(BR, y, 1)},IF({a_year(BR, y, 2)},""))' for y in BY[1:]}, PCT)
DEV = trow("Rightmove's New Homes developments at 31 December", {ICOL[y]: KB[y][1] for y in BY}, NUM0)
DEV_G = trow('  growth', {ICOL[y]: f'=IF(AND(ISNUMBER({ICOL[y]}{DEV}),ISNUMBER({ICOL[y - 1]}{DEV})),{ICOL[y]}{DEV}/{ICOL[y - 1]}{DEV}-1,"")' for y in BY[1:]}, PCT)
LU = trow('All offices of estate agents and letting agents in the UK', {ICOL[y]: NOMIS_LU[y] for y in BY}, NUM0)
trow("  Rightmove's Agency branches as % of them", {ICOL[y]: f'=IF(ISNUMBER({ICOL[y]}{BR}),{ICOL[y]}{BR}/{ICOL[y]}{LU},"")' for y in BY}, PCT)
r += 1
erow('br_cagr', 'Agency branches: growth a year, 2013-2025', f'=({ICOL[BY[-1]]}{BR}/{ICOL[BY[0]]}{BR})^(1/12)-1')
erow('br_sd', '  standard deviation of the yearly changes', f'=STDEV({span(BR_G, BY[1], BY[-1])})')
erow('dev_cagr', 'New Homes developments: growth a year, 2013-2025', f'=({ICOL[BY[-1]]}{DEV}/{ICOL[BY[0]]}{DEV})^(1/12)-1')
erow('dev_sd', '  standard deviation of the yearly changes', f'=STDEV({span(DEV_G, BY[1], BY[-1])})')
erow('lu_cagr', 'For comparison: all offices of UK agents, growth a year 2013-2025', f'=({ICOL[BY[-1]]}{LU}/{ICOL[BY[0]]}{LU})^(1/12)-1', note_='the official count is larger than the number of Rightmove branches: it also counts agencies that deal only in business premises, and agencies that do not advertise on Rightmove')
r += 1
sect('Estimate for 2026E')
erow('adv26_lo', 'Growth of Agency branches over 2026, guidance: lower end', 0.01, PCT, 'H1 2026 results: "Estate Agency membership growing c.1-2%"; trading update of 6 Nov 2026: "Membership guidance is unchanged"')
erow('adv26_hi', 'Growth of Agency branches over 2026, guidance: higher end', 0.02, PCT, 'H1 2026 results')
erow('dev26_lo', 'Change in New Homes developments over 2026, guidance: lower end', -0.10, PCT, 'H1 2026 results: "New Homes developments declining 6-10%"; there were 6% fewer at 31 Oct 2026 than at 31 Dec 2025 (trading update, 6 Nov 2026)')
erow('dev26_hi', 'Change in New Homes developments over 2026, guidance: higher end', -0.06, PCT, 'H1 2026 results')
for k_, lab_, line_, cnt_ in (('adv', 'Agency advertisers', 'ea_adv', 'br'), ('dev', 'New Homes developments', 'nh_dev', 'dev')):
    erow(f'{k_}_h1', f'{lab_}: growth of the average number, H1 2025 to H1 2026', f'={h1g(line_)}')
    erow(f'{k_}_h2', f'{lab_}: growth of the average number, H2 2025 to H2 2026E', f'=({hc(cnt_, H26)}+{ICOL[2025]}{BR if cnt_ == "br" else DEV}*(1+AVERAGE({at(k_ + "26_lo")},{at(k_ + "26_hi")})))/({hc(cnt_, H25)}+{ICOL[2025]}{BR if cnt_ == "br" else DEV})-1', PCT,
         'the average of a half-year is taken as the mean of the counts at its start and end; December 2026E is at the midpoint of guidance')
    erow(f'{k_}26', f'{lab_}: growth of the average number, 2026E (mean of the two half-years)', f'=AVERAGE({at(k_ + "_h1")},{at(k_ + "_h2")})', PCT, '', bold=True)
est26('ea_adv_g', f'={loc(EV["adv26"])}'); est26('nh_dev_g', f'={loc(EV["dev26"])}')
r += 1
hdr3()
zz, sq = loc(EV['z']), 'SQRT(10)'
erow('adv_g', f'Agency advertisers: growth a year 2027E-{RULE_END}E',
     (f'={loc(EV["br_cagr"])}-{zz}*{loc(EV["br_sd"])}/{sq}', f'={loc(EV["br_cagr"])}', f'={loc(EV["br_cagr"])}+{zz}*{loc(EV["br_sd"])}/{sq}'), PCT, 'Base: growth a year 2013-2025. Bear and Bull: Base -/+ z x the standard deviation of the yearly changes / sqrt(10), the standard error of a ten-year mean', bold=True)
erow('dev_g', f'New Homes developments: growth a year 2028E-{RULE_END}E',
     (f'={loc(EV["dev_cagr"])}-{zz}*{loc(EV["dev_sd"])}/{sq}', f'={loc(EV["dev_cagr"])}', f'={loc(EV["dev_cagr"])}+{zz}*{loc(EV["dev_sd"])}/{sq}'), PCT, 'calculated in the same way; 2027E is the mean of the 2026E rate and this one', bold=True)
drivers()

# ---------------------------------------------------------------- 4. Strategic Growth Areas and other revenue
esub('4. Strategic Growth Areas and other revenue', "Revenue outside Agency and New Homes. Strategic Growth Areas is the company's name for Rental Services, Commercial Property and Mortgages together.")
NOV26 = 'Rightmove trading update, 6 Nov 2026, Outlook and guidance'
SGA27 = f'2027E: the 2026E rate (Bear and Bull: scaled to the ends of the guided 20-30%). 2028E-{RULE_END}E: decay towards the terminal growth rate. {FADE_YRS}: section 9.'
drv('rental_g', 'Rental Services: growth of revenue', '%', src='2026E: H1 2026 results and guidance for H2. ' + SGA27)
drv('comm_g', 'Commercial Property: growth of revenue', '%', src='2026E: the H1 2026 growth rate. ' + SGA27)
drv('mort_g', 'Mortgages: growth of revenue', '%', src='2026E: H1 2026 results and guidance for H2. ' + SGA27)
drv('data_g', 'Property data, listings of homes abroad and advertising sold to other companies: growth of revenue', '%', src='2026E: the H1 2026 growth rate. 2027E onward: the scenario\'s terminal growth rate.')
sect('Estimate for 2026E')
H126 = 'H1 2026 results: '
erow('rental26', 'Rental Services: growth of revenue 2026E', f'=2*{hc("rental", H26)}/{hc("rental", 2025)}-1', PCT, '2 x H1 2026 revenue versus 2025 revenue. ' + H126 + '"H2 revenues are expected to be similar to H1 revenues"', bold=True)
erow('comm26', 'Commercial Property: growth of revenue 2026E', f'={h1g("comm")}', PCT, 'growth from H1 2025 to H1 2026. ' + H126 + 'the H2 growth rate "is expected to be higher than that seen in H1"; no figure is given, so the H1 rate is used', bold=True)
erow('mort26', 'Mortgages: growth of revenue 2026E', f'=2*{hc("mort", H26)}/{hc("mort", 2025)}-1', PCT, '2 x H1 2026 revenue versus 2025 revenue. ' + H126 + '"H2 revenues are expected to be similar to or above H1"', bold=True)
erow('data26', 'Property data, listings of homes abroad and advertising sold to other companies: growth of revenue 2026E', f'={h1g("data")}', PCT, 'growth from H1 2025 to H1 2026; no guidance for these services', bold=True)
for k_ in ('rental', 'comm', 'mort', 'data'): est26(f'{k_}_g', f'={loc(EV[k_ + "26"])}')
r += 1
sect('Estimates for 2027E and later')
erow('k_young', 'Decay rate k of the three Strategic Growth Areas', f'={PLS["k"]}', NUM3,
     "growth above the terminal growth rate shrinks by the factor b = exp(-k) a year, b being the slope of each year's revenue growth on that of the year before across 11 listed peers and Rightmove (Peer_History section 2, table A). " + SRC_DECAY)
erow('b_panel', '  slope of that regression', f'={PLS["b"]}', NUM3)
erow('sd_panel', '  standard error of the regression (standard deviation of the residuals)', f'={PLS["sd"]}', PCT)
SGA3 = ('rental', 'comm', 'mort')
erow('sga_lo', 'Growth of the three services together in 2027, guidance: lower end', 0.20, PCT, f'{NOV26}: "Strategic Growth Areas growth of 20-30%"')
erow('sga_hi', 'Growth of the three services together in 2027, guidance: higher end', 0.30, PCT, NOV26)
erow('sga27', 'Growth of the three services together in 2027E if each keeps its 2026E rate',
     '=(' + '+'.join(f'{hc(k_, 2025)}*(1+{at(k_ + "26")})*{at(k_ + "26")}' for k_ in SGA3) + ')/(' + '+'.join(f'{hc(k_, 2025)}*(1+{at(k_ + "26")})' for k_ in SGA3) + ')', PCT, 'the 2026E rates weighted by 2026E revenue')
hdr3()
erow('sga_f', 'Factor on the 2026E rate of each service in 2027E', (f'=MIN(1,{at("sga_lo")}/{at("sga27")})', '=1', f'=MAX(1,{at("sga_hi")}/{at("sga27")})'), NUM3,
     'Base keeps the 2026E rates; Bear and Bull scale them so that the three together grow at the lower and the higher end of guidance')
for key, lab in [('rental_g', 'Rental Services'), ('comm_g', 'Commercial Property'), ('mort_g', 'Mortgages')]:
    base26 = loc(EV[key.replace('_g', '26')])
    erow(f'{key}_27', f'{lab}: growth of revenue 2027E = the 2026E rate x that factor', tuple(f'={base26}*{one(EV["sga_f"], s)}' for s in SCEN))
    erow(f'{key}_start', f'{lab}: rate from which the decay starts (Base: the 2026E rate; Bear and Bull: Base -/+ z x the standard error above)',
         (f'={base26}-{zz}*{loc(EV["sd_panel"])}', f'={base26}', f'={base26}+{zz}*{loc(EV["sd_panel"])}'))
r += 1
put(ins, f'A{r}', f'From 2028E: growth in year t = g + (starting rate - g) x exp(-k x (t - 2027)); from {RULE_END + 1}E the part above g is also multiplied by ({FC_END} - t) / {FC_END - RULE_END} (section 9)', bold=True)
r += 1
enote(SRC_DECAY)
for key in ('rental_g', 'comm_g', 'mort_g'): decay(key, f'{key}_start', 'k_young', f'{key}_27')
hdr3()
erow('data_g', 'Property data, listings of homes abroad and advertising sold to other companies: growth of revenue a year from 2027E', tuple(f'={loc(EV["g_T"][s])}' for s in SCEN), PCT, 'the terminal growth rate of each scenario', bold=True)
drivers()

# ---------------------------------------------------------------- 5. ARPA
esub('5. Average revenue per advertiser (ARPA)', 'ARPA has outgrown the economy through price rises and product upsell, which cannot last indefinitely, so its growth above the terminal growth rate decays exponentially.')
drv('ea_arpa_g', 'Agency ARPA without Rental Services: growth', '%',
    src=f'Without Rental Services, which has its own driver (section 4). 2026E: growth in H1 2026. 2027E: the guided rise of GBP100-110 (Bear the lower end, Base the middle, Bull the higher end). 2028E-{RULE_END}E: decay towards the terminal growth rate from a starting rate that differs by scenario. {FADE_YRS}: section 9.')
drv('nh_arpa_g', 'New Homes ARPA: growth', '%',
    src=f'2026E: the guided rise in ARPA. 2027E: changed by the same factor as Agency ARPA. 2028E-{RULE_END}E: decay towards the terminal growth rate. {FADE_YRS}: section 9.')
KPI_ARPA = {y: known('arpa_tot', y, kp(f'FY{y}', 'arpa_gbp_per_month')) for y in range(2006, 2026)}
ATARPR = {2014: 1181, 2015: 1252, 2016: 1384, 2017: 1546, 2018: 1695, 2019: 1844, 2020: 1949, 2021: 1324, 2022: 2210, 2023: 2437, 2024: 2721, 2025: 2854, 2026: 2995}
enote("Rightmove ARPA: annual results. Auto Trader, the UK's largest online car marketplace, charges dealers a monthly subscription per forecourt and reports the same measure (ARPR), so its years are a second record. Left out: Rightmove before 2010, the Covid years 2020-22, and years in which growth is less than 0.2pp above the terminal growth rate.")
enote('k is minus the slope of ln(growth - terminal growth rate) against the year, fitted by least squares: a gap that shrinks by the same share every year lies on a straight line in logarithms. ' + SRC_DECAY)
AY = list(range(2006, 2027))
ar_yr = years_row(AY)
LEVEL = {}                               # company -> the row of its revenue per advertiser
def decay_rows(label, series, left_out):
    """The rows a decay rate is fitted on: a series, its growth, the years used, and ln(growth - terminal growth) in each
    scenario. Returns the rows of the growth, of the years used and of the three logarithms."""
    lv = trow(label, {ICOL[y]: series.get(y) for y in AY}, NUM0); LEVEL[label.split(' ARP')[0]] = lv
    g = trow('  growth', {ICOL[y]: f'=IF(AND(ISNUMBER({ICOL[y]}{lv}),ISNUMBER({ICOL[y - 1]}{lv})),{ICOL[y]}{lv}/{ICOL[y - 1]}{lv}-1,"")' for y in AY if y > min(series) and series.get(y)}, PCT)
    use = trow('  used in the calculation below (1 = yes, 0 = left out)', {ICOL[y]: 0 if y in left_out else 1 for y in AY if series.get(y)}, '0', F_KEY)
    ln = {s: trow(f'  natural logarithm of (growth - the terminal growth rate of {s})', {ICOL[y]: f'=IF(AND(N({ICOL[y]}{use})=1,ISNUMBER({ICOL[y]}{g})),IF({ICOL[y]}{g}>{one(EV["g_T"], s)}+0.002,LN({ICOL[y]}{g}-{one(EV["g_T"], s)}),""),"")' for y in AY}, NUM3)
          for s in SCEN}
    return g, use, ln
RMV_G, RMV_USE, RMV_LN = decay_rows('Rightmove ARPA (GBP a month)', KPI_ARPA, {2006, 2007, 2008, 2009, 2020, 2021, 2022})
AT_G, AT_USE, AT_LN = decay_rows('Auto Trader ARPR (GBP a month, years to March)', ATARPR, {2021, 2022})
r += 1
def slope_k(row):
    rng, yr = (f'${ICOL[AY[0]]}${x}:${ICOL[AY[-1]]}${x}' for x in (row, ar_yr))
    return f'=-SLOPE(IF(ISNUMBER({rng}),{rng}),IF(ISNUMBER({rng}),{yr}))'
hdr3()
for key, ln, label in (('k_rmv', RMV_LN, 'Decay rate k of Rightmove: minus the slope of the straight line fitted by least squares through its logarithms above, against the year'), ('k_at', AT_LN, 'Decay rate k of Auto Trader: the same for its average revenue per retailer (ARPR)')):
    for col, s in zip('CDE', SCEN): arrf(ins, f'{col}{r}', slope_k(ln[s]), NUM3)
    put(ins, f'A{r}', label); EV[key] = {s: f'Assumptions!${c}${r}' for s, c in zip(SCEN, 'CDE')}; r += 1
erow('k', 'Decay rate k used: Bear = the higher of the two, Base = their mean, Bull = the lower of the two',
     (f'=MAX({loc(EV["k_rmv"]["Bear"])},{loc(EV["k_at"]["Bear"])})', f'=AVERAGE({loc(EV["k_rmv"]["Base"])},{loc(EV["k_at"]["Base"])})', f'=MIN({loc(EV["k_rmv"]["Bull"])},{loc(EV["k_at"]["Bull"])})'),
     NUM3, "each scenario's ARPA growth decays towards that scenario's terminal growth rate", bold=True)
erow('half', 'Years in which the growth above the terminal growth rate halves (half-life) = ln(2) / k', tuple(f'=LN(2)/{one(EV["k"], s)}' for s in SCEN), NUM2, SRC_HALF)
# shock size: pooled one-year-ahead regression of pricing growth (both series) - residual standard deviation
r += 1
put(ins, f'A{r}', "Regression of each year's ARPA growth on that of the year before (Rightmove and Auto Trader together; pairs of consecutive years that are both used)", bold=True); r += 1
def this_yr(row): return span(row, AY[0], AY[-2])
def next_yr(row): return span(row, AY[1], AY[-1])
pairs_rmv = f'({this_yr(RMV_USE)}=1)*({next_yr(RMV_USE)}=1)*ISNUMBER({this_yr(RMV_G)})*ISNUMBER({next_yr(RMV_G)})'
pairs_at = f'({this_yr(AT_USE)}=1)*({next_yr(AT_USE)}=1)*ISNUMBER({this_yr(AT_G)})*ISNUMBER({next_yr(AT_G)})'
def _num(rg): return f'IF(ISNUMBER({rg}),{rg},0)'
X1, Y1, X2, Y2 = _num(this_yr(RMV_G)), _num(next_yr(RMV_G)), _num(this_yr(AT_G)), _num(next_yr(AT_G))
def S(expr1, expr2): return f'(SUMPRODUCT({pairs_rmv}*({expr1}))+SUMPRODUCT({pairs_at}*({expr2})))'
erow('pp_n', '  number of pairs', f'={S("1", "1")}', '0')
nn = loc(EV['pp_n'])
erow('pp_mx', "  mean of the growth of the year before", f'={S(X1, X2)}/{nn}')
erow('pp_my', "  mean of the growth of the year", f'={S(Y1, Y2)}/{nn}')
erow('pp_b', '  slope', f'=({S(X1 + "*" + Y1, X2 + "*" + Y2)}/{nn}-{loc(EV["pp_mx"])}*{loc(EV["pp_my"])})/({S(X1 + "^2", X2 + "^2")}/{nn}-{loc(EV["pp_mx"])}^2)', NUM3)
erow('pp_a', '  intercept', f'={loc(EV["pp_my"])}-{loc(EV["pp_b"])}*{loc(EV["pp_mx"])}')
erow('sig_p', 'Standard error of the regression (standard deviation of the residuals)', f'=SQRT({S("(" + Y1 + "-" + loc(EV["pp_a"]) + "-" + loc(EV["pp_b"]) + "*" + X1 + ")^2", "(" + Y2 + "-" + loc(EV["pp_a"]) + "-" + loc(EV["pp_b"]) + "*" + X2 + ")^2")}/({nn}-2))', PCT,
     'Bear and Bull 2027E ARPA growth = Base 2027E ARPA growth -/+ z (1.28) x this figure', bold=True)
for k_ in ('pp_n', 'pp_mx', 'pp_my', 'pp_b', 'pp_a', 'sig_p'):
    ref = loc(EV[k_]).replace('$', '')
    fx = ins[ref].value; fm = ins[ref].number_format
    ins[ref] = ArrayFormula(ref, fx); ins[ref].font = font(bold=(k_ == 'sig_p')); ins[ref].number_format = fm
r += 1
sect('Estimate for 2026E')
erow('g26_lo', 'Rise in ARPA over 2026, guidance: lower end', 100, NUM, f'{NOV26}: "ARPA growth of GBP100-GBP110 (previously GBP110-GBP120) entirely reflects the dynamics in New Homes ..., with no change to our Estate Agency ARPA expectations"', unit='GBP')
erow('g26_hi', 'Rise in ARPA over 2026, guidance: higher end', 110, NUM, NOV26, unit='GBP')
erow('t26', 'ARPA of agents and housebuilders together 2026E, at the midpoint of guidance', f'={hc("arpa_tot", 2025)}+AVERAGE({at("g26_lo")},{at("g26_hi")})', NUM, unit='GBP')
erow('ea_h1', 'Agency ARPA as the company reports it: growth, H1 2025 to H1 2026', f'={h1g("arpa_ea")}', PCT, 'applied to the whole of 2026, since on 6 Nov 2026 the company left what it expects for Agency ARPA unchanged')
erow('ar26', 'Agency ARPA as the company reports it, 2026E', f'={hc("arpa_ea", 2025)}*(1+{at("ea_h1")})', NUM, unit='GBP')
erow('adv26n', 'Agency advertisers 2026E, average over the year', f'={hc("ea_adv", 2025)}*(1+{dref("ea_adv_g", "Base", 2026)})', NUM0, unit='#')
erow('dev26n', 'New Homes developments 2026E, average over the year', f'={hc("nh_dev", 2025)}*(1+{dref("nh_dev_g", "Base", 2026)})', NUM0, unit='#')
erow('n26', 'New Homes ARPA 2026E: the figure at which the ARPA of agents and housebuilders together comes to the midpoint of guidance', f'=({at("t26")}*({at("adv26n")}+{at("dev26n")})-{at("ar26")}*{at("adv26n")})/{at("dev26n")}', NUM,
     'with the fall in developments, New Homes revenue falls in 2026E, in line with guidance (trading update, 6 Nov 2026)', unit='GBP')
erow('rent26', 'Rental Services revenue 2026E (section 4)', f'={hc("rental", 2025)}*(1+{dref("rental_g", "Base", 2026)})', NUM, unit='GBP m')
erow('a26', 'Agency ARPA without Rental Services, 2026E', f'={at("ar26")}-{at("rent26")}*1000000/(12*{at("adv26n")})', NUM, unit='GBP')
erow('ea26', 'Agency ARPA without Rental Services: growth 2026E', f'={at("a26")}/{hc("ea_arpa", 2025)}-1', PCT, '', bold=True)
erow('nh26', 'New Homes ARPA: growth 2026E', f'={at("n26")}/{hc("nh_arpa", 2025)}-1', PCT, '', bold=True)
est26('ea_arpa_g', f'={loc(EV["ea26"])}'); est26('nh_arpa_g', f'={loc(EV["nh26"])}')
EA26, NA26 = at('ea26'), at('nh26')
r += 1
sect('Estimate for 2027E')
erow('g_lo', 'Rise in ARPA over 2027, guidance: lower end', 100, NUM, f'{NOV26}: "ARPA growth of GBP100-GBP110", "broadly flat Core membership", "Strategic Growth Areas growth of 20-30%"', unit='GBP')
erow('g_hi', 'Rise in ARPA over 2027, guidance: higher end', 110, NUM, NOV26, unit='GBP')
erow('t27', 'ARPA of agents and housebuilders together 2027E, at the midpoint of guidance', f'={at("t26")}+AVERAGE({at("g_lo")},{at("g_hi")})', NUM, unit='GBP')
erow('t27_lo', '  at the lower end of guidance (Bear)', f'={at("t26")}+{at("g_lo")}', NUM, unit='GBP')
erow('t27_hi', '  at the higher end of guidance (Bull)', f'={at("t26")}+{at("g_hi")}', NUM, unit='GBP')
erow('adv27', 'Agency advertisers 2027E, average over the year (Base)', f'={at("adv26n")}*(1+{dref("ea_adv_g", "Base", 2027)})', NUM0, unit='#')
erow('dev27', 'New Homes developments 2027E, average over the year (Base)', f'={at("dev26n")}*(1+{dref("nh_dev_g", "Base", 2027)})', NUM0, unit='#')
erow('rent27', 'Rental Services revenue 2027E (Base, section 4)', f'={at("rent26")}*(1+{dref("rental_g", "Base", 2027)})', NUM, unit='GBP m')
def _ratio(t):
    return (f'=({at(t)}*({at("adv27")}+{at("dev27")})-{at("rent27")}*1000000/12-{at("adv27")}*{at("a26")}-{at("dev27")}*{at("n26")})/({at("adv27")}*{at("a26")}*{EA26}+{at("dev27")}*{at("n26")}*{NA26})')
hdr3()
erow('g_ratio', 'Factor that turns the 2026E growth of Agency ARPA and of New Homes ARPA into their 2027E growth', (_ratio('t27_lo'), _ratio('t27'), _ratio('t27_hi')), NUM3,
     'the factor at which the ARPA of agents and housebuilders together comes to the 2027E figure above: Bear the lower end of guidance, Base the middle, Bull the higher end', bold=True)
erow('ea_27', 'Agency ARPA without Rental Services: growth 2027E = the 2026E rate x that factor', tuple(f'={EA26}*{one(EV["g_ratio"], s)}' for s in SCEN), PCT, bold=True)
erow('nh_27', 'New Homes ARPA: growth 2027E = the 2026E rate x that factor', tuple(f'={NA26}*{one(EV["g_ratio"], s)}' for s in SCEN), PCT, bold=True)
BASE27 = one(EV['ea_27'], 'Base'), one(EV['nh_27'], 'Base')
erow('ea_start', 'Agency ARPA without Rental Services: rate from which the decay starts',
     (f'={BASE27[0]}-{loc(EV["z"])}*{loc(EV["sig_p"])}', f'={BASE27[0]}', f'={BASE27[0]}+{loc(EV["z"])}*{loc(EV["sig_p"])}'), PCT, 'Base: its 2027E rate. Bear and Bull: Base -/+ z x the standard error of the regression above; 2027E itself is guided, so the scenarios part from 2028E', bold=True)
erow('nh_start', 'New Homes ARPA: rate from which the decay starts',
     (f'={BASE27[1]}-{loc(EV["z"])}*{loc(EV["sig_p"])}', f'={BASE27[1]}', f'={BASE27[1]}+{loc(EV["z"])}*{loc(EV["sig_p"])}'), PCT, 'calculated in the same way', bold=True)
r += 1
put(ins, f'A{r}', f'From 2028E: ARPA growth in year t = g + (starting rate - g) x exp(-k x (t - 2027)); from {RULE_END + 1}E the part above g is also multiplied by ({FC_END} - t) / {FC_END - RULE_END} (section 9)', bold=True)
r += 1
enote(SRC_DECAY)
decay('ea_arpa_g', 'ea_start', 'k', 'ea_27')
decay('nh_arpa_g', 'nh_start', 'k', 'nh_27')
drivers()
hdr3()
erow('ea_cagr_chk', f'For comparison: Agency ARPA without Rental Services, growth a year 2027E-{RULE_END}E',
     tuple(f'=PRODUCT(1+{dref("ea_arpa_g", s, 2027)}:{dref("ea_arpa_g", s, RULE_END)})^(1/{RULE_END - 2026})-1' for s in SCEN), PCT,
     "ARPA grew 8.0% a year at Rightmove over 2015-2025, and Auto Trader's ARPR 8.1% a year over FY2014-FY2026")
r += 1
sect("Rightmove's fees against the revenue of agents")
enote('How much of an estate agent\'s revenue goes to Rightmove, and how far each scenario lets that share rise. An order of magnitude: the offices counted include commercial agents and agencies that do not advertise on Rightmove.')
erow('ag_rev', 'Revenue of UK estate and letting agents, 2026 (estimate)', 15500, NUM0, 'IBISWorld, Estate Agents in the UK, market size 2026: GBP15.5bn', unit='GBP m')
erow('ag_off', 'Offices of UK estate and letting agents, March 2026', NOMIS_LU[2026], NUM0, 'NOMIS, UK Business Counts, local units in SIC 68310', unit='#')
erow('ag_per', 'Revenue of an average office', f'={at("ag_rev")}*1000000/{at("ag_off")}', NUM0, unit='GBP')
erow('ag_fee', "Rightmove's fees for one branch, 2026E = Agency ARPA as the company reports it x 12", f'={at("ar26")}*12', NUM0, unit='GBP')
erow('ag_share', "Rightmove's fees as % of the revenue of an average office, 2026E", f'={at("ag_fee")}/{at("ag_per")}', PCT, bold=True)
hdr3()
for key_, y_ in (('ag_share36', RULE_END), ('ag_share56', FC_END)):
    erow(key_, f'The same in {y_}E, if the revenue of an office grows at the Base terminal growth rate',
         tuple(f'={at("ag_share")}*PRODUCT(1+{dref("ea_arpa_g", s, 2027)}:{dref("ea_arpa_g", s, y_)})/(1+{one(EV["g_T"], "Base")})^{y_ - 2026}' for s in SCEN), PCT)
for s, col in zip(SCEN, 'CDE'):
    for key_ in ('ea_cagr_chk', 'ag_share36', 'ag_share56'):
        ref = one(EV[key_], s).replace('$', ''); fx = ins[ref].value
        ins[ref] = ArrayFormula(ref, fx); ins[ref].font = font(); ins[ref].number_format = PCT

# ---------------------------------------------------------------- 6. new growth initiatives
esub('6. New Growth initiatives', 'New businesses that Rightmove plans to announce in 2027 and 2028, sized on REA Group\'s move into mortgage broking: none of its percentage of revenue in Bear, half in Base, all in Bull.')
drv('newg', 'New Growth initiatives: revenue', 'GBP m', fmt=NUM,
    src="Bear: none. Base and Bull: a straight line from 2028E to half (Base) or all (Bull) of the percentage of revenue that REA Group's financial services reached in nine years.")
erow('rea_fs', 'REA Group: revenue of its financial services (mortgage broking), after commissions, FY2026', 114.4, NUM, 'REA Annual Report 2026 p88 (AUD m)', unit='AUD m')
erow('rea_tot', 'REA Group: total revenue (operating income), FY2026', 1730.4, NUM, 'REA Annual Report 2026 p88', unit='AUD m')
erow('rea_share', 'REA Group: revenue of its financial services as % of the total, FY2026', f'={loc(EV["rea_fs"])}/{loc(EV["rea_tot"])}', PCT)
erow('rea_yrs', 'REA Group: years it took to reach that percentage, from its entry into mortgage broking (with Smartline, an Australian franchise of mortgage brokers, Dec 2017)', 9, '0', 'FY2018 to FY2026', unit='years')
erow('rmv25', 'Rightmove: revenue 2025', f'={hc("rev", 2025)}', NUM, unit='GBP m')
hdr3()
erow('ng_part', "Part of REA Group's percentage that Rightmove's New Growth initiatives reach", (0.0, 0.5, 1.0), PCT, "judgement: nothing has been disclosed, so Bear assumes no revenue, Bull the whole of REA Group's percentage and Base the midpoint, since the company plans to launch the businesses", fill=F_KEY)
sect("Revenue in year t = that part x REA Group's percentage x (t - 2027) / 9, at most 1, x 2025 revenue grown at the terminal growth rate")
for s in SCEN:
    for y in FC: dput('newg', s, y, f'={one(EV["ng_part"], s)}*{loc(EV["rea_share"])}*MIN(1,MAX(0,{y}-2027)/{loc(EV["rea_yrs"])})*{loc(EV["rmv25"])}*(1+{loc(EV["g_T"][s])})^{y - 2025}')
drivers()

# ---------------------------------------------------------------- 7. net finance cost and the average share count
esub('7. Net finance cost and average share count', 'Net interest and the basic share count, used for EPS only.')
drv('net_fin', 'Net finance income / (cost) (GBP m)', 'GBP m', fmt=NUM,
    src='2026E: H1 2026 and the guided H2 cost. 2027E: guidance (Bear the higher end, Base the middle, Bull the lower end). Later years: the 2027E cost. Used for EPS; the DCF values free cash flow before interest.')
drv('avg_sh', 'Weighted average number of shares, basic (m)', 'm', fmt=NUM, common=True,
    src=f'Used for EPS only. 2026E: H1 2026 and the monthly share counts of H2. 2027E: the mid-year count after the planned buybacks. 2028E-{RULE_END}E: the yearly fall of 2015-2025. {FADE_YRS}: the fall shrinks to none.')
ein('int_h2', 'Guided net interest cost of H2 2026, about GBP1m', -1.0, 'GBP m', NUM, 'H1 2026 presentation p35')
ein('int27_lo', 'Net interest cost of 2027: lower end of the guided GBP6-10m, used in Bull (Base uses the middle)', 6.0, 'GBP m', NUM, 'H1 2026 presentation p35: "GBP6-10m in 2027"')
ein('int27_hi', 'Net interest cost of 2027: higher end of the guided GBP6-10m, used in Bear', 10.0, 'GBP m', NUM, 'H1 2026 presentation p35; the revolving credit facility costs SONIA + 1% when fully drawn')
est26('net_fin', f'={hc("net_fin", H26)}+{GI["int_h2"]}')
for _s, _f in [('Bear', f'=-{GI["int27_hi"]}'), ('Base', f'=-AVERAGE({GI["int27_lo"]},{GI["int27_hi"]})'), ('Bull', f'=-{GI["int27_lo"]}')]:
    dput('net_fin', _s, 2027, _f)
r += 1; sect('Average number of shares')
enote('Rightmove annual reports, note on EPS (shares multiplied by 10 for 2015-2017, before the 10-for-1 share split of 2018)')
sh_yr = years_row(HY)
SHR = trow('Weighted average number of shares, basic (m)', {ICOL[y]: known('avg_sh', y, None) for y in HY}, NUM)
r += 1
TVR = 'Total Voting Rights announcements on RNS (shares in issue less treasury shares)'
for k_, lab_, v_ in (('jun', '30 Jun', 745.409917), ('jul', '31 Jul', 742.113516), ('aug', '31 Aug', 734.074677), ('sep', '30 Sep', 728.179448), ('oct', '31 Oct', 722.716526)):
    erow(f'tvr_{k_}', f'Total voting rights at {lab_} 2026', v_, NUM, TVR if k_ == 'jun' else '', unit='m')
erow('sh_ye', 'Number of shares at 31 Dec 2026E, basic count', f'={GI["sh_dil_ye"]}-{GI["sh_dil"]}', NUM, unit='m', note_='diluted shares at that date less the dilutive effect of share awards')
erow('sh_h2', 'Average number of shares H2 2026E, basic count',
     f'=(({at("tvr_jun")}+{at("sh_ye")}+{GI["sh_ebt"]})/2+{at("tvr_jul")}+{at("tvr_aug")}+{at("tvr_sep")}+{at("tvr_oct")}+{GI["sh_vr"]})/6-{GI["sh_ebt"]}', NUM, 'the mean of the six months, each the mean of its opening and closing counts, less the shares the two trusts hold; the count at 30 Nov 2026 is in the share count section above', unit='m')
erow('sh26', 'Average number of shares 2026E, basic count', f'=AVERAGE({hc("avg_sh", H26)},{at("sh_h2")})', NUM, 'the mean of H1 2026 as reported and H2 2026E', bold=True, unit='m')
erow('bb_12m', 'Share buybacks that the company plans from 31 Jul 2026 to 31 Jul 2027', 330.0, NUM, 'H1 2026 results: "share buybacks of c.GBP330m"', unit='GBP m')
erow('bb_h1_27', 'Share buybacks January-June 2027E', f'=({at("bb_12m")}-{GI["bb_aug_nov"]}-{GI["bb_dec"]})*6/7', NUM, unit='GBP m', note_='six sevenths of what is left of that plan after December 2026, since January to June are six of the seven months left')
erow('sh27', 'Average number of shares 2027E, basic count', f'={at("sh_ye")}-{at("bb_h1_27")}/({GI["price"]}/100)', NUM, 'the number at 31 Dec 2026E less the January-June buybacks at the share price on the valuation date; the count in the middle of the year stands for the average of the year', bold=True, unit='m')
erow('sh_g', 'Average number of shares: change a year, 2015-2025', f'=({ICOL[2025]}{SHR}/{ICOL[2015]}{SHR})^(1/10)-1', PCT2, 'it falls because of the share buybacks', bold=True)
est26('avg_sh', f'={loc(EV["sh26"])}')
dput('avg_sh', 'Base', 2027, f'={loc(EV["sh27"])}')
drivers()
for _s in SCEN:                          # each later year: the year before
    for _y in range(2028, FC_END + 1): dput('net_fin', _s, _y, f'={dref("net_fin", _s, _y - 1)}')
for _y in EXPL[1:]: dput('avg_sh', 'Base', _y, f'={dref("avg_sh", "Base", _y - 1)}*(1+{loc(EV["sh_g"])}' + (')' if _y <= RULE_END else f'*{left(_y)})'))

# ---------------------------------------------------------------- 8. costs, capital expenditure and working capital
esub('8. Operating costs, capital expenditure and working capital', 'Drivers of operating costs, capital expenditure, leases and working capital.')
H1G = '2026E: H1 2026 results. '
drv('heads_g', 'Number of employees: growth of the average over the year', '%', src=f"{H1G}2027E-{RULE_END}E: a fixed part of the scenario's revenue growth. {FADE_YRS}: section 9.")
drv('cph_g', 'Payroll per employee: growth', '%', src=f'{H1G}2027E-{RULE_END}E: growth in UK average weekly earnings and in Rightmove\'s payroll per employee. {FADE_YRS}: section 9.')
drv('cap_rate', 'Capitalised development as % of payroll', '%', common=True, src='2026E: the investment announced on 7 Nov 2025, which covers 2026 to 2028. From 2029E: the 2025A percentage. 2027E and 2028E: one third and two thirds of the way.')
drv('oth_pct', 'Other operating costs (marketing, cloud and technology, offices, professional fees) as % of revenue', '%',
    src='2026E: the percentage at which underlying operating profit and EPS meet guidance. From 2029E: percentages of past years. 2027E and 2028E: one third and two thirds of the way.')
drv('sbp_pct', 'Share-based payments as % of revenue', '%', src='2026E: the H1 2026 percentage. From 2027E: percentages of past years. Deducted from free cash flow as a cost.')
drv('capex_pct', 'PPE capex as % of revenue', '%', common=True, src='2026E: the H1 2026 percentage. From 2027E: mean of 2016-2025 without 2020.')
drv('dep', 'Depreciation, leased offices included (GBP m)', 'GBP m', fmt=NUM, common=True, src='2026E: twice the H1 2026 charge, which includes a new office floor. From 2027E it grows at the inflation target.')
drv('amort_acq', 'Amortisation of acquired intangibles (GBP m)', 'GBP m', fmt=NUM, common=True, src='Straight-line amortisation of the customer relationships and software of two acquisitions. Capitalised development is amortised on the Valuation sheet.')
drv('lease', 'Lease payments (GBP m)', 'GBP m', fmt=NUM, common=True, src='2026E: twice the H1 2026 payments. From 2027E they grow at the inflation target. Leases are kept out of net debt, so lease payments are deducted from free cash flow.')
enote('Rightmove annual reports: revenue (income statement); average employees and payroll (staff costs note); depreciation and lease payments (cash flow statement)')
CY = list(range(2006, 2026))
cy_yr = years_row(CY)
REV = trow('Revenue (GBP m)', {ICOL[y]: known('rev', y, round(hv('revenue', y), 3)) for y in CY}, NUM)
EMP = trow('Average number of employees', {ICOL[y]: known('heads', y, float(HC[y]['avg_employees'])) for y in CY}, NUM0)
PAY = trow('Payroll, without share-based payments (GBP m)', {ICOL[y]: known('payroll', y, round(float(HC[y]['total_payroll_gbp000']) / 1000, 3)) for y in CY}, NUM)
CPH = trow('Payroll per employee (GBP 000 a year)', {ICOL[y]: f'={ICOL[y]}{PAY}/{ICOL[y]}{EMP}*1000' for y in CY}, NUM)
DEPR = trow('Depreciation, leased offices included (GBP m)', {ICOL[y]: known('dep', y, None) for y in CY}, NUM)
LSR = trow('Lease payments (GBP m)', {ICOL[y]: known('lease', y, None) for y in CY}, NUM)
r += 1
sect('Estimate for 2026E: employees and payroll')
erow('heads26', 'Number of employees: growth 2026E', f'={h1g("heads")}', PCT, 'growth from H1 2025 to H1 2026: the average rose by 37 to 935 (H1 2026 results)', bold=True)
erow('pay26_g', 'Payroll: growth 2026E', f'={h1g("payroll")}', PCT, 'growth from H1 2025 to H1 2026: more staff, higher pay and higher national insurance, as the H1 2026 results explain')
erow('cph26', 'Payroll per employee: growth 2026E', f'=(1+{at("pay26_g")})/(1+{at("heads26")})-1', PCT, '(1 + growth of payroll) / (1 + growth of employees) - 1', bold=True)
erow('pay26', 'Payroll 2026E', f'={hc("payroll", 2025)}*(1+{at("pay26_g")})', NUM, unit='GBP m')
r += 1; sect('Estimate for 2026E: capital expenditure, depreciation and lease payments')
erow('cap26_x', 'Capitalised development in 2026 above the 2025 amount, in line with guidance', 6.0, NUM, 'Rightmove investor update, 7 Nov 2025: "In 2026, the incremental P&L investment will be c.GBP12m with a further c.GBP6m capitalised"', unit='GBP m')
erow('cap26', 'Capitalised development as % of payroll, 2026E', f'=({hc("capdev", 2025)}+{at("cap26_x")})/{at("pay26")}', PCT, '(2025 amount + the amount above) / payroll 2026E', bold=True)
erow('ppe26', 'PPE capex as % of revenue, H1 2026', f'={hc("capex_ppe", H26)}/{hc("rev", H26)}', PCT2, '', bold=True)
erow('dep26', 'Depreciation 2026E', f'=2*{hc("dep", H26)}', NUM, 'twice the H1 2026 charge', bold=True, unit='GBP m')
erow('lease26', 'Lease payments 2026E', f'=2*{hc("lease", H26)}', NUM, 'twice the H1 2026 payments', bold=True, unit='GBP m')
r += 1; sect('Estimate for 2026E: operating profit, other operating costs and share-based payments')
erow('sbp26', 'Share-based payments as % of revenue, H1 2026', f'={hc("sbp", H26)}/{hc("rev", H26)}', PCT2, '', bold=True)
erow('g26_uop', 'Guided growth of underlying operating profit in 2026, at least', 0.03, PCT, 'Rightmove trading update, 6 Nov 2026: "at least 3%, within previous guidance of 3% to 5%"')
erow('g26_eps', 'Guided growth of underlying EPS in 2026, at least', 0.07, PCT, 'Rightmove trading update, 6 Nov 2026: "at least 7% (previously at least 5%)"')
erow('uop26_a', 'Underlying operating profit 2026E if it grows in line with guidance', f'={hc("uop", 2025)}*(1+{at("g26_uop")})', NUM, unit='GBP m')
erow('uop26_b', 'Underlying operating profit 2026E if underlying EPS grows in line with guidance',
     f'=({hc("uop", 2025)}+{hc("pbt", 2025)}-{hc("ebit", 2025)})/{hc("avg_sh", 2025)}*(1+{at("g26_eps")})*{dref("avg_sh", "Base", 2026)}-{dref("net_fin", "Base", 2026)}', NUM,
     'underlying EPS of 2025 x (1 + the guided growth) x average number of shares 2026E / (1 - tax rate) - net finance income 2026E (section 7)', unit='GBP m')
erow('uop26', 'Underlying operating profit 2026E: the higher of the two, which meets both expectations', f'=MAX({at("uop26_a")},{at("uop26_b")})', NUM, unit='GBP m')
erow('rev26', 'Revenue 2026E (Valuation)', f'={mv("rev", 2026)}', NUM, unit='GBP m')
erow('am26', 'Amortisation 2026E (Valuation)', f'={mv("amort", 2026)}', NUM, unit='GBP m')
erow('oth26', 'Other operating costs as % of revenue, 2026E',
     f'=({at("rev26")}-{at("pay26")}-{at("dep26")}-{at("am26")}-{at("uop26")})/{at("rev26")}', PCT, '(revenue - payroll - depreciation - amortisation - underlying operating profit) / revenue; includes the extra spending of about GBP12m in 2026 announced on 7 Nov 2025 (cloud, AI)', bold=True)
for k_, e_ in (('heads_g', 'heads26'), ('cph_g', 'cph26'), ('cap_rate', 'cap26'), ('oth_pct', 'oth26'), ('sbp_pct', 'sbp26'), ('capex_pct', 'ppe26'), ('dep', 'dep26'), ('lease', 'lease26')):
    est26(k_, f'={loc(EV[e_])}')
r += 1
sect('Acquired intangibles')
NOTE13 = '2025 annual report, notes 13 and 25: '
erow('cr_lt', 'Rightmove Landlord & Tenant Services: customer relationships, amortised over 10 years from 30 Sep 2019', 4.521, NUM, NOTE13 + 'cost, acquisition date and useful life', unit='GBP m')
erow('cr_hv', 'HomeViews: customer relationships, amortised over 10 years from 1 Feb 2024', 1.845, NUM, NOTE13 + 'cost, acquisition date and useful life', unit='GBP m')
erow('sw_hv', "HomeViews: software, amortised over 4 years from 1 Feb 2024 (the model's assumption; the company reports 3 to 5 years)", 0.757, NUM, NOTE13 + 'cost and acquisition date', unit='GBP m')
for y in FC:    # cost / life x the part of the year in which the asset is still amortised
    dput('amort_acq', 'Base', y, '=' + '+'.join(f'{loc(EV[k_])}/{life}*MAX(0,MIN(1,{start}+{life}-{y}))' for k_, life, start in (('cr_lt', 10, '2019+9/12'), ('cr_hv', 10, '2024+1/12'), ('sw_hv', 4, '2024+1/12'))))
r += 1
sect('Estimates for 2027E and later')
def elast(y0): return f'=LN({ICOL[2025]}{EMP}/{ICOL[y0]}{EMP})/LN({ICOL[2025]}{REV}/{ICOL[y0]}{REV})'
erow('el_07', 'Growth of employees for each 1% of revenue growth, 2007-2025', elast(2007), NUM2, note_='log change of employees / log change of revenue')
erow('el_14', 'The same, 2014-2025', elast(2014), NUM2)
lr_x = f'LN({span(REV, 2011, 2025)}/{span(REV, 2010, 2024)})'
lr_y = f'LN({span(EMP, 2011, 2025)}/{span(EMP, 2010, 2024)})'
ex_cov = f'(({span(cy_yr, 2011, 2025)}<>2020)*({span(cy_yr, 2011, 2025)}<>2021))'
erow('el_reg', 'The same, by a regression on the yearly changes of 2011-2025 without the Covid years (through the origin)', f'=SUMPRODUCT({ex_cov},{lr_x},{lr_y})/SUMPRODUCT({ex_cov},{lr_x}^2)', NUM2)
hdr3()
erow('heads_el', 'Growth of employees for each 1% of revenue growth, from 2027E',
     (f'={loc(EV["el_14"])}', f'={loc(EV["el_07"])}', f'={loc(EV["el_reg"])}'), NUM2, 'Bear: 2014-2025; Base: 2007-2025; Bull: the regression', bold=True)
erow('cph_rmv', 'Rightmove payroll per employee: growth a year, 2008-2025', f'=({ICOL[2025]}{CPH}/{ICOL[2008]}{CPH})^(1/17)-1')
erow('cph_g', 'Payroll per employee: growth a year from 2027E',
     (f'={loc(EV["awe_15"])}', f'={loc(EV["awe_00"])}', f'={loc(EV["cph_rmv"])}'), PCT, 'Bear: growth of UK average weekly earnings 2015-2025; Base: the same 2000-2025; Bull: growth of Rightmove payroll per employee 2008-2025', bold=True)
r += 1
def dcells(key, y0, y1, covid=False):
    """The actual years y0 to y1 of a forecast driver, without 2020 unless covid: the cells of the Valuation sheet that its actual years link to."""
    return ','.join(mv(key, y) for y in range(y0, y1 + 1) if covid or y != 2020)
erow('oth_recent', 'Other operating costs as % of revenue, mean of 2023-2025', f'=AVERAGE({dcells("oth_pct", 2023, 2025)})')
erow('oth_med', 'Other operating costs as % of revenue, median of 2015-2025 without 2020', f'=MEDIAN({dcells("oth_pct", 2015, 2025)})')
hdr3()
erow('oth_pct', 'Other operating costs as % of revenue, from 2029E',
     (f'={loc(EV["oth26"])}', f'={loc(EV["oth_recent"])}', f'={loc(EV["oth_med"])}'), PCT, 'Bear: the 2026E percentage; Base: the mean of 2023-2025; Bull: the median of 2015-2025 without 2020. 2027E and 2028E are one third and two thirds of the way from the 2026E percentage', bold=True)
r += 1
erow('sbp_recent', 'Share-based payments as % of revenue, mean of 2023-2025', f'=AVERAGE({dcells("sbp_pct", 2023, 2025)})')
erow('sbp_avg', 'Share-based payments as % of revenue, mean of 2015-2025 without 2020', f'=AVERAGE({dcells("sbp_pct", 2015, 2025)})')
erow('sbp_max', 'Share-based payments as % of revenue, highest year of 2015-2025', f'=MAX({dcells("sbp_pct", 2015, 2025, covid=True)})')
hdr3()
erow('sbp_pct', 'Share-based payments as % of revenue, from 2027E',
     (f'={loc(EV["sbp_max"])}', f'={loc(EV["sbp_recent"])}', f'={loc(EV["sbp_avg"])}'), PCT2, 'Bear: the highest year of 2015-2025; Base: the mean of 2023-2025; Bull: the mean of 2015-2025 without 2020', bold=True)
r += 1
erow('ppe_pct', 'PPE capex as % of revenue from 2027E, mean of 2016-2025 without 2020 (all scenarios)', f'=AVERAGE({dcells("capex_pct", 2016, 2025)})', PCT2, 'offices are fitted out in a few of the years only, so the mean of a long period is used', bold=True)
erow('cap_rate', 'Capitalised development as % of payroll from 2029E: the 2025A percentage (all scenarios)', f'={mv("cap_rate", 2025)}', PCT, 'years before 2024 are left out, because since then more of the development is capitalised', bold=True)
erow('nwc_pct', 'Cash tied up in working capital as % of the increase in revenue, 2015-2025 (all scenarios)', f'={mv("k_wc")}', PCT2, 'from the cash flow statements: the cash flow ratios at the end of the Valuation sheet', bold=True)
GI['nwc_pct'] = loc(EV['nwc_pct'])     # the working capital ratio each scenario uses
erow('cost_infl', 'Lease payments and depreciation: growth a year from 2027E (all scenarios)', f'={loc(EV["target"])}', PCT, 'the inflation target', bold=True)
drivers()

# ---------------------------------------------------------------- 9. the years after the rules
esub(f'9. Convergence to the steady state, {RULE_END + 1}E-{FC_END}E', f"Every driver moves in a straight line to the steady state that the terminal value assumes, as in the transition stage of a three-stage DCF (Damodaran, Investment Valuation).")
for t_ in (f'Growth of Agency advertisers, New Homes developments and employees falls in a straight line from its {RULE_END}E rate to zero in {FC_END}E.',
           f"Growth of payroll per employee moves in a straight line from its {RULE_END}E rate to the terminal growth rate in {FC_END}E.",
           f'Growth of ARPA and of the Strategic Growth Areas above the terminal growth rate is also multiplied by ({FC_END} - t) / {FC_END - RULE_END}, so that none is left in {FC_END}E.',
           'Other revenue keeps growing at the terminal growth rate, costs keep their percentages, and lease payments and depreciation grow at the inflation target.'):
    put(ins, f'A{r}', t_); r += 1
r += 1
put(ins, f'A{r}', "Figures set by judgement: the part of REA Group's percentage that New Growth initiatives reach (section 6), the years left out of the regression in section 5, which revenue lines count for the DST, the peers and years used on Comps and Peer_History, and the yellow cells on the Litigation and Takeover sheets.", color=GREY, italic=True)

# ---------------------------------------------------------------- the forecast drivers from 2027E, and their actual years, from the evidence
def from_evidence(key, ev_key, years=EXPL):
    for s in SCEN:
        for y in years: dput(key, s, y, f'={one(EV[ev_key], s)}')
def fade(key, target=None):
    """The FADE years of a driver (section 9): a straight line from its RULE_END value to zero, or to target, a figure of the evidence for each scenario."""
    for s in SCEN:
        v = dref(key, s, RULE_END)
        for y in FADE: dput(key, s, y, f'={v}*{left(y)}' if target is None else f'={one(target, s)}+({v}-{one(target, s)})*{left(y)}')
from_evidence('ea_adv_g', 'adv_g', RULE); from_evidence('data_g', 'data_g')
from_evidence('cph_g', 'cph_g', RULE); from_evidence('sbp_pct', 'sbp_pct'); from_evidence('capex_pct', 'ppe_pct'); from_evidence('cap_rate', 'cap_rate', range(2029, FC_END + 1))
from_evidence('nh_dev_g', 'dev_g', range(2028, RULE_END + 1)); from_evidence('oth_pct', 'oth_pct', range(2029, FC_END + 1))
fade('ea_adv_g'); fade('nh_dev_g'); fade('cph_g', EV['g_T'])
for s in SCEN:
    dput('nh_dev_g', s, 2027, f'=({dref("nh_dev_g", s, 2026)}+{one(EV["dev_g"], s)})/2')
    for key in ('oth_pct', 'cap_rate'):
        e26, e29 = dref(key, s, 2026), one(EV[key], s)
        dput(key, s, 2027, f'={e26}+({e29}-{e26})/3')
        dput(key, s, 2028, f'={e26}+2*({e29}-{e26})/3')
    for key in ('lease', 'dep'):
        for y in EXPL: dput(key, s, y, f'={dref(key, s, y - 1)}*(1+{loc(EV["cost_infl"])})')
def linked(row):
    """The actual years of a table row, each as a link to its cell."""
    return lambda y: f'={ICOL[y]}{row}' if ins[f'{ICOL[y]}{row}'].value is not None else None
def growth_of(row):
    """The actual years of the growth of a table row."""
    return lambda y: f'={ICOL[y]}{row}/{ICOL[y - 1]}{row}-1' if y > IY[0] and None not in (ins[f'{ICOL[y]}{row}'].value, ins[f'{ICOL[y - 1]}{row}'].value) else None
actuals('m_br', linked(BR_G)); actuals('m_dev', linked(DEV_G))
actuals('heads_g', growth_of(EMP)); actuals('cph_g', growth_of(CPH))
# every other driver: the line of the same name on the Valuation sheet (2026E onward of that line links back to the driver)
actuals('dep', linked(DEPR)); actuals('lease', linked(LSR)); actuals('avg_sh', linked(SHR))
for _key in INPUT_DRIVERS:
    if _key in ACT and _key not in ('dep', 'lease', 'avg_sh'): actuals(_key, lambda y: f'={mv(_key, y)}' if has(_key, y) else None)

# headcount growth from 2027E = the ratio of section 8 x the scenario's revenue growth (no circularity: revenue does not depend on costs)
for s in SCEN:
    for y in RULE: dput('heads_g', s, y, f'={loc(EV["heads_el"][s])}*{mv("rev_g", y, s=s)}')
fade('heads_g')
assert not PENDING and not DLIST, (PENDING[:3], len(DLIST))
for key in INPUT_DRIVERS:
    for s in SCEN:
        for y in FC: assert ins[dref(key, s, y)].value is not None, (key, s, y)
# H2 2026E free cash flow for the net cash at 31 Dec 2026E, in Base (Bear and Bull add their difference from Base, the legal costs)
put(ins, GI['fcf_h2'].replace('$', ''), f'={mv("fcfe", 2026)}+{mv("sbp", 2026)}-{GI["fcf_h1"]}', fmt=NUM)
put(ins, GI['fcf_h2'].replace('$', '').replace('C', 'D'), 'GBP m', color=GREY)

# ================================================================== PRICE DATA: weekly and monthly prices, and the peer betas calculated from them
bd = wb.create_sheet('Price_Data')
title(bd, 'Share prices, indices and interest rates',
      "Prices behind the betas and the interest rate sensitivities, from Rightmove's listing (10 Mar 2006) to 4 Dec 2026. Shares and indices: Yahoo Finance, last close of each week or month (Rightmove on 4 Dec 2026: 547.2p from the closing auction, Stooq). Gilt yields and Bank Rate: Bank of England (IUDMNPY, IUDBEDR).")
widths(bd, [26, 10, 24, 11, 10, 9, 10, 10, 10, 10, 11, 9, 3, 12, 10, 11, 9, 10, 10, 3, 10])
PEER0 = top('Price_Data') + 2             # section 1, the peer betas, is written with the peers further down
BAND2 = PEER0 + 18                       # section 2 starts here; its data start at B0
B0 = BAND2 + 2
subband(bd, BAND2, '2. Weekly prices of Rightmove and the indices it is compared with (columns A to L), monthly prices (N to S), and weekly prices of the peers and their home indices (from column U)', 80)
hdrs = ['Week ending', 'Rightmove share price (pence)', 'FTSE All-Share index', 'FTSE 250 index', 'Auto Trader share price (pence)', 'Yield of 10-year gilts (%)', 'Rightmove return', 'FTSE All-Share return', 'FTSE 250 return', 'Auto Trader return', 'Change in the gilt yield (pp)', 'Bank Rate (%)']
for j, h in enumerate(hdrs): put(bd, f'{L(j + 1)}{B0 - 1}', h, bold=True, wrap=True)
wk = list(csv.DictReader(open(DATA_OUT + '/weekly_long.csv')))
for i, row in enumerate(wk):
    rr = B0 + i
    put(bd, f'A{rr}', dt.date.fromisoformat(row['date'][:10]), fmt=DATE, color=BLACK)
    for j, k in enumerate(['RMV', 'FTAS', 'FTMC', 'AUTO', 'GILT10']):
        v = fnum(row[k])
        if v is not None: put(bd, f'{L(2 + j)}{rr}', round(v, 4), fmt=NUM2)
    if fnum(row['BANKRATE']) is not None: put(bd, f'L{rr}', fnum(row['BANKRATE']), fmt=NUM2)
    if i > 0:
        prev = wk[i - 1]
        for j, (src, k) in enumerate([('B', 'RMV'), ('C', 'FTAS'), ('D', 'FTMC'), ('E', 'AUTO')]):
            if fnum(row[k]) is not None and fnum(prev[k]) is not None:
                put(bd, f'{L(7 + j)}{rr}', f'={src}{rr}/{src}{rr - 1}-1', fmt=PCT2)
        if fnum(row['GILT10']) is not None and fnum(prev['GILT10']) is not None:
            put(bd, f'K{rr}', f'=F{rr}-F{rr - 1}', fmt=NUM3)
B1, BN = B0 + 1, B0 + len(wk) - 1
B5Y = BN - 259   # last 260 weekly returns (5 years)
B10Y = BN - 519  # last 520 weekly returns (10 years)
B2Y = BN - 103   # last 104 weekly returns
WKDATE = {i: dt.date.fromisoformat(r_['date'][:10]) for i, r_ in enumerate(wk)}
# monthly block (columns N-S)
mo = list(csv.DictReader(open(DATA_OUT + '/monthly_long.csv')))
for j, h in enumerate(['Month end', 'Rightmove share price (pence)', 'FTSE All-Share index', 'Yield of 10-year gilts (%)', 'Rightmove return', 'FTSE All-Share return']): put(bd, f'{L(14 + j)}{B0 - 1}', h, bold=True, wrap=True)
for i, row in enumerate(mo):
    rr = B0 + i
    put(bd, f'N{rr}', dt.date.fromisoformat(row['month_end']), fmt=DATE, color=BLACK); put(bd, f'O{rr}', round(float(row['RMV']), 4), fmt=NUM2)
    put(bd, f'P{rr}', round(float(row['FTAS']), 4), fmt=NUM2)
    if row['GILT10']: put(bd, f'Q{rr}', float(row['GILT10']), fmt=NUM2)
    if i > 0: put(bd, f'R{rr}', f'=O{rr}/O{rr - 1}-1', fmt=PCT2); put(bd, f'S{rr}', f'=P{rr}/P{rr - 1}-1', fmt=PCT2)
M1, MN = B0 + 1, B0 + len(mo) - 1
M5Y = MN - 59

# ================================================================== COST OF CAPITAL: section 10 of the Assumptions sheet
r += 1
esub('10. Cost of capital', "CAPM cost of equity (10-year gilt yield less the UK default spread, Damodaran's UK equity risk premium, Vasicek-adjusted beta) and the cost of the revolving credit facility, weighted at the borrowing that the interest guidance implies.")
r -= 1
def wrow(key, label, val, fmt=PCT2, src='', fill=None, bold=False, unit='%'):
    assert key not in EV, key
    erow(key, label, val, fmt, src, bold, fill, unit); W[key] = loc(EV[key])
def wsub(t, note=''):
    global r
    r += 1; sect(t)
    if note: enote(note)
wsub('Risk-free rate', 'Gilt yields (UK government bonds), less the default spread of the UK.')
wrow('g10', INP['g10']['label'], inpv('g10'), src=INP['g10']['src']); placed('g10', ins, W['g10'])
wrow('g20', 'Yield of 20-year gilts, 27 Nov 2026 (par yield)', 0.05417, src='Bank of England IUDLNPY')
wrow('s10', 'Yield of 10-year gilts, 30 Nov 2026 (zero-coupon yield)', 0.05169, src='BoE yield curve archive, month-end GLC nominal spot curve')
wrow('s20', 'Yield of 20-year gilts, 30 Nov 2026 (zero-coupon yield)', 0.05666, src='BoE yield curve archive')
wrow('dspread', "Default spread of UK government debt, from its credit rating (Moody's Aa3)", 0.0051, src='Damodaran ctryprem.xlsx (Jan 2026 update), adjusted default spread')
wrow('rf', 'Risk-free rate used: the 10-year gilt yield less that default spread', f'={W["g10"]}-{W["dspread"]}', bold=True,
     src="the country premium below is built from the same default spread, so the spread comes out of the gilt yield, as in Damodaran's method; left in, the UK's default risk would count twice")
wsub('Equity risk premium', 'Damodaran, January 2026 update.')
wrow('erp_m', 'Premium for a mature stock market, calculated from share prices at the start of 2026 (implied equity risk premium)', 0.0423, src='Damodaran ctryprem.xlsx (Jan 2026 update)')
wrow('crp', "Country premium for the UK: its default spread x the volatility of shares relative to government bonds", 0.00776, src='Damodaran ctryprem.xlsx; the measure based on CDS prices gives 0.35%')
wrow('erp', 'Equity risk premium used: the two added up', f'={W["erp_m"]}+{W["crp"]}', bold=True, src="Damodaran's UK total premium, Jan 2026; the alternative based on CDS prices is 4.58%")
wsub('Beta: regressions', "Regression betas of Rightmove's weekly and monthly returns on UK indices, from the prices on Price_Data, and the adjustments considered.")
def _rng(c, a_, b_): return f'Price_Data!{c}{a_}:{c}{b_}'
wrow('b_ftas5', 'Rightmove against the FTSE All-Share (the broad UK market index), weekly returns over 5 years (Dec 2021 - Dec 2026)', f'=SLOPE({_rng("G", B5Y, BN)},{_rng("H", B5Y, BN)})', fmt=NUM2, unit='x', src="the starting point of the beta used below. Five years follow Koller, Goedhart and Wessels (Bloomberg's default is two years of weekly returns)")
wrow('r2_ftas5', '  R-squared', f'=RSQ({_rng("G", B5Y, BN)},{_rng("H", B5Y, BN)})', fmt=NUM2, unit='x')
wrow('se_ftas5', '  standard error', f'=STEYX({_rng("G", B5Y, BN)},{_rng("H", B5Y, BN)})/(STDEV({_rng("H", B5Y, BN)})*SQRT(COUNT({_rng("H", B5Y, BN)})-1))', fmt=NUM2, unit='x')
wrow('b_ftmc5', 'Rightmove against the FTSE 250 (UK mid-caps), weekly returns over 5 years', f'=SLOPE({_rng("G", B5Y, BN)},{_rng("I", B5Y, BN)})', fmt=NUM2, unit='x')
wrow('b_ftas2', 'Rightmove against the FTSE All-Share, weekly returns over 2 years', f'=SLOPE({_rng("G", B2Y, BN)},{_rng("H", B2Y, BN)})', fmt=NUM2, unit='x')
wrow('b_ftas10', 'Rightmove against the FTSE All-Share, weekly returns over 10 years', f'=SLOPE({_rng("G", B10Y, BN)},{_rng("H", B10Y, BN)})', fmt=NUM2, unit='x')
wrow('b_ftas_all', 'Rightmove against the FTSE All-Share, weekly returns since it was listed (Mar 2006 - Dec 2026)', f'=SLOPE({_rng("G", B1, BN)},{_rng("H", B1, BN)})', fmt=NUM2, unit='x')
wrow('se_ftas_all', '  standard error', f'=STEYX({_rng("G", B1, BN)},{_rng("H", B1, BN)})/(STDEV({_rng("H", B1, BN)})*SQRT(COUNT({_rng("H", B1, BN)})-1))', fmt=NUM2, unit='x')
wrow('b_m_all', 'Rightmove against the FTSE All-Share, monthly returns since it was listed', f'=SLOPE(Price_Data!R{M1}:R{MN},Price_Data!S{M1}:S{MN})', fmt=NUM2, unit='x', src='less affected by thin trading')
wrow('b_m5', 'Rightmove against the FTSE All-Share, monthly returns over 5 years', f'=SLOPE(Price_Data!R{M5Y}:R{MN},Price_Data!S{M5Y}:S{MN})', fmt=NUM2, unit='x')
wrow('b_auto5', 'Auto Trader against the FTSE All-Share, weekly returns over 5 years', f'=SLOPE({_rng("J", B5Y, BN)},{_rng("H", B5Y, BN)})', fmt=NUM2, unit='x')
wsub('Beta: rolling five-year regressions')
put(ins, f'A{r}', 'Rightmove against the FTSE All-Share, weekly returns over the 5 years to each year-end:'); r += 1
RB0 = r
for yy in range(2011, 2027):
    endi = max(i for i, d_ in WKDATE.items() if d_ <= dt.date(yy, 12, 31))
    e_, s_ = B0 + endi, B0 + endi - 259
    put(ins, f'A{r}', f'  5 years to {WKDATE[endi].day} {WKDATE[endi]:%B %Y}'); put(ins, f'C{r}', f'=SLOPE({_rng("G", s_, e_)},{_rng("H", s_, e_)})', fmt=NUM2); r += 1
RB1 = r - 1
wrow('b_roll_med', 'Median of these betas, 2011-2026', f'=MEDIAN(C{RB0}:C{RB1})', fmt=NUM2, unit='x')
wrow('b_roll_lo', '  lowest', f'=MIN(C{RB0}:C{RB1})', fmt=NUM2, unit='x')
wrow('b_roll_hi', '  highest', f'=MAX(C{RB0}:C{RB1})', fmt=NUM2, unit='x')
wsub('Beta: other estimates')
wrow('b_blume', "Rightmove's 5-year beta moved one third of the way to 1 (Blume adjustment: 0.67 x beta + 0.33)", f'=0.67*{W["b_ftas5"]}+0.33', fmt=NUM2, unit='x', src='Blume (Journal of Finance, 1971 and 1975) found that betas move towards 1 in later periods')
put(ins, f'A{r}', 'Betas of the closest peers: weekly returns over 5 years, each against its home index (Price_Data)', bold=True); r += 1
PB_T = {}                                # closest peer -> its row; the betas are put in once the Price_Data sheet has them
for p_ in PEERS:
    if p_['close'] == 1: put(ins, f'A{r}', f'  {p_["name"]}'); PB_T[p_['tk']] = r; r += 1
PBR = f'$C${min(PB_T.values())}:$C${max(PB_T.values())}'
wrow('b_yahoo_med', 'Median beta of the closest peers (weekly returns over 5 years, each against its home index)', '=0', fmt=NUM2, unit='x', src='calculated on the Price_Data sheet')
wrow('b_damo', 'Beta of European internet software companies published by Damodaran ("Software (Internet)", levered), Jan 2026', 0.838, fmt=NUM2, unit='x', src="Damodaran betaEurope.xls; Rightmove's debt is 4.0% of debt + equity (below), so its levered beta is about 3% above its unlevered one")
wsub('Beta used: Vasicek adjustment')
wrow('pb_mean', 'Mean beta of the closest peers (used in the Vasicek adjustment below)', '=0', fmt=NUM2, unit='x', src='5-year weekly betas against each home index, computed on the Price_Data sheet')
wrow('pb_var', 'Cross-sectional variance of the betas of the closest peers (used in the Vasicek adjustment below)', '=0', fmt=NUM3, unit='x', src='sample variance of the 5-year weekly betas of the closest listed peers')
wrow('v_w', "Weight of Rightmove's own beta in the Vasicek adjustment", f'={W["pb_var"]}/({W["pb_var"]}+{W["se_ftas5"]}^2)', fmt=PCT, unit='%',
     src="variance of the peers' betas / (that variance + squared standard error of Rightmove's beta); Vasicek (Journal of Finance, 1973): the less certain Rightmove's own beta is, the more the mean of its peers counts")
wrow('beta', "Beta used: Rightmove's own 5-year beta, moved towards the mean of its closest peers (Vasicek adjustment)", f'={W["v_w"]}*{W["b_ftas5"]}+(1-{W["v_w"]})*{W["pb_mean"]}', fmt=NUM2, unit='x', bold=True,
     src="weight x Rightmove's beta + (1 - weight) x mean of the peers. It replaces the fixed weights of 0.67 and 0.33 of the Blume adjustment, which is shown above for comparison")
wsub('Cost of equity', 'Capital asset pricing model (CAPM).')
wrow('ke', 'Cost of equity = risk-free rate + beta x equity risk premium', f'={W["rf"]}+{W["beta"]}*{W["erp"]}', bold=True)
wsub('Cost of debt', 'The cost of the revolving credit facility, before and after tax relief on interest.')
wrow('sonia', INP['sonia']['label'], inpv('sonia'), src=INP['sonia']['src']); placed('sonia', ins, W['sonia'])
wrow('margin', 'Margin over SONIA on the GBP200m revolving credit facility', 0.01, src='H1 2026 presentation p35: "SONIA + 1% margin when fully drawn"')
wrow('kd', 'Cost of debt before tax = SONIA + that margin', f'={W["sonia"]}+{W["margin"]}')
wrow('kd_at', 'Cost of debt after tax = cost of debt before tax x (1 - tax rate)', f'={W["kd"]}*(1-{GI["tax"]})')
wsub('Capital structure and WACC', 'Target borrowing and the resulting WACC.')
wrow('d_amt', 'Planned borrowing = middle of the net interest that Rightmove expects to pay in 2027 (GBP8m) / cost of debt before tax', f'=AVERAGE({GI["int27_lo"]},{GI["int27_hi"]})/{W["kd"]}', fmt=NUM, unit='GBP m', src='guidance: GBP6-10m of net interest in 2027 (H1 2026 presentation p35)')
wrow('dv', 'Debt as % of debt + equity', f'={W["d_amt"]}/({W["d_amt"]}+{GI["price"]}/100*{GI["sh_dil_ye"]})', fmt=PCT, src='planned borrowing / (planned borrowing + share price on the valuation date x diluted shares at 31 Dec 2026E)')
wrow('wacc', 'WACC = (1 - debt %) x cost of equity + debt % x cost of debt after tax', f'=(1-{W["dv"]})*{W["ke"]}+{W["dv"]}*{W["kd_at"]}', bold=True)
wsub('Cross-checks', 'The WACC and the cost of equity that other sources and other choices give.')
wrow('x_zoopla', 'Zoopla: the rate before tax at which its owner discounts its cash flows in the 2025 accounts (goodwill impairment test)', 0.131, src='accounts of Zephyr Midco 2 Ltd, the holding company of Houseful (the group that owns Zoopla), 2025, note 11 (Companies House)')
wrow('x_zoopla_pt', '  roughly the same after tax = that rate x (1 - tax rate)', f'={W["x_zoopla"]}*(1-{GI["tax"]})', src='an approximation: the exact post-tax rate depends on the timing of the cash flows and of the tax payments')
wrow('x_damo', 'WACC of European internet software companies published by Damodaran ("Software (Internet)"), Jan 2026', 0.0705, src='calculated in US dollars with the yield of US government bonds as the risk-free rate; the gilt yield used here is about 0.7pp higher')
wrow('x_ke_alt', 'Cost of equity with the median beta of the closest peers', f'={W["rf"]}+{W["b_yahoo_med"]}*{W["erp"]}')
wrow('x_ke_mature', 'Cost of equity with the unadjusted gilt yield and the premium of a mature market, without a country premium', f'={W["g10"]}+{W["beta"]}*{W["erp_m"]}', src="the other consistent treatment of the UK's default risk: left in the gilt yield, and out of the premium")
wrow('x_ke_double', 'Cost of equity with the unadjusted gilt yield and the country premium together', f'={W["g10"]}+{W["beta"]}*{W["erp"]}', src="counts the UK's default risk twice; shown for comparison")
wrow('x_wacc_blume', 'WACC with the Blume-adjusted beta', f'=(1-{W["dv"]})*({W["rf"]}+{W["b_blume"]}*{W["erp"]})+{W["dv"]}*{W["kd_at"]}')
wrow('x_wacc_20y', 'WACC with the yield of 20-year gilts, less the default spread, as the risk-free rate', f'=(1-{W["dv"]})*({W["g20"]}-{W["dspread"]}+{W["beta"]}*{W["erp"]})+{W["dv"]}*{W["kd_at"]}')

INS_R = r                                 # Assumptions resumes here with section 11, after Peer_History section 4

# ================================================================== COMPS (financials from company reports; prices and forecasts from market data)
# Free-cash-flow basis. Free cash flow to equity = operating cash flow - capex - lease principal - net interest when it sits outside
# operating cash flow. Unlevered free cash flow = equity free cash flow + net interest after tax. Leases are treated as an operating
# cost (lease cash is deducted), so enterprise value leaves lease liabilities out; this puts IFRS and US GAAP companies on the same footing.

# one row a company: its multiples on the left, the figures from its own reports that they use on the right
cp = wb.create_sheet('Comps')
CPC = {}
ccols = [('name', 'Company', 26), ('tk', 'Ticker', 10), ('grp', 'Group', 40), ('close', 'Closest peer (1 = yes)', 8), ('reg', 'Used in the regressions of section 3 (1 = yes)', 9),
         ('qccy', 'Currency of the share price', 12), ('rccy', 'Currency of the reports', 8), ('px', 'Share price', 9), ('unit', 'Unit of the share price (0.01 = pence)', 7), ('sh', 'Number of shares (m), from the reports', 9),
         ('fx', 'Exchange rate: units of the currency of the reports for one unit of that of the share price', 8), ('debt', 'Borrowings, without leases', 9), ('cash', 'Cash', 9), ('adj', 'Non-controlling interests less non-operating investments', 10), ('mcap', 'Market capitalisation', 10), ('ev', 'Enterprise value', 10),
         ('mcapg', 'Market capitalisation (GBP m)', 9), ('rev', 'Revenue, LTM', 10), ('ni', 'Net profit, LTM', 9), ('epsl', 'Diluted EPS, LTM', 9),
         ('fcf', 'Free cash flow to equity, LTM', 10), ('fcfs', 'FCF to equity after share-based payments, LTM', 10), ('ufcf', 'Unlevered FCF, LTM', 10), ('ufcfs', 'Unlevered FCF after share-based payments, LTM', 10),
         ('fy1', 'Current financial year ends', 10), ('rev1', 'Revenue forecast, current year', 10), ('rev2', 'Revenue forecast, next year', 10), ('eps1', 'EPS forecast, current year', 9),
         ('eps2', 'EPS forecast, next year', 9), ('m27', 'Months of the current financial year that fall in 2027', 7), ('rev27', 'Forecast revenue, calendar year 2027', 10), ('eps27', 'Forecast EPS, calendar year 2027', 9),
         ('pfcfs', 'Price / FCF after share-based payments', 8), ('pfcf', 'Price / FCF before share-based payments', 8), ('evfs', 'EV / unlevered FCF after share-based payments', 8), ('evf', 'EV / unlevered FCF before share-based payments', 8),
         ('fcfys', 'FCF yield after share-based payments', 8), ('pe', 'P/E on forecast EPS 2027', 8), ('pel', 'P/E on reported EPS, LTM', 8), ('evr', 'EV / forecast revenue 2027', 8),
         ('revg', 'Forecast revenue growth, next year', 8), ('epsg', 'Forecast EPS growth, next year', 8), ('fcfm', 'Unlevered FCF after share-based payments as % of revenue (FCF margin)', 8), ('sbcm', 'Share-based payments as % of revenue', 8),
         ('conv', 'FCF after share-based payments as % of net profit', 8), ('ndf', 'Net debt / unlevered FCF', 8), ('rpe', 'Revenue per employee (GBP 000)', 9), ('emp', 'Employees', 8), ('beta', 'Beta: weekly returns over 5 years against the home index (Price_Data)', 9),
         ('nan', 'Number of analysts behind the EPS forecast', 7), ('note', 'Note', 70), ('f1', 'Counted in regression 1 (1 = yes)', 6), ('f2', 'Counted in regression 2 (1 = yes)', 6), ('f3', 'Counted in regression 3 (1 = yes)', 6)]
title(cp, 'Comparable companies',
      f"Trading multiples of 14 listed peers and what Rightmove would be worth at them. From column {L(len(ccols) + 2)} on: the figures behind them, from each company's own reports (section 5), in millions of the currency of the reports. LTM = latest full year + current year to date - the same part of the year before. Prices, exchange rates and forecasts: market data of 4 Dec 2026; Rightmove's forecasts: the analysts' consensus collected by Modular Finance.")
CPHEAD = top('Comps') + 10               # the column headers of section 1, under its exchange rates
for j, (k, h, w) in enumerate(ccols):
    CPC[k] = L(j + 1)
    put(cp, f'{L(j + 1)}{CPHEAD}', h, bold=True, wrap=True)
    cp.column_dimensions[L(j + 1)].width = w
C_ = CPC
ITEMS = [('rev', 'Revenue'), ('op', 'Operating profit (EBIT)'), ('ni', 'Net profit to shareholders'), ('eps', 'Diluted EPS'), ('da', 'Depreciation and amortisation'),
         ('ocf', 'Operating cash flow'), ('capex', 'Capital expenditure (PPE + intangibles)'), ('lprin', 'Lease principal paid'),
         ('nint', 'Net interest paid (paid - received)'), ('sbc', 'Share-based payments'),
         ('p0', 'Profit the cash flow statement starts from'), ('da_cf', 'Depreciation and amortisation as the cash flow statement adds it back'),
         ('sbc_cf', 'Share-based payments as the cash flow statement adds them back (zero where it has no such line)'),
         ('adj', 'Other items between that profit and operating cash flow (working capital, tax and interest charged less paid, other non-cash items)')]
PFC = {}
hdr = [('fy_lab', 'Latest full year', 40), ('ytd_lab', 'Part of the current year already reported (year to date)', 46), ('ltm_end', 'LTM ends', 20)]
for k, lab in ITEMS:
    for suf, sl in [('fy', 'full year'), ('ytd', 'year to date'), ('py', 'same period of the year before'), ('ltm', 'LTM')]:
        hdr.append((f'{k}_{suf}', f'{lab}: {sl}', 9))
hdr += [('iocf', 'Interest counted in operating cash flow (1 = yes)', 8), ('tax', 'Tax rate on net interest, for unlevered free cash flow', 7),
        ('fcf_cfo', 'Free cash flow to equity calculated from operating cash flow, LTM', 10), ('fcf_ni', 'Free cash flow to equity calculated from profit, LTM', 10),
        ('fcf_dif', 'Difference between the two calculations, as % of the first', 9),
        ('fcf', 'Free cash flow to equity, LTM: the mean of the two calculations', 10), ('fcfs', 'Free cash flow to equity after share-based payments, LTM', 10),
        ('ufcf', 'Unlevered free cash flow, LTM', 10), ('ufcfs', 'Unlevered free cash flow after share-based payments, LTM', 10),
        ('cash', 'Cash and short-term investments', 9), ('debt', 'Borrowings, without leases', 9), ('lease', 'Lease liabilities (for information; not in the enterprise value)', 9),
        ('nonop', 'Non-operating investments, deducted from EV', 10), ('nci', 'Non-controlling interests (book value)', 9),
        ('shares', 'Number of shares (m)', 10), ('emp', 'Employees', 8)]
CNOTES = [('src', 'Documents'), ('cf_note', 'Cash flow'), ('rec_note', 'Profit to cash flow'), ('bs_note', 'Balance sheet'), ('sh_note', 'Share count'), ('emp_note', 'Employees'), ('flags', 'Limitations')]
CNOTE = {}                               # (company, kind) -> a note on its figures, listed in section 5
for j, (k, h, w) in enumerate(hdr):
    c = PFC[k] = L(len(ccols) + 2 + j)
    put(cp, f'{c}{CPHEAD}', h, bold=True, wrap=True)
    cp.column_dimensions[c].width = w
subband(cp, CPHEAD - 10, '1. Multiples', len(ccols)); NCP = len(ccols) + 1 + len(hdr)
for c in range(len(ccols) + 2, NCP + 1): cp.cell(row=CPHEAD - 10, column=c).fill = F_SUB
put(cp, f'{L(len(ccols) + 2)}{CPHEAD - 10}', 'Figures from company reports (millions of the currency of the reports)', bold=True)
r = FXR0 = CPHEAD - 9                     # the exchange rates, which the multiples below use
BOEFX = {x['currency']: (float(x['per_GBP']), x['series'], x['date']) for x in csv.DictReader(open(DATA_OUT + '/fx_boe_latest.csv'))}
put(cp, f'A{r}', f'Exchange rates: units of each currency per 1 GBP (Bank of England daily spot rates, {BOEFX["USD"][2]}, the latest published before the 4 Dec price date)', bold=True); r += 1
FXROW = {}
for ccy in ['GBP', 'AUD', 'EUR', 'SEK', 'CHF', 'USD', 'NOK']:
    v, ser = (1.0, '') if ccy == 'GBP' else BOEFX[ccy][:2]
    put(cp, f'A{r}', ccy); put(cp, f'B{r}', v, fmt='0.0000'); put(cp, f'C{r}', ser, color=GREY); FXROW[ccy] = r; r += 1
assert r == CPHEAD - 1
FXA, FXB = f'$A${FXR0 + 1}:$A${r - 1}', f'$B${FXR0 + 1}:$B${r - 1}'
def fxof(cell): return f'INDEX({FXB},MATCH({cell},{FXA},0))'
D26 = dt.date(2026, 12, 31)
# Market data on 4 Dec 2026 (Yahoo Finance quote summary). The analysts' forecasts (Yahoo Finance; Rightmove's: the consensus
# collected by Modular Finance) and Yahoo's betas may not be passed on, so they are read from the data folder: for each company the
# revenue and EPS forecasts for the next two financial years, the beta and the number of analysts.
LIC = json.load(open(f'{DATA_OUT}/forecasts_and_past_prices_2026-12-04.json'))
FC = LIC['forecasts']
_rmv = FC['RMV.L']
MKT = {
    'RMV.L': ('GBP', inpv('price'), 0.01, D26, *_rmv, "the company valued in this workbook; forecasts are the analysts' consensus on Rightmove's investor site, collected by Modular Finance "
              f"(underlying EPS {_rmv[2] * 100:.2f}p / {_rmv[3] * 100:.2f}p, {_rmv[5]} brokers)"),
    'REA.AX': ('AUD', 160.95, 1, dt.date(2027, 6, 30), *FC['REA.AX'], "Australia's largest property website; News Corp owns 61% of it; tried to buy Rightmove in 2024"),
    'G24.DE': ('EUR', 88.0, 1, D26, *FC['G24.DE'], "Germany's largest property website (ImmoScout24); bought Fotocasa and Habitaclia in Spain in 2026"),
    'HEM.ST': ('SEK', 50.0, 1, D26, *FC['HEM.ST'], "Sweden's largest property website; home sellers pay for each listing; revenue fell 22% in the first nine months of 2026 as competition rose"),
    'SMG.SW': ('CHF', 29.5, 1, D26, *FC['SMG.SW'], "Switzerland's largest websites for property and cars; listed in Sep 2025"),
    'Z': ('USD', 29.98, 1, D26, *FC['Z'], 'the largest US property website; its share-based payments are larger than its free cash flow'),
    'CSGP': ('USD', 33.93, 1, D26, *FC['CSGP'], 'US property data and listings; owns OnTheMarket and Homes.com; its capex includes office buildings; left out of the regressions'),
    'AUTO.L': ('GBP', 556.2, 0.01, dt.date(2027, 3, 31), *FC['AUTO.L'], "the UK's largest online car marketplace; dealers pay a monthly subscription per forecourt, as agents pay Rightmove per branch"),
    'CAR.AX': ('AUD', 25.64, 1, dt.date(2027, 6, 30), *FC['CAR.AX'], "Australia's largest website for cars on sale (carsales), with others in the US, Brazil, Korea and Chile"),
    'CARG': ('USD', 33.015, 1, D26, *FC['CARG'], 'US website for cars on sale'),
    'CARS': ('USD', 13.02, 1, D26, *FC['CARS'], 'US website for cars on sale, smaller than CarGurus and Autotrader.com'),
    'SEK.AX': ('AUD', 13.11, 1, dt.date(2027, 6, 30), *FC['SEK.AX'], "Australia's largest website for jobs; its investments in other companies are deducted from EV"),
    'BCG.L': ('GBP', 2.684, 1, dt.date(2027, 4, 30), *FC['BCG.L'], 'the largest websites for property, cars and jobs in the Baltic countries; share price in pounds, reports in euros'),
    'VEND.OL': ('NOK', 231.4, 1, D26, *FC['VEND.OL'], 'websites for property, cars, jobs and second-hand goods in the Nordic countries (FINN, Blocket); its stake in Adevinta is deducted from EV'),
    'EBAY': ('USD', 107.56, 1, D26, *FC['EBAY'], 'online marketplace that earns a part of each sale; sold its classified advertising websites in 2021'),
}
# ---------------------------------------------------------------- PEER BETAS: computed from weekly prices against each home market (replaces the vendor betas)
section(bd, PEER0 - 2, '1. Peer betas', 'Each peer against its home index, from the weekly prices below (Dec 2016 - Dec 2026, local currency), for Assumptions section 10. A return counts only when the share and its index both traded that week and the week before; betas with fewer than 104 weekly returns are left out of the mean (Swiss Marketplace Group, listed in September 2025).', 80)
PBMAP = [('REA.AX', 'REA', 'IX_AXJO', 'S&P/ASX 200'), ('G24.DE', 'G24', 'IX_GDAXI', 'DAX'), ('HEM.ST', 'HEM', 'IX_OMXSPI', 'OMX Stockholm PI'), ('SMG.SW', 'SMG', 'IX_SSHI', 'Swiss Performance Index'),
         ('Z', 'Z', 'IX_GSPC', 'S&P 500'), ('CSGP', 'CSGP', 'IX_GSPC', 'S&P 500'), ('AUTO.L', 'AUTO', 'IX_FTAS', 'FTSE All-Share'), ('CAR.AX', 'CAR', 'IX_AXJO', 'S&P/ASX 200'),
         ('CARG', 'CARG', 'IX_GSPC', 'S&P 500'), ('CARS', 'CARS', 'IX_GSPC', 'S&P 500'), ('SEK.AX', 'SEK', 'IX_AXJO', 'S&P/ASX 200'), ('BCG.L', 'BCG', 'IX_FTAS', 'FTSE All-Share'),
         ('VEND.OL', 'VEND', 'IX_OSEBX_OL', 'Oslo Børs benchmark (OSEBX)'), ('EBAY', 'EBAY', 'IX_GSPC', 'S&P 500')]
pw = list(csv.reader(open(DATA_OUT + '/peer_weekly_10y.csv')))
PWH, PD = pw[0], pw[1:]
D0, PC = B0, 21                           # the first row and the first column (U) of the peers' weekly prices
cols_close = PWH[1:]
CC = {name: L(PC + 1 + j) for j, name in enumerate(cols_close)}
put(bd, f'{L(PC)}{D0 - 1}', 'Week (year and number)', bold=True)
CODE = {code: next((p_['name'] for p_ in PEERS if p_['tk'] == tk), tk) for tk, code, _, _ in PBMAP} | {ix: ixname if ixname.endswith('Index') else ixname + ' index' for _, _, ix, ixname in PBMAP}
for name, col in CC.items(): put(bd, f'{col}{D0 - 1}', CODE[name] + ('' if name.startswith('IX_') else ' share price'), bold=True, wrap=True)
for i, row in enumerate(PD):
    rr = D0 + i
    put(bd, f'{L(PC)}{rr}', row[0])
    for j, v in enumerate(row[1:]):
        fv = fnum(v)
        if fv is not None: put(bd, f'{L(PC + 1 + j)}{rr}', round(fv, 6), fmt='0.00')
DN = D0 + len(PD) - 1
RC = {}
for k, (tk, code, ix, ixname) in enumerate(PBMAP):
    sc, ic = L(PC + 1 + len(cols_close) + 2 * k), L(PC + 2 + len(cols_close) + 2 * k)
    RC[tk] = (sc, ic)
    put(bd, f'{sc}{D0 - 1}', f'{CODE[code]} return', bold=True, wrap=True); put(bd, f'{ic}{D0 - 1}', f'{ixname} return (same weeks)', bold=True, wrap=True)
    si, ii = PWH.index(code), PWH.index(ix)
    for i in range(1, len(PD)):
        a_, b_ = PD[i - 1], PD[i]
        if all(fnum(x) is not None for x in (a_[si], b_[si], a_[ii], b_[ii])):
            rr = D0 + i
            put(bd, f'{sc}{rr}', f'={CC[code]}{rr}/{CC[code]}{rr - 1}-1', fmt=PCT2)
            put(bd, f'{ic}{rr}', f'={CC[ix]}{rr}/{CC[ix]}{rr - 1}-1', fmt=PCT2)
hd = ['Company', 'Ticker', 'Home index', 'First week', 'Beta, weekly returns over 5 years', 'R-squared', 'Standard error', 'Number of weekly returns used', 'Beta, all weeks (up to 10 years)', 'Number of weekly returns used', 'Beta published by Yahoo Finance (for comparison; not used)']
for j, h in enumerate(hd): put(bd, f'{L(j + 1)}{PEER0}', h, bold=True, wrap=True)
PBROW = {}
W5 = DN - 259
for k, (tk, code, ix, ixname) in enumerate(PBMAP):
    rr = PEER0 + 1 + k; PBROW[tk] = rr
    sc, ic = RC[tk]
    y5, x5 = f'{sc}{W5}:{sc}{DN}', f'{ic}{W5}:{ic}{DN}'
    ya_, xa_ = f'{sc}{D0}:{sc}{DN}', f'{ic}{D0}:{ic}{DN}'
    first = next((PD[i][0] for i in range(len(PD)) if fnum(PD[i][PWH.index(code)]) is not None), '')
    put(bd, f'A{rr}', {p_['tk']: p_['name'] for p_ in PEERS}.get(tk, tk)); put(bd, f'B{rr}', tk); put(bd, f'C{rr}', ixname); put(bd, f'D{rr}', first)
    put(bd, f'H{rr}', f'=COUNT({y5})', fmt='0'); put(bd, f'J{rr}', f'=COUNT({ya_})', fmt='0')
    put(bd, f'E{rr}', f'=IF(H{rr}>=104,SLOPE({y5},{x5}),"")', fmt=NUM2, bold=True)
    put(bd, f'F{rr}', f'=IF(H{rr}>=104,RSQ({y5},{x5}),"")', fmt=NUM2)
    put(bd, f'G{rr}', f'=IF(H{rr}>=104,STEYX({y5},{x5})/(STDEV({x5})*SQRT(H{rr}-1)),"")', fmt=NUM2)
    put(bd, f'I{rr}', f'=SLOPE({ya_},{xa_})', fmt=NUM2)
    vb = MKT.get(tk, [None] * 9)[8] if tk in MKT else None
    if vb is not None: put(bd, f'K{rr}', vb, fmt=NUM2)
PB1 = PEER0 + len(PBMAP)
put(bd, f'A{PB1 + 1}', 'Mean of the closest peers (used in the Vasicek adjustment, Assumptions section 10)', bold=True)
put(bd, f'E{PB1 + 1}', f'=Assumptions!{W["pb_mean"]}', fmt=NUM2)
assert PB1 + 1 < BAND2

CP0 = CPHEAD + 1
GRP_NAMES = ['Property portals', 'Car and jobs portals', 'Multi-category classifieds and marketplaces']
order = [('Subject', ['RMV.L'])] + [(g, [p['tk'] for p in PEERS if p['grp'] == g]) for g in GRP_NAMES]
INFO = {p['tk']: p for p in PEERS}
INFO['RMV.L'] = dict(name='Rightmove', grp='Subject', close=0, reg=0, ccy='GBP')
CPROW = {}                               # company -> row: each group of peers has its name in a row above it
r = CP0
for grp, tks in order:
    if grp != 'Subject':
        subband(cp, r, grp, NCP); r += 1
    for tk in tks: CPROW[tk] = r; r += 1
CPLAST = r - 1

# Rightmove: its full year from the Valuation sheet and its half-years from the Assumptions sheet
r = CPROW['RMV.L']
RPER = {'fy': 2025, 'ytd': H26, 'py': H25}
rmv_src = {'rev': ['rev'], 'op': ['ebit'], 'ni': ['ni'], 'da': ['dep', 'amort'], 'ocf': ['cfo'], 'capex': ['capex_ppe', 'capdev'], 'lprin': ['lease'], 'sbc': ['n_sbc']}
for k, v in (('fy_lab', 'FY Dec-2025'), ('ytd_lab', 'H1 to Jun-2026'), ('ltm_end', '30 Jun 2026')): put(cp, f'{PFC[k]}{r}', v)
for k, _ in ITEMS:
    for suf in ('fy', 'ytd', 'py'):
        p = RPER[suf]
        if k == 'eps':
            fx = rv('eps', p) / 100                    # pence to pounds
        elif k == 'nint':
            fx = -rv('int_rec', p)   # financial expenses paid are inside operating cash flow; interest received is in investing
        elif k in ('p0', 'da_cf', 'sbc_cf', 'adj'):
            fx = rmv_recon(p)[k]
        else:
            fx = round(sum(rv(x, p) for x in rmv_src[k]), 6)
        put(cp, f'{PFC[k + "_" + suf]}{r}', fx, fmt='0.000' if k == 'eps' else NUM)
put(cp, f'{PFC["iocf"]}{r}', 0, fmt='0'); put(cp, f'{PFC["tax"]}{r}', inpv('tax'), fmt=PCT)
put(cp, f'{PFC["cash"]}{r}', rv('cash', H26), fmt=NUM)
put(cp, f'{PFC["debt"]}{r}', 0, fmt=NUM); put(cp, f'{PFC["lease"]}{r}', 5.361, fmt=NUM); put(cp, f'{PFC["nonop"]}{r}', 0, fmt=NUM); put(cp, f'{PFC["nci"]}{r}', 0, fmt=NUM)
put(cp, f'{PFC["shares"]}{r}', inpv('sh_vr'), fmt=NUM)
put(cp, f'{PFC["emp"]}{r}', rv('heads', 2025), fmt=NUM0)
for k, v in [('cf_note', 'cash flow statements, as shown on the Valuation and Assumptions sheets; financial expenses paid (Rightmove had no borrowings) are inside operating cash flow and interest received is in investing, so net interest paid outside operating cash flow = - interest received; share-based payments are the charge settled in shares, since the national insurance on awards is paid in cash inside operating cash flow'),
             ('rec_note', 'the Valuation and Assumptions sheets: profit after tax; income tax expense less income taxes paid, financial expenses paid less net finance income, other adjustments, working capital'),
             ('bs_note', '30 Jun 2026: cash 34.345, with no money market deposits and no borrowings, the revolving credit facility being signed on 21 Jul 2026; lease liabilities 2.865 current + 2.496 non-current (H1 2026 statements)'),
             ('sh_note', 'total voting rights at 30 Nov 2026 (Total Voting Rights announcement)'), ('emp_note', 'average employees 2025'), ('src', 'Rightmove annual report 2025 and half-year reports 2025 and 2026'),
             ('flags', 'EPS is basic (as reported); operating profit is reported (after share-based payments and legal costs)')]:
    CNOTE['RMV.L', k] = v
for p in PEERS:
    r = CPROW[p['tk']]
    for k in ('fy_lab', 'ytd_lab', 'ltm_end'):
        put(cp, f'{PFC[k]}{r}', p[k])
    for k, _ in ITEMS:
        vals = p.get(k)
        if vals is None: continue
        for i, suf in enumerate(('fy', 'ytd', 'py')):
            put(cp, f'{PFC[k + "_" + suf]}{r}', round(vals[i], 6) if isinstance(vals[i], float) else vals[i], fmt='0.000' if k == 'eps' else NUM)
    put(cp, f'{PFC["iocf"]}{r}', p['iocf'], fmt='0'); put(cp, f'{PFC["tax"]}{r}', p['tax'], fmt=PCT)
    for k in ('cash', 'debt', 'lease', 'nonop', 'nci', 'shares', 'emp'):
        if p.get(k) is not None: put(cp, f'{PFC[k]}{r}', p[k], fmt=NUM0 if k == 'emp' else NUM)
    for k, _ in CNOTES:
        if p.get(k): CNOTE[p['tk'], k] = p[k]
for rr in CPROW.values():
    for k, _ in ITEMS:
        c = {s: f'{PFC[k + "_" + s]}{rr}' for s in ('fy', 'ytd', 'py', 'ltm')}
        put(cp, c['ltm'], f'=IF(ISNUMBER({c["fy"]}),{c["fy"]}+N({c["ytd"]})-N({c["py"]}),"")', fmt='0.000' if k == 'eps' else NUM, bold=True)
    g = lambda k: f'{PFC[k + "_ltm"]}{rr}'
    put(cp, f'{PFC["fcf_cfo"]}{rr}', f'={g("ocf")}-{g("capex")}-N({g("lprin")})-(1-{PFC["iocf"]}{rr})*N({g("nint")})', fmt=NUM)
    put(cp, f'{PFC["fcf_ni"]}{rr}', f'=IF(ISNUMBER({g("p0")}),{g("p0")}+{g("da_cf")}+N({g("sbc_cf")})+{g("adj")}-{g("capex")}-N({g("lprin")})-(1-{PFC["iocf"]}{rr})*N({g("nint")}),"")', fmt=NUM)
    put(cp, f'{PFC["fcf_dif"]}{rr}', f'=IF(ISNUMBER({PFC["fcf_ni"]}{rr}),({PFC["fcf_cfo"]}{rr}-{PFC["fcf_ni"]}{rr})/{PFC["fcf_cfo"]}{rr},"")', fmt=PCT)
    put(cp, f'{PFC["fcf"]}{rr}', f'=IF(ISNUMBER({PFC["fcf_ni"]}{rr}),({PFC["fcf_cfo"]}{rr}+{PFC["fcf_ni"]}{rr})/2,{PFC["fcf_cfo"]}{rr})', fmt=NUM, bold=True)
    put(cp, f'{PFC["fcfs"]}{rr}', f'={PFC["fcf"]}{rr}-N({g("sbc")})', fmt=NUM, bold=True)
    put(cp, f'{PFC["ufcf"]}{rr}', f'={PFC["fcf"]}{rr}+N({g("nint")})*(1-{PFC["tax"]}{rr})', fmt=NUM, bold=True)
    put(cp, f'{PFC["ufcfs"]}{rr}', f'={PFC["ufcf"]}{rr}-N({g("sbc")})', fmt=NUM, bold=True)

for grp, tks in order:
    for tk in tks:
        r = CPROW[tk]
        p = INFO[tk]
        q, px, unit, fy1, rev1, rev2, eps1, eps2, beta, nan_, nt = MKT[tk]
        put(cp, f'{C_["name"]}{r}', p['name'], bold=(tk == 'RMV.L')); put(cp, f'{C_["tk"]}{r}', tk); put(cp, f'{C_["grp"]}{r}', grp if grp != 'Subject' else 'Company valued in this workbook')
        put(cp, f'{C_["close"]}{r}', p['close'], fmt='0', fill=F_KEY); put(cp, f'{C_["reg"]}{r}', p['reg'], fmt='0', fill=F_KEY)
        put(cp, f'{C_["qccy"]}{r}', q); put(cp, f'{C_["rccy"]}{r}', p['ccy'])
        put(cp, f'{C_["px"]}{r}', px, fmt=NUM2); put(cp, f'{C_["unit"]}{r}', unit, fmt='0.00')
        for k, src_k in [('sh', 'shares'), ('rev', 'rev_ltm'), ('ni', 'ni_ltm'), ('epsl', 'eps_ltm'), ('fcf', 'fcf'), ('fcfs', 'fcfs'), ('ufcf', 'ufcf'), ('ufcfs', 'ufcfs'),
                         ('emp', 'emp'), ('cash', 'cash'), ('debt', 'debt')]:
            put(cp, f'{C_[k]}{r}', f'={PFC[src_k]}{r}', fmt='0.000' if k == 'epsl' else (NUM0 if k == 'emp' else NUM))
        put(cp, f'{C_["adj"]}{r}', f'={PFC["nci"]}{r}-{PFC["nonop"]}{r}', fmt=NUM)
        for k, v, fm in [('fy1', fy1, 'yyyy-mm'), ('rev1', rev1, NUM), ('rev2', rev2, NUM), ('eps1', eps1, '0.000'), ('eps2', eps2, '0.000'), ('nan', nan_, '0')]:
            if v is not None: put(cp, f'{C_[k]}{r}', v, fmt=fm)
        put(cp, f'{C_["beta"]}{r}', f'=Assumptions!{W["b_ftas5"]}' if tk == 'RMV.L' else f'=Price_Data!E{PBROW[tk]}', fmt=NUM2)
        put(cp, f'{C_["note"]}{r}', nt, color=GREY)
r = CPLAST + 1
for tk, rr in CPROW.items():
    c = {k: f'{C_[k]}{rr}' for k in C_}
    put(cp, c['fx'], f'={fxof(c["rccy"])}/{fxof(c["qccy"])}', fmt='0.0000')
    put(cp, c['mcap'], f'={c["px"]}*{c["unit"]}*{c["sh"]}*{c["fx"]}', fmt=NUM0)
    put(cp, c['ev'], f'={c["mcap"]}+{c["debt"]}-{c["cash"]}+{c["adj"]}', fmt=NUM0)
    put(cp, c['mcapg'], f'={c["mcap"]}/{fxof(c["rccy"])}', fmt=NUM0)
    put(cp, c['m27'], f'=IF(ISNUMBER({c["fy1"]}),IF(YEAR({c["fy1"]})=2027,MONTH({c["fy1"]}),0),"")', fmt='0')
    put(cp, c['rev27'], f'=IF(AND(N({c["rev1"]})>0,N({c["rev2"]})>0),{c["rev1"]}*{c["m27"]}/12+{c["rev2"]}*(1-{c["m27"]}/12),"")', fmt=NUM)
    put(cp, c['eps27'], f'=IF(AND(N({c["eps1"]})>0,N({c["eps2"]})>0),{c["eps1"]}*{c["m27"]}/12+{c["eps2"]}*(1-{c["m27"]}/12),"")', fmt='0.000')
    put(cp, c['pfcfs'], f'=IF(N({c["fcfs"]})>0,{c["mcap"]}/{c["fcfs"]},"")', fmt=MULT)
    put(cp, c['pfcf'], f'=IF(N({c["fcf"]})>0,{c["mcap"]}/{c["fcf"]},"")', fmt=MULT)
    put(cp, c['evfs'], f'=IF(N({c["ufcfs"]})>0,{c["ev"]}/{c["ufcfs"]},"")', fmt=MULT)
    put(cp, c['evf'], f'=IF(N({c["ufcf"]})>0,{c["ev"]}/{c["ufcf"]},"")', fmt=MULT)
    put(cp, c['fcfys'], f'=IF(ISNUMBER({c["fcfs"]}),{c["fcfs"]}/{c["mcap"]},"")', fmt=PCT)
    put(cp, c['pe'], f'=IF(ISNUMBER({c["eps27"]}),{c["px"]}*{c["unit"]}*{c["fx"]}/{c["eps27"]},"")', fmt=MULT)
    put(cp, c['pel'], f'=IF(N({c["epsl"]})>0,{c["px"]}*{c["unit"]}*{c["fx"]}/{c["epsl"]},"")', fmt=MULT)
    put(cp, c['evr'], f'=IF(ISNUMBER({c["rev27"]}),{c["ev"]}/{c["rev27"]},"")', fmt=MULT)
    put(cp, c['revg'], f'=IF(AND(N({c["rev1"]})>0,N({c["rev2"]})>0),{c["rev2"]}/{c["rev1"]}-1,"")', fmt=PCT)
    put(cp, c['epsg'], f'=IF(AND(N({c["eps1"]})>0,N({c["eps2"]})>0),{c["eps2"]}/{c["eps1"]}-1,"")', fmt=PCT)
    put(cp, c['fcfm'], f'=IF(N({c["rev"]})>0,{c["ufcfs"]}/{c["rev"]},"")', fmt=PCT)
    put(cp, c['sbcm'], f'=IF(N({c["rev"]})>0,({c["ufcf"]}-{c["ufcfs"]})/{c["rev"]},"")', fmt=PCT)
    put(cp, c['conv'], f'=IF(N({c["ni"]})>0,{c["fcfs"]}/{c["ni"]},"")', fmt=PCT)
    put(cp, c['ndf'], f'=IF(N({c["ufcf"]})>0,({c["debt"]}-{c["cash"]})/{c["ufcf"]},"")', fmt=MULT)
    put(cp, c['rpe'], f'=IF(N({c["emp"]})>0,{c["rev"]}/{fxof(c["rccy"])}/{c["emp"]}*1000,"")', fmt=NUM0)
    put(cp, c['f1'], f'={c["reg"]}*ISNUMBER({c["pe"]})*ISNUMBER({c["epsg"]})', fmt='0')
    put(cp, c['f2'], f'={c["reg"]}*ISNUMBER({c["evr"]})*ISNUMBER({c["revg"]})*ISNUMBER({c["fcfm"]})', fmt='0')
    put(cp, c['f3'], f'={c["reg"]}*ISNUMBER({c["evfs"]})*ISNUMBER({c["revg"]})', fmt='0')
r += 1
put(cp, f'A{r}', "EV = market capitalisation + borrowings - cash + non-controlling interests - non-operating investments (REA India, SEEK's Growth Fund and Zhaopin, Vend's Adevinta stake); lease liabilities are left out because lease payments are deducted from free cash flow. Market capitalisations use the latest share counts in the reports. The closest peers (column D = 1) are chosen by judgement: REA Group, Scout24, Hemnet, Swiss Marketplace Group, Auto Trader, CAR Group and Baltic Classifieds Group.", color=GREY, italic=True)
r += 1
put(cp, f'A{r}', 'Free cash flow to equity = operating cash flow - capex - lease principal - net interest paid outside operating cash flow; unlevered free cash flow adds back net interest paid x (1 - tax rate). "After share-based payments" deducts that expense as a cost. Each is calculated a second time from the profit the cash flow statement starts from, and the mean of the two is used.', color=GREY, italic=True)
r += 1
put(cp, f'A{r}', 'Companies left out, with the reason: LIFULL, Info Edge, Recruit and Kakaku.com (reports mainly in Japanese or Indian formats, and weak comparability); Allegro (online shop with its own deliveries; full-year figures not reachable); Autohome (controlled by Haier, net cash close to market value); UK subscription businesses in other industries (not similar enough).', color=GREY, italic=True)

r += 2

# ---------------------------------------------------------------- statistics
RNG = lambda k: f'${C_[k]}${CP0}:${C_[k]}${CPLAST}'
STAT_COLS = ['pfcfs', 'pfcf', 'evfs', 'evf', 'fcfys', 'pe', 'pel', 'evr', 'revg', 'epsg', 'fcfm', 'sbcm', 'conv', 'ndf', 'rpe', 'beta']
SFMT = {'pfcfs': MULT, 'pfcf': MULT, 'evfs': MULT, 'evf': MULT, 'fcfys': PCT, 'pe': MULT, 'pel': MULT, 'evr': MULT, 'revg': PCT, 'epsg': PCT, 'fcfm': PCT, 'sbcm': PCT,
        'conv': PCT, 'ndf': MULT, 'rpe': NUM0, 'beta': NUM2}
RATIO_COLS = ('pfcfs', 'pfcf', 'evfs', 'evf', 'fcfys', 'pe', 'pel', 'evr', 'rpe', 'beta', 'ndf', 'conv')
r = section(cp, r, '2. Peer medians and percentiles', 'Peer medians and quartiles of every multiple and growth rate, and Rightmove against them, each in the column of section 1 that it summarises.', len(ccols)) + 1
CPS = {}
RMR = CPROW['RMV.L']
stat_rows = [('rmv', 'Rightmove', None, None),
             ('cl_med', 'Closest peers: median', 'close', 'MEDIAN'), ('cl_q1', 'Closest peers: 25th percentile', 'close', 'Q1'), ('cl_q3', 'Closest peers: 75th percentile', 'close', 'Q3'),
             ('cl_n', 'Closest peers: number of companies', 'close', 'COUNT')]
for g in GRP_NAMES:
    stat_rows.append((f'g_{g}', f'{g}: median', ('grp', g), 'MEDIAN'))
stat_rows += [('all_med', 'All 14 peers: median', ('grpin', GRP_NAMES), 'MEDIAN'), ('rmv_vs', 'Rightmove versus the median of its closest peers (growth and % of revenue: the difference in pp)', None, 'VS')]
for key, lab, cond, fn in stat_rows:
    put(cp, f'A{r}', lab, bold=key in ('rmv', 'cl_med', 'rmv_vs'))
    for k in STAT_COLS:
        ref = f'{C_[k]}{r}'
        rg = RNG(k)
        if key == 'rmv':
            put(cp, ref, f'={C_[k]}{RMR}', fmt=SFMT[k], bold=True); continue
        if fn == 'VS':
            put(cp, ref, f'=IF(AND(ISNUMBER({C_[k]}{CPS["rmv"]}),ISNUMBER({C_[k]}{CPS["cl_med"]})),{C_[k]}{CPS["rmv"]}/{C_[k]}{CPS["cl_med"]}-1,"")'
                if k in RATIO_COLS else
                f'=IF(AND(ISNUMBER({C_[k]}{CPS["rmv"]}),ISNUMBER({C_[k]}{CPS["cl_med"]})),{C_[k]}{CPS["rmv"]}-{C_[k]}{CPS["cl_med"]},"")', fmt=PCT, bold=True)
            continue
        if cond == 'close':
            cnd = f'({RNG("close")}=1)*ISNUMBER({rg})'
        elif cond[0] == 'grp':
            cnd = f'({RNG("grp")}="{cond[1]}")*ISNUMBER({rg})'
        else:
            cnd = '(' + '+'.join(f'({RNG("grp")}="{g}")' for g in cond[1]) + f')*ISNUMBER({rg})'
        if fn == 'MEDIAN': arrf(cp, ref, f'=MEDIAN(IF({cnd},{rg}))', SFMT[k], bold=key == 'cl_med')
        elif fn == 'Q1': arrf(cp, ref, f'=QUARTILE(IF({cnd},{rg}),1)', SFMT[k])
        elif fn == 'Q3': arrf(cp, ref, f'=QUARTILE(IF({cnd},{rg}),3)', SFMT[k])
        elif fn == 'COUNT': put(cp, ref, f'=SUMPRODUCT({cnd})', fmt='0')
    CPS[key] = r; r += 1
r += 1

# ---------------------------------------------------------------- regressions
r = section(cp, r, '3. Multiples adjusted for growth and FCF margin', "Cross-sectional regressions of multiples on forecast growth and FCF margin across the peers marked 1 in column E, applied to Rightmove's own growth and margin.", len(ccols)) + 1
put(cp, f'A{r}', 'Ordinary least squares in formulas, so a change to a mark in column E or to any figure recalculates it; Rightmove is excluded from the fit.', color=GREY, italic=True); r += 1
REG = {}
def regblock(key, label, fcol, ycol, xcols):
    global r
    put(cp, f'A{r}', label, bold=True); r += 1
    f = RNG(fcol)
    n = f'SUM({f})'
    def mean(col): return f'SUMPRODUCT({f},{RNG(col)})/{n}'
    def cov(a, b): return f'(SUMPRODUCT({f},{RNG(a)},{RNG(b)})/{n}-SUMPRODUCT({f},{RNG(a)})/{n}*SUMPRODUCT({f},{RNG(b)})/{n})'
    cells = {}
    def line(k, lab, fx, fmt=NUM3):
        global r
        put(cp, f'A{r}', '  ' + lab); put(cp, f'D{r}', fx, fmt=fmt); cells[k] = f'$D${r}'; r += 1
    line('n', 'number of companies in the fit', f'={n}', '0')
    line('my', 'mean of the multiple', f'={mean(ycol)}', NUM2)
    line('syy', 'variance of the multiple', f'={cov(ycol, ycol)}', NUM3)
    if len(xcols) == 1:
        x = xcols[0]
        line('mx', 'mean of x', f'={mean(x)}', NUM3)
        line('sxx', 'variance of x', f'={cov(x, x)}', '0.00000')
        line('sxy', 'covariance of x and the multiple', f'={cov(x, ycol)}', '0.00000')
        line('b1', 'slope: change in the multiple if x is 100 percentage points higher', f'={cells["sxy"]}/{cells["sxx"]}', NUM2)
        line('a', 'intercept', f'={cells["my"]}-{cells["b1"]}*{cells["mx"]}', NUM2)
        line('r2', 'R-squared', f'={cells["sxy"]}^2/({cells["sxx"]}*{cells["syy"]})', NUM2)
        line('xr', 'Rightmove\'s value of x', f'={C_[x]}{RMR}', PCT)
        line('pred', 'fitted multiple for Rightmove', f'={cells["a"]}+{cells["b1"]}*{cells["xr"]}', MULT)
    else:
        x1, x2 = xcols
        line('m1', 'mean of x1 (revenue growth)', f'={mean(x1)}', NUM3)
        line('m2', 'mean of x2 (FCF margin after share-based payments)', f'={mean(x2)}', NUM3)
        line('s11', 'variance of x1', f'={cov(x1, x1)}', '0.00000')
        line('s22', 'variance of x2', f'={cov(x2, x2)}', '0.00000')
        line('s12', 'covariance of x1 and x2', f'={cov(x1, x2)}', '0.00000')
        line('s1y', 'covariance of x1 and the multiple', f'={cov(x1, ycol)}', '0.00000')
        line('s2y', 'covariance of x2 and the multiple', f'={cov(x2, ycol)}', '0.00000')
        det = f'({cells["s11"]}*{cells["s22"]}-{cells["s12"]}^2)'
        line('b1', 'slope on x1: change in the multiple if revenue growth is 100 percentage points higher', f'=({cells["s22"]}*{cells["s1y"]}-{cells["s12"]}*{cells["s2y"]})/{det}', NUM2)
        line('b2', 'slope on x2: change in the multiple if the FCF margin is 100 percentage points higher', f'=({cells["s11"]}*{cells["s2y"]}-{cells["s12"]}*{cells["s1y"]})/{det}', NUM2)
        line('a', 'intercept', f'={cells["my"]}-{cells["b1"]}*{cells["m1"]}-{cells["b2"]}*{cells["m2"]}', NUM2)
        line('r2', 'R-squared', f'=({cells["b1"]}*{cells["s1y"]}+{cells["b2"]}*{cells["s2y"]})/{cells["syy"]}', NUM2)
        line('x1r', 'Rightmove revenue growth', f'={C_[x1]}{RMR}', PCT)
        line('x2r', 'Rightmove FCF margin after share-based payments', f'={C_[x2]}{RMR}', PCT)
        line('pred', 'fitted multiple for Rightmove', f'={cells["a"]}+{cells["b1"]}*{cells["x1r"]}+{cells["b2"]}*{cells["x2r"]}', MULT)
    REG[key] = cells
    r += 1
regblock('R1', 'Regression 1: P/E on forecast EPS 2027, explained by forecast EPS growth next year (x)', 'f1', 'pe', ['epsg'])
regblock('R2', 'Regression 2: EV / forecast revenue 2027, explained by forecast revenue growth next year (x1) and FCF margin after share-based payments (x2)', 'f2', 'evr', ['revg', 'fcfm'])
regblock('R3', 'Regression 3: EV / unlevered FCF after share-based payments, explained by forecast revenue growth next year (x)', 'f3', 'evfs', ['revg'])

# ---------------------------------------------------------------- implied values
r = section(cp, r, '4. Rightmove value per share at the multiples of its peers (pence)', "Peer multiple x Rightmove's own figure.", len(ccols)) + 1
put(cp, f'A{r}', "Rightmove's figures: its own reports (LTM to June 2026) and the analysts' consensus, on the same definitions as the peers. Net cash and diluted shares are the 31 Dec 2026 estimates (Assumptions).", color=GREY, italic=True); r += 1
CPV = {}
def cpv(key, label, fx, fmt=NUM, note_='', bold=False, fill=None):
    global r
    put(cp, f'A{r}', label, bold=bold); put(cp, f'D{r}', fx, fmt=fmt, bold=bold, fill=fill); CPV[key] = f'$D${r}'
    if note_: put(cp, f'F{r}', note_, color=GREY, italic=True)
    r += 1
ND, SH = f'Assumptions!{GI["netcash"]}', f'Assumptions!{GI["sh_dil_ye"]}'
cpv('fcfs', 'Rightmove free cash flow to equity after share-based payments, LTM to Jun 2026 (GBP m)', f'={C_["fcfs"]}{RMR}')
cpv('ufcfs', 'Rightmove unlevered free cash flow after share-based payments, LTM (GBP m)', f'={C_["ufcfs"]}{RMR}')
cpv('fcf', 'Rightmove free cash flow to equity before share-based payments, LTM (GBP m)', f'={C_["fcf"]}{RMR}')
cpv('rev27', 'Rightmove revenue 2027, forecast of the analysts (consensus, GBP m)', f'={C_["rev27"]}{RMR}')
cpv('eps27', 'Rightmove underlying EPS 2027, forecast of the analysts (consensus, pence)', f'={C_["eps27"]}{RMR}*100', NUM2)
cpv('epsl', 'Rightmove EPS as reported, LTM (pence)', f'={C_["epsl"]}{RMR}*100', NUM2)
def ev2px(mult, base): return f'=({mult}*{base}+{ND})/{SH}*100'
def eq2px(mult, base): return f'={mult}*{base}/{SH}*100'
r += 1
for j, h in enumerate(['Method', '', '', 'Multiple', 'Value (pence)', 'Versus share price', 'How the value is used']):
    put(cp, f'{["A", "B", "C", "D", "E", "F", "G"][j]}{r}', h, bold=True)
r += 1
IMP = []
IN_MEAN = 'in the mean and the range'
def imp(key, label, mult_fx, kind, used, fmtm=MULT):
    global r
    put(cp, f'A{r}', label); put(cp, f'D{r}', mult_fx, fmt=fmtm)
    if kind == 'pfcfs': vx = eq2px(f'D{r}', CPV['fcfs'])
    elif kind == 'pfcf': vx = eq2px(f'D{r}', CPV['fcf'])
    elif kind == 'evfs': vx = ev2px(f'D{r}', CPV['ufcfs'])
    elif kind == 'ev_rev': vx = ev2px(f'D{r}', CPV['rev27'])
    elif kind == 'pe': vx = f'=D{r}*{CPV["eps27"]}'
    elif kind == 'pel': vx = f'=D{r}*{CPV["epsl"]}'
    put(cp, f'E{r}', vx, fmt=NUM0, bold=used == IN_MEAN); put(cp, f'F{r}', f'=E{r}/{C_["px"]}{RMR}-1', fmt=PCT); put(cp, f'G{r}', used, color=GREY)
    CPV[key] = f'$E${r}'; IMP.append((key, r, used)); r += 1
S_ = lambda key, col: f'={C_[col]}{CPS[key]}'
imp('pf_med', 'Price / FCF after share-based payments: median of the closest peers', S_('cl_med', 'pfcfs'), 'pfcfs', IN_MEAN)
imp('pf_q1', 'Price / FCF after share-based payments: closest peers, 25th percentile', S_('cl_q1', 'pfcfs'), 'pfcfs', 'in the range only (lower end)')
imp('pf_q3', 'Price / FCF after share-based payments: closest peers, 75th percentile', S_('cl_q3', 'pfcfs'), 'pfcfs', 'in the range only (higher end)')
imp('ef_med', 'EV / unlevered FCF after share-based payments: median of the closest peers', S_('cl_med', 'evfs'), 'evfs', IN_MEAN)
imp('ef_q1', 'EV / unlevered FCF after share-based payments: closest peers, 25th percentile', S_('cl_q1', 'evfs'), 'evfs', 'in the range only (lower end)')
imp('ef_q3', 'EV / unlevered FCF after share-based payments: closest peers, 75th percentile', S_('cl_q3', 'evfs'), 'evfs', 'in the range only (higher end)')
imp('pe_med', 'P/E on forecast EPS 2027: median of the closest peers', S_('cl_med', 'pe'), 'pe', IN_MEAN)
imp('pfb_med', 'Price / FCF before share-based payments: median of the closest peers', S_('cl_med', 'pfcf'), 'pfcf', 'cross-check')
imp('pel_med', 'P/E on reported EPS, LTM: median of the closest peers', S_('cl_med', 'pel'), 'pel', 'cross-check')
imp('evr_med', 'EV / forecast revenue 2027: median of the closest peers', S_('cl_med', 'evr'), 'ev_rev', 'not used: it ignores Rightmove\'s higher FCF margin')
imp('pf_all', 'Price / FCF after share-based payments: median of all 14 peers', S_('all_med', 'pfcfs'), 'pfcfs', 'cross-check')
imp('ef_all', 'EV / unlevered FCF after share-based payments: median of all 14 peers', S_('all_med', 'evfs'), 'evfs', 'cross-check')
imp('r1', 'Regression 1: P/E, adjusted for EPS growth', f'={REG["R1"]["pred"]}', 'pe', IN_MEAN)
imp('r2', 'Regression 2: EV / revenue, adjusted for revenue growth and FCF margin', f'={REG["R2"]["pred"]}', 'ev_rev', IN_MEAN)
imp('r3', 'Regression 3: EV / unlevered FCF, adjusted for revenue growth', f'={REG["R3"]["pred"]}', 'evfs', IN_MEAN)
imp('auto_pf', 'Price / FCF after share-based payments of Auto Trader, the most similar company', f'={C_["pfcfs"]}{CPROW["AUTO.L"]}', 'pfcfs', 'cross-check')
imp('auto_ef', 'EV / unlevered FCF after share-based payments of Auto Trader', f'={C_["evfs"]}{CPROW["AUTO.L"]}', 'evfs', 'cross-check')
imp('rea_pf', 'Price / FCF after share-based payments of REA Group, which tried to buy Rightmove in 2024', f'={C_["pfcfs"]}{CPROW["REA.AX"]}', 'pfcfs', 'cross-check')
r += 1
used_cells = ','.join(f'E{rr}' for k, rr, u in IMP if u == IN_MEAN)
cpv('v_mid', 'Mean of six peer-multiple values', f'=AVERAGE({used_cells})', NUM0, bold=True, note_='the six values marked "in the mean and the range" above')
cpv('v_lo', 'Range of the peer-multiple values: lowest', f'=MIN({CPV["pf_q1"]},{CPV["ef_q1"]},{used_cells})', NUM0, note_='the lowest of the six values in the mean and the two values at the 25th percentile')
cpv('v_hi', 'Range of the peer-multiple values: highest', f'=MAX({CPV["pf_q3"]},{CPV["ef_q3"]},{used_cells})', NUM0, note_='the highest of the six values in the mean and the two values at the 75th percentile')
cpv('v_pf_lo', 'Price / FCF after share-based payments of the closest peers: value at the 25th percentile', f'={CPV["pf_q1"]}', NUM0)
cpv('v_pf_hi', 'Price / FCF after share-based payments of the closest peers: value at the 75th percentile', f'={CPV["pf_q3"]}', NUM0)
cpv('v_ef_lo', 'EV / unlevered FCF after share-based payments of the closest peers: value at the 25th percentile', f'={CPV["ef_q1"]}', NUM0)
cpv('v_ef_hi', 'EV / unlevered FCF after share-based payments of the closest peers: value at the 75th percentile', f'={CPV["ef_q3"]}', NUM0)
cpv('v_reg_lo', 'Three regressions: lowest value', f'=MIN({CPV["r1"]},{CPV["r2"]},{CPV["r3"]})', NUM0)
cpv('v_reg_hi', 'Three regressions: highest value', f'=MAX({CPV["r1"]},{CPV["r2"]},{CPV["r3"]})', NUM0)
r += 1
put(cp, f'A{r}', "Limitations: free cash flow covers the last 12 reported months, so one-off payments move it (Scout24, eBay); Zillow has no positive multiple after share-based payments; the forecasts are analysts'; financial years not ending in December are converted to calendar 2027 by months; each regression uses 12 companies.", color=GREY, italic=True)
r = section(cp, r + 2, '5. Notes on the figures from company reports', 'The documents each figure comes from, and what it includes.', NCP)
for _, tks in order:
    for tk in tks:
        r += 1; put(cp, f'A{r}', INFO[tk]['name'], bold=True)
        for k, lab in CNOTES:
            if (tk, k) in CNOTE: r += 1; put(cp, f'A{r}', f'  {lab}'); put(cp, f'B{r}', CNOTE[tk, k], color=GREY)
# the median, mean and variance of the closest peers' betas, for the cost of capital
for tk, rr in PB_T.items(): put(ins, f'C{rr}', f'=Price_Data!E{PBROW[tk]}', fmt=NUM2)
for key, fn, fm in (('b_yahoo_med', 'MEDIAN', NUM2), ('pb_mean', 'AVERAGE', NUM2), ('pb_var', 'VAR', NUM3)):
    arrf(ins, W[key].replace('$', ''), f'={fn}(IF(ISNUMBER({PBR}),{PBR}))', fm)

# ================================================================== PEER HISTORY: 3. revenue per advertiser
r = section(pl, PLEND + 2, '3. Growth in revenue per advertiser', "Mean monthly revenue from one advertiser at Rightmove (ARPA) and at Auto Trader (ARPR), the same measure (Assumptions section 5).", NPL) + 1
for j, h in enumerate(['Calendar year', 'Rightmove ARPA (GBP a month)', 'Rightmove growth', 'Auto Trader year', 'Auto Trader ARPR (GBP a month)', 'Auto Trader growth', 'Rightmove index (2014 = 100)', 'Auto Trader index (FY2015 = 100)']):
    put(pl, f'{L(j + 1)}{r}', h, bold=True, wrap=True)
r += 1
arpa_at = lambda co, y: f'=Assumptions!{ICOL[y]}{LEVEL[co]}'
PR0 = r
for y in range(2014, 2026):
    put(pl, f'A{r}', str(y)); put(pl, f'B{r}', arpa_at('Rightmove', y), fmt=NUM0)
    put(pl, f'D{r}', f'FY{y + 1} (to Mar {y + 1})'); put(pl, f'E{r}', arpa_at('Auto Trader', y + 1), fmt=NUM0)
    if y > 2014:
        put(pl, f'C{r}', f'=B{r}/B{r - 1}-1', fmt=PCT); put(pl, f'F{r}', f'=E{r}/E{r - 1}-1', fmt=PCT)
    put(pl, f'G{r}', f'=B{r}/B${PR0}*100', fmt=NUM0); put(pl, f'H{r}', f'=E{r}/E${PR0}*100', fmt=NUM0)
    r += 1
PR1 = r - 1
put(pl, f'A{r}', 'Growth a year, 2014-2025 (CAGR)', bold=True); put(pl, f'C{r}', f'=(B{PR1}/B{PR0})^(1/11)-1', fmt=PCT, bold=True); put(pl, f'F{r}', f'=(E{PR1}/E{PR0})^(1/11)-1', fmt=PCT, bold=True)
r += 1
put(pl, f'A{r}', 'Growth a year, 2019-2025 (CAGR; 2019 is the last year before the COVID-19 discounts of 2020)', bold=True); put(pl, f'C{r}', f'=(B{PR1}/B{PR0 + 5})^(1/6)-1', fmt=PCT); put(pl, f'F{r}', f'=(E{PR1}/E{PR0 + 5})^(1/6)-1', fmt=PCT); r += 1
put(pl, f'A{r}', 'Sources: Rightmove results (ARPA, Agency + New Homes); Auto Trader results (ARPR per retailer forecourt). H1 FY2027 ARPR was GBP3,037 (+1.4%); Rightmove H1 2026 ARPA GBP1,726 (+7.3%).', color=GREY, italic=True)
r += 2
put(pl, f'A{r}', 'Latest growth in the revenue from one advertiser or one listing, as each portal reports it', bold=True); r += 1
for j, h in enumerate(['Company', 'Measure', 'Period', 'Growth', 'Context']):
    put(pl, f'{["A", "B", "D", "E", "F"][j]}{r}', h, bold=True)
r += 1
for nm, meas, per, g, ctx in [('REA Group', 'Revenue from one listing of a home for sale (Residential Buy yield)', 'FY to Jun 2026', 0.13, 'number of homes listed for sale flat; 7% price rise for Premiere+, its most visible listing; the company expects growth of just above 10% in FY2027'),
                              ('Scout24', 'Revenue from one professional customer (Professional ARPU)', 'Q2 2026', 0.104, 'customers moved to more expensive memberships, and prices are set by the value to the customer'),
                              ('Hemnet', 'Revenue from one listing', 'FY2025', 0.281, 'published listings -13%; net sales +9.5%'),
                              ('Domain', 'Revenue from one listing (price and depth yield)', 'H1 FY2025', 0.08, 'before the CoStar takeover'),
                              ('Auto Trader', 'ARPR', 'H1 FY2027', 0.014, 'higher prices +GBP117, more products +GBP15, fewer cars listed -GBP89'),
                              ('Rightmove', 'ARPA', 'H1 2026', f'=Assumptions!{h1g("arpa_tot")}', 'guidance: +GBP100-110 a year in 2026 and in 2027')]:
    put(pl, f'A{r}', nm); put(pl, f'B{r}', meas); put(pl, f'D{r}', per); put(pl, f'E{r}', g, fmt=PCT); put(pl, f'F{r}', ctx, color=GREY); r += 1
put(pl, f'A{r}', 'Source: company results. Each company defines its measure differently (column B), so the growth rates are not on the same basis.', color=GREY, italic=True)

# ================================================================== PEER HISTORY: 4. leaders of online property and car classifieds, and how often they lost the lead
# The reference class behind the fade of the excess operating margin (Assumptions section 11): the national leaders of the two kinds of
# classifieds in which professional advertisers pay a subscription, as agents pay Rightmove, in 13 countries. A market counts once a
# source names its leader; an overtake counts only where a source documents it. (market, leader around 2010, leader in 2025, overtakes,
# 2025 leader disputed, sources)
LEADERS = [
    ('United Kingdom, property', 'Rightmove', 'Rightmove', 0, 0, "Rightmove results 2010: the UK's number one property website; comScore, Feb 2011: Rightmove 44% of visits to UK property websites, Zoopla 22% (Zoopla release); Comscore, Sep 2026: 90% of the time spent on UK property portals (Rightmove)"),
    ('United States, property', 'realtor.com', 'Zillow', 1, 0, 'comScore, Nov 2009: realtor.com first (Inman, 18 Dec 2009); Experian Hitwise, Oct 2011: Zillow passed realtor.com (GeekWire, Nov 2011)'),
    ('Australia, property', 'realestate.com.au', 'realestate.com.au', 0, 0, 'Nielsen Online Ratings, Dec 2011: 2.6m monthly audience, domain.com.au 1.6m (Urban.com.au); REA Group results FY2026: number one, Ipsos iris'),
    ('Germany, property', 'ImmobilienScout24', 'ImmoScout24', 0, 0, 'YouGov: most users, Immonet and Immowelt about half as many each; Scout24 reports 2025'),
    ('France, property', 'SeLoger', 'leboncoin', 1, 0, 'SeLoger, 2010 (AMF filing): the specialist leader of online property in France; Mediametrie, Oct 2019: leboncoin property 12.0m unique visitors, SeLoger 5.7m (Immo Matin)'),
    ('Spain, property', 'idealista', 'idealista', 0, 0, 'OJD, Feb 2009: idealista 2.42m unique users, Fotocasa 2.24m (idealista); Semrush, Dec 2025: idealista 33.4m monthly visits, Fotocasa 7.1m'),
    ('Italy, property', 'Immobiliare.it', 'Immobiliare.it or idealista', 0, 1, 'Immobiliare.it: first by time spent (Similarweb, Sensor Tower, 2026); a consultant report of 2023 called idealista the leader by traffic'),
    ('Netherlands, property', 'funda', 'funda', 0, 0, 'funda reached 20.9% of Dutch internet users, Jaap 0.5% (MT Sprout, 2009); Semrush, 2025: funda first'),
    ('Sweden, property', 'Hemnet', 'Hemnet', 0, 0, 'Hemnet survey, 2007: 48% of 18-70-year-olds use Hemnet regularly; Hemnet annual report 2025'),
    ('Norway, property', 'FINN', 'FINN', 0, 0, 'Schibsted, 2010: FINN the leading online classifieds site in Norway; Vend Marketplaces annual report 2025'),
    ('Switzerland, property', 'Homegate', 'ImmoScout24, Homegate or Comparis', 0, 1, 'no source found for 2010; Semrush, Jul 2025: Comparis 2.97m monthly visits, Homegate 2.55m, ImmoScout24 2.42m (Homegate and ImmoScout24 have one owner)'),
    ('Canada, property', 'REALTOR.ca', 'REALTOR.ca', 0, 0, 'CREA: Comscore, more than 40% of visits; Semrush, 2026: REALTOR.ca first, 16.8m monthly visits'),
    ('New Zealand, property', 'Trade Me', 'Trade Me, realestate.co.nz or OneRoof', 0, 1, "Trade Me offer document, 2011: market leader in property classifieds; the three sites' claims for 2025 use measures that cannot be compared"),
    ('United Kingdom, cars', 'Auto Trader', 'Auto Trader', 0, 0, 'Auto Trader, 2009: 10.3m unique users a month; Auto Trader, 2022 and 2026: more than 75% of the time spent on UK automotive websites'),
    ('United States, cars', 'Autotrader.com', 'CarGurus', 1, 0, 'comScore: Autotrader the most traffic of third-party car shopping sites for 19 months to Feb 2017 (Autotrader); comScore, Mar 2018: CarGurus the most visited (CarGurus). eBay Motors had the largest audience in 2005-06 (Nielsen)'),
    ('Australia, cars', 'carsales', 'carsales', 0, 0, "Nielsen, Dec 2010: carsales Australia's number one automotive website, 3.94m unique visitors (carsales half-year report); CAR Group 2025"),
    ('Germany, cars', 'mobile.de', 'mobile.de', 0, 0, 'Horizont, 2009: mobile.de the market leader of online vehicle marketplaces; Semrush, 2026: mobile.de 30.0m monthly visits, AutoScout24 9.5m'),
    ('France, cars', 'La Centrale', 'La Centrale or leboncoin', 0, 1, 'Clubic, 2025: La Centrale first among car classifieds sites, leboncoin, a general site, ahead of it in audience'),
    ('Sweden, cars', 'Blocket', 'Blocket', 0, 0, 'Schibsted, 2010; Vend Marketplaces annual report 2025'),
    ('Norway, cars', 'FINN', 'FINN', 0, 0, 'Schibsted, 2010; Vend Marketplaces annual report 2025'),
    ('Canada, cars', 'AutoTrader.ca', 'AutoTrader.ca or Kijiji Autos', 0, 1, 'each claims to be the largest (AutoTrader.ca: 26m monthly visits; Kijiji Autos: over 50m with the vehicle pages of kijiji.ca)'),
    ('New Zealand, cars', 'Trade Me', 'Trade Me', 0, 0, 'Trade Me offer document, 2011: market leader in motor classifieds; Trade Me media kit, Oct 2025'),
]
r += 3
r = section(pl, r, '4. Leaders of online property and car classifieds markets, 2010-2025',
            "How often the national leader of an online property or car classifieds market lost the lead, in 13 countries: the reference class for the fade of the excess margin (Assumptions section 11). The leader is the most visited site for that kind of listing. A market counts from 2010; an overtake counts only where a source documents it. Spain, Italy, the Netherlands and Switzerland for cars are left out: no source names their leader.", NPL) + 1
pl_inp = {}
for key, lab, v in (('first', 'First year observed', 2010), ('last', 'Last year observed', 2025)):
    put(pl, f'A{r}', lab); put(pl, f'E{r}', v, fmt='0', **({'fill': F_KEY} if key == 'first' else {'color': BLACK})); pl_inp[key] = f'$E${r}'; r += 1
put(pl, f'G{r - 2}', 'judgement: sources name the leader of most markets from about 2010', color=GREY, italic=True)
r += 1
for c, h in (('A', 'Market'), ('B', 'Leader around 2010'), ('E', 'Leader in 2025'), ('H', 'Times the leader was overtaken'), ('I', 'Leader in 2025 disputed (1 = yes)'), ('J', 'Years observed'), ('K', 'Sources')):
    put(pl, f'{c}{r}', h, bold=True, wrap=True)
r += 1
LD0 = r
for mk, l0, l1, k_, d_, src in LEADERS:
    put(pl, f'A{r}', mk); put(pl, f'B{r}', l0); put(pl, f'E{r}', l1)
    put(pl, f'H{r}', k_, fmt='0'); put(pl, f'I{r}', d_, fmt='0'); put(pl, f'J{r}', f'={pl_inp["last"]}-{pl_inp["first"]}+1', fmt='0')
    put(pl, f'K{r}', src, color=GREY); r += 1
LD1 = r - 1
r += 1
def lds(key, label, fx, fmt=PCT2, note_=''):
    global r
    put(pl, f'A{r}', label); put(pl, f'E{r}', fx, fmt=fmt); PLS[key] = f'Peer_History!$E${r}'
    if note_: put(pl, f'G{r}', note_, color=GREY, italic=True)
    r += 1
lds('lead_n', 'Markets observed', f'=COUNTA(A{LD0}:A{LD1})', '0')
lds('lead_k', 'Overtakes documented', f'=SUM(H{LD0}:H{LD1})', '0')
lds('lead_T', 'Market-years observed', f'=SUM(J{LD0}:J{LD1})', '0')
E_ = lambda k: PLS[k].split('!')[1]
lds('lead_h', 'Yearly rate at which a leader lost the lead = overtakes / market-years', f'={E_("lead_k")}/{E_("lead_T")}', PCT2)
lds('lead_lo', '  80% confidence interval: lower end', f'=IF({E_("lead_k")}>0,CHIINV(0.9,2*{E_("lead_k")})/2/{E_("lead_T")},0)', PCT2,
    'exact interval for a rate of rare events counted over a time (Poisson distribution; Garwood, Biometrika, 1936): the rates whose chance of giving the count observed, or one further out, is 10%')
lds('lead_hi', '  higher end', f'=CHIINV(0.1,2*{E_("lead_k")}+2)/2/{E_("lead_T")}', PCT2)
lds('lead_hd', 'For comparison: the rate if each disputed market counted one overtake', f'=({E_("lead_k")}+SUM(I{LD0}:I{LD1}))/{E_("lead_T")}', PCT2)
r += 1
put(pl, f'A{r}', 'Each documented loss went to a company with a larger audience: Zillow, CarGurus and leboncoin, a general site. The companies of section 2 are all still listed, so that panel shows none of these losses.', color=GREY, italic=True)

# ================================================================== PEER HISTORY: 5. where the leaders of 2010 came from: the shift from print to the web
# The same markets one technology shift earlier, a row for each market of LEADERS in its order: (who started the leader of 2010, it came
# from a publisher of print classifieds, the advertisers set it up, the leading print medium was a national title for that one kind of
# listing, sources)
ORIGINS = [
    ('the four largest estate agency chains, 2000', 0, 1, 0, 'Rightmove, Our history: Countrywide, Connells, Halifax and Royal & Sun Alliance; Press Gazette, 11 May 2009: "In property classifieds, the winner isn\'t a publisher"'),
    ("the National Association of Realtors, the agents' trade body, 1996", 0, 1, 0, 'Inman, 3 Feb 2022: run under licence by RealSelect, later Homestore and Move'),
    ('a start-up of 1995', 0, 0, 0, 'ASX, "From garage startup to ASX giant": News Limited, a newspaper publisher, bought 44% in February 2001; the site of Fairfax, the leading publisher of property advertisements, was second (section 4)'),
    ('a start-up of 1998', 0, 0, 0, 'Scout24, About Scout24; ImmoScout24, Our milestones'),
    ('a start-up of 1992 on Minitel, the French videotex network', 0, 0, 0, 'Webmanagercenter, 9 Jul 2012: on the web from 1996; Euronext, listing notice, 2006'),
    ('a start-up of 2000', 0, 0, 0, 'idealista, Sobre nosotros'),
    ('a start-up of 2005', 0, 0, 0, 'Immobiliare.it, Chi siamo'),
    ("NVM, the estate agents' association, 2001", 0, 1, 0, 'Welingelichte Kringen, 2013: the newspaper publisher Wegener held 30% until it sold the stake to NVM'),
    ("the estate agents' associations, 1998", 0, 1, 0, 'Hemnet, Om Hemnet: with the newspapers Dagens Nyheter and Göteborgs-Posten as partners until 2012'),
    ('Schibsted and regional newspapers, 2000', 1, 0, 0, 'FINN, history; Adevinta, history: the newspapers of Norway pooled their classifieds in FINN.no AS'),
    ('Zürcher Kantonalbank, a bank, 2001', 0, 0, 0, 'Netzwoche; Comparis: the newspaper publishers Tamedia and Edipresse bought 14.5% each in 2004'),
    ("the Canadian Real Estate Association, the agents' trade body, 1996", 0, 1, 0, 'REALTOR.ca, About; CREA: launched as mls.ca'),
    ('a start-up of 1999', 0, 0, 0, 'Te Ara, the Encyclopedia of New Zealand; Trade Me, Our story: Fairfax, a newspaper publisher, bought it in 2006 for NZD700m'),
    ('Auto Trader, a magazine of car advertisements since 1977', 1, 0, 1, 'Auto Trader Group, Our history: first website 1996, last print edition June 2013'),
    ('Auto Trader, a magazine of car advertisements since 1973', 1, 0, 1, 'Cox Automotive, corporate fact sheet, 2018; Wikipedia, Autotrader.com: Cox Enterprises bought the magazine in 1988'),
    ('a start-up of 1997', 0, 0, 0, 'carsales, About us'),
    ('a start-up of 1996', 0, 0, 0, 'Autohaus, 2016: 20 Jahre mobile.de; Automotive Fleet, 2004: eBay bought it against bidders that included a consortium of publishers'),
    ('La Centrale, a magazine of car advertisements since 1969', 1, 0, 1, 'Wikipedia, Trader Classified Media: bought as a print title in 1990; Clubic, 2025'),
    ('a start-up of 1996', 0, 0, 0, 'Affärsvärlden; Vend, "An idea that started a movement": Schibsted, a newspaper publisher, bought it in December 2003'),
    ('Schibsted and regional newspapers, 2000', 1, 0, 0, 'FINN, history; Adevinta, history'),
    ('Auto Trader magazines of Trader Corporation', 1, 0, 1, 'Wikipedia, Trader Corporation; The Globe and Mail, June 2012: the magazines stopped in June 2012'),
    ('a start-up of 1999', 0, 0, 0, 'Te Ara, the Encyclopedia of New Zealand; Trade Me, Our story'),
]
assert len(ORIGINS) == len(LEADERS)
r += 3
r = section(pl, r, '5. Where the leaders of 2010 came from: the shift from print to the web',
            "The same 22 markets one technology shift earlier, when these advertisements moved from newspapers and magazines to websites: whether the site that led around 2010 came from a publisher of print classifieds, the leader of the old medium. Assumptions section 12 takes from it the chance that a leader loses the lead in a technology shift.", NPL) + 1
for c, h in (('A', 'Market'), ('B', 'Leader around 2010'), ('E', 'Started by'), ('H', 'From a publisher of print classifieds (1 = yes)'), ('I', 'Set up by the advertisers (1 = yes)'), ('J', 'Leading print medium was a national title for this one kind of listing (1 = yes)'), ('K', 'Sources')):
    put(pl, f'{c}{r}', h, bold=True, wrap=True)
r += 1
OR0 = r
for (mk, l0, *_), (who, p_, a_, s_, src) in zip(LEADERS, ORIGINS):
    put(pl, f'A{r}', mk); put(pl, f'B{r}', l0); put(pl, f'E{r}', who)
    put(pl, f'H{r}', p_, fmt='0'); put(pl, f'I{r}', a_, fmt='0'); put(pl, f'J{r}', s_, fmt='0'); put(pl, f'K{r}', src, color=GREY); r += 1
OR1 = r - 1
r += 1
lds('web_n', 'Markets observed', f'=COUNTA(A{OR0}:A{OR1})', '0')
lds('web_print', 'Leaders of 2010 that came from a publisher of print classifieds', f'=SUM(H{OR0}:H{OR1})', '0')
lds('web_adv', 'Leaders of 2010 that the advertisers had set up: estate agents or their associations', f'=SUM(I{OR0}:I{OR1})', '0')
lds('web_new', 'Leaders of 2010 that were new entrants', f'={E_("web_n")}-{E_("web_print")}-{E_("web_adv")}', '0')
lds('web_lost', 'Markets in which the lead passed from print publishers to others', f'={E_("web_n")}-{E_("web_print")}', '0')
lds('web_pl', 'Chance that the leader of the old medium lost the lead = (markets lost + 1) / (markets + 2)', f'=({E_("web_lost")}+1)/({E_("web_n")}+2)', PCT,
    "Laplace's rule of succession: from s events in n trials the chance is estimated as (s + 1) / (n + 2), which stays off 0% and 100% in a small sample (Laplace, 1814; Jaynes, Probability Theory, 2003, chapter 18)")
lds('web_sn', 'Markets whose leading print medium was a national title for this one kind of listing', f'=SUM(J{OR0}:J{OR1})', '0')
lds('web_sl', '  of which lost the lead', f'=SUM(J{OR0}:J{OR1})-SUMPRODUCT(J{OR0}:J{OR1},H{OR0}:H{OR1})', '0')
lds('web_ps', '  chance that such a leader lost the lead = (lost + 1) / (markets + 2)', f'=({E_("web_sl")}+1)/({E_("web_sn")}+2)', PCT)
lds('web_rate', 'For comparison with section 4: the chance in all markets as a yearly rate over the fifteen years 1995-2010', f'=1-(1-{E_("web_pl")})^(1/15)', PCT2, '1 - (1 - chance) ^ (1 / 15)')
r += 1
put(pl, f'A{r}', 'Each print leader that kept the lead was a national title for one kind of listing (Auto Trader in three countries, La Centrale) or a company in which the newspapers of a country pooled their classifieds (FINN). No newspaper kept the lead on its own, and US newspapers lost 70% of their classified revenue between 2000 and 2009 (Newspaper Association of America, via Poynter, 1 Feb 2010).', color=GREY, italic=True)

# ================================================================== ASSUMPTIONS: 11. the fade of the excess operating margin
r = INS_R
esub('11. Fade of the excess operating margin', "The operating margin above that of an ordinary company shrinks by a share f every year from 2028E: a yearly chance f of losing the lead, and the excess with it, leaves the same margin on average. f is the rate at which leaders of online property and car classifieds lost the lead (Peer_History section 4). The period of excess returns is the competitive advantage period of Mauboussin and Johnson (Financial Management, 1997).")
erow('lead_h', 'Yearly rate at which leaders of national online property and car classifieds lost the lead, 2010-2025', f'={PLS["lead_h"]}', PCT2, 'overtakes documented / market-years observed (Peer_History section 4)')
erow('lead_lo', '  80% confidence interval: lower end', f'={PLS["lead_lo"]}', PCT2)
erow('lead_hi', '  higher end', f'={PLS["lead_hi"]}', PCT2)
r += 1
hdr3()
erow('fade_f', 'Fade of the excess operating margin a year, from 2028E', (f'={at("lead_hi")}', f'={at("lead_h")}', f'={at("lead_lo")}'), PCT2,
     'Bear: the higher end of the interval; Base: the rate; Bull: the lower end. 2026E and 2027E keep the margin that the guidance gives', bold=True)
erow('fade_half', 'Years in which the excess margin halves = ln(2) / -ln(1 - f)', tuple(f'=LN(2)/-LN(1-{one(EV["fade_f"], s)})' for s in SCEN), NUM0)
for s in SCEN: GI[f'fade_{s}'] = loc(EV['fade_f'][s])     # the fade rate each scenario uses

# ================================================================== ASSUMPTIONS: 12. a technology shift
esub('12. A technology shift', "Section 11 counts losses of the lead in 2010-2025, when the place where a search for a home starts did not change. This section adds the chance that AI assistants become that place and that Rightmove then loses the lead, from the shift of the same markets from print to the web (Peer_History section 5). The scenarios leave the shift out; the simulation draws it.")
sect('Chance of the shift')
erow('tr_k', 'Earlier changes in where a search for a home or a car starts that moved the lead in these markets: the web', 1, '0', 'judgement; Peer_History section 5', fill=F_KEY)
erow('tr_n', 'Earlier changes of that kind: the web, search engines, social networks, smartphones, voice assistants', 5, '0',
     "judgement: Google showed property listings on its maps from 2009 and withdrew them in 2011 for lack of use; Facebook Marketplace stopped taking the listings of dealers' and agents' pages in 2023; the portals' own apps took the smartphone; voice assistants never carried listings", fill=F_KEY)
erow('tr_p', 'Chance that AI assistants become the place where a search starts = (changes that moved the lead + 1) / (changes + 2)', f'=({at("tr_k")}+1)/({at("tr_n")}+2)', PCT,
     "Laplace's rule of succession (Peer_History section 5 names the source)", bold=True)
r += 1
sect('Chance of losing the lead in it')
erow('tr_class', 'Chance that the leader of the old medium lost the lead in the shift from print to the web: all 22 markets', f'={PLS["web_pl"]}', PCT, 'Peer_History section 5')
erow('tr_spec', '  the markets whose leading print medium was a national title for one kind of listing', f'={PLS["web_ps"]}', PCT, 'Rightmove is a national site for one kind of listing, paid by the advertisers directly, as those titles were')
r += 1
hdr3()
erow('tr_loss', 'Chance that Rightmove loses the lead if the shift comes', (f'={at("tr_class")}', f'=AVERAGE({at("tr_class")},{at("tr_spec")})', f'={at("tr_spec")}'), PCT,
     'Bear: the chance in all markets; Bull: that of the national titles for one kind of listing; Base: the midpoint, since Rightmove has the features of those titles, but none of them faced a rival that answers the search itself', bold=True)
r += 1
sect('Timing')
erow('tr_y0', 'First year of the shift in the forecast', 2028, '0', 'model choice: guidance gives the margins of 2026E and 2027E', fill=F_KEY)
erow('tr_y1', 'Last year of the shift', RULE_END, '0', 'model choice: the shift to the web took about fifteen years, 1995-2010, and ChatGPT opened in November 2022', fill=F_KEY)
erow('tr_b4', 'Last year before the shift', f'={at("tr_y0")}-1', '0')
erow('tr_ny', 'Years of the shift', f'={at("tr_y1")}-{at("tr_y0")}+1', '0')
erow('tr_joint', 'Chance that Rightmove loses the lead to the shift by its last year = chance of the shift x chance of losing the lead in it (Base)', f'={at("tr_p")}*{one(EV["tr_loss"], "Base")}', PCT)
GI.update(tr_p=loc(EV['tr_p']), tr_loss=loc(EV['tr_loss']['Base']), tr_ny=loc(EV['tr_ny']), tr_b4=loc(EV['tr_b4']))

# ================================================================== MARKET HISTORY: Rightmove's multiples and returns, and interest rates
mh = wb.create_sheet('Market_History')
title(mh, 'Market history and interest rates', "Rightmove's P/E since 2007, alone and against Auto Trader, total shareholder returns, and the sensitivity of the share price and the DCF value to gilt yields.")
widths(mh, [31, 12, 13, 13, 13, 13, 13, 13, 12, 12, 12, 50])
MH = {}
r = top('Market_History') - 2
def hrow(key, label, val, fmt=NUM3, src='', bold=False, fill=None, unit=''):
    global r
    r += 1; MH[key] = f'$G${r}'
    put(mh, f'A{r}', label, bold=bold); put(mh, f'F{r}', unit, color=GREY)
    put(mh, f'G{r}', val, fmt=fmt, bold=bold, fill=fill)
    if src: put(mh, f'H{r}', src, color=GREY, italic=True)
def hsub(t, note=''):
    global r
    r = section(mh, r + 2, t, note, 12)
hsub("1. Rightmove's P/E at year-ends", 'Earnings yield = EPS / share price, set against the 10-year gilt yield. Share price and basic EPS in pence; figures before 2018 are divided by 10 for the share split of that year.')
r += 1
for j, h in enumerate(['Year', 'Share price at year-end', 'Basic EPS', 'P/E', 'Earnings yield', 'Yield of 10-year gilts', 'Earnings yield less gilt yield']):
    put(mh, f'{L(j + 1)}{r}', h, bold=True, wrap=True)
r += 1; OWN0 = r
YE = {int(x['year']): x for x in csv.DictReader(open(DATA_OUT + '/rmv_year_end_prices.csv'))}
OWNROW, OWNPX = {}, {}
for y in range(2007, 2026):
    x = YE[y]
    pxx = float(x['annual_report_close_p']) / (10 if y < 2018 else 1) if x['annual_report_close_p'] else float(x['yahoo_close_p_post_2018_split_basis'])
    e = hv('eps_basic_p', y) * 1000 / (10 if y < 2018 else 1)   # hv() returns thousands-to-millions scaled values; EPS is in pence
    OWNPX[y] = round(pxx, 3)
    put(mh, f'A{r}', str(y)); put(mh, f'B{r}', OWNPX[y], fmt=NUM); put(mh, f'C{r}', known('eps', y, round(e, 4)), fmt=NUM2); put(mh, f'D{r}', f'=B{r}/C{r}', fmt=MULT)
    put(mh, f'E{r}', f'=C{r}/B{r}', fmt=PCT); put(mh, f'F{r}', float(x['gilt10_year_end']) / 100, fmt=PCT2); put(mh, f'G{r}', f'=E{r}-F{r}', fmt=PCT)
    put(mh, f'H{r}', ('price: Rightmove annual report' if x['annual_report_close_p'] else 'price: Yahoo (not stated in the report)'), color=GREY, italic=True)
    OWNROW[y] = r; r += 1
OWNLAST = r - 1
put(mh, f'A{r}', 'Sources: year-end price from each annual report (2009-2025), Yahoo for 2007-08; basic EPS from annual results; 10-year gilt par yield on the last business day (Bank of England IUDMNPY). 2020 EPS was reduced by the fee discount of April to July 2020.', color=GREY, italic=True); r += 1
put(mh, f'A{r}', '4 Dec 2026, on LTM EPS'); put(mh, f'B{r}', inpv('price'), fmt=NUM); put(mh, f'C{r}', f'={lit(rv("eps", 2025))}-{lit(rv("eps", H25))}+{lit(rv("eps", H26))}', fmt=NUM2); put(mh, f'D{r}', f'=B{r}/C{r}', fmt=MULT)
put(mh, f'E{r}', f'=C{r}/B{r}', fmt=PCT); put(mh, f'F{r}', f'=Assumptions!{W["g10"]}', fmt=PCT2); put(mh, f'G{r}', f'=E{r}-F{r}', fmt=PCT)
put(mh, f'H{r}', 'LTM EPS = FY2025 - H1 2025 + H1 2026', color=GREY, italic=True)
OWN1 = r
hsub("2. Rightmove's P/E compared with Auto Trader's", "Auto Trader, the UK's largest online car marketplace, has the same subscription model. A ratio above 1 means a higher P/E for Rightmove. At each calendar year-end.")
r += 1
put(mh, f'A{r}', 'Auto Trader\'s year ends in March: calendar-year EPS = 1/4 of the year to that March + 3/4 of the year to the next. Basic EPS for both; both discounted fees in 2020.', color=GREY, italic=True); r += 1
for j, h in enumerate(['Year', 'Rightmove share price at year-end (pence)', 'Rightmove basic EPS (pence)', 'Rightmove P/E', 'Auto Trader share price at year-end (pence)', 'Auto Trader EPS, year to March (pence)', 'Auto Trader EPS, year to the next March (pence)', 'Auto Trader EPS, calendar year (pence)', 'Auto Trader P/E', "Rightmove's P/E divided by Auto Trader's", 'Yield of 10-year gilts']):
    put(mh, f'{L(j + 1)}{r}', h, bold=True, wrap=True)
r += 1
AT_EPS = {2016: 12.67, 2017: 15.64, 2018: 17.74, 2019: 21.00, 2020: 22.19, 2021: 13.24, 2022: 25.61, 2023: 25.01, 2024: 28.15, 2025: 31.66, 2026: 34.17}
AT_PX = {2016: 409.0, 2017: 352.8, 2018: 454.8, 2019: 594.6, 2020: 596.0, 2021: 740.0, 2022: 515.6, 2023: 721.4, 2024: 793.0, 2025: 586.4}
PHR0 = r
for y in range(2016, 2026):
    put(mh, f'A{r}', str(y))
    put(mh, f'B{r}', f'=B{OWNROW[y]}', fmt=NUM); put(mh, f'C{r}', f'=C{OWNROW[y]}', fmt=NUM2); put(mh, f'D{r}', f'=B{r}/C{r}', fmt=MULT)
    put(mh, f'E{r}', AT_PX[y], fmt=NUM); put(mh, f'F{r}', AT_EPS[y], fmt=NUM2); put(mh, f'G{r}', AT_EPS[y + 1], fmt=NUM2)
    put(mh, f'H{r}', f'=0.25*F{r}+0.75*G{r}', fmt=NUM2); put(mh, f'I{r}', f'=E{r}/H{r}', fmt=MULT); put(mh, f'J{r}', f'=D{r}/I{r}', fmt=NUM2)
    put(mh, f'K{r}', f'=F{OWNROW[y]}', fmt=PCT2)
    r += 1
PHR1 = r - 1
r -= 1
hrow('rel_avg', "Rightmove's P/E divided by Auto Trader's: mean of 2016-2025", f'=AVERAGE(J{PHR0}:J{PHR1})', NUM2)
hrow('rel_med', "Rightmove's P/E divided by Auto Trader's: median of 2016-2025", f'=MEDIAN(J{PHR0}:J{PHR1})', NUM2, bold=True)
hrow('rel_min', '  lowest', f'=MIN(J{PHR0}:J{PHR1})', NUM2)
hrow('rel_max', '  highest', f'=MAX(J{PHR0}:J{PHR1})', NUM2)
r += 2
put(mh, f'A{r}', "At the valuation date, on the EPS of 2026 (Rightmove: the analysts' consensus; Auto Trader: FY2026 as reported and the consensus for FY2027)", bold=True)
hrow('rmv_eps26', 'Rightmove EPS 2026, consensus (pence)', round(MKT['RMV.L'][6] * 100, 4), NUM2, src='analysts\' consensus collected by Modular Finance (Comps)')
hrow('rmv_pe26', 'Rightmove P/E on that EPS', f'=B{OWN1}/{MH["rmv_eps26"]}', MULT)
hrow('at_eps26', 'Auto Trader EPS, calendar year 2026 (pence)', f'=0.25*{AT_EPS[2026]}+0.75*{lit(round(MKT["AUTO.L"][6] * 100, 4))}', NUM2, src='0.25 x the 34.17p of FY2026 + 0.75 x the consensus for FY2027')
hrow('at_px', 'Auto Trader share price on the valuation date (pence)', MKT['AUTO.L'][1], NUM, src='Yahoo Finance, 4 Dec 2026 close (Comps)')
hrow('at_pe26', 'Auto Trader P/E on that EPS', f'={MH["at_px"]}/{MH["at_eps26"]}', MULT)
hrow('rel_now', "Rightmove's P/E divided by Auto Trader's at the valuation date", f'={MH["rmv_pe26"]}/{MH["at_pe26"]}', NUM2, bold=True)
hrow('v_at', 'Rightmove share price if that ratio were at its median of 2016-2025 (pence)', f'={MH["rel_med"]}*{MH["at_pe26"]}*{MH["rmv_eps26"]}', NUM0, bold=True,
    src='median ratio x Auto Trader P/E x Rightmove EPS 2026. The consensus for Rightmove is of underlying EPS, which is not exactly the basic EPS of the past years')
hrow('v_at_lo', '  at the lowest ratio of 2016-2025 (pence)', f'={MH["rel_min"]}*{MH["at_pe26"]}*{MH["rmv_eps26"]}', NUM0)
hrow('v_at_hi', '  at the highest ratio of 2016-2025 (pence)', f'={MH["rel_max"]}*{MH["at_pe26"]}*{MH["rmv_eps26"]}', NUM0)

hsub('3. Total shareholder returns', 'Total shareholder return with dividends reinvested, in local currency (Yahoo adjusted closes).')
r += 1
for j, h in enumerate(['Company', 'Price on 4 Dec 2026', 'Price 1 year ago, adjusted for dividends since', 'Price 3 years ago, adjusted for dividends since', 'Price 5 years ago, adjusted for dividends since', '1-year return', '3-year return', '5-year return', '5-year return, a year (CAGR)']):
    put(mh, f'{L(j + 1)}{r}', h, bold=True, wrap=True)
r += 1
# Prices 1, 3 and 5 years before, adjusted for dividends since (Yahoo Finance), and the FTSE All-Share's levels (FTSE Russell), read
# from the data folder, since their licences do not allow them to be passed on.
TR = [(nm, now, *LIC['past_prices'][nm]) for nm, now in (
    ('Rightmove', inpv('price')), ('Auto Trader', MKT['AUTO.L'][1]), ('REA Group', MKT['REA.AX'][1]), ('Scout24', MKT['G24.DE'][1]),
    ('Hemnet', MKT['HEM.ST'][1]), ('Swiss Marketplace Group', MKT['SMG.SW'][1]), ('CAR Group', MKT['CAR.AX'][1]),
    ('Baltic Classifieds Group', MKT['BCG.L'][1]), ('Zillow Group', MKT['Z'][1]), ('CoStar Group', MKT['CSGP'][1]))]
TR.append(('FTSE All-Share (price index)', *LIC['ftse_all_share']))
TR0 = r
for nm, now, a1, a3, a5 in TR:
    put(mh, f'A{r}', nm); put(mh, f'B{r}', now, fmt=NUM2)
    for col, v in [('C', a1), ('D', a3), ('E', a5)]:
        if v is not None: put(mh, f'{col}{r}', v, fmt=NUM2)
    put(mh, f'F{r}', f'=IF(N(C{r})>0,B{r}/C{r}-1,"")', fmt=PCT); put(mh, f'G{r}', f'=IF(N(D{r})>0,B{r}/D{r}-1,"")', fmt=PCT)
    put(mh, f'H{r}', f'=IF(N(E{r})>0,B{r}/E{r}-1,"")', fmt=PCT); put(mh, f'I{r}', f'=IF(N(E{r})>0,(B{r}/E{r})^(1/5)-1,"")', fmt=PCT)
    r += 1
put(mh, f'A{r}', 'Dates: 4 Dec 2025, 4 Dec 2023 and 3 Dec 2021 closes. FTSE All-Share is a price index (no dividends), so it understates the market\'s total return by the dividend yield, about 3-4% a year. Swiss Marketplace Group listed in Sep 2025.', color=GREY, italic=True)

y_, x1, x2 = f'Price_Data!G{B5Y}:G{BN}', f'Price_Data!H{B5Y}:H{BN}', f'Price_Data!K{B5Y}:K{BN}'
ya = f'Price_Data!J{B5Y}:J{BN}'
yL, x1L, x2L = f'Price_Data!G{B1}:G{BN}', f'Price_Data!H{B1}:H{BN}', f'Price_Data!K{B1}:K{BN}'
denL = f'(VARP({x1L})*VARP({x2L})-COVAR({x1L},{x2L})^2)'
den = f'(VARP({x1})*VARP({x2})-COVAR({x1},{x2})^2)'
hsub('4. Share price sensitivity to gilt yields', "Sensitivity of Rightmove's weekly returns to changes in the 10-year gilt yield, controlling for the FTSE All-Share, over 5 years and since 2006.")
hrow('b_y', 'Rightmove: change in share price when the yield of 10-year gilts rises by 1pp', f'=(VARP({x1})*COVAR({x2},{y_})-COVAR({x1},{x2})*COVAR({x1},{y_}))/{den}', PCT, 'two-factor regression solved with covariances: weekly return = a + b1 x FTSE All-Share return + b2 x change in yield; this is b2', bold=True)
hrow('b_m', '  its beta against the FTSE All-Share in the same regression (b1)', f'=(VARP({x2})*COVAR({x1},{y_})-COVAR({x1},{x2})*COVAR({x2},{y_}))/{den}', NUM2, unit='x')
hrow('b_y_auto', 'Auto Trader: change in share price when the yield of 10-year gilts rises by 1pp', f'=(VARP({x1})*COVAR({x2},{ya})-COVAR({x1},{x2})*COVAR({x1},{ya}))/{den}', PCT, 'for comparison')
hrow('b_y_simple', 'Rightmove: the same without the market factor', f'=SLOPE({y_},{x2})', PCT, src='regression of weekly returns on changes in yield alone')
hrow('corr_y', "Correlation of Rightmove's weekly returns with changes in yield", f'=CORREL({y_},{x2})', NUM2)
hrow('b_y_all', 'Rightmove: change in share price when the yield of 10-year gilts rises by 1pp, all weeks since listing (Mar 2006 - Dec 2026)', f'=(VARP({x1L})*COVAR({x2L},{yL})-COVAR({x1L},{x2L})*COVAR({x1L},{yL}))/{denL}', PCT,
     'the twenty years include falling yields (2008-2020) and rising yields (2022-23)')
hrow('b_m_all', '  its beta against the FTSE All-Share in the same regression', f'=(VARP({x2L})*COVAR({x1L},{yL})-COVAR({x1L},{x2L})*COVAR({x2L},{yL}))/{denL}', NUM2, unit='x')
hsub('5. Duration of the DCF value', 'Effective duration of the Base DCF value per share with respect to the WACC.')
for k, dlt in [('v_m100', -0.01), ('v_m50', -0.005), ('v_0', 0.0), ('v_p50', 0.005), ('v_p100', 0.01)]:
    wcell, gcell = f'({mv("wacc")}+({lit(dlt)}))', mv('g')
    fx = (f'=(SUMPRODUCT({mv("fcff", 2027, FC_END)},(1+{wcell})^(-{mv("t", 2027, FC_END)}))'
          f'+{mv("fcff", FC_END)}*(1+{gcell})/({wcell}-{gcell})/(1+{wcell})^{mv("t_tv")}+{mv("netcash")})/{mv("shares")}*100')
    hrow(k, f'Value per share with the WACC changed by {dlt * 100:+.1f}pp', fx, NUM, unit='pence')
hrow('dur', 'Duration: fall in the value per share for each 1pp by which the WACC rises', f'=-({MH["v_p100"]}-{MH["v_m100"]})/(2*0.01*{MH["v_0"]})/100', PCT, '(value at -1pp - value at +1pp) / (2 x value)', bold=True)
hrow('dur_mkt', 'For comparison: fall in the share price for each 1pp by which the gilt yield rises (section 4, 5 years)', f'=-{MH["b_y"]}', PCT, 'lower than the DCF figure: a rise in yields often comes with higher expected growth in prices and incomes')
hsub('6. Earnings yield against the 10-year gilt yield', "Regression of Rightmove's year-end earnings yield on the 10-year gilt yield, 2007-2025 (section 1), and the P/E and share price it implies at the gilt yield of the valuation date.")
ey = f'E{OWN0}:E{OWNLAST}'; gy = f'F{OWN0}:F{OWNLAST}'
hrow('ey_slope', 'Slope', f'=SLOPE({ey},{gy})', NUM2, unit='x')
hrow('ey_int', 'Intercept', f'=INTERCEPT({ey},{gy})', PCT)
hrow('ey_r2', 'R-squared', f'=RSQ({ey},{gy})', NUM2)
hrow('ey_now_fit', 'Fitted earnings yield at the gilt yield of the valuation date', f'={MH["ey_int"]}+{MH["ey_slope"]}*F{OWN1}', PCT, src='intercept + slope x gilt yield')
hrow('pe_fit', 'P/E at that earnings yield = 1 / earnings yield', f'=1/{MH["ey_now_fit"]}', MULT, unit='x')
hrow('px_fit', 'Share price at that P/E = P/E x LTM EPS', f'={MH["pe_fit"]}*C{OWN1}', NUM, unit='pence')
hrow('pe_now', 'P/E at the valuation date, on LTM EPS', f'=D{OWN1}', MULT, unit='x')
hsub("7. Homes sold and Rightmove's revenue", 'Whether Rightmove earns less in years in which fewer homes are sold. Agents pay for being listed and not for each sale, so the connection could be weak. Growth over the year before, 2007-2025.')
r += 1
for j, h in enumerate(['Year', 'Rightmove revenue (GBP m)', 'Growth of revenue', 'Homes sold in the UK (HMRC)', 'Growth of homes sold', 'Average rate of 2-year fixed mortgages', 'Used in the second correlation below (1 = yes)']):
    put(mh, f'{L(j + 1)}{r}', h, bold=True, wrap=True)
hm = {2006: 1670450, 2007: 1613810, 2008: 900200, 2009: 858350, 2010: 885770, 2011: 884790, 2012: 932480, 2013: 1074450, 2014: 1218750, 2015: 1229580, 2016: 1235020, 2017: 1220060,
      2018: 1191520, 2019: 1176870, 2020: 1045130, 2021: 1476050, 2022: 1258240, 2023: 1019470, 2024: 1102480, 2025: 1213850}
mr2 = {2006: 4.95, 2007: 5.84, 2008: 5.88, 2009: 4.24, 2010: 3.76, 2011: 3.34, 2012: 3.54, 2013: 2.68, 2014: 2.40, 2015: 1.92, 2016: 1.72, 2017: 1.46, 2018: 1.69, 2019: 1.59, 2020: 1.58, 2021: 1.45, 2022: 3.51, 2023: 5.31, 2024: 4.81, 2025: 4.29}
HZ0 = r + 1
for y in range(2006, 2026):
    r += 1
    put(mh, f'A{r}', str(y)); put(mh, f'B{r}', f'=Assumptions!{ICOL[y]}{REV}', fmt=NUM)
    put(mh, f'D{r}', hm[y], fmt=NUM0); put(mh, f'F{r}', mr2[y] / 100, fmt=PCT2)
    if y > 2006: put(mh, f'G{r}', 0 if y in (2020, 2021) else 1, fmt='0')
    if y > 2006:
        put(mh, f'C{r}', f'=B{r}/B{r - 1}-1', fmt=PCT); put(mh, f'E{r}', f'=D{r}/D{r - 1}-1', fmt=PCT)
HZ1 = r
r += 1
put(mh, f'A{r}', 'Sources: revenue from annual results (2008-09 include Holiday Lettings, a holiday-rental listings site Rightmove then owned); HMRC monthly property transactions (UK, residential); Bank of England IUMBV34.', color=GREY, italic=True)
hrow('corr_tx', 'Correlation of the growth of revenue with the growth of homes sold', f'=CORREL(C{HZ0 + 1}:C{HZ1},E{HZ0 + 1}:E{HZ1})', NUM2)
cx, ex_, gm = f'C{HZ0 + 1}:C{HZ1}', f'E{HZ0 + 1}:E{HZ1}', f'G{HZ0 + 1}:G{HZ1}'
nn = f'SUM({gm})'
hrow('corr_tx_ex20', 'The same without 2020 and 2021, when fees were cut for COVID-19 and then restored',
     f'=({nn}*SUMPRODUCT({gm},{cx},{ex_})-SUMPRODUCT({gm},{cx})*SUMPRODUCT({gm},{ex_}))/SQRT(({nn}*SUMPRODUCT({gm},{cx},{cx})-SUMPRODUCT({gm},{cx})^2)*({nn}*SUMPRODUCT({gm},{ex_},{ex_})-SUMPRODUCT({gm},{ex_})^2))', NUM2)
hrow('yrs_rev_down', 'Number of years in which revenue fell, 2007-2025', f'=COUNTIF(C{HZ0 + 1}:C{HZ1},"<0")', NUM0, '2009 (financial crisis) and 2020 (COVID fee discounts)')
hrow('yrs_tx_down', 'Number of years in which fewer homes were sold, 2007-2025', f'=COUNTIF(E{HZ0 + 1}:E{HZ1},"<0")', NUM0)
hsub("8. Discount rates in Zoopla's goodwill impairment tests", "The discount rate in the annual goodwill impairment tests of Zoopla's owner, a second view on the WACC of this model.")
r += 1
for j, h in enumerate(['Year-end', 'Zoopla discount rate', 'Before or after tax', 'Yield of 10-year gilts at year-end', 'Discount rate less gilt yield', 'Amount written off (impairment, GBP m)']):
    put(mh, f'{L(j + 1)}{r}', h, bold=True, wrap=True)
for y, dr, basis, g10, imp in [('2019 (Sep)', 0.085, 'after tax', 0.0049, 0), ('2021', 0.110, 'before tax', 0.0101, 0), ('2022', 0.132, 'before tax', 0.0380, 515.0),
                               ('2023', 0.127, 'before tax', 0.0362, 0), ('2024', 0.137, 'before tax', 0.0452, 0), ('2025', 0.131, 'before tax', 0.0447, 0)]:
    r += 1
    put(mh, f'A{r}', y); put(mh, f'B{r}', dr, fmt=PCT); put(mh, f'C{r}', basis); put(mh, f'D{r}', g10, fmt=PCT2); put(mh, f'E{r}', f'=B{r}-D{r}', fmt=PCT); put(mh, f'F{r}', imp, fmt=NUM)
r += 1
put(mh, f'A{r}', 'Source: Zephyr Midco 2 Ltd (Houseful/Zoopla owner) group accounts, Companies House. The 2019 gilt yield is the yield of September 2019.', color=GREY, italic=True)

# ---- long-run gilt yields and Bank Rate since 1900
hsub('9. Gilt yields and Bank Rate since 1900', 'The risk-free rate against history. Bank Rate is the Bank of England policy rate; each year\'s figure is the mean over that year.')
r += 1
for j, h in enumerate(['Decade', 'Yield of long gilts, mean', 'Bank Rate, mean', 'Number of years']): put(mh, f'{L(j + 1)}{r}', h, bold=True, wrap=True)
GL = list(csv.DictReader(open(DATA_OUT + '/gilt_bankrate_annual_1900_2026.csv')))
GA0 = r + 20
for k_, dec in enumerate(range(1900, 2030, 10)):
    rr = r + 1 + k_
    put(mh, f'A{rr}', f'{dec}s')
    put(mh, f'B{rr}', f'=AVERAGEIFS($J${GA0}:$J${GA0 + len(GL) - 1},$I${GA0}:$I${GA0 + len(GL) - 1},">="&{dec},$I${GA0}:$I${GA0 + len(GL) - 1},"<="&{dec + 9})/100', fmt=PCT2)
    put(mh, f'C{rr}', f'=AVERAGEIFS($K${GA0}:$K${GA0 + len(GL) - 1},$I${GA0}:$I${GA0 + len(GL) - 1},">="&{dec},$I${GA0}:$I${GA0 + len(GL) - 1},"<="&{dec + 9})/100', fmt=PCT2)
    put(mh, f'D{rr}', f'=COUNTIFS($I${GA0}:$I${GA0 + len(GL) - 1},">="&{dec},$I${GA0}:$I${GA0 + len(GL) - 1},"<="&{dec + 9})', fmt='0')
r = r + 1 + 13
hrow('g_lr_avg', 'Yield of long gilts, mean of 1900-2025', f'=AVERAGEIFS($J${GA0}:$J${GA0 + len(GL) - 1},$I${GA0}:$I${GA0 + len(GL) - 1},"<=2025")/100', PCT2)
hrow('g_lr_now', 'Yield of 10-year gilts (27 Nov 2026)', f'=Assumptions!{W["g10"]}', PCT2)
hrow('g_lr_pct', 'Part of the years 1900-2025 in which long gilts yielded more than that', f'=COUNTIFS($J${GA0}:$J${GA0 + len(GL) - 1},">"&{MH["g_lr_now"]}*100,$I${GA0}:$I${GA0 + len(GL) - 1},"<=2025")/COUNTIFS($I${GA0}:$I${GA0 + len(GL) - 1},"<=2025")', PCT,
     'compares the yield in the row above with the history')
put(mh, f'I{GA0 - 1}', 'Year', bold=True); put(mh, f'J{GA0 - 1}', 'Yield of long gilts (%)', bold=True); put(mh, f'K{GA0 - 1}', 'Bank Rate (%)', bold=True); put(mh, f'L{GA0 - 1}', 'Series and source', bold=True)
for k_, x in enumerate(GL):
    rr = GA0 + k_
    put(mh, f'I{rr}', int(x['year']), fmt='0', color=BLACK); put(mh, f'J{rr}', float(x['long_gilt_yield_avg_pct']), fmt=NUM2); put(mh, f'K{rr}', float(x['bankrate_avg_pct']), fmt=NUM2)
    put(mh, f'L{rr}', f"{x['series']}; {x['source']}", color=GREY)
r = max(r, GA0 + len(GL)) + 1

# ================================================================== LITIGATION (Newman v Rightmove)
lt = wb.create_sheet('Litigation')
title(lt, 'Newman v Rightmove: expected cost of the claim',
      "Jeremy Newman's collective action for the estate agents, letting agents and housebuilders that paid Rightmove's fees, alleging abuse of a dominant position through excessive fees (case 1771/7/7/26 at the CAT, the UK tribunal for such claims). Outcomes, probabilities and costs, from the claim documents, the hearing of 2-3 Nov 2026 and the 78 collective actions brought at the tribunal.")
widths(lt, [44, 12, 12, 12, 10] + [12] * 9)
LI = {}
r = top('Litigation') - 2
def lrow(key, label, val, fmt=PCT, src='', fill=None, bold=False, unit=''):
    global r
    r += 1; LI[key] = f'$F${r}'
    put(lt, f'A{r}', label, bold=bold); put(lt, f'E{r}', unit, color=GREY)
    put(lt, f'F{r}', val, fmt=fmt, fill=fill, bold=bold)
    if src: put(lt, f'G{r}', src, color=GREY, italic=True)
def lsub(t, note=''):
    global r
    r = section(lt, r + 2, t, note, 14)
lsub('The claim', 'How much is claimed, and for whom.')
lrow('claim', 'Amount claimed, with interest', 1600.0, NUM, 'claim filed 1 Apr 2026; CAT summary (16 Apr 2026): "in the region of GBP1.6 billion"; at the hearing the group was put at c.13,400 agents and developers; the claim asks that all of them are in it unless they leave (opt-out); Innsworth, a company that finances lawsuits, pays for it', unit='GBP m')
lrow('corp_share', 'Part of that amount that belongs to about 200 large companies', 0.33, PCT, 'hearing transcript Day 2: they hold roughly a third of the value; in a hybrid claim they would have to sign up')
lsub('Stage 1: certification', 'The tribunal first decides whether the claim may go ahead for the whole group (certification) and in what form: opt-out (everyone is in unless they leave), opt-in (only those who sign up) or a hybrid. Heard on 2-3 Nov 2026; no decision at the valuation date.')
lrow('p_cert', 'Probability that the claim is allowed to go ahead, in any form (opt-out, hybrid or opt-in)', 0.85, PCT, 'all 15 decided claims most like this one were allowed to go ahead, and 80% of all decided claims about abuse of a dominant position; Rightmove conceded that the claim suits a collective action; the Supreme Court made opt-out claims harder in Evans (a foreign-exchange claim against banks, Dec 2025)', fill=F_KEY)
lrow('p_out', '  if it is: probability of opt-out (every business that paid the fees is in unless it leaves)', 0.45, PCT, 'the hearing was mostly about the choice between opt-out and opt-in, so the narrower forms get 55% of the probability between them', fill=F_KEY)
lrow('p_hyb', '  if it is: probability of a hybrid (small businesses are in unless they leave, large companies must sign up)', 0.35, PCT, 'chair: "what are the chances of converting 13,500 of these sort of businesses ... to opt in?"', fill=F_KEY)
lrow('p_in', '  if it is: probability of opt-in (only businesses that sign up are in)', f'=1-{LI["p_out"]}-{LI["p_hyb"]}', PCT, 'what is left of 100%')
lrow('take_corp', 'Large companies that would sign up where they have to, as % of their part of the claim', 0.60, PCT, 'judgement: large firms with in-house legal teams and material claims', fill=F_KEY)
lrow('take_small', 'Small agents that would sign up where they have to, as % of their part of the claim', 0.10, PCT, 'judgement: 82% of the group have claims under GBP50k; a petition against Rightmove drew c.1,850 signatures (13% of the group)', fill=F_KEY)
lrow('eff_out', 'Amount left in the claim as % of the amount claimed: opt-out', '=1', PCT)
lrow('eff_hyb', 'Amount left in the claim as % of the amount claimed: hybrid', f'=(1-{LI["corp_share"]})+{LI["corp_share"]}*{LI["take_corp"]}', PCT)
lrow('eff_in', 'Amount left in the claim as % of the amount claimed: opt-in', f'={LI["corp_share"]}*{LI["take_corp"]}+(1-{LI["corp_share"]})*{LI["take_small"]}', PCT)
lsub('Stage 2: settlement or trial', 'Outcomes if the claim is certified.')
lrow('p_settle', 'Probability that the two sides settle before the trial is decided', 0.40, PCT, 'of the 11 claims at the CAT that went ahead and have ended, 4 were settled and 6 decided at trial', fill=F_KEY)
lrow('settle_pct', 'Payment in a settlement, as % of the amount left in the claim', 0.15, PCT, 'Merricks v Mastercard (card fees) 1.4%, Rodger v Google (app store developers) 17.5% of the top of the range, McLaren v MOL (car shipping) 65%', fill=F_KEY)
lrow('p_win', 'Probability that Rightmove loses if the case goes to trial', 0.20, PCT, 'those who brought the claim won 1 of 6 trials at the CAT; claims about excessive prices were lost in Le Patourel v BT (landline prices) and Neill v Sony (PlayStation Store, 17 Nov 2026, chaired by Ben Tidswell, who also chairs the Newman panel and chaired Kent v Apple)', fill=F_KEY)
lrow('dmg_pct', 'Damages that Rightmove pays if it loses, as % of the amount left in the claim', 0.40, PCT, 'Kent v Apple (App Store commission): 67% of the high claim value; tribunals usually accept less than is claimed', fill=F_KEY)
lrow('adv_costs', 'Legal costs of the other side that Rightmove pays if it loses at trial', 25.0, NUM, 'judgement: above the project costs of c.GBP21.7m quoted at the hearing', unit='GBP m', fill=F_KEY)
lsub('Defence costs, timing and tax', "Rightmove's own legal costs, the timing of each outcome and the tax relief on payments.")
lrow('yrs_nc', 'Years from the valuation date to the end of the case: claim stopped at stage 1', 0.4, NUM2, 'judgement: the decision is expected in H1 2027', unit='years', fill=F_KEY)
lrow('yrs_settle', 'Years from the valuation date to the end of the case: settlement', 3.0, NUM2, 'judgement: before the end of a trial; claims at the CAT that went ahead typically ended 4-5 years after they were filed (median), and this one was filed in Apr 2026', unit='years', fill=F_KEY)
lrow('yrs_trial', 'Years from the valuation date to the end of the case: decision at trial', 4.5, NUM2, 'judgement: claims that went ahead ended 61 months after they were filed (median), and this one was filed in Apr 2026', unit='years', fill=F_KEY)
def linp(key, k2=None):
    d = INP[key]; lrow(k2 or key, d['label'], d['val'], d['fmt'], d['src'], d['fill'], unit=d['unit']); placed(key, lt, LI[k2 or key])
linp('exc26_lo'); linp('exc26_hi')
lrow('def_rate', "Rightmove's own legal costs a year: the middle of the guided GBP4-7m for 2026", f'=AVERAGE({LI["exc26_lo"]},{LI["exc26_hi"]})', NUM, 'H1 2026 results; GBP2.3m spent in H1 2026', unit='GBP m')
lrow('def_nc', "Rightmove's own legal costs if the claim is stopped at stage 1 = costs a year x years", f'={LI["def_rate"]}*{LI["yrs_nc"]}', NUM, unit='GBP m')
lrow('def_settle', "Rightmove's own legal costs if it settles = costs a year x years", f'={LI["def_rate"]}*{LI["yrs_settle"]}', NUM, unit='GBP m')
lrow('def_trial', "Rightmove's own legal costs if the case goes to trial = costs a year x years", f'={LI["def_rate"]}*{LI["yrs_trial"]}', NUM, 'a year of preparing a trial costs more than a year of the first stage, so this figure is on the low side', unit='GBP m')
lrow('disc', 'Rate at which these later payments are discounted: the cost of debt before tax', f'=Assumptions!{W["kd"]}', PCT2, 'an amount that is owed is as certain as a debt, so it is discounted as one')
linp('tax')
lrow('tax_relief', 'Part of damages and settlement deductible for tax', 1.0, PCT, 'HMRC Business Income Manual BIM38510 and BIM38540: damages that arise from normal trading lower the taxed profit, penalties do not. Damages paid to customers are compensation, not a penalty')
lsub('Lower listing fees after a loss at trial', 'If the tribunal finds that the fees were too high, the model also lowers them afterwards, by the percentage found.')
for y in range(2020, 2026):
    lrow(f'fees{y}', f'Agency and New Homes revenue together, {y}', round(rv('rev_ea', y) + rv('rev_nh', y), 6), NUM, 'Rightmove annual report: revenue by segment' if y == 2020 else '', unit='GBP m')
lrow('aff_rev', 'Fees that the group paid in the years of the claim, 1 Apr 2020 - 1 Apr 2026 (Agency and New Homes revenue)',
     f'=0.75*{LI["fees2020"]}+SUM({LI["fees2021"]}:{LI["fees2025"]})+0.25*({mv("rev_ea", 2026)}+{mv("rev_nh", 2026)})',
     NUM, "years of the claim from the announcement of 2026 (Today's Conveyancer, Apr 2026)", unit='GBP m')
lrow('oc_claim', 'Part of those fees that the claim says was too much = amount claimed / fees', f'={LI["claim"]}/{LI["aff_rev"]}', PCT, "the claim starts from Rightmove's profit margins")
lrow('oc_found', 'Part of the fees that the tribunal would find too much if Rightmove loses = damages % x the percentage above', f'={LI["dmg_pct"]}*{LI["oc_claim"]}', PCT)
lrow('rem_pv', 'PV of lowering the listing fees by that percentage from the decision at trial on, after tax',
     f'={LI["oc_found"]}*(1-{LI["tax"]})*(SUMPRODUCT(({mv("t", 2027, FC_END)}>={LI["yrs_trial"]}-0.5)*({mv("ea_core", 2027, FC_END)}+{mv("rev_nh", 2027, FC_END)})*{mv("df", 2027, FC_END)})'
     f'+({mv("ea_core", FC_END)}+{mv("rev_nh", FC_END)})*(1+{mv("g")})/({mv("wacc")}-{mv("g")})/(1+{mv("wacc")})^{mv("t_tv")})',
     NUM, 'discounted at the WACC; if the fees stayed as they were, the same damages would arise again every year', unit='GBP m')
lrow('ev_base', 'Enterprise value, Base scenario', f'={mv("ev")}', NUM, '', unit='GBP m')
lrow('remedy', '  that PV as % of the enterprise value', f'={LI["rem_pv"]}/{LI["ev_base"]}', PCT)

lsub('Possible outcomes', 'Each row is one way the case could end, with its probability and its cost to Rightmove. The probabilities add up to 100%.')
r += 1
for j, h in enumerate(['Outcome', 'Probability', 'Cash paid: damages or settlement, and legal costs', 'PV of lower listing fees', 'Years from the valuation date', 'Total cost after tax, PV', 'Probability x cost']):
    put(lt, f'{L(j + 1)}{r}', h, bold=True, wrap=j > 0)
T0 = r + 1
leaves = []
def leaf(label, prob, cost_dmg, cost_def, yrs, remedy=False):
    global r
    r += 1
    put(lt, f'A{r}', label); put(lt, f'B{r}', prob, fmt=PCT)
    put(lt, f'C{r}', f'={cost_dmg}+{cost_def}', fmt=NUM)
    put(lt, f'D{r}', f'={LI["rem_pv"]}' if remedy else '=0', fmt=NUM)
    put(lt, f'E{r}', f'={yrs}', fmt=NUM2)
    # after-tax PV: damages relieved at tax_relief x tax; defence costs fully relieved; pricing impact is already an after-tax PV today
    put(lt, f'F{r}', f'=(({cost_dmg})*(1-{LI["tax_relief"]}*{LI["tax"]})+({cost_def})*(1-{LI["tax"]}))/(1+{LI["disc"]})^E{r}+D{r}', fmt=NUM)
    put(lt, f'G{r}', f'=B{r}*F{r}', fmt=NUM)
    leaves.append(r)
leaf('Claim stopped at stage 1', f'=1-{LI["p_cert"]}', '0', LI['def_nc'], LI['yrs_nc'])
for form, pk, ek in [('opt-out', 'p_out', 'eff_out'), ('hybrid', 'p_hyb', 'eff_hyb'), ('opt-in', 'p_in', 'eff_in')]:
    pc = f'{LI["p_cert"]}*{LI[pk]}'
    eff = f'{LI["claim"]}*{LI[ek]}'
    leaf(f'Goes ahead as {form}: settlement', f'={pc}*{LI["p_settle"]}', f'{eff}*{LI["settle_pct"]}', LI['def_settle'], LI['yrs_settle'])
    leaf(f'Goes ahead as {form}: Rightmove loses at trial', f'={pc}*(1-{LI["p_settle"]})*{LI["p_win"]}', f'{eff}*{LI["dmg_pct"]}+{LI["adv_costs"]}', LI['def_trial'], LI['yrs_trial'], remedy=True)
    leaf(f'Goes ahead as {form}: Rightmove wins at trial', f'={pc}*(1-{LI["p_settle"]})*(1-{LI["p_win"]})', '0', LI['def_trial'], LI['yrs_trial'])
T1 = r
r += 1
put(lt, f'A{r}', 'Total, and expected cost', bold=True); put(lt, f'B{r}', f'=SUM(B{T0}:B{T1})', fmt=PCT, bold=True)
put(lt, f'G{r}', f'=SUM(G{T0}:G{T1})', fmt=NUM, bold=True); LI['exp_pv'] = f'$G${r}'; LI['p_sum'] = f'$B${r}'
lsub('Results', 'Probability-weighted cost, deducted from the value per share.')
lrow('exp_pv2', 'Expected cost of the claim after tax, PV', f'={LI["exp_pv"]}', NUM, 'the probabilities x costs above, added up', unit='GBP m', bold=True)
lrow('per_share', 'Expected cost for each Rightmove share', f'={LI["exp_pv2"]}/Assumptions!{GI["sh_dil_ye"]}*100', NUM, '', unit='pence', bold=True)
lrow('pct_claim', '  as % of the amount claimed', f'={LI["exp_pv2"]}/{LI["claim"]}', PCT)
linp('price')
lrow('pct_mcap', '  as % of market capitalisation', f'={LI["exp_pv2"]}/({LI["price"]}/100*Assumptions!{GI["sh_dil_ye"]})', PCT)
lrow('p_loss', 'Probability that the case goes to trial and Rightmove loses', f'=SUMPRODUCT((B{T0}:B{T1})*(D{T0}:D{T1}>0))', PCT)
lrow('worst', 'Cost of the worst outcome, after tax, PV', f'=MAX(F{T0}:F{T1})', NUM, 'the claim goes ahead as opt-out and Rightmove loses at trial; lower listing fees included', unit='GBP m')
lrow('worst_x', '  as a multiple of the expected cost', f'={LI["worst"]}/{LI["exp_pv2"]}', MULT, unit='x')
lrow('worst_ps', '  for each share', f'={LI["worst"]}/Assumptions!{GI["sh_dil_ye"]}*100', NUM, unit='pence')
lrow('p_over100', 'Probability that the claim costs more than GBP100m (after tax, PV)', f'=SUMPRODUCT((B{T0}:B{T1})*(F{T0}:F{T1}>100))', PCT)
lrow('claim_ps', 'For comparison: the whole GBP1.6bn claimed, for each share, before tax', f'={LI["claim"]}/Assumptions!{GI["sh_dil_ye"]}*100', NUM, unit='pence')
r += 2
put(lt, f'A{r}', 'The worst outcome is a claim that goes ahead as opt-out and that Rightmove loses at trial, after which its listing fees also fall.', color=GREY, italic=True)

# ================================================================== TAKEOVER: the chance and the price of a bid, then the deals behind them
ma = wb.create_sheet('Takeover')
title(ma, 'Takeover bid: past takeovers, probability and price',
      "What buyers paid for similar companies, the probability and price of a takeover bid for Rightmove, and what the chance of one adds to the value per share. Sachem Head Capital Management, a US activist hedge fund, disclosed 5.96% on 11 Sep 2026, held through CFDs; Reuters reported on 13 Nov 2026 that it held about 9% and was pressing for a sale.")
widths(ma, [44, 11, 10, 14, 11, 10, 10, 10, 10, 9, 9, 9, 10, 10, 10, 10, 10, 80, 60, 80])
M = {}
r = top('Takeover') - 2
def mrow(key, label, val, fmt=PCT, src='', fill=None, bold=False, unit=''):
    global r
    r += 1; M[key] = f'$F${r}'
    put(ma, f'A{r}', label, bold=bold); put(ma, f'E{r}', unit, color=GREY)
    put(ma, f'F{r}', val, fmt=fmt, fill=fill, bold=bold)
    if src: put(ma, f'G{r}', src, color=GREY, italic=True)
def msub(t, note=''):
    global r
    r = section(ma, r + 2, t, note, 20)
r = section(ma, top('Takeover'), '1. Past takeovers of similar companies (millions of the deal currency)',
            'Multiples of free cash flow and premiums paid for whole companies. Deal terms: offer documents and announcements. Cash flows: the last full-year statement before each offer (column T).', 20)
deals = [
    # name, ann, ccy, type, EV, rev, ocf, capex, lease, nint, iocf, tax, prem, lead, basis, deal src, cf src
    ('ZPG (Zoopla) by Silver Lake', '2018-05', 'GBP', 'private equity', 2540, 244.5, 80.984, 7.100, 0, 5.852, 0, 0.19, 0.31, 'no',
     'year to September 2017 (the last annual figures before the offer); 31% premium to the undisturbed price', 'Silver Lake Rule 2.7 announcement 11 May 2018',
     'ZPG full-year results FY2017, consolidated cash flow statement: operating cash flow 80,984k; PPE 1,215k + intangibles 5,885k; interest paid 5,899k in financing less interest received 47k in investing; no finance leases'),
    ('OnTheMarket by CoStar', '2023-10', 'GBP', 'company in the industry', 87, 35.0, None, None, None, None, None, None, 0.56, 'no',
     'made a loss, so it has no free cash flow multiple', 'CoStar Rule 2.7 announcement 19 Oct 2023', ''),
    ('Domain by CoStar', '2025-02', 'AUD', 'company in the industry', 3000, 391.1, 117.410, 37.143, 4.704, 11.883, 1, 0.30, None, 'no',
     'year to June 2024 (the last annual figures before the offer)', 'CoStar release 9 May 2025',
     'Domain Annual Report 2024, consolidated cash flow statement: net cash inflow from operating activities 117,410k after finance costs paid 13,419k and interest received 1,536k, so net interest paid is 11,883k; PPE and software 37,143k; lease principal 4,704k'),
    ('Rightmove: REA final proposal (rejected)', '2024-09', 'GBP', 'company in the industry', 6125, 364.3, 206.711, 3.346, 2.530, 0, 0, 0.25, 0.40, 'yes',
     'FY2023 figures; 781p including a 6p dividend, at REA\'s closing price on 27 Sep 2024; 40% premium to the undisturbed price of 556p (close on 30 Aug 2024)', 'REA Rule 2.4 announcements Sep 2024',
     'Rightmove Annual Report 2023: operating cash flow 206,711k; PPE 2,018k + intangibles 1,328k; lease principal 2,530k; no borrowings'),
    ('Adevinta by Permira/Blackstone', '2023-11', 'EUR', 'private equity', 14000, 1826, 467, 120, 22, 77, 1, 0.25, 0.53, 'yes',
     'FY2023; premium to the 3-month average share price before press reports of the offer', 'offer announcement 21 Nov 2023; Adevinta FY2023 results',
     'Adevinta 2023 consolidated financial statements (eBay 10-K/A exhibit 99.01, 29 May 2024): operating cash flow 467 after interest paid 84 and received 7; capex 120; lease payments 22'),
    ('idealista by Cinven', '2024-06', 'EUR', 'private equity', 2925, 259.4, None, None, None, None, None, None, None, 'yes', 'FY2023 (Spanish registry filings); cash flow not public', 'EQT and Cinven releases 28 Jun 2024', ''),
    ('Scout24 by Hellman & Friedman and Blackstone (lapsed)', '2019-02', 'EUR', 'private equity', 5700, 531.748, 207.468, 28.384, 0, 10.059, 0, 0.30, 0.27, 'yes',
     'FY2018 group including AutoScout24; 27% premium to the unaffected share price', 'Blackstone/Scout24 releases 15 Feb 2019; Reuters',
     'Scout24 Annual Report 2018 cash flow: operating cash flow 207,468k; intangibles 19,217k + PPE 9,167k; interest paid 10,062k in financing less interest received 3k (2019 report comparative)'),
    ('AutoScout24 by Hellman & Friedman', '2019-12', 'EUR', 'private equity', 2892, 235.0, None, None, None, None, None, None, None, 'yes', 'part of a larger group, with no cash flow statement of its own', 'Scout24 ad hoc release 17 Dec 2019', ''),
    ('Adevinta Spain by EQT', '2025-07', 'EUR', 'private equity', 2000, None, None, None, None, None, None, None, None, 'yes', 'part of a larger group, with no cash flow statement of its own', 'EQT release 21 Jul 2025; press', ''),
    ('Fotocasa/Habitaclia by Scout24', '2025-09', 'EUR', 'company in the industry', 153, 60.0, None, None, None, None, None, None, None, 'no', 'part of a larger group: only an estimate of its 2025 revenue is public', 'Scout24 release 18 Sep 2025', ''),
    ('Trade Me by Apax', '2018-12', 'NZD', 'private equity', 2740, None, None, None, None, None, None, None, 0.27, 'yes', 'premium to the 1-month average share price', 'Apax / Trade Me scheme implementation agreement 12 Dec 2018', ''),
    ('Trader Interactive (remaining 51%) by carsales', '2022-06', 'USD', 'company in the industry', 1897, 125, None, None, None, None, None, None, None, 'yes', 'private target: revenue only', 'carsales ASX announcement 27 Jun 2022; Eurazeo release', ''),
    ('PropertyGuru by EQT', '2024-08', 'USD', 'private equity', None, None, None, None, None, None, None, None, 0.52, 'yes', 'equity value about US$1.1bn', 'PropertyGuru / EQT releases 16 Aug 2024', ''),
    ('eBay Classifieds Group by Adevinta', '2020-07', 'USD', 'company in the industry', 9200, None, None, None, None, None, None, None, None, 'yes', 'US$2.5bn cash plus 540m Adevinta shares; no standalone statements', 'eBay 8-K exhibit 99.1, 21 Jul 2020', ''),
]
RMV23 = rmv_recon(2023)
PREC_REC = [
    ('ZPG (Zoopla) by Silver Lake', 48.087, 1.154 + 17.194, 7.647, sum([-0.047, 5.664, -1.540, 11.334, -1.563, 9.152, -1.015, -15.083]),
     'ZPG Annual Report 2017 cash flow statement: starts from profit before tax; finance income and costs, gain on a barter transaction, movement in contingent and deferred consideration 11.334, working capital, income tax paid'),
    ('Domain by CoStar', 50.204, 44.376, 4.448, sum([0.960, 0.991, 0.143, -0.233, 0.113, -11.243, 12.885, 1.888, 12.878]),
     'Domain Annual Report 2024 note 24A, reconciliation of net profit after income tax expense to net cash inflow from operating activities: net profit for the year; impairment 0.960, remeasurement of contingent consideration 0.991, disposals, other non-cash items, working capital, movement in tax balances 12.878'),
    ('Rightmove: REA final proposal (rejected)', RMV23['p0'], RMV23['da_cf'], RMV23['sbc_cf'], RMV23['adj'], 'Valuation sheet, 2023A'),
    ('Adevinta by Permira/Blackstone', -110, 447, 44, sum([108, 3, -54, -6, 0, -8, 78, 7, -84, 42]),
     'Adevinta 2023 consolidated financial statements (eBay 10-K/A exhibit 99.01, 29 May 2024): starts from profit before taxes of continuing and discontinued operations; adds back depreciation, amortisation and impairment losses together; associates 108, taxes paid, net interest expense and interest paid and received, other items and working capital'),
    ('Scout24 by Hellman & Friedman and Blackstone (lapsed)', 164.427, 66.093, 0, sum([54.045, -42.686, 15.440, -0.053, -1.635, -1.853, -4.302, -0.175, 11.024, -52.857]),
     'Scout24 Annual Report 2018 cash flow statement: earnings after tax; income tax expense, finance income and costs, equity-accounted investments, disposals, other non-cash items, working capital, provisions, income taxes paid; the statement has no separate share-based payments line'),
]
OCF_REP = {d[0]: d[6] for d in deals}     # the operating cash flow each statement reports
part(ma, 'Operating cash flow of the companies bought, calculated two ways', first=True)
r += 1; put(ma, f'A{r}', 'Calculated a second time from the profit each cash flow statement starts from; the table of takeovers uses the mean of the two.', color=GREY, italic=True)
r += 1
for j, h in enumerate(['Deal', 'Profit the cash flow statement starts from', 'Depreciation and amortisation', 'Share-based payments', 'Other items between that profit and operating cash flow',
                       'Operating cash flow calculated from profit', 'Operating cash flow as reported', 'Difference', 'Operating cash flow used: the mean of the two', 'Source']):
    put(ma, f'{L(j + 1)}{r}', h, bold=True, wrap=True)
RECROW = {}
for nm, p0, da, sbc, adj, src in PREC_REC:
    r += 1; RECROW[nm] = r
    put(ma, f'A{r}', nm)
    for col, v in (('B', p0), ('C', da), ('D', sbc), ('E', adj)):
        put(ma, f'{col}{r}', round(v, 3) if isinstance(v, float) else v, fmt=NUM)
    put(ma, f'F{r}', f'=SUM(B{r}:E{r})', fmt=NUM, bold=True)
    put(ma, f'G{r}', OCF_REP[nm], fmt=NUM)
    put(ma, f'H{r}', f'=G{r}-F{r}', fmt=NUM3)
    put(ma, f'I{r}', f'=(F{r}+G{r})/2', fmt=NUM, bold=True)
    put(ma, f'J{r}', src, color=GREY)
PREC_REC_ROWS = (r - len(PREC_REC) + 1, r)
assert {d[0] for d in deals if d[6] is not None} == set(RECROW)
part(ma, 'Takeovers')
r += 1
heads = ['Deal', 'Month announced', 'Currency', 'Buyer', 'EV', 'Revenue', 'Operating cash flow: the mean of the two calculations above', 'Capex', 'Lease principal', 'Net interest paid', 'Interest counted in operating cash flow (1 = yes)',
         'Tax rate', 'Unlevered FCF (before share-based payments)', 'EV / revenue', 'EV / unlevered FCF', 'Premium: offer versus the share price before it (column R names that price)', 'Market leader in its country or kind', 'Basis of figures', 'Deal source', 'Cash flow source']
for j, h in enumerate(heads):
    put(ma, f'{L(j + 1)}{r}', h, bold=True, wrap=True)
PD0 = r + 1
for i, d in enumerate(deals):
    rr = PD0 + i
    nm, ann, ccy, typ, ev, rev, ocf, capx, lea, nint, iocf, tax, prem, lead, basis, dsrc, csrc = d
    if nm in RECROW: put(ma, f'G{rr}', f'=I{RECROW[nm]}', fmt=NUM)
    for col, v, fmt in [('A', nm, None), ('B', ann, None), ('C', ccy, None), ('D', typ, None), ('E', ev, NUM0), ('F', rev, NUM), ('H', capx, NUM), ('I', lea, NUM),
                        ('J', nint, NUM), ('K', iocf, '0'), ('L', tax, PCT), ('P', prem, PCT), ('Q', lead, None), ('R', basis, None), ('S', dsrc, None), ('T', csrc, None)]:
        if v is not None: put(ma, f'{col}{rr}', v, fmt=fmt, color=GREY if col in 'RST' else None)
    put(ma, f'M{rr}', f'=IF(ISNUMBER(G{rr}),G{rr}-H{rr}-I{rr}-(1-K{rr})*J{rr}+J{rr}*(1-L{rr}),"")', fmt=NUM)
    put(ma, f'N{rr}', f'=IF(AND(N(E{rr})>0,N(F{rr})>0),E{rr}/F{rr},"")', fmt=MULT)
    put(ma, f'O{rr}', f'=IF(AND(N(E{rr})>0,N(M{rr})>0),E{rr}/M{rr},"")', fmt=MULT)
PD1 = PD0 + len(deals) - 1
r = PD1 + 2
PS = {}
Orng, Qrng, Prng, Nrng = f'O{PD0}:O{PD1}', f'Q{PD0}:Q{PD1}', f'P{PD0}:P{PD1}', f'N{PD0}:N{PD1}'
for lab, fx, key, isarr, fm in [('EV / unlevered FCF: median of all deals for which it is known', f'=MEDIAN(IF(ISNUMBER({Orng}),{Orng}))', 'med_all', True, MULT),
                                ('EV / unlevered FCF: median of the market leaders', f'=MEDIAN(IF(({Qrng}="yes")*ISNUMBER({Orng}),{Orng}))', 'med_lead', True, MULT),
                                ('EV / unlevered FCF: lowest and highest', f'=TEXT(MIN({Orng}),"0.0x")&" - "&TEXT(MAX({Orng}),"0.0x")', 'rng', False, None),
                                ('EV / unlevered FCF: number of deals for which it is known', f'=COUNT({Orng})', 'n_ef', False, '0'),
                                ('EV / revenue: median of all deals for which it is known', f'=MEDIAN(IF(ISNUMBER({Nrng}),{Nrng}))', 'med_evr', True, MULT),
                                ('Premium: median of the deals that disclosed one', f'=MEDIAN(IF(ISNUMBER({Prng}),{Prng}))', 'prem', True, PCT),
                                ('Premium: number of deals that disclosed one', f'=COUNT({Prng})', 'n_prem', False, '0')]:
    put(ma, f'A{r}', lab, bold=True)
    if isarr: arrf(ma, f'F{r}', fx, fm, bold=True)
    else: put(ma, f'F{r}', fx, fmt=fm, bold=True, align='right')
    PS[key] = f'$F${r}'; r += 1
r += 1
put(ma, f'A{r}', 'Rightmove value per share at these transaction multiples (which include a control premium)', bold=True); r += 1
def pv_(key, label, fx, fmt=NUM):
    global r
    put(ma, f'A{r}', label); put(ma, f'F{r}', fx, fmt=fmt); PS[key] = f'$F${r}'; r += 1
pv_('ufcf', 'Rightmove unlevered FCF before share-based payments, LTM to Jun 2026 (GBP m), calculated as for the companies bought', f'=Comps!{C_["ufcf"]}{RMR}')
pv_('v_all', 'Value per share at the median EV / unlevered FCF of all deals (pence)', f'=({PS["med_all"]}*{PS["ufcf"]}+Assumptions!{GI["netcash"]})/Assumptions!{GI["sh_dil_ye"]}*100')
pv_('v_lead', 'Value per share at the median EV / unlevered FCF of the market leaders (pence)', f'=({PS["med_lead"]}*{PS["ufcf"]}+Assumptions!{GI["netcash"]})/Assumptions!{GI["sh_dil_ye"]}*100')
pv_('v_rea', "Value per share at the EV / unlevered FCF of REA Group's 2024 proposal (pence)", f'=(O{PD0 + 3}*{PS["ufcf"]}+Assumptions!{GI["netcash"]})/Assumptions!{GI["sh_dil_ye"]}*100')
pv_('v_prem', 'Value per share from similar listed companies = mean of six peer-multiple values (Comps) x (1 + median premium) (pence)', f'=Comps!{CPV["v_mid"]}*(1+{PS["prem"]})')
pv_('trade_prem', 'For comparison: median EV / unlevered FCF of all deals versus that of the closest peers at the valuation date', f'={PS["med_all"]}/Comps!{C_["evf"]}{CPS["cl_med"]}-1', PCT)
r += 1
put(ma, f'A{r}', "Unlevered free cash flow, after capex, leases and tax and before interest, is used in place of EBITDA, since the companies bought differ in what they capitalise, rent and borrow. It is before share-based payments, as operating cash flow adds them back.", color=GREY, italic=True); r += 1
put(ma, f'A{r}', "Limitation: the five deals with a cash flow multiple were announced between May 2018 and February 2025, when 10-year gilts yielded 0.3% to 4.5% at year-ends, against 5.2% on the valuation date.", color=GREY, italic=True)

msub('2. Probability of a firm offer within two years', 'A firm offer binds the buyer (Rule 2.7 of the UK Takeover Code). The estimate starts from how often UK companies receive one, is raised for the activist investor and lowered for the small number of possible buyers.')
mrow('base_yr', 'UK-listed companies that receive an offer in a year, as % of all', 0.05, PCT, 'Travers Smith, "Public M&A Trends 2024": about 1 in 20')
mrow('base_2y', 'Probability of an offer within two years for a typical company = 1 - (1 - that percentage) ^ 2', f'=1-(1-{M["base_yr"]})^2', PCT)
mrow('act_mult', 'Factor for the activist investor, who makes an offer more likely', 3.0, NUM, 'Boyson, Gantchev and Shivdasani (Journal of Financial Economics, 2017): an offer within two years is 3-6 times more likely with one; the lower end is used', fill=F_KEY, unit='x')
mrow('buyer_adj', 'Factor for the small number of possible buyers, which makes an offer less likely', 0.6, NUM, 'judgement: CoStar (OnTheMarket) and Silver Lake (Zoopla) would be unlikely to be allowed to buy a rival, REA Group withdrew in 2024, and a leveraged buyer would have to finance the whole price (section 5)', fill=F_KEY, unit='x')
mrow('p_bid', 'Probability of a firm offer within two years = the three figures multiplied (at most 95%)', f'=MIN(0.95,{M["base_2y"]}*{M["act_mult"]}*{M["buyer_adj"]})', PCT, '', bold=True)
mrow('conv', 'For comparison: possible offers that became firm offers in the UK in 2025, as % of all (a possible offer is an approach made public under Rule 2.4)', 0.52, PCT, 'LexisNexis: 30 of 58')
msub('3. Assumed bid price', "Mean of two estimates: the undisturbed price plus the median premium of comparable takeovers, and REA Group's last 2024 proposal at REA's current share price.")
def minp(key, k2=None, label=None):
    d = INP[key]; mrow(k2 or key, label or d['label'], d['val'], d['fmt'], d['src'], d['fill'], unit=d['unit']); placed(key, ma, M[k2 or key])
minp('price_undist', 'undist', 'Undisturbed price: the share price on 10 Sep 2026, the last trading day before the activist investor Sachem Head Capital Management disclosed its stake')
mrow('prem', 'Median takeover premium to the undisturbed price', f'={PS["prem"]}', PCT, "section 1; median of the 7 takeovers with a disclosed premium (ZPG, OnTheMarket, REA's 2024 proposal, Adevinta, Scout24, Trade Me, PropertyGuru)")
mrow('bid_prem', 'First estimate = undisturbed price x (1 + premium)', f'={M["undist"]}*(1+{M["prem"]})', NUM, unit='pence')
mrow('rea_cash', "REA Group's last proposal of 2024 (rejected): cash for each Rightmove share", 346.0, NUM, 'REA announcement of a possible offer under Rule 2.4 of the Takeover Code, 27 Sep 2024', unit='pence')
mrow('rea_ratio', '  REA shares for each Rightmove share', 0.0417, NUM3, 'same announcement', unit='x')
mrow('rea_div', '  special dividend for each Rightmove share', 6.0, NUM, 'same announcement', unit='pence')
mrow('rea_px', 'Price of one REA share on the valuation date', MKT['REA.AX'][1], NUM2, 'Yahoo Finance, 4 Dec 2026 close (Comps)', unit='AUD')
mrow('audgbp', 'Exchange rate on the valuation date: AUD for 1 GBP', BOEFX['AUD'][0], NUM3, f'Bank of England daily spot rate {BOEFX["AUD"][1]}, 3 Dec 2026 (Comps)', unit='AUD')
mrow('rea_now', "Second estimate: what that proposal is worth at REA's share price on the valuation date", f'={M["rea_cash"]}+{M["rea_ratio"]}*{M["rea_px"]}/{M["audgbp"]}*100+{M["rea_div"]}', NUM, "cash + REA shares x REA price / exchange rate + dividend; it was worth 781p at REA's closing price on 27 Sep 2024", unit='pence')
mrow('bid', 'Assumed bid price = the mean of the two estimates', f'=AVERAGE({M["bid_prem"]},{M["rea_now"]})', NUM, '', unit='pence', bold=True)
msub('4. Value per share with and without a bid', 'A bid adds to the value only if it is above what the share is worth without one, since the board and the shareholders can turn down a lower price.')
mrow('standalone', 'Standalone value per share: Rightmove on its own', f'={mv("v_sa")}', NUM, 'Valuation sheet: the expected DCF value less the expected cost of the Newman claim', unit='pence')
mrow('ev_bid', 'Expected value considering a chance of a takeover bid', f'={M["p_bid"]}*MAX({M["bid"]},{M["standalone"]})+(1-{M["p_bid"]})*{M["standalone"]}', NUM, "probability x the higher of the assumed bid price and the standalone value + (1 - probability) x standalone value; a bid below the standalone value counts as refused", unit='pence', bold=True)
mrow('bid_uplift', '  how much the chance of a bid adds to the standalone value', f'={M["ev_bid"]}-{M["standalone"]}', NUM, unit='pence')
minp('price', 'px')
mrow('implied_p', 'Probability of a bid at which the expected value would equal the share price', f'=IF({M["bid"]}>{M["standalone"]},MAX(0,({M["px"]}-{M["standalone"]})/({M["bid"]}-{M["standalone"]})),"not applicable")', PCT, '(share price - standalone value) / (assumed bid price - standalone value), at least zero')
mrow('run_up', 'Share price on the valuation date versus the undisturbed price', f'={M["px"]}/{M["undist"]}-1', PCT)
mrow('implied_p_undist', 'The same probability if the share without a bid were worth only the undisturbed price', f'=MAX(0,({M["px"]}-{M["undist"]})/({M["bid"]}-{M["undist"]}))', PCT, 'treats the whole rise in the share price since 10 Sep 2026 as the expectation of a bid, so it overstates the probability')
_i0 = max(i for i, d_ in WKDATE.items() if d_ <= dt.date(2026, 9, 10))
mrow('ftas0', f'FTSE All-Share index: last weekly close before the disclosure ({WKDATE[_i0].day} {WKDATE[_i0]:%b %Y})', f'=Price_Data!C{B0 + _i0}', NUM, 'Yahoo Finance weekly close (Price_Data)', unit='index')
mrow('ftas1', f'FTSE All-Share index: last week in Price_Data ({WKDATE[BN - B0].day} {WKDATE[BN - B0]:%b %Y})', f'=Price_Data!C{BN}', NUM, 'Yahoo Finance weekly close (Price_Data)', unit='index')
mrow('ftas_move', 'Change of the whole UK market (FTSE All-Share) over the same period', f'={M["ftas1"]}/{M["ftas0"]}-1', PCT, 'last weekly close before the disclosure (4 Sep 2026) to the last week in Price_Data (27 Nov 2026)')
msub('5. Leveraged buyout analysis', 'Whether a private-equity buyer could pay the assumed bid price: entry at that price, Base scenario cash flows, exit after five years at the entry multiple.')
part(ma, 'Entry', first=True)
mrow('lbo_px', 'Entry price per share: the assumed bid price', f'={M["bid"]}', NUM, unit='pence')
mrow('lbo_eq_purchase', 'Equity purchase price', f'={M["lbo_px"]}/100*Assumptions!{GI["sh_dil_ye"]}', NUM, unit='GBP m')
mrow('lbo_fees', 'Transaction fees (assumed 2% of the equity price)', f'=0.02*{M["lbo_eq_purchase"]}', NUM, unit='GBP m')
mrow('lbo_ev', 'Total purchase price: equity, net debt and fees', f'={M["lbo_eq_purchase"]}-Assumptions!{GI["netcash"]}+{M["lbo_fees"]}', NUM, unit='GBP m')
mrow('lbo_cf', 'Free cash flow to the firm 2026E (after share-based payments)', f'={mv("fcff", 2026)}', NUM, unit='GBP m')
mrow('lbo_mult', 'Entry multiple of that cash flow', f'={M["lbo_ev"]}/{M["lbo_cf"]}', MULT, unit='x')
part(ma, 'Financing')
mrow('lev', 'Debt as a multiple of that cash flow', 8.0, MULT, 'typical leverage of subscription-software buyouts in 2025-26 (about 6x EBITDA, about 8x free cash flow for Rightmove)', fill=F_KEY, unit='x')
mrow('lbo_debt', 'Debt', f'={M["lev"]}*{M["lbo_cf"]}', NUM, unit='GBP m')
minp('sonia')
mrow('lbo_rate', 'Interest rate on the debt (SONIA + 4.5%)', f'={M["sonia"]}+0.045', PCT2, 'the 4.5% is an assumption for loans of this kind (unitranche or term loan B)')
mrow('lbo_eq', 'Sponsor equity', f'={M["lbo_ev"]}-{M["lbo_debt"]}', NUM, unit='GBP m')
part(ma, 'Exit after five years')
mrow('lbo_fcf', 'Free cash flow 2027E-2031E before interest (Base)', f'=SUM({mv("fcff", 2027, 2031)})', NUM, unit='GBP m')
minp('tax')
mrow('lbo_int', 'Interest over the five years, after tax', f'={M["lbo_rate"]}*(1-{M["tax"]})*5*({M["lbo_debt"]}-0.25*{M["lbo_fcf"]})', NUM, "on the debt at the start less a quarter of the five years' free cash flow, which stands for the average debt", unit='GBP m')
mrow('lbo_debt_exit', 'Debt left after five years', f'=MAX(0,{M["lbo_debt"]}-({M["lbo_fcf"]}-{M["lbo_int"]}))', NUM, unit='GBP m')
mrow('lbo_exit_ev', 'Exit enterprise value = entry multiple x 2031E free cash flow', f'={M["lbo_mult"]}*{mv("fcff", 2031)}', NUM, unit='GBP m')
mrow('lbo_exit_eq', 'Exit equity value = exit enterprise value - debt left', f'={M["lbo_exit_ev"]}-{M["lbo_debt_exit"]}', NUM, unit='GBP m')
mrow('lbo_moic', '  as a multiple of sponsor equity', f'={M["lbo_exit_eq"]}/{M["lbo_eq"]}', MULT, unit='x')
mrow('lbo_irr', 'Sponsor IRR over five years', f'=({M["lbo_exit_eq"]}/{M["lbo_eq"]})^(1/5)-1', PCT, 'buyout funds usually aim for 15-20% a year', bold=True)
r += 2
put(ma, f'A{r}', "Context: Sachem Head's campaigns usually end in board seats or a new chief executive, not a sale (exception: Whitbread's sale of Costa Coffee, 2018). Bids after activism complete 96% of the time (Boyson, Gantchev and Shivdasani).", color=GREY, italic=True)


# ================================================================== MONTE CARLO (fixed draws, so the workbook recalculates to the same answer every time)
import random as _rnd
NSIM = 1000
_rnd.seed(20261204)
DRAWS = [[_rnd.gauss(0.0, 1.0) for _ in range(6)] for _ in range(NSIM)]
_rnd7 = _rnd.Random(20261215)              # the fade of the excess margin, added later: its own seed keeps the six draws above
for row_ in DRAWS: row_.append(_rnd7.gauss(0.0, 1.0))
_rnd8 = _rnd.Random(20261223)              # the technology shift, added later, again from a seed of its own
_order = list(range(NSIM)); _rnd.Random(20261224).shuffle(_order)
for row_, k_ in zip(DRAWS, _order): row_ += [_rnd8.gauss(0.0, 1.0), (k_ + 0.5) / NSIM]     # the last one spreads the runs evenly over 0-1, so a chance p picks p of them
ND = len(DRAWS[0])                         # nine draws for each run
mc = wb.create_sheet('Monte_Carlo')
title(mc, 'Monte Carlo simulation of the value per share',
      f'1,000 valuations of the Base scenario, each with seven drivers drawn independently from normal distributions; their spreads are the standard errors of separate estimates on Assumptions. Each run also draws whether a technology shift comes and the chance of losing the lead in it (Assumptions section 12). The draws were generated once (Python random, four fixed seeds) and are stored as values, so the results do not change on recalculation.')
NY = len(EXPL)                     # simulated years 2027E..FC_END
widths(mc, [14, 12, 12, 12, 12, 12, 12, 12] + [9] * (3 * NY + 2) + [12] * 4 + [3] + [11] * ND)
MC = {}
r = top('Monte_Carlo')
def mrw(key, label, fx, fmt=NUM3, note_='', bold=False, fill=None):
    global r
    put(mc, f'A{r}', label, bold=bold); put(mc, f'G{r}', fx, fmt=fmt, bold=bold, fill=fill); MC[key] = f'$G${r}'
    if note_: put(mc, f'H{r}', note_, color=GREY, italic=True)
    r += 1
r = section(mc, r, 'The figures drawn at random', 'Base value and standard deviation of each of the seven drivers, then the technology shift; the last rows are constants used in every run.', 12) + 1
mrw('z', 'z-score of the 90th percentile of a normal distribution', f'={EV["z"]}')
mrw('p_start', 'ARPA growth, starting rate of the decay: standard deviation', f'={EV["sig_p"]}', PCT, "standard error of the regression of each year's ARPA growth on that of the year before (Assumptions section 5)")
mrw('k0', 'Decay rate k of ARPA growth: Base', f'={EV["k"]["Base"]}')
mrw('sd_k', 'Decay rate k: standard deviation', f'=ABS({EV["k_rmv"]["Base"]}-{EV["k_at"]["Base"]})/2', NUM3, 'half the difference between the rates of Rightmove and of Auto Trader (Assumptions section 5)')
mrw('g0', 'Terminal growth rate: Base', f'={EV["g_T"]["Base"]}', PCT)
mrw('sd_g', 'Terminal growth rate: standard deviation', f'=({EV["g_T"]["Bull"]}-{EV["g_T"]["Bear"]})/(2*{MC["z"]})', PCT, '(Bull - Bear) / (2 x z), since Bear and Bull stand for the 10th and 90th percentiles')
mrw('ea0', 'ARPA growth, starting rate of the decay: Base (Agency ARPA without Rental Services; the rate of 2027E, which is guided)', f'={EV["ea_start"]["Base"]}', PCT)
mrw('adv0', 'Growth of Agency advertisers a year: Base', f'={EV["adv_g"]["Base"]}', PCT)
mrw('sd_adv', 'Growth of Agency advertisers a year: standard deviation', f'={EV["br_sd"]}/SQRT(10)', PCT, note_='standard error of a ten-year mean = standard deviation of the yearly changes / sqrt(10)')
mrw('oth0', 'Other operating costs as % of revenue: Base', f'={EV["oth_pct"]["Base"]}', PCT)
mrw('sd_oth', 'Other operating costs as % of revenue: standard deviation', f'=({EV["oth_pct"]["Bear"]}-{EV["oth_pct"]["Bull"]})/(2*{MC["z"]})', PCT, note_='(Bear - Bull) / (2 x z)')
mrw('w0', 'WACC: Base', f'=Assumptions!{W["wacc"]}', PCT2)
mrw('sd_w', 'WACC: standard deviation', f'=SQRT(1/(1/Assumptions!{W["pb_var"]}+1/Assumptions!{W["se_ftas5"]}^2))*Assumptions!{W["erp"]}*(1-Assumptions!{W["dv"]})', PCT2, note_='standard deviation of the beta after the Vasicek adjustment x equity risk premium x equity as % of debt + equity')
mrw('f0', 'Fade of the excess operating margin a year: Base', f'=Assumptions!{GI["fade_Base"]}', PCT2)
mrw('sd_f', 'Fade a year: standard deviation', f'=(Assumptions!{GI["fade_Bear"]}-Assumptions!{GI["fade_Bull"]})/(2*{MC["z"]})', PCT2, note_='(Bear - Bull) / (2 x z); a draw below zero counts as no fade')
mrw('trp', 'Chance of a technology shift', f'=Assumptions!{GI["tr_p"]}', PCT, 'Assumptions section 12; the runs whose last draw is at or below it have the shift')
mrw('trl0', 'Chance that Rightmove loses the lead in a technology shift: Base', f'=Assumptions!{GI["tr_loss"]}', PCT)
mrw('sd_trl', 'Chance of losing the lead in a shift: standard deviation', f'=(Assumptions!{loc(EV["tr_loss"]["Bear"])}-Assumptions!{loc(EV["tr_loss"]["Bull"])})/(2*{MC["z"]})', PCT, note_='(Bear - Bull) / (2 x z); a draw is kept between 0% and 100%')
mrw('wp', 'Part of 2026E revenue that the drawn ARPA growth changes (Agency listings and New Homes)', f'=({mv("ea_core", 2026)}+{mv("rev_nh", 2026)})/{mv("rev", 2026)}', PCT)
mrw('wa', 'Part of 2026E revenue that the drawn growth of advertisers changes (Agency listings)', f'={mv("ea_core", 2026)}/{mv("rev", 2026)}', PCT)
mrw('rev26', 'Revenue 2026E (GBP m)', f'={mv("rev", 2026)}', NUM)
mrw('tax', INP['tax']['label'], inpv('tax'), PCT, note_=INP['tax']['src']); placed('tax', mc, MC['tax'])
mrw('px', INP['price']['label'] + ' (pence)', inpv('price'), NUM, note_=INP['price']['src']); placed('price', mc, MC['px'])
mrw('netcash', 'Net cash at 31 Dec 2026E (GBP m)', f'=Assumptions!{GI["netcash"]}', NUM)
mrw('shares', 'Diluted shares at 31 Dec 2026E (m)', f'=Assumptions!{GI["sh_dil_ye"]}', NUM)
mrw('t_tv', f'Years from the valuation date to 31 Dec {FC_END}', f'={mv("t_tv")}', NUM2)
r += 1
# Base anchors by year
def ycol(j): return L(7 + j)               # the columns of this table: 2027..FC_END -> G..AJ
put(mc, f'A{r}', 'Base scenario by year', bold=True)
for j, y in enumerate(EXPL): put(mc, f'{ycol(j)}{r}', ylab(y), bold=True, align='right')
r += 1
ANC = {}
for key, lab, fx, fm in [('g', 'revenue growth', lambda y: f'={mv("rev_g", y)}', PCT), ('m', 'FCF to the firm as % of revenue', lambda y: f'={mv("fcff_m", y)}', PCT),
                         ('t', 'years from the valuation date to 1 July of the year', lambda y: f'={mv("t", y)}', NUM2),
                         ('xs', 'operating margin above that of an ordinary company, before the fade', lambda y: f'={mv("xs", y)}', PCT),
                         ('left', 'part of that excess still left at the Base fade', lambda y: f'={mv("fade_left", y)}', PCT),
                         ('n', 'years after 2027, in which the excess margin fades', lambda y: f'={mv("rv_n", y)}', '0'),
                         ('trm', 'part of a technology shift completed by the end of the year (Assumptions section 12)', lambda y: f'={mv("tr_m", y)}', PCT),
                         ('af', f'part of the way to the steady state still to go: all to {RULE_END}E, then falling to none in {FC_END}E (Assumptions section 9)', None, PCT),
                         ('pb', 'ARPA growth = g + (starting rate - g) x exp(-k x years after 2027) x the part in the row above (Assumptions section 5)', None, PCT)]:
    put(mc, f'A{r}', lab)
    for j, y in enumerate(EXPL):
        if key == 'pb':
            fx_ = f'={MC["g0"]}+({MC["ea0"]}-{MC["g0"]})*EXP(-{MC["k0"]}*{y - 2027})*{ycol(j)}{ANC["af"]}'
        elif key == 'af':
            fx_ = f'=MIN(1,{left(y)})'
        else:
            fx_ = fx(y)
        put(mc, f'{ycol(j)}{r}', fx_, fmt=fm)
    ANC[key] = r; r += 1
r += 1
# result block placeholder rows (filled after the simulation table)
RES0 = r
r += 58
SIM_HDR = r
cols = ['Simulation', 'ARPA growth, starting rate', 'Decay rate k', 'Terminal growth rate', 'Growth of Agency advertisers', 'Other operating costs as % of revenue', 'WACC', 'Fade of the excess margin a year'] + [f'Revenue growth {y}' for y in EXPL] + [f'Revenue {y}' for y in EXPL] + [f'PV of FCF {y}' for y in EXPL] + ['PV of terminal value', 'Value per share without a technology shift (pence)', 'Chance of losing the lead in a shift', 'Shift in this run (1 = yes)', 'Change in value per share in a shift (pence)', 'Value per share (pence)', None] + ['Draw: ' + h for h in ('ARPA growth, starting rate', 'decay rate k', 'terminal growth rate', 'growth of Agency advertisers', 'other operating costs as % of revenue', 'WACC', 'fade of the excess margin', 'chance of losing the lead in a shift', 'whether a shift comes (0 to 1)')]
for j, h in enumerate(cols):
    if h: put(mc, f'{L(1 + j)}{r}', h, bold=True, wrap=True)
r += 1
SIM0 = r
def gcol(j): return L(9 + j)              # growth 2027..FC_END -> I..AL
def rcol(j): return L(9 + NY + j)         # revenue -> AM..BP
def pcol(j): return L(9 + 2 * NY + j)     # PV -> BQ..CT
TVC, VC = L(9 + 3 * NY), L(10 + 3 * NY)   # CU, CV
TLC, TIC, TDC, VFC = (L(11 + 3 * NY + k) for k in range(4))      # the technology shift: chance of losing the lead, whether it comes, the change in value, the value
def zcol(j): return L(16 + 3 * NY + j)    # the draws, after an empty column
def sim_row(rr, name, draws):
    """One valuation: the seven drawn drivers, revenue, the present values and the value per share without and with a technology
    shift, from the draws in the last nine columns."""
    zz = lambda j: f'${zcol(j)}{rr}'
    for j in range(ND):
        d = draws[j]
        put(mc, f'{zcol(j)}{rr}', d, fmt='0.0000', color=BLACK if d == 0 or isinstance(d, str) else None)
    put(mc, f'A{rr}', name, fmt='0', color=BLACK)
    put(mc, f'B{rr}', f'={MC["ea0"]}+{zz(0)}*{MC["p_start"]}', fmt=PCT)
    put(mc, f'C{rr}', f'=MAX(0.005,{MC["k0"]}+{zz(1)}*{MC["sd_k"]})', fmt=NUM3)
    put(mc, f'D{rr}', f'={MC["g0"]}+{zz(2)}*{MC["sd_g"]}', fmt=PCT2)
    put(mc, f'E{rr}', f'={MC["adv0"]}+{zz(3)}*{MC["sd_adv"]}', fmt=PCT2)
    put(mc, f'F{rr}', f'={MC["oth0"]}+{zz(4)}*{MC["sd_oth"]}', fmt=PCT2)
    put(mc, f'G{rr}', f'=MAX($D{rr}+0.02,{MC["w0"]}+{zz(5)}*{MC["sd_w"]})', fmt=PCT2)
    put(mc, f'H{rr}', f'=MAX(0,{MC["f0"]}+{zz(6)}*{MC["sd_f"]})', fmt=PCT2)
    # free cash flow as % of revenue: Base's, changed by the drawn other costs and the drawn fade. The operating margin moves by
    # excess x (part left at the drawn fade - part left at Base's) - the change in other costs x part left at the drawn fade
    fm = lambda j: (f'({ycol(j)}${ANC["m"]}+({ycol(j)}${ANC["xs"]}*((1-$H{rr})^{EXPL[j] - 2027}-{ycol(j)}${ANC["left"]})'
                    f'-($F{rr}-{MC["oth0"]})*(1-$H{rr})^{EXPL[j] - 2027})*(1-{MC["tax"]}))')
    for j, y in enumerate(EXPL):
        anc = f'{ycol(j)}$'
        pricing = f'($D{rr}+($B{rr}-$D{rr})*EXP(-$C{rr}*{y - 2027})*{anc}{ANC["af"]}-{anc}{ANC["pb"]})'
        put(mc, f'{gcol(j)}{rr}', f'={anc}{ANC["g"]}' + (f'+{MC["wp"]}*{pricing}' if y > 2027 else '') + f'+{MC["wa"]}*($E{rr}-{MC["adv0"]})*{anc}{ANC["af"]}', fmt=PCT)
        prev = MC['rev26'] if j == 0 else f'{rcol(j - 1)}{rr}'
        put(mc, f'{rcol(j)}{rr}', f'={prev}*(1+{gcol(j)}{rr})', fmt=NUM0)
        put(mc, f'{pcol(j)}{rr}', f'={rcol(j)}{rr}*{fm(j)}/(1+$G{rr})^{anc}{ANC["t"]}', fmt=NUM0)
    last = pcol(NY - 1)
    xe = f'({ycol(NY - 1)}${ANC["xs"]}-($F{rr}-{MC["oth0"]}))*(1-$H{rr})^{FC_END - 2027}*(1-{MC["tax"]})'     # the excess left in the last year, after tax
    put(mc, f'{TVC}{rr}', f'={rcol(NY - 1)}{rr}*(({fm(NY - 1)}-{xe})*(1+$D{rr})/($G{rr}-$D{rr})+{xe}*(1+$D{rr})*(1-$H{rr})/($G{rr}-((1+$D{rr})*(1-$H{rr})-1)))/(1+$G{rr})^{MC["t_tv"]}', fmt=NUM0)
    put(mc, f'{VC}{rr}', f'=(SUM({pcol(0)}{rr}:{last}{rr})+{TVC}{rr}+{MC["netcash"]})/{MC["shares"]}*100', fmt=NUM0, bold=name == 'all draws = 0')
    # a technology shift multiplies the excess left by 1 - chance of losing the lead x part of the shift completed, and the excess part of the terminal value by 1 - that chance
    anc_ = lambda key: f'${ycol(0)}${ANC[key]}:${ycol(NY - 1)}${ANC[key]}'
    put(mc, f'{TLC}{rr}', f'=MIN(1,MAX(0,{MC["trl0"]}+{zz(7)}*{MC["sd_trl"]}))', fmt=PCT)
    put(mc, f'{TIC}{rr}', f'=IF({zz(8)}<={MC["trp"]},1,0)', fmt='0')
    put(mc, f'{TDC}{rr}', f'=(SUMPRODUCT(${rcol(0)}{rr}:${rcol(NY - 1)}{rr}*({anc_("xs")}-($F{rr}-{MC["oth0"]}))*(1-$H{rr})^{anc_("n")}*(-${TLC}{rr}*{anc_("trm")})/(1+$G{rr})^{anc_("t")})'
                         f'-{rcol(NY - 1)}{rr}*{xe}*${TLC}{rr}*(1+$D{rr})*(1-$H{rr})/($G{rr}-((1+$D{rr})*(1-$H{rr})-1))/(1+$G{rr})^{MC["t_tv"]}/(1-{MC["tax"]}))*(1-{MC["tax"]})/{MC["shares"]}*100', fmt=NUM0)
    put(mc, f'{VFC}{rr}', f'={VC}{rr}+{TIC}{rr}*{TDC}{rr}', fmt=NUM0, bold=name == 'all draws = 0')
for i in range(NSIM + 1):          # row SIM0 is the zero-shock check
    sim_row(SIM0 + i, 'all draws = 0' if i == 0 else i, [round(x, 6) for x in DRAWS[i - 1]] if i else [0] * 8 + [1])     # a last draw of 1 is above any chance: no shift
SIM1 = SIM0 + NSIM
V0 = f'${VC}${SIM0 + 1}:${VC}${SIM1}'      # the values without a technology shift
V = f'${VFC}${SIM0 + 1}:${VFC}${SIM1}'     # the values
for k, (lab, f_) in enumerate((('Mean of the draws', 'AVERAGE'), ('Standard deviation of the draws', 'STDEV'))):
    put(mc, f'{VC}{SIM1 + 2 + k}', lab, align='right')
    for j in range(6): put(mc, f'{zcol(j)}{SIM1 + 2 + k}', f'={f_}({zcol(j)}{SIM0 + 1}:{zcol(j)}{SIM1})', fmt=NUM3)
put(mc, f'{VC}{SIM1 + 4}', 'expected 0 and 1; the sampling error of 1,000 draws is about 0.03 and 0.02', color=GREY, italic=True, align='right')
# one driver at a time: its draw at -z and at +z, every other draw at zero
DRIVERS = ['ARPA growth from 2028E (starting rate of its decay)', 'Decay rate k of ARPA growth', 'Terminal growth rate', 'Growth of Agency advertisers', 'Other operating costs as % of revenue', 'WACC', 'Fade of the excess margin a year']
put(mc, f'A{SIM1 + 6}', 'One driver at its 10th or 90th percentile, every other driver at Base', bold=True)
ONE = {}                                  # driver -> its two rows
for j, name_ in enumerate(DRIVERS):
    for k, sign in enumerate(('-', '')):
        rr_ = SIM1 + 7 + 2 * j + k
        sim_row(rr_, f'{name_}: {"10th" if k == 0 else "90th"} percentile', [f'={sign}{MC["z"]}' if q == j else 0 for q in range(7)] + [0, 1])
        ONE[j, k] = rr_
SHIFT_ROW = SIM1 + 7 + 2 * len(DRIVERS)
sim_row(SHIFT_ROW, 'A technology shift, every driver at Base', [0] * 8 + [0])      # a last draw of 0 is below any chance: the shift comes
# results
r = RES0
r = section(mc, r, 'Results', 'Distribution of the 1,000 values in pence per share, before the Newman claim and without a takeover bid. The mean is the expected DCF value on Valuation.', 12) + 1
mrw('chk', 'Check: the value with all draws at 0 less the Base DCF value per share (0 = pass)', f'={VC}{SIM0}-{mv("vps")}', NUM2)
mrw('chk_tr', 'Check: the change in value in a technology shift with all draws at 0 less that of Valuation (0 = pass)', f'={TDC}{SIM0}-{mv("tr_d")}', NUM2)
mrw('mean', 'Mean value: the expected DCF value', f'=AVERAGE({V})', NUM0, bold=True)
mrw('mean0', '  mean without a technology shift', f'=AVERAGE({V0})', NUM0)
mrw('n_tr', '  runs with a technology shift', f'=SUM(${TIC}${SIM0 + 1}:${TIC}${SIM1})', '0')
mrw('d_tr', '  mean change in value per share in those runs', f'=IF({MC["n_tr"]}=0,0,SUMPRODUCT(${TIC}${SIM0 + 1}:${TIC}${SIM1},${TDC}${SIM0 + 1}:${TDC}${SIM1})/{MC["n_tr"]})', NUM0)
mrw('median', 'Median value', f'=MEDIAN({V})', NUM0, bold=True)
mrw('median0', '  median without a technology shift', f'=MEDIAN({V0})', NUM0)
mrw('sd', 'Standard deviation', f'=STDEV({V})', NUM0)
for p_ in (5, 10, 25, 75, 90, 95):
    mrw(f'p{p_}', f'{p_}th percentile', f'=PERCENTILE({V},{p_ / 100})', NUM0, bold=p_ in (10, 90))
mrw('p_above', 'Share of the 1,000 values above the share price', f'=COUNTIF({V},">"&{MC["px"]})/{NSIM}', PCT, bold=True)
mrw('mean_vs_px', 'Mean value versus the share price', f'={MC["mean"]}/{MC["px"]}-1', PCT)
mrw('swanson', "For comparison, without a technology shift: 30% x 10th percentile + 40% x median + 30% x 90th percentile", f'=0.3*PERCENTILE({V0},0.1)+0.4*{MC["median0"]}+0.3*PERCENTILE({V0},0.9)', NUM0, "Swanson's rule for the mean of a skewed distribution (Keefer and Bodily, Management Science, 1983)")
mrw('below_bear', 'Share of the 1,000 values below the Bear DCF value', f'=COUNTIF({V},"<"&{mv("vps", s="Bear")})/{NSIM}', PCT, 'Bear and Bull set every driver at its 10th or 90th percentile at once, a combination far less likely than one in ten when the drivers move independently')
mrw('above_bull', 'Share of the 1,000 values above the Bull DCF value', f'=COUNTIF({V},">"&{mv("vps", s="Bull")})/{NSIM}', PCT)
MC_V = f'Monte_Carlo!{V}'
mrw('v_shift', 'Value per share in a technology shift, every driver at Base', f'={VFC}{SHIFT_ROW}', NUM0, 'against the Base DCF value without one; the chance of losing the lead at its Base value')
r += 1
put(mc, f'A{r}', 'Value per share with one driver at its 10th or 90th percentile and every other driver at Base (pence)', bold=True); r += 1
for c, h in zip('ACDEFG', ('Driver', 'Driver at its 10th percentile', 'Driver at its 90th percentile', 'Value at the 10th percentile', 'Value at the 90th percentile', 'Difference')): put(mc, f'{c}{r}', h, bold=True, wrap=c != 'A', align=None if c == 'A' else 'right')
r += 1
SENS0 = r
for j, name_ in enumerate(DRIVERS):
    lo_, hi_ = ONE[j, 0], ONE[j, 1]; dcol = 'BCDEFGH'[j]; f_ = (PCT, NUM3, PCT2, PCT2, PCT2, PCT2, PCT2)[j]
    put(mc, f'A{r}', name_); put(mc, f'C{r}', f'={dcol}{lo_}', fmt=f_); put(mc, f'D{r}', f'={dcol}{hi_}', fmt=f_)
    put(mc, f'E{r}', f'={VC}{lo_}', fmt=NUM0); put(mc, f'F{r}', f'={VC}{hi_}', fmt=NUM0); put(mc, f'G{r}', f'=ABS(F{r}-E{r})', fmt=NUM0)
    r += 1
SENS1 = r - 1
r += 1
put(mc, f'A{r}', f'How many of the {NSIM:,} values fall into each band of 100p', bold=True); r += 1
put(mc, f'A{r}', 'Band of 100p, starting at (pence)', bold=True, wrap=True); put(mc, f'B{r}', 'Number of values', bold=True, wrap=True); put(mc, f'C{r}', 'Part of all values', bold=True, wrap=True); r += 1
HB0 = r
for b in range(200, 1300, 100):
    put(mc, f'A{r}', b, fmt=NUM0, color=BLACK)
    put(mc, f'B{r}', f'=COUNTIFS({V},">="&A{r},{V},"<"&(A{r}+100))' if b < 1200 else f'=COUNTIF({V},">="&A{r})', fmt='0')
    put(mc, f'C{r}', f'=B{r}/{NSIM}', fmt=PCT); r += 1
HB1 = r - 1
put(mc, f'A{r}', 'below 200'); put(mc, f'B{r}', f'=COUNTIF({V},"<200")', fmt='0'); r += 1
hist = BarChart(); hist.type = 'col'; hist.title = 'Value per share: number of the 1,000 values in each band of 100p'
hist.add_data(Reference(mc, min_col=2, min_row=HB0 - 1, max_row=HB1), titles_from_data=True)
hist.set_categories(Reference(mc, min_col=1, min_row=HB0, max_row=HB1))
hist.legend = None; hist.roundedCorners = False; hist.x_axis.delete = False; hist.y_axis.delete = False; hist.title.overlay = False
hist.height = 7; hist.width = 16; hist.y_axis.majorGridlines = gridlines()
mc.add_chart(hist, f'I{RES0 + 2}')
assert r < SIM_HDR, (r, SIM_HDR)

# ================================================================== BACKGROUND, then RESULTS: the company, the method and what each sheet holds; then, on a sheet of its own, the results
# Both sheets are laid out on small columns of one width, and a text takes as many of them as it needs as one merged cell, so that the
# name of a row is as wide as names are and not as wide as the longest label further down.
sm = wb.create_sheet('Background', 0)
SMW = 14                                  # columns of the sheet, seven of which are as wide as a text may be (MAX_COL): a name is in A:B and its text
widths(sm, [11.4] * SMW)                  # in C:I, a label in A:E, figures in F to I, a comment in H:N or J:N
put(sm, 'A1', 'Rightmove PLC (London Stock Exchange: RMV)', bold=True, size=16)
put(sm, 'A2', 'Equity valuation', bold=True, size=13)
put(sm, 'A3', f'Valuation date: {inpv("val_date").day} {inpv("val_date"):%B %Y}', italic=True)
def across(c0, c1, v, **k):
    """A text across columns c0 to c1 of row r."""
    put(sm, f'{c0}{r}', v, **k); sm.merge_cells(f'{c0}{r}:{c1}{r}')
def shead(text, *heads):
    """A heading, with the headers of the figures under it: value, against the share price, comment."""
    global r
    r += 2; subband(sm, r, text, SMW)
    for c, h in zip('FGH', heads):
        if h: put(sm, f'{c}{r}', h, bold=True, wrap=c == 'G', align='right' if c in 'FG' else None)
def ssub(t, first=False):
    """A named group inside a heading: an empty row, unless it opens the heading, then its name in bold."""
    global r
    r += 1 if first else 2
    across('A', 'E', t, bold=True)
def named(name, text, fill=None):
    global r
    r += 1; across('A', 'B', name, fill=fill); across('C', 'I', text)
def sline(label, fx, fmt=NUM, what='', bold=False, fill=None, versus=False):
    """A result: its value in column F, that value against the share price in column G, and what it is in column H."""
    global r
    r += 1
    across('A', 'E', label, bold=bold); put(sm, f'F{r}', fx, fmt=fmt, bold=bold, fill=fill)
    if bold and versus:
        for k in range(1, SMW + 1): sm.cell(r, k).border = TOTAL
    if versus: put(sm, f'G{r}', f'=F{r}/{PX}-1', fmt=PCT, bold=bold)
    if what: across('H', 'N', what, color=GREY, italic=True)
def linked(ref, sheet, text=None):
    """Make the text of a cell a link to a sheet, or to a row of this one."""
    sm[ref].hyperlink = Hyperlink(ref=ref, location=f"'{sheet}'!{text or 'A1'}", display=sm[ref].value)
    sm[ref].font = Font(name=FONT, color=LINK, bold=True, underline='single', size=10)
put(sm, 'A4', 'Go to the results'); linked('A4', 'Results')
r = 4
# The reader knows finance but not Rightmove, its market or the UK: Terms explains only what is specific to them or to this
# model, never basic finance.
shead('Background')
background = [('Rightmove', "Rightmove runs the UK's largest property portal (website and app). Consumers search its listings free of charge, while estate agents, letting agents and housebuilders pay to advertise; it has been listed on the London Stock Exchange since March 2006"),
              ('Business model', "Estate agents and letting agents (UK residential sales and rental brokers) pay a monthly subscription per branch, and housebuilders one per development, however many properties they list. Subscriptions are tiered into packages that differ in prominence, branding and tools: 35% of agency advertisers were on the top package, Optimiser Edge, at the end of 2025. At that date there were 16,385 agency branches and 2,887 developments; ARPA was GBP1,530 a month for Agency and GBP2,135 for New Homes (2025 annual report)"),
              ("Rightmove's revenue", "Revenue was GBP425.1m in 2025: Agency GBP304.7m (71.7%), New Homes GBP75.3m (17.7%) and Other GBP45.1m (10.6%: Commercial Property listings, mortgage fees from a partner lender, data services and third-party advertising). The underlying operating margin was 70%"),
              ("Rightmove's UK rivals", "Zoopla, owned by Silver Lake since 2018, and OnTheMarket, owned by CoStar Group since December 2023, are the other two UK portals. Rightmove took 78% of the three portals' combined revenue in 2025 (Peer_History)"),
              ('Most similar listed company', "Auto Trader, the UK's largest online car marketplace, runs the same model: dealers pay a monthly subscription per forecourt (sales site)"),
              ('Takeover attempt, 2024', "REA Group, operator of Australia's largest property portal, made four proposals to buy Rightmove in September 2024, the last worth about 781p a share. The board rejected all four and REA withdrew (Takeover)"),
              ('Activist investor, 2026', "Sachem Head Capital Management, a US activist hedge fund, disclosed a 5.96% interest on 11 September 2026. On 13 November 2026 Reuters reported that it held about 9% and was pressing for a sale (Takeover)"),
              ('Artificial intelligence', "Under 1% of Rightmove's traffic came from AI assistants in 2026; it opened an app inside ChatGPT in March 2026 and plans about GBP60m of investment in 2026-28, much of it in AI (company). The simulation gives a shift of search to AI assistants the chance that the record of earlier such changes suggests, and Rightmove a chance of losing the lead in it taken from the shift from print to the web (Assumptions section 12)"),
              ('Newman claim', "Jeremy Newman filed a GBP1.6bn opt-out collective action at the Competition Appeal Tribunal in April 2026 on behalf of the agents and housebuilders that paid Rightmove's fees, alleging abuse of a dominant position through excessive fees and the exclusion of rivals. Certification is pending (Litigation)")]
for a_, b_ in background: named(a_, b_)
shead('How the valuation works')
for a_, b_ in [('1. Forecast', f'An explicit forecast to {FC_END}. Base sets every driver at its central estimate; Bear and Bull set every driver at its 10th or 90th percentile at once. From {RULE_END + 1} every driver moves in a straight line to the steady state of the terminal value; from 2028 the excess operating margin fades at the rate at which leaders of online classifieds lost the lead'),
               ('2. Discounted cash flow', f'Free cash flow to the firm, after share-based payments and lease payments, is discounted at the WACC from 2027 with a mid-year convention, with a growing-perpetuity terminal value after {FC_END}. Net cash and diluted shares are taken at 31 December 2026'),
               ('3. Value per share', 'The expected DCF value, which is the mean of 1,000 simulations that draw seven drivers independently and a technology shift with its chance, less the expected after-tax cost of the Newman claim, plus the expected gain from a takeover bid above the standalone value'),
               ('4. Cross-checks', 'Trading multiples of 14 listed peers, precedent transactions, what the share price implies for growth, the discount rate and the loss of the lead, and APV and free cash flow to equity valuations')]:
    named(a_, b_)
shead('Terms')
terms = [
    ('Rightmove and its market', [
        ('Estate agent; letting agent', 'UK terms for a residential sales broker and a rental broker; letting agents often also manage the let'),
        ('Advertiser', 'a paying branch of an estate or letting agency, or a paying development of a housebuilder'),
        ('Branch', 'an office of an estate or letting agency; an agency with several offices pays Rightmove for each'),
        ('Development', 'a site on which a housebuilder builds and sells new homes; one subscription covers the whole site'),
        ('Package', "a tier of Rightmove's subscription. Higher tiers give more prominent listings and branding and more tools; Optimiser Edge is the top package for agents, Ascend for housebuilders"),
        ('ARPA', "monthly revenue per Agency or New Homes advertiser, averaged over the year (the company's definition)"),
        ('Agency; New Homes', "the two main revenue lines in Rightmove's reports: estate agents and letting agents, and housebuilders"),
        ('Rental Services', 'tenant referencing (checks on prospective tenants) and rent guarantee insurance, sold mainly to letting agents'),
        ('Commercial Property', 'listings of offices, shops and other business premises'),
        ('Mortgages', "fees from a partner lender for mortgages in principle (a lender's conditional statement of how much it would lend) that home buyers obtain on Rightmove"),
        ('Strategic Growth Areas', "the company's name for Rental Services, Commercial Property and Mortgages together"),
        ('Underlying operating profit', "the company's headline profit measure: operating profit before share-based payments, the Digital Services Tax and one-off costs")]),
    ('UK institutions and taxes', [
        ('DST', 'a UK tax of 2% on the UK revenue of large online marketplaces, search engines and social media above an allowance of GBP25m'),
        ('National insurance', 'a UK payroll tax paid by employers and employees'),
        ('Gilts; Bank Rate; SONIA', "UK government bonds; the Bank of England's policy rate; the sterling overnight benchmark rate on which bank loans are priced"),
        ('FTSE All-Share; FTSE 250', 'the broad UK equity index; the 250 largest UK-listed companies after the FTSE 100'),
        ('RNS; Companies House', "the London Stock Exchange's channel for regulatory announcements; the UK register where companies, Zoopla's owner included, file their accounts"),
        ('Firm offer; possible offer', 'under the UK Takeover Code, a firm offer (Rule 2.7) commits the bidder; a possible offer (Rule 2.4) is an approach made public before its terms are firm'),
        ('Undisturbed price', 'the share price before an approach or a stake became public, from which a takeover premium is measured'),
        ('CAT; opt-out collective action', 'the UK court for competition claims, collective actions included; a UK class action in which everyone in the defined class is included unless they opt out')]),
    ('This model', [
        ('FCF', 'free cash flow to the firm is after share-based payments, capital expenditure, capitalised development and lease payments, and before interest; free cash flow to equity is after net interest'),
        ('Consensus', "the mean of analysts' forecasts collected by Modular Finance for Rightmove's investor site"),
        ('Peers; closest peers', 'the 14 listed classifieds and marketplace companies on Comps; the seven most similar to Rightmove are the closest peers'),
        ('Standalone value', 'the value per share without a takeover, after the expected cost of the Newman claim'),
        ('Decay rate k', 'the yearly rate at which growth above the terminal growth rate shrinks, by the same share every year (Fama and French, Journal of Business, 2000); the half-life is ln(2) / k'),
        ('Fade of the excess margin', "the share of the operating margin above an ordinary company's that the model takes away every year from 2028, set from how often leaders of online classifieds markets lost the lead"),
        ('Blume and Vasicek adjustments', "two ways of moving a regression beta towards a prior: Blume one third of the way to 1, Vasicek towards the peers' mean, weighted by the precision of each"),
        ('Expected DCF value', 'the mean of the 1,000 simulated DCF values on Monte_Carlo, before the Newman claim and without a takeover bid')])]
for i_, (t_, group_) in enumerate(terms):
    ssub(t_, first=i_ == 0)
    for a_, b_ in group_: named(a_, b_)
shead('Sheets')
guide = [('Results', 'the value per share by each method, the range of each method with its chart, and figures of the Base scenario'),
         ('Valuation', f'the main sheet: financials 2015A-{FC_END}E, free cash flow, DCF, reverse DCF and cross-checks (Base scenario)'),
         ('Assumptions', 'every forecast driver with its sources and calculations, the share count and net cash at 31 December 2026, and the cost of capital'),
         ('Bear_and_Bull', 'the Valuation sheet for the Bear and Bull scenarios'),
         ('Monte_Carlo', 'a simulation of 1,000 runs of the Base value over seven uncertain drivers; its mean is the expected DCF value'),
         ('Comps', 'trading multiples of 14 listed peers, three regressions, and the values they imply for Rightmove'),
         ('Market_History', "Rightmove's P/E since 2007 and against Auto Trader, total shareholder returns, sensitivity to gilt yields, and gilt yields and Bank Rate since 1900"),
         ('Peer_History', 'Rightmove against its UK rivals since 2013, long-run growth and cash conversion of 11 peers, and ARPA growth against Auto Trader'),
         ('Takeover', '14 past takeovers of similar companies, the probability and price of a bid, and a leveraged buyout test'),
         ('Litigation', 'the Newman claim: possible outcomes, their probabilities and the expected cost'),
         ('Price_Data', 'share prices, indices and interest rates since 2006, and peer betas'),
         ('Line_Items', "each company's reported line names against the model's, and where lines are combined"),
         ('Checks', 'integrity checks, and the forecast against guidance and consensus')]
for a_, b_ in guide: named(a_, b_); linked(f'A{r}', a_)
shead('Colour code')
for name_, what, look in LEGEND.values(): named(name_, what, look)
shead('Notation')
for lab, what in [('Currencies', 'pounds sterling (GBP), Australian dollars (AUD), Swiss francs (CHF), euros (EUR), Norwegian kroner (NOK), New Zealand dollars (NZD), Swedish kronor (SEK), US dollars (USD)'),
                  ('m, bn, k', 'millions, billions, thousands'), ('p', 'pence (GBP 0.01)'),
                  ('2025A, 2026E', 'actual (reported) and estimated years'), ('x', 'a multiple, such as 18.0x, or multiplied by')]:
    named(lab, what)

# Results: a sheet of its own after Background.
rs = sm = wb.create_sheet('Results', 1)
widths(sm, [11.4] * SMW)
title(sm, 'Results', 'Value per share of Rightmove PLC in pence by each method, the range of each method, and figures of the Base scenario. Background describes the company and the method.')
r = top('Results') - 2
NEITHER = 'before the Newman claim, without a takeover bid'
shead('Value per share (pence)', 'Value', 'Versus share price', 'What it is')
sline('Share price', inpv('price'), what=INP['price']['src'])
PX = f'$F${r}'; placed('price', sm, PX)
for s_, outcome in zip(SCEN, ('every driver at its 10th percentile at once', 'every driver at its central estimate', 'every driver at its 90th percentile at once')):
    sline(f'DCF value: {s_} scenario', f'={mv("vps", s=s_)}', versus=True)
    put(sm, f'H{r}', f'="{outcome}; terminal growth rate "&TEXT(Assumptions!{GI["g_" + s_]},"0.0%")', color=GREY, italic=True)
sline('DCF value: Base scenario in a technology shift', f'={mv("v_tr")}', what='if AI assistants became the place where a search for a home starts, with the chance of losing the lead of Assumptions section 12; the three scenarios above leave the shift out', versus=True)
sline('Expected DCF value', f'={mv("v_pw")}', what=f'mean of 1,000 simulated values, each drawing seven drivers independently and, with the chance of Assumptions section 12, a technology shift (Monte_Carlo); {NEITHER}', bold=True, versus=True)
sline('  of which the chance of a technology shift', f'={mv("v_ai")}', what='the expected DCF value less the mean of the simulated values without a shift')
sline('  less: expected cost of the Newman claim', f'={mv("v_claim")}', what='probability-weighted, after tax, present value (Litigation)')
sline('Standalone value', f'={mv("v_sa")}', what='after the Newman claim, without a takeover bid', bold=True, versus=True)
sline('  probability of a takeover offer within two years', f'={mv("p_bid")}', PCT, 'firm offer under Rule 2.7 of the UK Takeover Code (Takeover)')
sline('  assumed price of a takeover offer', f'={mv("v_bid")}', what="mean of the undisturbed price plus the median precedent premium, and REA Group's 2024 proposal at REA's current share price (Takeover)", versus=True)
sline('Expected value considering a chance of a takeover bid', f'={mv("v_exp")}', what='after the Newman claim, with a chance of a takeover bid: the standalone value, raised by the chance of a bid above it; the board and shareholders would turn down a lower bid', bold=True, versus=True)
sline('Mean of six peer-multiple values', f'=Comps!{CPV["v_mid"]}', what=f'six trading-multiple valuations on Comps; {NEITHER}', versus=True)
sline('Median of the simulated values', f'=Monte_Carlo!{MC["median"]}', what=f'half of the 1,000 simulated values are below it; {NEITHER}', versus=True)
sline('Number of checks that fail', '=0', '0', '0 = every test passes; failing tests are marked CHECK on the Checks sheet'); CHECKS_CELL = f'F{r}'      # filled once the Checks sheet exists

r += 2; FF0 = r
subband(sm, r, 'Range of the value by method (pence per share)', SMW)
r += 1
for c, h in zip('FGHI', ('Lowest', 'Highest', 'Difference', 'Midpoint')): put(sm, f'{c}{r}', h, bold=True, align='right')
across('A', 'E', 'Method', bold=True); across('J', 'N', 'What gives the lowest and the highest value', bold=True)
gridcell = lambda i: f'Valuation!{L(3 + GRID_G.index(0.0))}{MR["Base"]["grid"] + 1 + i}'      # the sensitivity grid at the Base terminal growth rate and WACC step i
ff = [('DCF value: Bear to Bull scenario', 'every driver at its 10th or its 90th percentile at once', f'={mv("vps", s="Bear")}', f'={mv("vps", s="Bull")}'),
      ('DCF value, Base scenario: WACC 1pp higher or lower', 'the WACC 1pp higher and 1pp lower', f'={gridcell(GRID_W.index(0.010))}', f'={gridcell(GRID_W.index(-0.010))}'),
      ('Monte Carlo simulation', '10th and 90th percentiles of 1,000 runs', f'=Monte_Carlo!{MC["p10"]}', f'=Monte_Carlo!{MC["p90"]}'),
      ('Trading multiples: price / FCF', "closest peers' 25th and 75th percentiles, after share-based payments", f'=Comps!{CPV["v_pf_lo"]}', f'=Comps!{CPV["v_pf_hi"]}'),
      ('Trading multiples: EV / unlevered FCF', "closest peers' 25th and 75th percentiles, after share-based payments", f'=Comps!{CPV["v_ef_lo"]}', f'=Comps!{CPV["v_ef_hi"]}'),
      ('Trading multiples, regression-adjusted', 'lowest and highest of three regressions on growth and FCF margin', f'=Comps!{CPV["v_reg_lo"]}', f'=Comps!{CPV["v_reg_hi"]}'),
      ('Rightmove\'s P/E compared with Auto Trader\'s', 'lowest and highest ratio between the two at year-ends 2016-2025, applied to Auto Trader\'s present P/E and Rightmove\'s 2026E EPS', f'=Market_History!{MH["v_at_lo"]}', f'=Market_History!{MH["v_at_hi"]}'),
      ('Precedent transactions', 'lowest and highest of three methods on Takeover, control premium included', f'=MIN(Takeover!{PS["v_all"]},Takeover!{PS["v_lead"]},Takeover!{PS["v_prem"]})', f'=MAX(Takeover!{PS["v_all"]},Takeover!{PS["v_lead"]},Takeover!{PS["v_prem"]})'),
      ('Price of a takeover offer for Rightmove', 'the two values whose mean is the assumed price of an offer', f'=MIN(Takeover!{M["bid_prem"]},Takeover!{M["rea_now"]})', f'=MAX(Takeover!{M["bid_prem"]},Takeover!{M["rea_now"]})'),
      ('Share price over the last 52 weeks', '52-week closing low and high: ' + INP['lo52']['src'] + '; ' + INP['hi52']['src'], inpv('lo52'), inpv('hi52'))]
for lab, how, lo, hi in ff:
    r += 1
    across('A', 'E', lab); across('J', 'N', how); put(sm, f'F{r}', lo, fmt=NUM0); put(sm, f'G{r}', hi, fmt=NUM0)
    put(sm, f'H{r}', f'=G{r}-F{r}', fmt=NUM0); put(sm, f'I{r}', f'=AVERAGE(F{r}:G{r})', fmt=NUM0)
FF1 = r
ch = BarChart(); ch.type = 'bar'; ch.grouping = 'stacked'; ch.overlap = 100
ch.title = 'Value per share by method (pence)'
d1 = Reference(sm, min_col=6, min_row=FF0 + 1, max_row=FF1)   # low (invisible)
d2 = Reference(sm, min_col=8, min_row=FF0 + 1, max_row=FF1)   # width
ch.add_data(d1, titles_from_data=True); ch.add_data(d2, titles_from_data=True)
ch.set_categories(Reference(sm, min_col=1, min_row=FF0 + 2, max_row=FF1))
ch.series[0].graphicalProperties.noFill = True
ch.series[0].graphicalProperties.line.noFill = True
ch.series[1].graphicalProperties.solidFill = '2F5597'
ch.legend = None; ch.roundedCorners = False; ch.x_axis.delete = False; ch.y_axis.delete = False
ch.title.overlay = False
ch.y_axis.scaling.min = 300; ch.y_axis.scaling.max = 1200; ch.y_axis.majorUnit = 100
ch.x_axis.scaling.orientation = 'maxMin'
ch.y_axis.number_format = '0'; ch.y_axis.majorGridlines = gridlines()
ch.height = 13; ch.width = 24
sm.add_chart(ch, f'A{FF1 + 3}')
r = FF1 + 3 + 24                          # the chart is 13 cm high, 26 rows
shead('What the share price implies', 'Implied', 'Base scenario')
for lab, fx, base_fx, fm in [
        ('DCF value per share that the share price implies (pence)', f'={mv("px_dcf")}', f'={mv("vps")}', NUM),
        (f'Revenue growth a year 2026E-{RULE_END}E (CAGR) at which the DCF value equals it', f'={mv("rv_cagr10")}', f'={mv("rv_cagr10_s")}', PCT),
        ('WACC at which the DCF value equals it', f'={mv("iw")}', f'=Assumptions!{W["wacc"]}', PCT2),
        ('Fade of the excess margin a year at which the DCF value equals it', f'={mv("if")}', f'=Assumptions!{GI["fade_Base"]}', PCT2),
        ('Chance of a technology shift at which the expected value equals the share price', f'={mv("ip")}', f'=Assumptions!{GI["tr_p"]}', PCT)]:
    sline(lab, fx, fm); put(sm, f'G{r}', base_fx, fmt=fm)
across('H', 'N', 'each found with everything else as the model has it (Valuation, Market-implied expectations)', color=GREY, italic=True)
shead('Value per share with one driver at its 10th or 90th percentile (pence)', '10th', '90th')
for j, name_ in enumerate(DRIVERS):
    sline(name_, f'=Monte_Carlo!E{SENS0 + j}', NUM0); put(sm, f'G{r}', f'=Monte_Carlo!F{SENS0 + j}', fmt=NUM0)
across('H', 'N', 'every other driver at its Base value (Monte_Carlo)', color=GREY, italic=True)
shead('Base scenario in figures', 'Value')
for t_, rows_ in [('Revenue, margins and cash conversion', [
        ('Revenue 2025A (GBP m)', f'={mv("rev", 2025)}', NUM), ('Revenue 2026E (GBP m)', f'={mv("rev", 2026)}', NUM), ('Revenue 2030E (GBP m)', f'={mv("rev", 2030)}', NUM),
        (f'Growth of revenue a year, 2025A-{FC_END}E (CAGR)', f'={mv("rv_cagr_s")}', PCT),
        ('  growth at which the DCF value would equal the value the share price implies', f'={mv("rv_cagr")}', PCT),
        ('Underlying operating profit as % of revenue, 2026E', f'={mv("uop_m", 2026)}', PCT), (f'Underlying operating profit as % of revenue, {FC_END}E', f'={mv("uop_m", FC_END)}', PCT), (f'Operating profit as % of revenue, {FC_END}E, after the fade of the excess margin', f'={mv("ebit_m", FC_END)}', PCT),
        ('Free cash flow to the firm as % of operating profit, 2015A-2025A together', f'={mv("k_conv")}', PCT), ('Free cash flow to the firm as % of operating profit, 2027E', f'={mv("fcff_conv", 2027)}', PCT)]),
                  ('Cost of capital and terminal value', [('WACC', f'=Assumptions!{W["wacc"]}', PCT2), ('  cost of equity', f'=Assumptions!{W["ke"]}', PCT2),
        ('  beta (Vasicek-adjusted)', f'=Assumptions!{W["beta"]}', NUM2),
        ('  risk-free rate: 10-year gilt yield less the UK default spread', f'=Assumptions!{W["rf"]}', PCT2), (f'Terminal growth rate (g) of free cash flow after {FC_END}', f'=Assumptions!{GI["g_Base"]}', PCT),
        ('Terminal value as % of enterprise value', f'={mv("tv_share")}', PCT)]),
                  ('Net cash, market value and multiples', [('Net cash / (net debt) at 31 Dec 2026E (GBP m)', f'=Assumptions!{GI["netcash"]}', NUM), ('Market capitalisation on diluted shares at 31 Dec 2026E (GBP m)', f'={PX}/100*Assumptions!{GI["sh_dil_ye"]}', NUM0),
        ('Enterprise value by the DCF as a multiple of 2027E free cash flow to the firm', f'={mv("ev_fcf27")}', MULT), ('Equity value by the DCF as a multiple of 2027E free cash flow to equity', f'={mv("p_fcf27")}', MULT), ('DCF value per share as a multiple of 2027E underlying EPS', f'={mv("pe27")}', MULT)])]:
    ssub(t_, first=t_ == 'Revenue, margins and cash conversion')
    for lab, fx, fm in rows_: sline(lab, fx, fm)
shead('Cross-checks and comparisons', 'Value')
for lab, fx, fm in [
        ('Base value per share, free cash flow to equity method (pence)', f'={mv("fe_vps")}', NUM0), ('Base value per share, APV method (pence)', f'={mv("apv_vps")}', NUM0),
        (f'Base value per share if new investment after {FC_END} earned only the WACC (pence)', f'={mv("tv_alt_vps")}', NUM0),
        ('Monte Carlo: share of the 1,000 values above the share price', f'=Monte_Carlo!{MC["p_above"]}', PCT),
        ('Rightmove\'s P/E on 2027E profit versus the median of its closest peers', f'=Comps!{C_["pe"]}{CPS["rmv_vs"]}', PCT), ('Rightmove\'s price / FCF (after share-based payments) versus the median of its closest peers', f'=Comps!{C_["pfcfs"]}{CPS["rmv_vs"]}', PCT),
        ('Rightmove\'s EV / unlevered FCF (after share-based payments) versus the median of its closest peers', f'=Comps!{C_["evfs"]}{CPS["rmv_vs"]}', PCT),
        ('Rightmove\'s P/E divided by Auto Trader\'s, on 2026E EPS at the valuation date', f'=Market_History!{MH["rel_now"]}', NUM2), ('  the same at year-ends, median of 2016-2025', f'=Market_History!{MH["rel_med"]}', NUM2),
        ("Rightmove's share of the three UK portals' combined revenue, 2025", f'=Peer_History!{UKV["share25"]}', PCT)]:
    sline(lab, fx, fm)

# ================================================================== VALUATION, BEAR AND BULL: the models written out, now that every figure they refer to has its cell
ELSE.update(claim=f'Litigation!{LI["per_share"]}', p_bid=f'Takeover!{M["p_bid"]}', bid=f'Takeover!{M["bid"]}', ev_bid=f'Takeover!{M["ev_bid"]}', mc_mean=f'Monte_Carlo!{MC["mean"]}', mc_mean0=f'Monte_Carlo!{MC["mean0"]}')
va = wb.create_sheet('Valuation')
title(va, 'Financials and valuation, Base scenario',
      f'GBP m, years to 31 December. Base scenario: reported years 2015A-2025A and estimates to {FC_END}E, then free cash flow and the DCF valuation. Assumptions gives the source of each estimate.')
bb = wb.create_sheet('Bear_and_Bull')
title(bb, 'Bear and Bull scenarios',
      'GBP m, years to 31 December. The Valuation model with every driver at its 10th percentile (Bear) or its 90th (Bull); the actual years are the same in every scenario.')
for ws_ in (va, bb): widths(ws_, [72, 9] + [10] * len(YEARS))
for s in SCEN:
    if s != 'Base': band(bb, MODEL_TOP[s] - 1, f'{s} scenario', len(YEARS) + 2)
    build_model(s, wb[MS[s]], MODEL_TOP[s])

# ================================================================== LINE ITEMS: report labels behind every standardised line
_li = {}; exec(open(PEER_PY + '/line_item_labels.py').read(), _li)
li = wb.create_sheet('Line_Items')
title(li, 'Line items as reported and as named in the model',
      'For each figure, the line as the report prints it, the page, and what the model did with its name: same = kept; renamed = one printed line under the common name; unit = cents or pence converted; derived = several printed lines added (column D); unmatched = taken from the report by hand, its line not found again by a text search.')
widths(li, [28, 10, 30, 70, 44, 11, 70])
r = 4
r = section(li, r, 'A. Rightmove', "The names on the Valuation sheet beside those in Rightmove's annual financial report for 2025 (RNS, 27 Feb 2026).", 7) + 1
for j, h in enumerate(['Line in the model', '', '', 'Label as printed by Rightmove', '', 'What was done with the name']): put(li, f'{L(j + 1)}{r}', h, bold=True)
r += 1
for std, lab, how in _li['RMV']:
    put(li, f'A{r}', std); put(li, f'D{r}', lab); put(li, f'F{r}', how, color=GREY); r += 1
r += 1
r = section(li, r, 'B. Peers', 'Figures on Comps: the latest full year, and the balance sheet at the latest report.', 7) + 1
for j, h in enumerate(['Company', 'Ticker', 'Line in the model', 'Label as printed in the report', 'Document and page', 'What was done with the name', 'Reason for the model\'s name, or note']): put(li, f'{L(j + 1)}{r}', h, bold=True, wrap=True)
r += 1
NAMES = {p_['tk']: p_['name'] for p_ in PEERS}
LI0 = r
for tk, fld, lab, doc, how, note_ in _li['LTM']:
    put(li, f'A{r}', NAMES.get(tk, tk)); put(li, f'B{r}', tk); put(li, f'C{r}', _li['STD'].get(fld, fld)); put(li, f'D{r}', lab); put(li, f'E{r}', doc)
    put(li, f'F{r}', how, bold=how in ('derived', 'unmatched'))
    put(li, f'G{r}', note_ if note_ else (_li['WHY'].get(fld, '') if how in ('renamed', 'unit') else ''), color=GREY, italic=True); r += 1
LI1 = r - 1
r += 1
r = section(li, r, 'C. Long-run histories', 'Printed labels found for the figures of Peer_History section 2, by company and line, all years.', 7) + 1
for j, h in enumerate(['Company', 'Line in the model', '', 'Printed label(s) found, with the number of years', 'Years checked', 'Years matched to one printed line', 'Reason the other years are not matched']): put(li, f'{L(j + 1)}{r}', h, bold=True, wrap=True)
r += 1
KW = {'rev': r'revenue|sales|income|turnover', 'op': r'profit|ebit|income|earnings|operations', 'ni': r'profit|income|earnings', 'ocf': r'operat', 'capex': r'purchase|payment|acquisition|investment|capitali|development|property|intangible|plant',
      'lease': r'lease', 'intf': r'interest|finance|financial', 'sbc': r'share|stock|equity-settled|option'}
HL_ = {'rev': 'Revenue', 'op': 'Operating profit (EBIT)', 'ni': 'Net profit', 'ocf': 'Operating cash flow', 'capex': 'Capital expenditure', 'lease': 'Lease principal paid', 'intf': 'Interest paid in financing', 'sbc': 'Share-based payments',
       'p0': 'Profit the cash flow statement starts from', 'da_cf': 'Depreciation and amortisation as the cash flow statement adds it back', 'sbc_cf': 'Share-based payments as the cash flow statement adds them back'}
import re as _re
from collections import Counter as _C, defaultdict as _dd
_g = _dd(list)
for x in csv.DictReader(open(os.path.join(VAL, 'data', 'peers', 'long_run_history_line_item_labels_auto.csv'))):
    _g[(x['company'], x['field'])].append(x['label_found'])
_rows = {}
for (co, fld), labs in _g.items():
    ok_ = [l_ for l_ in labs if _re.search(KW.get(fld, '.'), l_, _re.I) and not l_.startswith('NOT FOUND') and len(l_) < 90]
    _rows[(co, fld)] = (_C(ok_), len(labs), len(ok_), 'derived from several printed lines (capex = property + intangibles; US peers read from XBRL tags), or the year\'s report is a scan without searchable tables' if len(ok_) < len(labs) else '')
for co in {k[0] for k in PLR}:   # the reconciliation of profit to operating cash flow, read line by line from each statement
    yrs = [d for (c_, y_), d in sorted(PLR.items()) if c_ == co]
    for fld, k in (('p0', 'profit'), ('da_cf', 'da'), ('sbc_cf', 'sbc')):
        labs = [' + '.join(d['lab'][k]) for d in yrs if d['lab'][k]]
        one = sum(1 for d in yrs if len(d['lab'][k]) == 1)
        why = ([f'no such line in {len(yrs) - len(labs)} of the years (zero used)'] if len(labs) < len(yrs) else []) + ([f'{len(labs) - one} of the years add several printed lines (joined by +)'] if one < len(labs) else []) \
            + (['FY2015-FY2025 are linked to the Valuation sheet'] if co == 'RMV' else [])
        _rows[(co, fld)] = (_C(labs), len(yrs), one, '; '.join(why))
for (co, fld), (cnt, n_chk, n_ok, why) in sorted(_rows.items()):
    put(li, f'A{r}', co); put(li, f'B{r}', HL_.get(fld, fld)); put(li, f'D{r}', '; '.join(f'"{l_}" ({n_})' for l_, n_ in cnt.most_common(3)) or '(none found as one line)')
    put(li, f'E{r}', n_chk, fmt='0', color=BLACK); put(li, f'F{r}', n_ok, fmt='0', color=BLACK)
    put(li, f'G{r}', why, color=GREY, italic=True)
    r += 1
r += 1
put(li, f'A{r}', 'US peers (CoStar, Zillow, CarGurus, Cars.com) in section C were read from SEC XBRL company facts; the tags used are NetCashProvidedByUsedInOperatingActivities, OperatingIncomeLoss, NetIncomeLoss, '
    'PaymentsToAcquirePropertyPlantAndEquipment / PaymentsToAcquireProductiveAssets / PaymentsToDevelopSoftware, ShareBasedCompensation and revenue tags; their printed labels for 2025 are in section B. Their reconciliation of profit to operating cash flow was read from the cash flow statement of each 10-K.', color=GREY, italic=True)

# ================================================================== CHECKS
ck = wb.create_sheet('Checks')
title(ck, 'Model checks', 'Integrity checks, and the forecast against guidance and the analysts\' consensus. Each row compares a figure of the model with the limits beside it: OK = within them, CHECK = outside them. Guidance is that of the trading statement of 6 Nov 2026.')
CK0 = top('Checks') + 1                  # the first check
widths(ck, [84, 14, 14, 14, 10, 100, 14, 14])
for j, h in enumerate(['Test', 'Figure in the model', 'Lowest allowed, or largest difference allowed', 'Highest allowed', 'Result', 'Note', "Consensus: mean of the analysts' forecasts", 'Model versus that mean']):
    put(ck, f'{L(j + 1)}{CK0 - 1}', h, bold=True)
r = CK0 - 1
def chk(label, model, lo=None, hi=None, fmt=NUM, note_='', kind='range'):
    global r
    r += 1
    put(ck, f'A{r}', label); put(ck, f'B{r}', model, fmt=fmt)
    if lo is not None: put(ck, f'C{r}', lo, fmt=fmt)
    if hi is not None: put(ck, f'D{r}', hi, fmt=fmt)
    if kind == 'range': fx = f'=IF(AND(B{r}>=C{r}-0.000001,B{r}<=D{r}+0.000001),"OK","CHECK")'
    elif kind == 'min': fx = f'=IF(B{r}>=C{r}-0.000001,"OK","CHECK")'
    elif kind == 'abs': fx = f'=IF(ABS(B{r})<=C{r},"OK","CHECK")'
    put(ck, f'E{r}', fx, bold=True)
    if note_: put(ck, f'F{r}', note_, color=GREY, italic=True)
# Rightmove's consensus by year: the mean, lowest and highest forecast of the analysts (Modular Finance), read from the data
# folder, since it may not be passed on.
CONS = {y: [(k, lab, *LIC['consensus'][str(y)][k], fm) for k, lab, fm in
            (('rev', 'Revenue (GBP m)', NUM), ('uop', 'Underlying operating profit (GBP m)', NUM), ('ueps', 'Underlying EPS (pence)', NUM2))]
        for y in (2026, 2027, 2028)}
part(ck, 'Reported figures and source data', first=True)
worst = lambda line, y0=HY[0], y1=HY[-1]: f'=MAX(MAX({mv(line, y0, y1)}),-MIN({mv(line, y0, y1)}))'      # the largest absolute difference of a check row
chk('Revenue 2015A-2025A: Agency, New Homes and Other added up, less reported revenue (largest difference in any year, GBP m)', worst('rev_chk'), 0.15, None, NUM2, 'the three are published to GBP0.1m from 2022, so their sum can differ from revenue by 0.15 at most', kind='abs')
chk('Operating profit 2015A-2025A: underlying operating profit less the costs left out of it, less reported operating profit (largest difference in any year, GBP m)', worst('ebit_chk'), 0.15, None, NUM2, kind='abs')
_ye_gap = '=MAX(' + ','.join('ABS(%s/%s-1)' % (lit(OWNPX[y]), lit(YE[y]['yahoo_close_p_post_2018_split_basis'])) for y in range(2009, 2026)) + ')'
chk("Price_Data: Rightmove's year-end prices 2009-2025 on Yahoo versus those in its annual reports (largest difference)", _ye_gap, 0, 0.005, PCT, 'year-end prices from the remuneration report or share-based payment note of each annual report', kind='range')
chk('Price_Data: number of peers with at least 104 weekly returns over the 5 years (at least 12)', f'=COUNT(Price_Data!E{PEER0 + 1}:E{PEER0 + 14})', 12, 14, '0', kind='range')
chk('Line_Items: number of peer figures whose printed line was not found again ("unmatched"; at most 3)', f'=COUNTIF(Line_Items!F{LI0}:F{LI1},"unmatched")', 0, 3, '0', 'Auto Trader share-based payments, Vend EPS and SEEK; listed for review', kind='range')
chk('Peer_History section 2: number of pairs of years in table A (at least 50)', f'={PLS["n"]}', 50, 999, '0', kind='range')
chk('Comps: number of closest peers with a P/E (at least 6)', f'=Comps!{C_["pe"]}{CPS["cl_n"]}', 6, 99, '0', kind='range')
chk('Comps: number of companies in each regression (at least 10)', f'=MIN(Comps!{REG["R1"]["n"]},Comps!{REG["R2"]["n"]},Comps!{REG["R3"]["n"]})', 10, 99, '0', kind='range')
chk('Takeover: number of deals with an EV / free cash flow multiple (at least 4)', f'=Takeover!{PS["n_ef"]}', 4, 99, '0', kind='range')
part(ck, 'Free cash flow, calculated two ways')
sumabs = lambda rng: f'SUMPRODUCT(ABS({rng}))'
halfabs = lambda line: sumabs(f'Assumptions!{HALF[H25]}{HT[line]}:{HALF[H26]}{HT[line]}')
chk('Free cash flow to equity before share-based payments: the calculation from the cash flow statement less the one from profit, 2015A to H1 2026 (all differences added up, GBP m)', f'={sumabs(mv("fcf_chk", 2015, 2025))}+{halfabs("fcf_chk")}', 0.01, None, NUM3, kind='abs')
chk('Free cash flow to equity 2015A-2025A: the figure of the free cash flow section, with share-based payments added back, less the figure before share-based payments (all differences added up, GBP m)', f'={sumabs(mv("fcfe_chk", 2015, 2025))}', 0.01, None, NUM3, kind='abs')
chk(f'Free cash flow to the firm: the first calculation less the second, 2015A-{FC_END}E, all three scenarios (all differences added up, GBP m)', '=' + '+'.join(sumabs(mv('fcff_chk', 2015, FC_END, s_)) for s_ in SCEN), 0.01, None, NUM3, kind='abs')
chk('Comps: Rightmove FCF to equity, LTM, less the same figure added up from its parts (operating cash flow - capex - leases - interest paid elsewhere, GBP m)', '=' + f'Comps!{PFC["fcf_cfo"]}{CPROW["RMV.L"]}-(' + '-'.join(f'Comps!{PFC[k]}{CPROW["RMV.L"]}' for k in ('ocf_ltm', 'capex_ltm', 'lprin_ltm', 'nint_ltm')) + ')', 0.01, None, NUM2, kind='abs')
off = lambda sheet, c, r0, r1: f'COUNTIF({sheet}!{c}{r0}:{c}{r1},">0.03")+COUNTIF({sheet}!{c}{r0}:{c}{r1},"<-0.03")'
chk('Comps: number of companies whose free cash flow to equity differs by more than 3% between its two calculations', '=' + off('Comps', PFC['fcf_dif'], CPROW['RMV.L'], CPLAST), 0, None, '0', kind='abs')
chk('Peer_History section 2: number of rows whose free cash flow to equity differs by more than 3% between its two calculations', '=' + off('Peer_History', PLC['fcf_dif'], PL0, PL1), 0, None, '0', kind='abs')
chk('Takeover section 1: operating cash flow of the companies bought less the same figure calculated from profit (all differences added up)', f'={sumabs(f"Takeover!H{PREC_REC_ROWS[0]}:H{PREC_REC_ROWS[1]}")}', 0.01, None, NUM3, kind='abs')
part(ck, 'Guidance')
chk('Revenue growth 2026E (guidance: 6-7%)', f'={mv("rev_g", 2026)}', 0.06, 0.07, PCT)
chk('Change in ARPA 2026E in GBP (guidance: GBP100-110)', f'={mv("arpa_chg", 2026)}', f'={EV["g26_lo"]}', f'={EV["g26_hi"]}', NUM0)
chk('Growth of underlying operating profit 2026E (guidance: at least 3%)', f'={mv("uop_g", 2026)}', f'={EV["g26_uop"]}', None, PCT, kind='min')
chk('Growth of underlying EPS 2026E (guidance: at least 7%)', f'={mv("ueps_g", 2026)}', f'={EV["g26_eps"]}', None, PCT, kind='min')
chk('New Homes revenue 2026E versus 2025 (guidance: a fall)', f'={mv("rev_nh_g", 2026)}', -1, 0, PCT)
chk('Growth of the Strategic Growth Areas 2026E (guidance: 20-30%)', f'={mv("sga_g", 2026)}', 0.20, 0.30, PCT)
chk('Revenue growth 2027E (guidance: growth "similar to 2026"; tested against 5.5-7.5%, the 6-7% of 2026 with 0.5pp more on each side)', f'={mv("rev_g", 2027)}', 0.055, 0.075, PCT)
chk('Change in ARPA 2027E in GBP (guidance: GBP100-110)', f'={mv("arpa_chg", 2027)}', f'={EV["g_lo"]}', f'={EV["g_hi"]}', NUM0)
chk('Growth of underlying operating profit 2027E (guidance: 4-7%)', f'={mv("uop_g", 2027)}', 0.04, 0.07, PCT)
chk('Underlying operating profit as % of revenue 2027E (guidance: at least 67%)', f'={mv("uop_m", 2027)}', 0.67, None, PCT, kind='min')
chk('Growth of underlying EPS 2027E (guidance: at least 10%)', f'={mv("ueps_g", 2027)}', 0.10, None, PCT, kind='min')
chk('Growth of the Strategic Growth Areas 2027E (guidance: 20-30%)', f'={mv("sga_g", 2027)}', 0.20, 0.30, PCT)
chk(f'PPE capex and capitalised development as % of revenue, Base: the higher of 2027E and {FC_END}E (guidance: at most 4%)', f'=MAX({mv("capex_all", 2027)},{mv("capex_all", FC_END)})', 0, 0.04, PCT, 'H1 2026 presentation p35')
part(ck, "Analysts' forecasts")
for yy in (2026, 2027, 2028):
    for key, lab, mean_, lo_, hi_, fm in CONS[yy]:
        chk(f'{lab} {yy}E: between the lowest and the highest forecast of the analysts', f'={mv(key, yy)}', lo_, hi_, fm, f'consensus mean {mean_}; Modular Finance IR consensus posted on plc.rightmove.co.uk, Nov 2026, 17-20 brokers (some forecasts may predate the 6 Nov 2026 trading statement)')
        put(ck, f'G{r}', mean_, fmt=fm); put(ck, f'H{r}', f'=B{r}/G{r}-1', fmt=PCT)
part(ck, 'Consistency of the model')
for s_ in SCEN:
    chk(f'{s_}: WACC less terminal growth rate (at least 3pp)', f'={mv("wacc", s=s_)}-Assumptions!{GI["g_" + s_]}', 0.03, None, PCT2, kind='min')
    chk(f'{s_}: centre cell of the sensitivity table less the DCF value per share (pence)', f'={MS[s_]}!{L(3 + GRID_G.index(0.0))}{MR[s_]["grid"] + 1 + GRID_W.index(0.0)}-{mv("vps", s=s_)}', 0.01, None, NUM2, kind='abs')
    chk(f'{s_}: terminal value as % of enterprise value (at most 75%)', f'={mv("tv_share", s=s_)}', 0, 0.75, PCT)
    chk(f'{s_}: market-implied revenue growth, enterprise value at the growth found less the enterprise value that the share price implies (GBP m)', f'={mv("rv_gap", s=s_)}', 0.1, None, NUM2, kind='abs')
chk('Base: market-implied WACC, enterprise value at the WACC found less the enterprise value that the share price implies (GBP m)', f'={mv("iw_gap")}', 0.1, None, NUM2, kind='abs')
chk('Base: market-implied fade, enterprise value at the fade found less the enterprise value that the share price implies (GBP m)', f'={mv("if_gap")}', 0.1, None, NUM2, kind='abs')
chk("Balance sheet: net assets less shareholders' equity, 2026E-" + f'{FC_END}E, all three scenarios (all differences added up, GBP m)', '=' + '+'.join(sumabs(mv('bs_chk', 2026, FC_END, s_)) for s_ in SCEN), 0.01, None, NUM3, 'the income statement, the cash flow and the balance sheet tie in every estimated year', kind='abs')
chk('Cash returned to shareholders 2026E by the balance sheet, less the dividends and buybacks paid or announced for 2026 (GBP m; at most 2 apart)',
    f'={mv("dist", 2026)}-Assumptions!{GI["dist26"]}', 2, None, NUM2, 'the balance sheet gives the cash returned as what is left; the announcements give it directly', kind='abs')
chk('Inputs typed on more than one sheet (share price, tax rate, valuation date and others): number of copies that differ from the first', '=0', 0, None, '0', 'an input changed on one sheet must be changed on every sheet that types it', kind='abs'); SAME_CELL = f'B{r}'
chk('Litigation: the probabilities of all outcomes add up to 100%', f'=Litigation!{LI["p_sum"]}', 1, 1, PCT)
chk('DCF value per share of Bear below Base, and Base below Bull (1 = true)', f'=IF(AND({mv("vps", s="Bear")}<{mv("vps")},{mv("vps")}<{mv("vps", s="Bull")}),1,0)', 1, 1, '0')
chk('Net debt at 31 Dec 2026E (GBP m; at most the GBP200m that the revolving credit facility allows)', f'=-Assumptions!{GI["netcash"]}', -1000, 200, NUM)
chk('Diluted shares at 31 Dec 2026E versus the number of shares on Yahoo (at most 1% apart)', f'=Assumptions!{GI["mcap_vs"]}', -0.01, 0.01, PCT)
chk('Income taxes paid as % of income tax charged, 2015A-2025A (95-105%, so that the model may tax profit in the year in which it is earned)', f'={mv("k_tax")}', 0.95, 1.05, PCT)
chk('Free cash flow to the firm as % of operating profit: 2027E less 2015A-2025A (at most 10pp apart)', f'={mv("fcff_conv", 2027)}-{mv("k_conv")}', -0.10, 0.10, PCT, 'compares the forecast with the eleven actual years on the same line')
chk('Terminal value: the return on new investment that the terminal growth rate needs, less the WACC (Base; at least 0)', f'=IF(ISNUMBER({mv("tv_ronic")}),{mv("tv_ronic")}-{mv("wacc")},1)', 0, None, PCT, kind='min')
chk('Assumptions section 5: lowest decay rate k of the three scenarios (above 0)', f'=MIN({EV["k"]["Bear"]},{EV["k"]["Base"]},{EV["k"]["Bull"]})', 0.0001, None, NUM3, kind='min')
chk('Assumptions section 2: terminal growth rate of Bear not above Base, and Base not above Bull (1 = true)', f'=IF(AND({EV["g_T"]["Bear"]}<={EV["g_T"]["Base"]},{EV["g_T"]["Base"]}<={EV["g_T"]["Bull"]}),1,0)', 1, 1, '0')
chk('Comps: Rightmove P/E 2027 x EPS 2027, less the share price (pence)', f'=Comps!{C_["pe"]}{CPROW["RMV.L"]}*Comps!{C_["eps27"]}{CPROW["RMV.L"]}*100-{lit(inpv("price"))}', 0.01, None, NUM2, kind='abs')
chk('Monte_Carlo: value with all draws at 0 less the Base DCF value per share (pence)', f'=Monte_Carlo!{MC["chk"]}', 0.5, None, NUM2, kind='abs')
chk('Monte_Carlo: change in value in a technology shift with all draws at 0 less that of Valuation (pence)', f'=Monte_Carlo!{MC["chk_tr"]}', 0.5, None, NUM2, kind='abs')
part(ck, 'Other methods against the DCF value')
chk('Mean of six peer-multiple values versus the expected DCF value (at most 25% apart)', f'=Comps!{CPV["v_mid"]}/{mv("v_pw")}-1', -0.25, 0.25, PCT, 'two independent methods')
chk("Monte Carlo: Swanson's rule on its 10th, 50th and 90th percentiles versus its mean (at most 2% apart)", f'=Monte_Carlo!{MC["swanson"]}/Monte_Carlo!{MC["mean0"]}-1', -0.02, 0.02, PCT, 'two estimates of the mean of the same distribution, the values without a technology shift')
chk('Monte Carlo median without a technology shift versus the Base DCF value per share (at most 5% apart)', f'=Monte_Carlo!{MC["median0"]}/{mv("vps")}-1', -0.05, 0.05, PCT)
chk('Value per share from free cash flow to equity versus the DCF value per share (Base; at most 5% apart)', f'={mv("fe_diff")}', -0.05, 0.05, PCT, kind='range')
chk('Value per share by adjusted present value versus the DCF value per share (Base; at most 5% apart)', f'={mv("apv_diff")}', -0.05, 0.05, PCT, kind='range')
r += 2
put(ck, f'A{r}', 'Number of tests that fail'); put(ck, f'B{r}', f'=COUNTIF(E{CK0}:E{r - 2},"CHECK")', fmt='0', bold=True)
rs[CHECKS_CELL].value = f'=Checks!$B${r}'

# ------------------------------------------------------------------ layout: every text fits, and no row is taller than its text
# Advance widths of the characters ' ' to '~' in 1/1000 em, from the hmtx tables of Arial and Arial Bold (italic = upright)
ARIAL = [278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
         1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
         333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584]
ARIAL_BOLD = [278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611,
              975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556,
              333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611, 611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584]
# Excel draws the same text wider, against a column of the same width, on Windows than on a Mac, so a column that
# holds a text on one line on Windows holds it on both. A row sizes itself to its wrapped text when the file is
# opened, so the file stores no height for it; only a row with a merged text needs one. Excel sizes the row from a
# measure that takes the text wider than it is then drawn, and draws it narrower again when zoomed in. A row is the
# height of its text at every zoom only where both ends of that range give its text the same number of lines. A column
# is widened towards that; a text it does not settle leaves its row up to a line taller than the text, which is
# centred in it. No text gets a line break of its own.
WIN = 96 / 72 / 7              # column-width units per point of text on Windows: text at 96 dpi, 7 pixels to a unit
MAC = 1 / 6                    # the same on a Mac: text at 72 dpi, 6 pixels to a unit
SLACK = 1.03                   # margin for differences in how Excel draws a text on one line
PAD = 5 / 7                    # part of a column's width that Excel keeps clear of a text on one line
# How a wrapped text is fitted: units per point of text, the share of its cell's width that a line may fill, and the
# width kept clear on top of that. Of each pair the first fit gives the most lines and the second the fewest.
ON_MAC = (MAC, 0.905, 0.5), (MAC, 0.99, 0)          # Excel for Mac 16, Dec 2026: rows sized at 0.92, lines drawn at 0.93 to 0.99
ON_WINDOWS = (WIN, 0.905, 0.5), (WIN, 0.99, 0)      # not measured: taken to be the same shares of the cell as on a Mac
TALLEST = ON_WINDOWS[0]        # the fit that gives the most lines of all
LINE_H = 13                    # height of one line of Arial 10, in points
HEAD_LINES = 4                 # most lines a column header, a wrapped text beside another in its row, may take
GROW = 1.10                    # to keep a text on one line its column grows by up to this factor,
MIN_GROW = 12                  # or, where the next cell of its row is filled, by this many column-width units if that is more
MERGE = 0.75                   # a wrapped text is merged across the empty cells to its right where its own column is less than this share of them
MAX_COL = 80                   # no column and no merged cell is wider than this; a text that needs more wraps
NOTE_LINES = 3                 # a column narrower than NOTE_W grows towards it while a wrapped text, the only one in its row, takes more lines than this
NOTE_W = 60
SETTLE = 1.10                  # to make rows the height of their text a column grows by up to this factor,
MIN_SETTLE = 2                 # or by this many column-width units if that is more
YEARLY = {'Valuation', 'Bear_and_Bull'}  # sheets whose columns from C on are years, which share one width
UNMERGED = {'Assumptions'}     # sheets read at a high zoom, which keep no merged cell: column A is MAX_COL wide, and
                               # every other column as narrow as what it shows allows, a formula taken to show what WIDEST gives:
WIDEST = {PCT: -0.999, PCT2: -0.9999, NUM: -999.9, NUM2: -999.99, NUM3: -99.999, NUM0: 99999, '0': 9999}  # two digits of a percentage, three of an amount, negative; five of a count


@functools.lru_cache(None)
def em_width(text, bold):
    """Width of the text in em, at any size."""
    tab = ARIAL_BOLD if bold else ARIAL
    return sum(tab[ord(ch) - 32] if ' ' <= ch <= '~' else 556 for ch in text) / 1000


FACES = {}                     # font number in the workbook -> whether it is bold, and its size
def face(c):
    k = c._style.fontId
    if k not in FACES: FACES[k] = bool(c.font.b), c.font.sz or 10
    return FACES[k]


def text_width(text, c, scale=WIN * SLACK):
    """Width of the text in the font of cell c, in column-width units."""
    bold, size = face(c)
    return em_width(text, bold) * size * scale


def shown(v, fmt):
    """The text a number or date shows in one of the number formats of this workbook."""
    if isinstance(v, (dt.date, dt.datetime)):
        assert fmt == DATE, fmt
        return v.strftime('%Y-%m-%d')
    assert fmt in (NUM, NUM0, NUM2, NUM3, PCT, PCT2, '0'), fmt
    parts = fmt.split(';')
    if len(parts) == 3 and v == 0:
        return parts[2].strip('"')
    neg = v < 0 and len(parts) > 1
    body, a = parts[0], abs(v) if neg else v
    pct = body.endswith('%')
    if pct:
        body, a = body[:-1], a * 100
    places = len(body.split('.')[1]) if '.' in body else 0
    s = (f'{a:,.{places}f}' if ',' in body else f'{a:.{places}f}') + ('%' if pct else '')
    return f'({s})' if neg else s


def shows(c):
    """The text cell c shows on one line; for a formula, whose result the script does not know, the widest WIDEST takes."""
    v = c.value
    if v is None or v == '':
        return None
    if hasattr(v, 'text') or (isinstance(v, str) and v.startswith('=')):
        v = WIDEST[c.number_format]
    elif isinstance(v, str):
        return v
    return shown(v, c.number_format)


def wrap(c, space, scale):
    """The words on each line the text of cell c takes in `space`, and the number of lines: a word longer than a line
    runs on to the next, and a line break in the text starts a new one."""
    return wrap_text(c.value, *face(c), space, scale)


@functools.lru_cache(None)
def wrap_text(text, bold, size, space, scale):
    rows, lines, blank = [], 0, em_width(' ', bold) * size * scale
    for part in text.split('\n'):
        rows.append([]); lines += 1; used = 0.0
        for word in part.split(' '):
            w = em_width(word, bold) * size * scale
            if used and used + blank + w > space:
                rows.append([]); lines += 1; used = 0.0
            used += w + (blank if used else 0)
            rows[-1].append(word)
            while used > space:
                lines += 1; used -= space
    return rows, lines


def text_lines(c, width, fit=TALLEST):
    """Lines the text of cell c takes when it wraps in a cell `width` wide."""
    scale, share, clear = fit
    return wrap(c, width * share - clear, scale)[1]


def splits_word(c, width):
    """Whether a word of the text of cell c is longer than a line at the fit that gives the most lines."""
    rows, lines = wrap(c, width * TALLEST[1] - TALLEST[2], TALLEST[0])
    return lines > len(rows)


def text_cells(ws):
    """The filled cells of each row, left to right, and the last column of each merged cell."""
    rows = {}
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None and c.value != '':
                rows.setdefault(c.row, []).append(c)
    return rows, {(m.min_row, m.min_col): m.max_col for m in ws.merged_cells.ranges}


def col(ws, k):
    """Column k. One the script gave no width is 13 wide from here on: openpyxl's default, which it writes once read."""
    return ws.column_dimensions[L(k)]


def col_width(ws, span):
    return sum(col(ws, k).width for k in span)


def widest(ws, span):
    return max(span, key=lambda k: col(ws, k).width)


def is_text(c):
    return isinstance(c.value, str) and not c.value.startswith('=')


def room(ws, cells, i, edge):
    """The columns the text of cells[i] may be merged across: its own, and the empty cells on the side it runs to, as many
    as keep the merged cell within MAX_COL: to the right of a text aligned to the left, up to the next filled cell of its
    row or the last column the sheet uses (`edge`); to the left of a text aligned to the right, back to the filled cell before it."""
    c = cells[i]
    first = last = c.column
    side = c.alignment.horizontal or 'left'
    if side == 'left':
        stop = cells[i + 1].column if i + 1 < len(cells) else edge + 1
        while last + 1 < stop and col_width(ws, range(first, last + 2)) <= MAX_COL:
            last += 1
    elif side == 'right':
        stop = cells[i - 1].column if i else 0
        while first - 1 > stop and col_width(ws, range(first - 1, last + 1)) <= MAX_COL:
            first -= 1
    return range(first, last + 1)


def wrapped(ws):
    """The wrapped texts of each row, each with the columns it is drawn across."""
    rows, spans = text_cells(ws)
    found = {r: [(c, range(c.column, spans.get((r, c.column), c.column) + 1))
                 for c in cells if is_text(c) and c.alignment.wrap_text] for r, cells in rows.items()}
    return {r: texts for r, texts in found.items() if texts}


def lines(ws, text, fit=TALLEST):
    """Height of a wrapped text in lines of Arial 10."""
    c, span = text
    return text_lines(c, col_width(ws, span), fit) * (c.font.sz or 10) / 10


def fit_columns(ws):
    """Widen a column whose wrapped text has a word longer than a line, or is a column header of more than HEAD_LINES
    lines, and the column of a text that is wider than it by no more than GROW or MIN_GROW allows, so that the text
    stays on one line."""
    rows, spans = text_cells(ws)
    grow = {}
    for r, cells in rows.items():
        most = HEAD_LINES if sum(1 for c in cells if is_text(c) and c.alignment.wrap_text) > 1 else math.inf
        for i, c in enumerate(cells):
            k = c.column
            if not is_text(c) or (r, k) in spans:
                continue
            if c.alignment.wrap_text:
                while (text_lines(c, col(ws, k).width) > most or splits_word(c, col(ws, k).width)) and col(ws, k).width < MAX_COL:
                    col(ws, k).width = min(col(ws, k).width + 1, MAX_COL)
                continue
            extra = text_width(c.value, c) - (col(ws, k).width - PAD)
            if (c.alignment.horizontal or 'left') == 'left':
                beside = i + 1 < len(cells) and cells[i + 1].column == k + 1
            else:
                beside = i > 0 and cells[i - 1].column == k - 1
            if 0 < extra <= max(col(ws, k).width * (GROW - 1), MIN_GROW * beside):
                grow[k] = max(grow.get(k, 0), extra)
    for k, extra in grow.items():
        col(ws, k).width = min(col(ws, k).width + math.ceil(extra), MAX_COL)
    if ws.title in YEARLY:
        wide = max(col(ws, k).width for k in range(3, ws.max_column + 1))
        for k in range(3, ws.max_column + 1): col(ws, k).width = wide


def referred(wb):
    """The ranges that formulas refer to on each sheet, as first column, first row, last column, last row."""
    ref = re.compile(r"(?:(\w+)!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?")
    found = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                fx = getattr(c.value, 'text', c.value)          # an array formula keeps its text there
                if isinstance(fx, str) and fx.startswith('='):
                    for sheet, k1, r1, k2, r2 in ref.findall(fx):
                        found.setdefault(sheet or ws.title, set()).add(
                            (column_index_from_string(k1), int(r1), column_index_from_string(k2 or k1), int(r2 or r1)))
    return found


def fit_text(ws, refs, merge=True):
    """Wrap every text that is still wider than its cell, so that no text runs past its cell: in
    its own column, or merged across the empty cells on the side it runs to (`room`) where it is the only filled cell
    of its row or its own column is less than MERGE of that space. A text aligned to the right moves to the first cell
    of its merged cell, unless a formula refers to any cell of it. With merge False every such text wraps in its own
    cell. Returns the rows with a merged text."""
    rows, spans = text_cells(ws)
    edge = ws.max_column
    merged = set()
    for r, cells in rows.items():
        for i, c in enumerate(cells):
            if not is_text(c) or c.alignment.wrap_text:
                continue
            own = range(c.column, spans.get((r, c.column), c.column) + 1)
            if text_width(c.value, c) <= col_width(ws, own) - PAD:
                continue
            c.alignment = Alignment(wrap_text=True, horizontal=c.alignment.horizontal)
            if (r, c.column) in spans:
                merged.add(r)
                continue
            span = room(ws, cells, i, edge)
            if not merge or len(span) == 1 or not (len(cells) == 1 or col(ws, c.column).width < MERGE * col_width(ws, span)):
                continue
            if span[0] != c.column:
                if any(k1 <= span[-1] and span[0] <= k2 and r1 <= r <= r2 for k1, r1, k2, r2 in refs.get(ws.title, ())):
                    continue
                to = ws.cell(r, span[0])
                to.value, to._style, c.value = c.value, copy(c._style), None
            ws.merge_cells(start_row=r, start_column=span[0], end_row=r, end_column=span[-1])
            merged.add(r)
    return merged


def fit_notes(ws):
    """Widen the last column the sheet fills, where it is narrower than NOTE_W and its wrapped texts, each the only one
    in its row and not merged, take more than NOTE_LINES lines: to the narrowest width up to NOTE_W that brings the
    tallest of them down to NOTE_LINES, or as far down as NOTE_W allows."""
    rows, _ = text_cells(ws)
    edge = max(c.column for cells in rows.values() for c in cells)
    found = {}
    for row in wrapped(ws).values():
        if len(row) == 1 and len(row[0][1]) == 1 and row[0][0].column == edge:
            found.setdefault(row[0][0].column, []).append(row[0][0])
    for k, cs in found.items():
        now = col(ws, k).width
        if now >= NOTE_W:
            continue
        tallest = lambda w: max(max(text_lines(c, w), NOTE_LINES) for c in cs)
        col(ws, k).width = min([now] + list(range(math.ceil(now) + 1, NOTE_W + 1)), key=lambda w: (tallest(w), w))


def loose(ws, texts, merged):
    """Wrapped texts that could leave their row taller than its text, on a Mac and on Windows: those that take more
    lines at the fit that sizes the row than any text of the row takes at the fit that draws the fewest. A row in
    `merged` has a stored height, sized for the fit that gives the most lines of all."""
    return tuple([t for r, row in texts.items() for t in row
                  if lines(ws, t, TALLEST if r in merged else most) > max(lines(ws, u, fewest) for u in row)]
                 for most, fewest in (ON_MAC, ON_WINDOWS))


def one_line(ws, k):
    """Narrowest width of column k that keeps each of its texts and numbers that do not wrap on one line; a formula counts
    where WIDEST knows its number format."""
    need = 0
    for c in ws[L(k)]:
        v = c.value
        if c.alignment.wrap_text or v is None or v == '':
            continue
        if hasattr(v, 'text') or (isinstance(v, str) and v.startswith('=')):
            if c.number_format not in WIDEST:
                continue
            s = shows(c)
        elif isinstance(v, str):
            s = v
        elif c.number_format in (NUM, NUM0, NUM2, NUM3, PCT, PCT2, '0', DATE):
            s = shown(v, c.number_format)
        else:
            s = str(v)
        need = max(need, text_width(s, c) + PAD)
    return need


def settle(ws, merged):
    """Widen each column under a wrapped text, by up to SETTLE or MIN_SETTLE, to the width that leaves the fewest
    loose texts, counting a Mac before Windows. Where MAX_COL stops the widening, the column may narrow instead by as much."""
    texts = wrapped(ws)
    over = {}                                           # the rows with a wrapped text over each column
    for r, row in texts.items():
        for _, span in row:
            for k in span:
                if ws.title in YEARLY and k >= 3: continue
                over.setdefault(k, set()).add(r)
    first = {k: col(ws, k).width for k in over}
    spans = [range(m.min_col, m.max_col + 1) for m in ws.merged_cells.ranges]
    for _ in range(4):                                  # a column settled early can come loose as later ones move
        moved = False
        for k in sorted(over):
            here = {r: texts[r] for r in over[k]}
            was, best = col(ws, k).width, None
            n = int(max(first[k] * (SETTLE - 1), MIN_SETTLE))
            spare = min([MAX_COL - col_width(ws, span) + was for span in spans if k in span], default=MAX_COL)     # the widest k may be
            up = [first[k] + e for e in range(n + 1) if e == 0 or first[k] + e <= min(MAX_COL, spare)]
            floor = one_line(ws, k)
            down = [first[k] - e for e in range(1, n - len(up) + 2) if first[k] - e >= floor]   # a column the cap holds back settles narrower by what it lost
            for w in up + down:
                col(ws, k).width = w
                left = tuple(len(found) for found in loose(ws, here, merged))
                if best is None or left < best[0]:
                    best = left, w
            col(ws, k).width = best[1]
            moved = moved or best[1] != was
        if not moved:
            break


def trim(ws):
    """Give up the last columns of a merged cell that a column grown since has made wider than MAX_COL."""
    for m in list(ws.merged_cells.ranges):
        last = m.max_col
        while last > m.min_col and col_width(ws, range(m.min_col, last + 1)) > MAX_COL:
            last -= 1
        if last < m.max_col:
            assert ws.cell(m.min_row, m.min_col).alignment.horizontal != 'right', (ws.title, str(m))
            ws.unmerge_cells(str(m))
            if last > m.min_col: ws.merge_cells(start_row=m.min_row, start_column=m.min_col, end_row=m.max_row, end_column=last)


def size_rows(ws, merged):
    """Store a height for the rows with a merged text, which Excel does not size by itself."""
    for r, row in wrapped(ws).items():
        tall = max(lines(ws, t) for t in row)
        if tall > 1 and r in merged:
            ws.row_dimensions[r].height = round(LINE_H * tall + 2)


def narrow(ws):
    """Make column A MAX_COL wide, and every other column as narrow as the widest text it shows on one line allows."""
    col(ws, 1).width = MAX_COL
    need = {}
    for row in ws.iter_rows(min_col=2):
        for c in row:
            if text := shows(c):
                parts = text.split(' ') if c.alignment.wrap_text else [text]          # a wrapped text needs its longest word only
                need[c.column] = max(need.get(c.column, 0), max(text_width(t, c) for t in parts) + PAD)
    for k, w in need.items():
        col(ws, k).width = math.ceil(w * 10) / 10


def cap(ws):
    """Bring every column the script made wider than MAX_COL down to it, before the texts are fitted."""
    for d in ws.column_dimensions.values():
        if d.width and d.width > MAX_COL:
            d.width = MAX_COL


def centre_vertically(ws):
    """Centre every cell of the sheet vertically, empty ones included."""
    for row in ws.iter_rows():
        for c in row:
            if c.alignment.vertical != 'center':
                a = copy(c.alignment)
                a.vertical = 'center'
                c.alignment = a


# ------------------------------------------------------------------ abbreviations written out
# Every use of an abbreviation becomes what it stands for with the abbreviation in parentheses, as in "discounted cash
# flow (DCF)". Shorthand that is no term (a month, a page, "c.") becomes the words. Text in double quotes, the printed labels on
# Line_Items (column D) keep their form, as do country, company and index names, tickers, data-series
# codes, currency codes and units; Background lists what the currency codes and units mean.
SPELLED = {
    'AI': 'artificial intelligence', 'APV': 'adjusted present value', 'ARPA': 'average revenue per advertiser', 'ARPR': 'average revenue per retailer', 'ARPU': 'average revenue per user',
    'ASX': 'Australian Securities Exchange', 'BoE': 'Bank of England', 'CAGR': 'compound annual growth rate', 'CAPM': 'capital asset pricing model', 'CAT': 'Competition Appeal Tribunal',
    'CDS': 'credit default swap', 'CEO': 'chief executive officer', 'CFD': 'contract for difference', 'CFDs': 'contracts for difference',
    'CMA': 'Competition and Markets Authority', 'CPI': 'consumer prices index', 'CPO': 'collective proceedings order',
    'D&A': 'depreciation and amortisation', 'DCF': 'discounted cash flow', 'DST': 'Digital Services Tax', 'EBIT': 'earnings before interest and tax',
    'EBITDA': 'earnings before interest, tax, depreciation and amortisation', 'EBT': 'employee benefit trust',
    'EDGAR': 'Electronic Data Gathering, Analysis and Retrieval system', 'EPS': 'earnings per share', 'ESOT': 'employee share ownership trust',
    'EV': 'enterprise value', 'FCF': 'free cash flow', 'FTE': 'full-time equivalent', 'FTEs': 'full-time equivalents',
    'GAAP': 'generally accepted accounting principles', 'GDP': 'gross domestic product', 'GLC': 'government liability curve',
    'HMRC': "His Majesty's Revenue and Customs", 'IADB': 'Interactive Database', 'IFRS': 'International Financial Reporting Standards',
    'IPO': 'initial public offering', 'IR': 'investor relations', 'IRR': 'internal rate of return', 'ISO': 'International Organization for Standardization',
    'KPI': 'key performance indicator', 'KPIs': 'key performance indicators', 'LBO': 'leveraged buyout', 'LSE': 'London Stock Exchange',
    'LTM': 'last twelve months', 'M&A': 'mergers and acquisitions', 'NI': 'National Insurance', 'NOPAT': 'net operating profit after tax',
    'OBR': 'Office for Budget Responsibility', 'OCF': 'operating cash flow', 'ONS': 'Office for National Statistics', 'P/E': 'price / earnings',
    'PPE': 'property, plant and equipment', 'PV': 'present value', 'RCF': 'revolving credit facility', 'RNS': 'Regulatory News Service',
    'SEC': 'Securities and Exchange Commission', 'SIC': 'Standard Industrial Classification', 'SIP': 'share incentive plan',
    'SONIA': 'Sterling Overnight Index Average', 'WACC': 'weighted average cost of capital', 'XBRL': 'Extensible Business Reporting Language',
    'YTD': 'year to date'}
MONTHS = {'Jan': 'January', 'Feb': 'February', 'Mar': 'March', 'Apr': 'April', 'Jun': 'June', 'Jul': 'July', 'Aug': 'August',
          'Sep': 'September', 'Sept': 'September', 'Oct': 'October', 'Nov': 'November', 'Dec': 'December'}
NTH = {'1': 'first', '2': 'second', '3': 'third', '4': 'fourth'}
SHORTHAND = [(re.compile(r'(?<![\w.])(' + '|'.join(MONTHS) + r')(?!\w)'), lambda m: MONTHS[m[1]]),
             (re.compile(r'(?<![\w.])c\.\s?(?=[\dG])'), lambda m: 'about '), (re.compile(r'\bincl\.'), lambda m: 'including'),
             (re.compile(r'\be\.g\.'), lambda m: 'for example'), (re.compile(r'\bi\.e\.'), lambda m: 'that is'),
             (re.compile(r'\bch\. ?(\d+)'), lambda m: f'chapter {m[1]}'), (re.compile(r'(?<![\w.])p(\d+)-(\d+)\b'), lambda m: f'pages {m[1]}-{m[2]}'),
             (re.compile(r'(?<![\w.])p(\d+)\b'), lambda m: f'page {m[1]}'), (re.compile(r'(?<![\w.])p\?'), lambda m: 'page not recorded'),
             (re.compile(r'\bAR(\d{4})\b'), lambda m: f'annual report {m[1]}'), (re.compile(r'\bn/a\b'), lambda m: 'not applicable'),
             (re.compile(r'(?<![\w.])(\d{1,2})y\b'), lambda m: f'{m[1]}-year'),
             (re.compile(r'\bavg\b'), lambda m: 'average'), (re.compile(r'\bacc\. '), lambda m: 'accession number '), (re.compile(r'\bex (?=[A-Z])'), lambda m: 'excluding '),
             (re.compile(r'\(pp\)'), lambda m: '(percentage points)'),
             (re.compile(r'\b(' + '|'.join(set(MONTHS.values())) + r')-(\d{4})\b'), lambda m: f'{m[1]} {m[2]}')]


def _fy(y):
    """The words for a financial year written FY2026 or FY26."""
    return f'financial year {y if len(y) == 4 else "20" + y}'


def _abbr(k):
    """An abbreviation standing on its own: not part of a longer word, code, index name or sheet name."""
    before = r'(?<![\w&./^-])' if k == 'ASX' else r'(?<![\w&.^-])'      # the ASX of S&P/ASX 200 is an index name
    return re.compile(before + k + r'(?![\w&])')


# Each pattern gives what an abbreviation stands for, the abbreviation as written, and any words that follow it.
ABBREVIATIONS = [(_abbr(re.escape(k)), lambda m: (SPELLED[m[0]], m[0], '')) for k in SPELLED]
ABBREVIATIONS += [
    (_abbr(r'[Cc]apex'), lambda m: ('capital expenditure', 'capex', '')),
    (_abbr(r'FY (' + '|'.join(set(MONTHS.values())) + r') (\d{4})'), lambda m: ('financial year', 'FY', f' to {m[1]} {m[2]}')),
    (_abbr(r'(\d{1,2})M(?: (\d{4}))?'), lambda m: (f'first {m[1]} months of {m[2]}' if m[2] else f'{m[1]} months', m[0], '')),
    (_abbr(r'FY(?:(\d{4})-FY(\d{4})|(\d{4})-(\d{2})(?!\d)|(\d{4}|\d{2}))?'),
     lambda m: (f'financial years {m[1]}-{m[2]}' if m[1] else f'financial years {m[3]}-20{m[4]}' if m[3] else _fy(m[5]) if m[5] else 'financial year', m[0], '')),
    (_abbr(r'H([12])(?: (FY\d{4}|FY\d{2}|\d{4}))?'),
     lambda m: (f'{NTH[m[1]]} half' + (f' of {_fy(m[2][2:]) if m[2].startswith("FY") else m[2]}' if m[2] else ''), m[0], '')),
    (_abbr(r'Q([1-4])(?: (\d{4}))?'), lambda m: (f'{NTH[m[1]]} quarter' + (f' of {m[2]}' if m[2] else ''), m[0], '')),
    (re.compile(r'(?<![\w.])(\d+(?:\.\d+)?) ?pp(?![\w&])'), lambda m: (f'{m[1]} percentage point{"" if m[1] == "1" else "s"}', 'pp', ''))]


def spell_out(text):
    """The text with every abbreviation written out and every other shorthand replaced by its words, outside quotes."""
    parts = re.split(r'("[^"\n]*")', text)
    for i in range(0, len(parts), 2):
        for rx, words in SHORTHAND:
            parts[i] = rx.sub(words, parts[i])
    text = ''.join(parts)
    quoted = [m.span() for m in re.finditer(r'"[^"\n]*"', text)]
    found = []
    for rx, words in ABBREVIATIONS:
        for m in rx.finditer(text):
            w, short, tail = words(m)
            done = text[m.start() - 1:m.start()] == '(' and text[:m.start() - 1].rstrip().lower().endswith(w.lower())   # written out by hand
            if not done and not any(a <= m.start() < b for a, b in quoted):
                found.append((m.start(), m.end(), w, short, tail))
    out, pos = [], 0
    for s, e, w, short, tail in sorted(found, key=lambda f_: (f_[0], f_[0] - f_[1])):
        if s < pos:
            continue                                        # inside a longer match taken already
        if not text[:s].strip() or text[:s].rstrip().endswith(('.', '\n')):
            w = w[0].upper() + w[1:]
        out += [text[pos:s], f'{w} ({short}){tail}']; pos = e
    out.append(text[pos:])
    return ''.join(out)


for w_ in wb.worksheets:
    for row_ in w_.iter_rows():
        for c_ in row_:
            v_ = c_.value
            if not isinstance(v_, str) or v_.startswith('=') or (w_.title == 'Line_Items' and c_.column == 4):
                continue
            c_.value = spell_out(v_)

def links(wb):
    """Fills orange every formula that refers to another sheet, unless it joins texts (&) or the cell already has a fill."""
    other = re.compile(r"(?<![A-Za-z0-9_.])'?(" + '|'.join(map(re.escape, wb.sheetnames)) + r")'?!")
    for ws in wb.worksheets:
        for row_ in ws.iter_rows():
            for c_ in row_:
                v_ = c_.value
                fx = v_.text if isinstance(v_, ArrayFormula) else v_
                if not (isinstance(fx, str) and fx.startswith('=')) or c_.fill.fill_type: continue
                bare = re.sub(r'"[^"]*"', '""', fx)
                if '&' not in bare and any(m != ws.title for m in other.findall(bare)): c_.fill = F_LINK
# ------------------------------------------------------------------ every sheet types the figures from sources that it uses
# A figure typed in from a source is shown with that source on every sheet that uses it, and a formula takes from another sheet only
# what is calculated there. A cell that only shows a figure typed on another sheet gets the figure itself, with its fill; then the
# build stops if a formula still takes a typed figure from another sheet.
ONE_REF = re.compile(r"^=(N\()?(?:('[^']+'|[A-Za-z_]+)!)?\$?([A-Z]{1,3})\$?(\d+)(\))?$")
def ref_end(sh, col, row, depth=0):
    """The cell that a chain of formulas each showing one other cell ends at."""
    c = wb[sh][f'{col}{row}']; v = c.value
    m = ONE_REF.match(v) if isinstance(v, str) else None
    if m and bool(m[1]) == bool(m[5]) and depth < 20: return ref_end(m[2].strip("'") if m[2] else sh, m[3], int(m[4]), depth + 1)
    return c
def is_figure(v):
    """A figure typed in, or a formula that is only a number."""
    return isinstance(v, (int, float, dt.date)) and not isinstance(v, bool) or isinstance(v, str) and re.fullmatch(r'=-?\d+(\.\d+)?', v) is not None
def own_figures(wb):
    for ws in wb.worksheets:
        for row_ in ws.iter_rows():
            for c_ in row_:
                m = ONE_REF.match(c_.value) if isinstance(c_.value, str) else None
                if not (m and m[2] and m[2].strip("'") != ws.title and bool(m[1]) == bool(m[5])): continue
                end = ref_end(m[2].strip("'"), m[3], int(m[4]))
                if is_figure(end.value):
                    c_.value = float(end.value[1:]) if isinstance(end.value, str) else end.value
                    c_.fill = copy(end.fill) if end.fill.fill_type else F_SRC
    bad = []
    for ws in wb.worksheets:
        for row_ in ws.iter_rows():
            for c_ in row_:
                fx = c_.value.text if isinstance(c_.value, ArrayFormula) else c_.value
                if not (isinstance(fx, str) and fx.startswith('=')): continue
                for m in re.finditer(r"(?:'([^']+)'|(?<![A-Za-z0-9_.])([A-Za-z_]+))!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)", re.sub(r'"[^"]*"', '""', fx)):
                    sh = m[1] or m[2]
                    if sh == ws.title or sh not in wb.sheetnames: continue
                    c1, r1, c2, r2 = range_boundaries(m[3].replace('$', ''))
                    for rr_ in range(r1, r2 + 1):
                        for cc_ in range(c1, c2 + 1):
                            if is_figure(wb[sh].cell(rr_, cc_).value): bad.append(f'{ws.title}!{c_.coordinate} takes {sh}!{L(cc_)}{rr_}')
    if bad: raise SystemExit(f'{len(bad)} formulas take a typed figure from another sheet, such as:\n' + '\n'.join(bad[:40]))
own_figures(wb)
ck[SAME_CELL].value = '=' + '+'.join(f'({c}<>{cells[0]})' for cells in INP_AT.values() if len(cells) > 1 for c in cells[1:])
links(wb)
shown_ = {k: look.fgColor.rgb for k, (_, _, look) in LEGEND.items() if look}
for w_ in wb.worksheets:
    if w_.title != 'Background':
        used = {c_.fill.fgColor.rgb for row_ in w_.iter_rows(min_row=top(w_.title) if w_.title in FILLS else 1) for c_ in row_ if c_.value is not None and c_.fill.fill_type}
        assert {k for k, rgb in shown_.items() if rgb in used} == set(FILLS.get(w_.title, {})), w_.title
refs = referred(wb)
for w_ in wb.worksheets:
    cap(w_)
    if w_.title in UNMERGED:
        narrow(w_)
        fit_text(w_, refs, merge=False)
    else:
        fit_columns(w_)
        merged_rows = fit_text(w_, refs)
        fit_columns(w_)                             # the texts fit_text wrapped
        fit_notes(w_)
        settle(w_, merged_rows)
        trim(w_)
        size_rows(w_, merged_rows)
    centre_vertically(w_)
    assert all(not d.width or d.width <= MAX_COL for d in w_.column_dimensions.values()), w_.title
    assert all(col_width(w_, range(m.min_col, m.max_col + 1)) <= MAX_COL for m in w_.merged_cells.ranges), w_.title

order = ['Background', 'Results', 'Valuation', 'Assumptions', 'Bear_and_Bull', 'Monte_Carlo', 'Comps', 'Market_History', 'Peer_History', 'Takeover', 'Litigation', 'Price_Data', 'Line_Items', 'Checks']
assert sorted(order) == sorted(wb.sheetnames), wb.sheetnames
wb._sheets = [wb[n] for n in order]
TABS = {'1F3864': ('Background', 'Results'), '2F5597': ('Valuation', 'Assumptions', 'Bear_and_Bull', 'Monte_Carlo'),
        '7F7F7F': ('Comps', 'Market_History', 'Peer_History', 'Takeover', 'Litigation'), 'BFBFBF': ('Price_Data', 'Line_Items', 'Checks')}
for w_ in wb.worksheets:
    for k in range(1, max(w_.max_column, 8) + 1): w_.cell(1, k).fill = F_HDR        # the title stands on a band
    w_['A1'].font = font(WHITE, True, size=w_['A1'].font.sz)
    w_.row_dimensions[1].height = 24
    w_.sheet_properties.tabColor = next(c for c, names in TABS.items() if w_.title in names)
    w_.oddFooter.left.text = 'Rightmove PLC equity valuation, 4 December 2026'; w_.oddFooter.center.text = '&A'; w_.oddFooter.right.text = 'Page &P of &N'
    w_.sheet_view.showGridLines = False
    w_.page_setup.orientation = 'landscape'
    w_.sheet_properties.pageSetUpPr.fitToPage = True
    w_.page_setup.fitToWidth = 1
    w_.page_setup.fitToHeight = 0
wb.save(OUT)
print('saved', OUT)
