"""Build rightmove_valuation_data.xlsx from the verified raw files in raw/."""
import csv, re, os, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.comments import Comment

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
R = lambda *p: os.path.join(ROOT, 'raw', *p)
OUT = os.path.join(ROOT, 'rightmove_valuation_data.xlsx')
ASOF = '1 December 2026'

F = 'Arial'
BLUE = Font(name=F, size=10, color='0000FF')
BLACK = Font(name=F, size=10, color='000000')
GREEN = Font(name=F, size=10, color='008000')
BOLD = Font(name=F, size=10, bold=True)
TITLE = Font(name=F, size=13, bold=True)
NOTE = Font(name=F, size=9, italic=True, color='555555')
HDR = Font(name=F, size=10, bold=True, color='FFFFFF')
HFILL = PatternFill('solid', fgColor='1F3864')
SUBFILL = PatternFill('solid', fgColor='D9E1F2')
YEL = PatternFill('solid', fgColor='FFFF00')
THIN = Border(bottom=Side(style='thin', color='999999'))
K = '#,##0;(#,##0);-'
K1 = '#,##0.0;(#,##0.0);-'
P2 = '0.00;(0.00);-'
PCT = '0.0%;(0.0%);-'

wb = Workbook()
wb.remove(wb.active)


def sheet(name, title, source, widths=None):
    ws = wb.create_sheet(name)
    ws['A1'] = title; ws['A1'].font = TITLE
    ws['A2'] = f'Source: {source}  |  Data as of {ASOF}'; ws['A2'].font = NOTE
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[CL(i)].width = w
    return ws


def header(ws, row, cols):
    for j, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=j, value=c)
        cell.font = HDR; cell.fill = HFILL; cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.freeze_panes = ws.cell(row=row + 1, column=2)


def put(ws, r, c, v, font=BLUE, fmt=None):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = font
    if fmt: cell.number_format = fmt
    return cell


def num(x):
    if x is None: return None
    x = str(x).strip()
    if x == '': return None
    try:
        return float(x.replace(',', '').replace('%', ''))
    except ValueError:
        return x


def blocks(path):
    L = open(path).read().splitlines(); out = {}; i = 0
    while i < len(L):
        m = re.match(r'^(\S+) N=(\d+) CS=(-?\d+)', L[i])
        if m:
            out[m.group(1)] = [(t.split(',')[0], float(t.split(',')[1])) for t in L[i + 1].split()]; i += 2
        else:
            i += 1
    return out


def d6(s):  # YYMMDD -> date
    return dt.date(2000 + int(s[:2]), int(s[2:4]), int(s[4:6]))


# ---------------------------------------------------------------- README
ws = sheet('README', 'Rightmove plc (LSE: RMV) - valuation data workbook', 'see each sheet', [26, 120])
rows = [
    ('Purpose', 'Raw and lightly derived data for the Rightmove valuation project. No forecasts or valuation yet; those go in the model workbook built on top of this one.'),
    ('Units', 'GBP thousands (£000) for statement items unless a row says otherwise; per-share items in pence; prices in pence (GBp) for LSE shares.'),
    ('Colour code', 'Blue text = hard-coded data copied from a source. Black text = formula. Yellow fill = assumption you may want to change (only the split-factor row).'),
    ('Share split', 'Rightmove subdivided each share into 10 on 31 Aug 2018. Per-share figures for FY2006-FY2017 are as reported (pre-split); the Annual_Financials sheet adds split-adjusted rows. All price series are split-adjusted.'),
    ('Accounting changes', 'IFRS 15 (contract assets/liabilities) and IFRS 16 (leases on balance sheet) both visible from FY2018. FY2008 includes Holiday Lettings (sold 2010); FY2009-FY2010 income statements are restated to continuing operations.'),
    ('Gaps', 'FY2015 results announcement is missing from Investegate, so FY2015 comes from FY2016 comparatives. Agency / new homes revenue split starts FY2008 (Segment_Revenue); branch / development counts are patchy before FY2016. ARPA definition changed in 2008 (point-in-time to 12-month average). FY2006-FY2007 segments were core business vs Home Information Packs only.'),
    ('Data flags', 'Checked against second sources (Price_Checks sheet): the 708p close on 2 Sep 2024 is real (+27.43% on the REA news, set in the closing auction); 531.2p for both RMV and AUTO.L on 1 Dec 2026 are both final closes (different opens, ranges and volumes, so a coincidence). The 19 Jul 2006 fall (-20%) is real (Government HIPs U-turn); the 4 Feb 2010 print of 69 (open=high=low=close) is a bad tick to exclude. Yahoo labels BCG.L in EUR but quotes it in GBP.'),
    ('Sheets', ''),
    ('Annual_Financials', 'Income statement, balance sheet, cash flow FY2006-FY2025 from the annual results announcements, plus derived ratios (formulas).'),
    ('H1_2026', 'Half-year statements to 30 Jun 2026 with H1 2025 and FY2025 comparatives.'),
    ('KPIs', 'ARPA, membership (agency branches, new homes developments), revenue by segment, traffic.'),
    ('Shares_TVR', 'Monthly total voting rights notices Dec 2016-Nov 2026 (issued, treasury, voting rights).'),
    ('Buybacks_Monthly', 'Monthly totals of open-market share repurchases parsed from the daily Transaction in Own Shares notices.'),
    ('RMV_Price', 'Rightmove close: weekly 2006-2023, daily 2024-Dec 2026 (GBp, split-adjusted).'),
    ('Daily_2024_2026', 'Daily close for RMV, FTSE 100, FTSE 250, Auto Trader.'),
    ('Monthly_Peers_FX', 'Month-end closes for indices, listed portal peers and GBP crosses, 2006-2026.'),
    ('Dividends', 'Dividend ex-dates and amounts (split-adjusted).'),
    ('Consensus', 'Company-compiled analyst consensus (Modular Finance, Nov 2026) for 2026E-2028E.'),
    ('Peers_Fundamentals', 'Revenue, EBITDA, EBIT, net income, FCF, debt, cash, shares for 9 listed peers (Yahoo Finance).'),
    ('Peers_Snapshot', 'One row per peer: latest twelve-month figures, market value and simple multiples (formulas).'),
    ('REA_Bid', 'The four REA Group proposals of Sep 2024 with implied values recomputed from REA price and GBP/AUD (formulas).'),
    ('Macro_Rates', 'Bank of England: Bank Rate (average and month-end), gilt yields 5/10/20y, quoted mortgage rates, mortgage approvals.'),
    ('Macro_CPI', 'UK CPI annual inflation rate (ONS D7G7).'),
    ('Events', 'Corporate, deal, activism, litigation and macro events timeline.'),
    ('Holdings_TR1', 'Major shareholder notifications (TR-1) Apr 2022-Nov 2026.'),
    ('RNS_Index', 'Index of the 195 key regulatory announcements 2006-2026 with links (full texts are in the downloaded valuation folder).'),
    ('HalfYear', 'Half-year revenue, profit, EPS, interim dividend, ARPA and membership H1 2006-H1 2026 (from the half-year report texts).'),
    ('Segment_Revenue', 'Agency, New Homes, Other (and Holiday Lettings) revenue FY2008-FY2025.'),
    ('Headcount_Costs', 'Average employees, payroll costs and operating-cost commentary FY2005-FY2025.'),
    ('Early_History', 'Rightmove Group Ltd accounts 2000-2005 from Companies House: revenue, losses, payroll, staff.'),
    ('Holdings_2006_2021', 'All 296 major-holding notices 2006-2021 parsed from the announcement texts (holder, date, % of voting rights).'),
    ('Price_Checks', 'Second-source checks of disputed or key closing prices.'),
    ('Precedents', 'Portal and classifieds takeovers with EV/revenue and EV/EBITDA multiples and sources.'),
    ('Takeover_Stats', 'Takeover Panel annual statistics 2013-2026 (offer periods, firm offers, schemes, outcomes).'),
    ('Takeover_Base_Rates', 'UK possible-offer to firm-offer conversion and related base rates.'),
    ('Activism', 'Academic and survey base rates for activist campaigns, and Sachem Head campaign history.'),
    ('Short_Interest', 'FCA aggregated net short position in Rightmove (daily from Jul 2026) and historic individual disclosures.'),
    ('CAT_Cases', 'All 78 CAT collective proceedings coded for outcome, timing, claim size and similarity to Newman v Rightmove.'),
    ('CAT_Base_Rates', 'Summary base rates derived from CAT_Cases (certification, settlement, timing, recovery).'),
    ('Google_Trends', 'Monthly UK search interest for Rightmove, Zoopla and OnTheMarket since 2004 (index, peak = 100).'),
    ('AutoTrader_ARPR', 'Auto Trader average revenue per retailer forecourt FY2014-H1 FY2027 (pricing power comparison).'),
    ('Peer_KPIs', 'Pricing KPIs for Hemnet, REA, Scout24, Domain and Auto Trader.'),
    ('Competitors_CH', 'Zoopla Ltd, ZPG plc, the Silver Lake group (Zephyr Midco 2), OnTheMarket and Agents Mutual figures from Companies House accounts (revenue, operating profit, marketing, staff, headcount).'),
    ('Yield_Curves', 'Bank of England month-end spot curves (nominal, real, inflation, OIS) at standard tenors, 1970-Nov 2026.'),
    ('Housing_Monthly', 'UK housing drivers by month: HMRC transactions, Land Registry prices and sales, ONS rents, BoE mortgage rates and approvals.'),
    ('Housing_Annual', 'Annual roll-up of Housing_Monthly.'),
    ('House_Building', 'England permanent dwellings started and completed by financial year (MHCLG Live Table 213).'),
    ('Discount_Rate', 'Damodaran Jan 2026: European industry betas, costs of capital and EV/EBITDA for related industries; country equity risk premiums.'),
    ('Implied_ERP_US', 'Damodaran implied US equity risk premium by year 1960-2025.'),
    ('Zoopla_Impairment_Rates', 'Discount rates and impairments in the Zoopla/Houseful goodwill tests 2019-2025 (a private-market read on the cost of capital for a UK portal).'),
    ('RMV_Daily_Full', 'Full daily open/high/low/close/volume history since the 2006 IPO, with checked anomalies flagged.'),
    ('Sources', 'Investegate (RNS archive, investegate.co.uk/company/RMV); plc.rightmove.co.uk; Yahoo Finance chart and fundamentals APIs; Bank of England IADB; ONS MM23; Competition Appeal Tribunal; Companies House; FCA; Takeover Panel; Google Trends; HMRC; HM Land Registry; MHCLG; Damodaran Online; Reuters, Bloomberg, CoStar and REA press releases for deals.'),
]
for i, (a, b) in enumerate(rows, 4):
    put(ws, i, 1, a, BOLD); c = put(ws, i, 2, b, BLACK); c.alignment = Alignment(wrap_text=True, vertical='top')

# ---------------------------------------------------------------- Annual financials
rows = list(csv.reader(open(R('fundamentals', 'rmv_annual_financials_2006_2025.csv'))))
years = rows[0][1:]
ws = sheet('Annual_Financials', 'Rightmove: annual financial statements FY2006-FY2025 (£000 unless stated)',
           'annual results announcements via Investegate (FY2012-FY2025 parsed; FY2006-FY2010 hand-transcribed; FY2011 and FY2015 from next-year comparatives)',
           [44, 9] + [11] * len(years))
header(ws, 4, ['Item', 'Unit'] + [f'FY{y}' for y in years])
unit = lambda k: 'pence' if k.endswith('_p') else '£000'
LABELS = {'op_profit_pre_sbp': 'underlying operating profit (before share-based pay and one-offs)',
          'dps_paid_in_year_p': 'dividends per share paid in the year (not declared)',
          'lease_liabilities_SUM': 'lease liabilities (current + non-current)', 'provisions_SUM': 'provisions (all)'}
rowof = {}
r = 5
for row in rows[1:]:
    k = row[0]
    if k == 'note':
        put(ws, r, 1, 'basis note', BOLD)
        for j, v in enumerate(row[1:], 3):
            c = put(ws, r, j, v or None, NOTE); c.alignment = Alignment(wrap_text=True, vertical='top')
        ws.row_dimensions[r].height = 60
        r += 1; continue
    put(ws, r, 1, LABELS.get(k, k.replace('_', ' ')), BLACK); put(ws, r, 2, unit(k), NOTE)
    for j, v in enumerate(row[1:], 3):
        x = num(v)
        if x is not None: put(ws, r, j, x, BLUE, P2 if k.endswith('_p') else K)
    rowof[k] = r; r += 1

r += 1
put(ws, r, 1, 'Derived (formulas)', BOLD); ws.cell(row=r, column=1).fill = SUBFILL; r += 1
first, last = 3, 2 + len(years)


def ref(k, j): return f'{CL(j)}{rowof[k]}'


def drow(key, label, unit_, fmt, f):
    global r
    put(ws, r, 1, label, BLACK); put(ws, r, 2, unit_, NOTE)
    for j in range(first, last + 1):
        put(ws, r, j, f(j), BLACK, fmt)
    rowof[key] = r; r += 1


drow('rev_growth', 'revenue growth', '%', PCT, lambda j: '' if j == first else f'=IFERROR({ref("revenue",j)}/{ref("revenue",j-1)}-1,"")')
drow('und_margin', 'underlying operating margin', '%', PCT, lambda j: f'=IFERROR({ref("op_profit_pre_sbp",j)}/{ref("revenue",j)},"")')
drow('op_margin', 'statutory operating margin', '%', PCT, lambda j: f'=IFERROR({ref("op_profit",j)}/{ref("revenue",j)},"")')
drow('etr', 'effective tax rate', '%', PCT, lambda j: f'=IFERROR(-{ref("tax_expense",j)}/{ref("pbt",j)},"")')
drow('capex', 'capex (PP&E + intangibles)', '£000', K, lambda j: f'=N({ref("capex_ppe",j)})+N({ref("capex_intangibles",j)})')
drow('fcf', 'free cash flow (CFO + capex + lease principal)', '£000', K,
     lambda j: f'=IF(ISNUMBER({ref("cfo",j)}),{ref("cfo",j)}+N({ref("capex_ppe",j)})+N({ref("capex_intangibles",j)})+N({ref("lease_principal_paid",j)}),"")')
drow('fcf_margin', 'FCF margin', '%', PCT, lambda j: f'=IFERROR({CL(j)}{rowof["fcf"]}/{ref("revenue",j)},"")')
drow('fcf_conv', 'FCF / net income', '%', PCT, lambda j: f'=IFERROR({CL(j)}{rowof["fcf"]}/{ref("net_income",j)},"")')
drow('returns', 'cash returned (dividends + buybacks)', '£000', K,
     lambda j: f'=-(N({ref("dividends_paid",j)})+N({ref("buyback_cancellation",j)})+N({ref("buyback_sip_ebt",j)})+N({ref("buyback_treasury",j)}))')
drow('ret_fcf', 'cash returned / FCF', '%', PCT, lambda j: f'=IFERROR({CL(j)}{rowof["returns"]}/{CL(j)}{rowof["fcf"]},"")')
drow('netcash', 'net cash excl. leases (cash + deposits + borrowings)', '£000', K,
     lambda j: f'=N({ref("cash",j)})+N({ref("money_market_deposits",j)})+N({ref("borrowings",j)})')
# split factor input row
put(ws, r, 1, 'share split factor (10 = pre-Aug-2018 reporting)', BLACK); put(ws, r, 2, 'x', NOTE)
for j, y in zip(range(first, last + 1), years):
    c = put(ws, r, j, 10 if int(y) <= 2017 else 1, BLUE, '0'); c.fill = YEL
ws.cell(row=r, column=1).comment = Comment('EPS and DPS for FY2006-FY2017 were reported before the 10-for-1 subdivision of 31 Aug 2018 (RNS Result of Meeting 22 Aug 2018).', 'data')
rowof['split'] = r; r += 1
drow('eps_adj', 'basic EPS, split-adjusted', 'pence', P2, lambda j: f'=IFERROR({ref("eps_basic_p",j)}/{CL(j)}{rowof["split"]},"")')
drow('dps_adj', 'DPS paid in year, split-adjusted', 'pence', P2, lambda j: f'=IFERROR(IF({ref("dps_paid_in_year_p",j)}="","",{ref("dps_paid_in_year_p",j)}/{CL(j)}{rowof["split"]}),"")')
drow('wa_shares', 'implied weighted average shares, split-adjusted (net income / EPS)', 'million', K1,
     lambda j: f'=IFERROR({ref("net_income",j)}*0.1/{CL(j)}{rowof["eps_adj"]},"")')
ws.cell(row=rowof['wa_shares'], column=1).comment = Comment('£000 x 1000 / (pence / 100) / 1e6 = net income x 0.1 / EPS. FY2006 uses total EPS including discontinued operations.', 'data')

# ---------------------------------------------------------------- H1 2026
ws = sheet('H1_2026', 'Rightmove: half-year statements to 30 June 2026', 'H1 2026 results announcement (31 Jul 2026), Investegate', [40, 14, 14, 14, 16])
header(ws, 4, ['Item', 'H1 2026', 'H1 2025', 'FY2025', 'Unit'])
for i, row in enumerate(list(csv.reader(open(R('fundamentals', 'rmv_h1_2026_statements.csv'))))[1:], 5):
    put(ws, i, 1, row[0].replace('_', ' '), BLACK)
    for j in range(1, 4):
        x = num(row[j]); fmt = P2 if 'pence' in row[4] else K
        if x is not None: put(ws, i, j + 1, x, BLUE, fmt)
    put(ws, i, 5, row[4], NOTE)

# ---------------------------------------------------------------- KPIs
rows = list(csv.reader(open(R('fundamentals', 'rmv_operating_kpis_2006_2026.csv'))))
ws = sheet('KPIs', 'Rightmove: operating KPIs', 'annual and half-year results announcements; see source_note column', [10, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 28, 60])
header(ws, 4, ['Period', 'ARPA £/month', 'Agency ARPA £', 'New Homes ARPA £', 'Total membership', 'Agency branches', 'New Homes developments',
               'Revenue Agency £m', 'Revenue New Homes £m', 'Revenue Other £m', 'Revenue total £m', 'Traffic', 'Note'])
for i, row in enumerate(rows[1:], 5):
    put(ws, i, 1, row[0], BLACK)
    for j in range(1, 11):
        x = num(row[j])
        if x is not None: put(ws, i, j + 1, x, BLUE, K1 if j >= 7 else K)
    put(ws, i, 12, row[11] or None, BLUE); c = put(ws, i, 13, row[12] or None, NOTE); c.alignment = Alignment(wrap_text=True)

# ---------------------------------------------------------------- Shares TVR
rows = list(csv.reader(open(R('fundamentals', 'rmv_total_voting_rights_2016_2026.csv'))))
ws = sheet('Shares_TVR', 'Rightmove: issued shares, treasury shares and voting rights (monthly notices)', 'Total Voting Rights RNS notices via Investegate', [13, 18, 15, 13, 15, 10, 18, 60])
header(ws, 4, ['Announced', 'As at', 'Issued shares', 'Treasury', 'Voting rights', 'Split factor', 'Voting rights (post-split basis)', 'Flag'])
for i, row in enumerate(rows[1:], 5):
    put(ws, i, 1, dt.datetime.strptime(row[0], '%d %b %Y').date(), BLUE, 'dd-mmm-yyyy')
    put(ws, i, 2, row[1], BLUE)
    put(ws, i, 3, int(row[2]), BLUE, K); put(ws, i, 4, int(row[3]), BLUE, K)
    put(ws, i, 5, f'=C{i}-D{i}', BLACK, K); put(ws, i, 6, int(row[5]), BLUE, '0'); put(ws, i, 7, f'=E{i}*F{i}', BLACK, K)
    if row[7]: put(ws, i, 8, row[7], NOTE)

# ---------------------------------------------------------------- Buybacks monthly (optional file)
bb = R('fundamentals', 'rmv_buybacks_monthly.csv')
if os.path.exists(bb):
    rows = list(csv.reader(open(bb)))
    ws = sheet('Buybacks_Monthly', 'Rightmove: open-market share repurchases by month', 'Transaction in Own Shares RNS notices via Investegate (parsed in browser; daily detail in the valuation folder)', [11, 16, 16, 18, 16, 12, 40])
    header(ws, 4, rows[0])
    for i, row in enumerate(rows[1:], 5):
        put(ws, i, 1, row[0], BLUE)
        for j in range(1, len(row)):
            x = num(row[j])
            if isinstance(x, float): put(ws, i, j + 1, x, BLUE, P2 if j == 3 else K)
            elif x: put(ws, i, j + 1, x, NOTE)

# ---------------------------------------------------------------- RMV price
ws = sheet('RMV_Price', 'Rightmove share price (GBp, split-adjusted)', 'Yahoo Finance chart API (RMV.L)', [13, 11, 10])
header(ws, 4, ['Date', 'Close (p)', 'Frequency'])
i = 5
for d, v in blocks(R('prices', 'rmv_weekly_2006_2023.txt'))['WEEKLY']:
    put(ws, i, 1, d6(d), BLUE, 'dd-mmm-yyyy'); put(ws, i, 2, v, BLUE, '0.00'); put(ws, i, 3, 'weekly', NOTE); i += 1
for d, v in blocks(R('prices', 'rmv_daily_2024_2026.txt'))['RMV_DAILY']:
    put(ws, i, 1, d6(d), BLUE, 'dd-mmm-yyyy'); put(ws, i, 2, v, BLUE, '0.00'); put(ws, i, 3, 'daily', NOTE); i += 1

# ---------------------------------------------------------------- daily 2024-2026
b = blocks(R('prices', 'daily_benchmarks_2024_2026.txt')); rm = dict(blocks(R('prices', 'rmv_daily_2024_2026.txt'))['RMV_DAILY'])
ws = sheet('Daily_2024_2026', 'Daily closes 2024 to Dec 2026', 'Yahoo Finance chart API', [13, 11, 11, 11, 11])
header(ws, 4, ['Date', 'RMV (p)', 'FTSE 100', 'FTSE 250', 'Auto Trader (p)'])
ser = [dict(b['^FTSE']), dict(b['^FTMC']), dict(b['AUTO.L'])]
for i, d in enumerate(sorted(set(rm) | set(ser[0])), 5):
    put(ws, i, 1, d6(d), BLUE, 'dd-mmm-yyyy')
    for j, s in enumerate([rm] + ser, 2):
        if d in s: put(ws, i, j, s[d], BLUE, '#,##0.00')

# ---------------------------------------------------------------- monthly peers & FX
b = blocks(R('prices', 'monthly_benchmarks_peers_fx.txt'))
names = {'^FTSE': 'FTSE 100', '^FTMC': 'FTSE 250', 'AUTO.L': 'Auto Trader (GBp)', 'BCG.L': 'Baltic Classifieds (GBP)', 'REA.AX': 'REA Group (AUD)',
         'CAR.AX': 'CAR Group (AUD)', 'G24.DE': 'Scout24 (EUR)', 'HEM.ST': 'Hemnet (SEK)', 'SMG.SW': 'Swiss Marketplace Grp (CHF)', 'Z': 'Zillow C (USD)',
         'CSGP': 'CoStar (USD)', '^AXJO': 'ASX 200', 'GBPAUD=X': 'AUD per GBP', 'GBPEUR=X': 'EUR per GBP', 'GBPSEK=X': 'SEK per GBP',
         'GBPCHF=X': 'CHF per GBP', 'GBPUSD=X': 'USD per GBP'}
tick = list(b)
ws = sheet('Monthly_Peers_FX', 'Month-end closes: indices, listed portal peers, GBP exchange rates', 'Yahoo Finance chart API (last close of each month; Dec 2026 = 1 Dec)', [10] + [13] * len(tick))
header(ws, 4, ['Month'] + [f'{names[t]}\n{t}' for t in tick])
ws.row_dimensions[4].height = 42
months = sorted({m for t in tick for m, _ in b[t]})
mrow = {}
for i, m in enumerate(months, 5):
    put(ws, i, 1, f'20{m[:2]}-{m[2:]}', BLUE); mrow[m] = i
for j, t in enumerate(tick, 2):
    for m, v in b[t]:
        put(ws, mrow[m], j, v, BLUE, '#,##0.00##')
MONTHLY_LAST = 4 + len(months)
mcol = {t: CL(j) for j, t in enumerate(tick, 2)}

# ---------------------------------------------------------------- dividends
ws = sheet('Dividends', 'Rightmove dividends by ex-date (GBp per share, split-adjusted)', 'Yahoo Finance; 2020 final dividend was cancelled (COVID)', [13, 10, 10, 60])
header(ws, 4, ['Ex-date', 'Type', 'Value', 'Note'])
for i, row in enumerate(list(csv.reader(open(R('prices', 'rmv_dividends_splits_yahoo.csv'))))[1:], 5):
    put(ws, i, 1, dt.date.fromisoformat(row[0]), BLUE, 'dd-mmm-yyyy'); put(ws, i, 2, row[1], BLUE)
    x = num(row[2]); put(ws, i, 3, x, BLUE, '0.00' if isinstance(x, float) else None); put(ws, i, 4, row[3] or None, NOTE)

# ---------------------------------------------------------------- consensus
rows = list(csv.reader(open(R('fundamentals', 'consensus_modular_finance_nov2026.csv'))))
ws = sheet('Consensus', 'Analyst consensus compiled for Rightmove by Modular Finance', rows[0][1], [9, 36, 8, 10, 10, 10, 10, 12])
header(ws, 4, rows[1])
for i, row in enumerate(rows[2:], 5):
    for j, v in enumerate(row, 1):
        x = num(v); put(ws, i, j, x, BLUE, '#,##0.00' if isinstance(x, float) else None)

# ---------------------------------------------------------------- peers long + snapshot
rows = list(csv.reader(open(R('fundamentals', 'peers_yahoo_fundamentals_long.csv'))))
ws = sheet('Peers_Fundamentals', 'Listed peers: reported fundamentals (millions of reporting currency; EPS per share)', 'Yahoo Finance fundamentals-timeseries API, pulled 1 Dec 2026', [10, 9, 15, 24, 12, 16])
header(ws, 4, rows[0])
for i, row in enumerate(rows[1:], 5):
    for j, v in enumerate(row[:5], 1): put(ws, i, j, v, BLUE)
    put(ws, i, 6, float(row[5]), BLUE, '#,##0.00##')
PL = 4 + len(rows) - 1

ws = sheet('Peers_Snapshot', 'Listed peers: latest twelve months and simple multiples (reporting currency, millions)',
           'Peers_Fundamentals (TTM and latest balance sheet) and Monthly_Peers_FX (latest price); formulas', [11, 9, 9, 9, 11, 11, 11, 11, 11, 11, 11, 11, 11, 12, 12, 10, 10, 10])
cols = ['Ticker', 'Report ccy', 'Price ccy', 'Price scale', 'FX (report per price ccy)', 'Latest price', 'Shares (m)', 'Market cap',
        'Debt', 'Cash', 'EV', 'TTM revenue', 'TTM EBITDA', 'TTM EBIT', 'TTM net income', 'EV/EBITDA', 'EV/EBIT', 'P/E']
header(ws, 4, cols); ws.row_dimensions[4].height = 30
peers = [('RMV.L', 'GBP', 'GBp', 0.01, None), ('AUTO.L', 'GBP', 'GBp', 0.01, None), ('BCG.L', 'EUR', 'GBP', 1, 'GBPEUR=X'), ('REA.AX', 'AUD', 'AUD', 1, None),
         ('CAR.AX', 'AUD', 'AUD', 1, None), ('G24.DE', 'EUR', 'EUR', 1, None), ('HEM.ST', 'SEK', 'SEK', 1, None), ('SMG.SW', 'CHF', 'CHF', 1, None),
         ('Z', 'USD', 'USD', 1, None), ('CSGP', 'USD', 'USD', 1, None)]
LF = "'Peers_Fundamentals'"
def sif(t, basis, field): return f'SUMIFS({LF}!$F$5:$F${PL},{LF}!$A$5:$A${PL},"{t}",{LF}!$C$5:$C${PL},"{basis}",{LF}!$D$5:$D${PL},"{field}")'
for i, (t, rc, pc, sc, fx) in enumerate(peers, 5):
    put(ws, i, 1, t, BLACK); put(ws, i, 2, rc, BLUE); put(ws, i, 3, pc, BLUE); put(ws, i, 4, sc, BLUE, '0.00')
    if fx: put(ws, i, 5, f"='Monthly_Peers_FX'!{mcol[fx]}{MONTHLY_LAST}", GREEN, '0.0000')
    else: put(ws, i, 5, 1, BLUE, '0.0000')
    if t == 'RMV.L':
        put(ws, i, 6, "=INDEX('Daily_2024_2026'!B:B,MATCH(9.99E+307,'Daily_2024_2026'!B:B))", GREEN, '#,##0.00')
        put(ws, i, 7, "=INDEX('Shares_TVR'!E:E,5)/1000000", GREEN, '#,##0.0')
        ws.cell(row=i, column=7).comment = Comment('Voting rights at 30 Nov 2026 (latest TVR notice), not the Yahoo share count.', 'data')
    else:
        put(ws, i, 6, f"='Monthly_Peers_FX'!{mcol[t]}{MONTHLY_LAST}", GREEN, '#,##0.00')
        put(ws, i, 7, f'={sif(t,"latest_quarter","OrdinarySharesNumber")}', BLACK, '#,##0.0')
    put(ws, i, 8, f'=F{i}*D{i}*E{i}*G{i}', BLACK, '#,##0')
    if t == 'RMV.L':
        put(ws, i, 9, "=-'H1_2026'!B30-'H1_2026'!B33", GREEN, '#,##0.0')
        ws.cell(row=i, column=9).comment = Comment('Lease liabilities at 30 Jun 2026 in £m (£000/1000 applied below). RCF drawings after June are not in this figure: see Nov 2026 trading update.', 'data')
        ws.cell(row=i, column=9).value = "=-('H1_2026'!B30+'H1_2026'!B33)/1000"
        put(ws, i, 10, "=('H1_2026'!B27+'H1_2026'!B26)/1000", GREEN, '#,##0.0')
        for j, fld in zip(range(12, 16), ['TotalRevenue', 'EBITDA', 'OperatingIncome', 'NetIncome']):
            put(ws, i, j, f'={sif(t,"ttm",fld)}', BLACK, '#,##0.0')
    else:
        put(ws, i, 9, f'={sif(t,"latest_quarter","TotalDebt")}', BLACK, '#,##0.0')
        put(ws, i, 10, f'={sif(t,"latest_quarter","CashAndCashEquivalents")}', BLACK, '#,##0.0')
        for j, fld in zip(range(12, 16), ['TotalRevenue', 'EBITDA', 'OperatingIncome', 'NetIncome']):
            put(ws, i, j, f'={sif(t,"ttm",fld)}', BLACK, '#,##0.0')
    put(ws, i, 11, f'=H{i}+I{i}-J{i}', BLACK, '#,##0')
    put(ws, i, 16, f'=IFERROR(IF(M{i}>0,K{i}/M{i},"n/m"),"")', BLACK, '0.0x')
    put(ws, i, 17, f'=IFERROR(IF(N{i}>0,K{i}/N{i},"n/m"),"")', BLACK, '0.0x')
    put(ws, i, 18, f'=IFERROR(IF(O{i}>0,H{i}/O{i},"n/m"),"")', BLACK, '0.0x')
n = 5 + len(peers)
put(ws, n + 1, 1, 'Notes: market cap = price x scale x FX x shares, in reporting currency. RMV debt = lease liabilities only at 30 Jun 2026; the new £200m RCF was being drawn from H2 2026. TTM periods differ by company (see Peers_Fundamentals period_end). Zillow and CoStar have low or negative EBIT, so multiples are not meaningful for them. Auto Trader and RMV both show 531.2p on 1 Dec 2026 in the Yahoo data; check before relying on it.', NOTE)

# ---------------------------------------------------------------- REA bid
rows = list(csv.reader(open(R('events', 'rea_2024_proposals.csv'))))
bw = blocks(R('prices', 'rea_gbpaud_bid_window_2024.txt'))
ws = sheet('REA_Bid', 'REA Group possible offer for Rightmove, September 2024', 'REA and Rightmove RNS announcements 2-30 Sep 2024; REA and GBP/AUD closes from Yahoo', [9, 12, 12, 9, 11, 10, 12, 13, 13, 14, 14, 50])
header(ws, 4, ['Proposal', 'Made', 'Rejected', 'Cash (p)', 'REA shares per RMV share', 'Special div (p)', 'Value as stated (p)', 'REA close on day made (A$)',
               'GBP/AUD on day made', 'Implied value recomputed (p)', 'Premium to undisturbed 556p', 'Basis of stated value'])
ws.row_dimensions[4].height = 42
reap = dict(bw['REA.AX']); fxp = dict(bw['GBPAUD=X'])
# price lookup tables to the right (separate date lists: Yahoo FX stamps can fall a day earlier than trading days)
for col, lab in zip([14, 15, 17, 18], ['REA date', 'REA.AX A$', 'FX date', 'AUD per GBP']):
    c = put(ws, 4, col, lab, HDR); c.fill = HFILL; ws.column_dimensions[CL(col)].width = 12
rd = sorted(reap); fd = sorted(fxp)
for i, d in enumerate(rd, 5):
    put(ws, i, 14, d6(d), BLUE, 'dd-mmm-yyyy'); put(ws, i, 15, reap[d], BLUE, '0.00')
for i, d in enumerate(fd, 5):
    put(ws, i, 17, d6(d), BLUE, 'dd-mmm-yyyy'); put(ws, i, 18, fxp[d], BLUE, '0.0000')
LR = 4 + len(rd); LFX = 4 + len(fd)
for i, row in enumerate(rows[1:], 5):
    put(ws, i, 1, int(row[0]), BLUE)
    put(ws, i, 2, dt.datetime.strptime(row[1], '%d-%b-%Y').date(), BLUE, 'dd-mmm-yyyy')
    put(ws, i, 3, dt.datetime.strptime(row[2], '%d-%b-%Y').date(), BLUE, 'dd-mmm-yyyy')
    put(ws, i, 4, float(row[3]), BLUE, '0'); put(ws, i, 5, float(row[4]), BLUE, '0.0000'); put(ws, i, 6, float(row[5]), BLUE, '0')
    if row[6]: put(ws, i, 7, float(row[6]), BLUE, '0')
    put(ws, i, 8, f'=IFERROR(INDEX($O$5:$O${LR},MATCH(B{i},$N$5:$N${LR},1)),"")', BLACK, '0.00')
    put(ws, i, 9, f'=IFERROR(INDEX($R$5:$R${LFX},MATCH(B{i},$Q$5:$Q${LFX},1)),"")', BLACK, '0.0000')
    put(ws, i, 10, f'=IFERROR(D{i}+E{i}*H{i}/I{i}*100+F{i},"")', BLACK, '0')
    put(ws, i, 11, f'=IFERROR(J{i}/556-1,"")', BLACK, PCT)
    c = put(ws, i, 12, row[7], NOTE); c.alignment = Alignment(wrap_text=True)
put(ws, 10, 1, 'Recomputed value uses REA close on the day the proposal was made (or the prior trading day) and Yahoo GBP/AUD; small differences from the announced figures come from the FX source and timing. Proposal 4 includes the 6p special dividend.', NOTE)

# ---------------------------------------------------------------- macro rates
a = list(csv.reader(open(R('macro', 'boe_rates_mortgages_monthly.csv'))))
bq = {row[0]: row[1:] for row in csv.reader(open(R('macro', 'boe_bankrate_mortgage_rates_monthly.csv')))}
ws = sheet('Macro_Rates', 'UK interest rates and mortgage approvals (monthly)', 'Bank of England Interactive Database (IADB); series codes in header', [13, 11, 11, 11, 11, 13, 11, 11, 11, 11])
header(ws, 4, ['Month end', 'Bank Rate avg %\nIUMABEDR', 'Gilt 5y %\nIUMSNPY', 'Gilt 10y %\nIUMMNPY', 'Gilt 20y %\nIUMLNPY', 'Mortgage approvals\nLPMVTVX',
               'Bank Rate month-end %\nIUMBEDR', '2y fixed 75% LTV %\nIUMBV34', '5y fixed 75% LTV %\nIUMBV42', 'SVR %\nIUMTLMV'])
ws.row_dimensions[4].height = 44
for i, row in enumerate(a[1:], 5):
    put(ws, i, 1, dt.datetime.strptime(row[0], '%d %b %Y').date(), BLUE, 'mmm-yyyy')
    for j, v in enumerate(row[1:], 2): put(ws, i, j, float(v), BLUE, K if j == 6 else '0.00')
    for j, v in enumerate(bq.get(row[0], []), 7): put(ws, i, j, float(v), BLUE, '0.00')
put(ws, 5 + len(a) - 1, 1, 'Bank Rate raised to 4.00% on 5 Nov 2026 (not yet in the monthly series above).', NOTE)

cpi = open(R('macro', 'ons_cpi_annual_rate_monthly.txt')).read().split('\n', 1)[1].split()
ws = sheet('Macro_CPI', 'UK CPI annual inflation rate (%)', 'ONS series D7G7 (dataset MM23), release 18 Nov 2026', [10, 10])
header(ws, 4, ['Month', 'CPI y/y %'])
for i, t in enumerate(cpi, 5):
    m, v = t.split(','); put(ws, i, 1, f'20{m[:2]}-{m[2:]}', BLUE); put(ws, i, 2, float(v), BLUE, '0.0')

# ---------------------------------------------------------------- text tables
def table(name, title, source, path, widths, skip=0):
    rows = list(csv.reader(open(path)))[skip:]
    ws = sheet(name, title, source, widths)
    header(ws, 4, rows[0])
    for i, row in enumerate(rows[1:], 5):
        for j, v in enumerate(row, 1):
            x = num(v); c = put(ws, i, j, x if isinstance(x, float) else (v or None), BLUE)
            if isinstance(x, float): c.number_format = '#,##0.####'
            c.alignment = Alignment(wrap_text=j > 2, vertical='top')
    return ws

table('Events', 'Timeline: corporate, deal, activism, litigation and macro events', 'RNS announcements; CAT; Reuters; Bloomberg; CoStar, REA and Bank of England releases (source column)',
      R('events', 'events_deals_activism_litigation.csv'), [12, 15, 60, 60, 45])
table('Holdings_TR1', 'Major shareholder notifications (TR-1), Apr 2022-Nov 2026', 'Holding(s) in Company RNS via Investegate; % of voting rights', R('events', 'major_holdings_tr1_2022_2026.csv'), [13, 40, 13, 11, 11, 11, 14, 12, 50])
ws = table('RNS_Index', 'Key Rightmove regulatory announcements 2006-2026', 'Investegate', R('events', 'rns_key_announcements_2006_2026.csv'), [13, 8, 60, 100])
table('Form8_2024', 'Takeover Code Form 8 dealing disclosures per day during the REA offer period', 'Investegate RMV page', R('events', 'form8_disclosures_by_day_2024.csv'), [13, 12, 70])


# ---------------------------------------------------------------- v2 sheets (added 1 Dec 2026, second pass)
D2 = lambda *p: R('device_data', *p)
table('HalfYear', 'Rightmove half-year results H1 2006-H1 2026 (£m unless stated)', 'half-year report texts (Investegate); see source_file column', R('fundamentals', 'rmv_half_year_2006_2026.csv'), [9, 11, 9, 9, 9, 9, 7, 18, 8, 8, 9, 9, 9, 8, 60, 40])
table('Segment_Revenue', 'Rightmove revenue by segment FY2008-FY2025 (£000)', 'segment notes in annual results announcements; FY2022-FY2025 from financial review (£m to 1dp)', R('fundamentals', 'rmv_segment_revenue_2008_2025.csv'), [7, 11, 11, 11, 11, 11, 11, 60])
table('Headcount_Costs', 'Rightmove headcount and payroll FY2005-FY2025', 'note 7 of the annual accounts and financial review commentary; see source column', R('fundamentals', 'rmv_headcount_costs_2005_2025.csv'), [7, 9, 11, 11, 9, 11, 11, 11, 40, 50, 50])
table('Early_History', 'Rightmove Group Ltd 2000-2005 (£000)', 'Companies House filings for company 03997679 (OCR of scanned accounts)', R('fundamentals', 'rmv_early_history_2000_2005.csv'), [6, 18, 10, 10, 10, 10, 10, 9, 16, 60, 50])
table('Holdings_2006_2021', 'Major holding notices 2006-2021 (% of voting rights)', 'Holding(s) in Company announcements via Investegate, parsed by scripts/parse_holdings_pre2022.py', R('events', 'major_holdings_2006_2021_parsed.csv'), [12, 20, 14, 40, 25, 18, 30, 9, 9, 10, 10, 12, 50])
table('Price_Checks', 'Second-source checks of key closing prices', 'see source column', R('prices', 'price_verification_2026-12-01.csv'), [11, 7, 10, 50, 50, 22, 60])
table('Precedents', 'Precedent transactions: property portals and classifieds', 'deal announcements, offer documents and press (sources column)', D2('events', 'precedent_transactions_portals_classifieds.csv'), [12, 11, 16, 30, 8, 22, 30, 12, 5, 12, 9, 22, 10, 10, 9, 9, 12, 8, 8, 8, 30, 40, 50])
table('Takeover_Stats', 'Takeover Panel statistics by Panel year (to 31 March)', 'Takeover Panel annual reports 2014-2026, Statistics section', D2('events', 'takeover_panel_annual_reports', 'takeover_panel_statistics_2013_2026.csv'), [8, 9] + [10] * 18 + [50])
table('Takeover_Base_Rates', 'UK takeover base rates', 'Takeover Panel; academic and adviser studies (source column)', D2('events', 'uk_takeover_base_rates.csv'), [30, 40, 12, 12, 60])
ws = table('Activism', 'Activist campaign base rates', 'academic studies and campaign trackers (source column)', D2('events', 'activism_base_rates.csv'), [30, 40, 12, 12, 60])
table('Sachem_Campaigns', 'Sachem Head Capital: past campaigns and outcomes', 'press and company announcements (source column)', D2('events', 'sachem_head_campaigns.csv'), [12, 22, 30, 40, 50])
table('Short_Interest', 'Rightmove aggregated net short position (% of issued shares), daily from Jul 2026', 'FCA aggregated net short position publication', D2('events', 'short_positions', 'rightmove_aggregated_net_short_daily_2026.csv'), [12, 12, 10, 60])
table('Short_Disclosures', 'Individual net short disclosures in Rightmove 2014-Jul 2026 (>= 0.5%)', 'FCA historic short position disclosures (10 Jul 2026 file)', D2('events', 'short_positions', 'rightmove_short_positions_historic_disclosures_10.07.2026.csv'), [40, 30, 12, 12, 12])
table('CAT_Cases', 'CAT collective proceedings coded (as at 1 Dec 2026)', 'CAT case pages and judgments; Simmons & Simmons tracker (19 Oct 2026); CMS report 2026', D2('litigation', 'cat_collective_actions', 'cat_collective_actions_coded_2026-12-01.csv'), [10, 30, 11, 30, 14, 16, 16, 30, 10, 10, 9, 9, 20, 14, 11, 40, 18, 18, 11, 10, 50, 8, 8, 8, 8, 8])
table('CAT_Base_Rates', 'Base rates from the coded CAT cases', 'scripts/cat_base_rates.py on CAT_Cases', D2('litigation', 'cat_collective_actions', 'cat_base_rates_summary_2026-12-01.csv'), [40, 40, 10, 6, 60])
table('Google_Trends', 'Google Trends UK search interest, monthly since 2004 (peak = 100 within the query)', 'Google Trends API (explore / multiline), pulled 1 Dec 2026', D2('market', 'google_trends', 'gtrends_GB_monthly_2004_rightmove_zoopla_otm_2026-12-01.csv'), [12, 11, 11, 13, 9])
table('AutoTrader_ARPR', 'Auto Trader ARPR and retailer forecourts', 'Auto Trader results announcements FY2015-H1 FY2027', D2('peers', 'autotrader_arpr_forecourts.csv'), [10, 12, 12, 14, 40, 50])
table('Peer_KPIs', 'Pricing and yield KPIs at listed portal peers', 'company results (source column)', D2('peers', 'peer_monetization_kpis.csv'), [22, 36, 14, 12, 12, 10, 60, 45])
table('Competitors_CH', 'UK competitors from Companies House accounts (£000)', 'Companies House filings (OCR of scanned accounts; page references in source_file)', R('competitors', 'competitor_financials_companies_house.csv'), [30, 12, 18, 11, 6, 10, 10, 10, 10, 10, 10, 9, 10, 9, 60, 50])
table('Yield_Curves', 'Bank of England month-end spot curves (% , continuously compounded)', 'BoE yield curve archive (GLC nominal, real, inflation; OIS) via scripts/build_yield_curve_tables.py', D2('macro', 'rates_boe', 'tidy', 'uk_spot_curves_month_end_wide.csv'), [11] + [8] * 48)
table('Housing_Monthly', 'UK housing drivers by month', 'HMRC monthly property transactions (Nov 2026); HM Land Registry UK HPI full file (Sep 2026); ONS PIPR (Nov 2026); BoE IADB', D2('macro', 'housing', 'tidy', 'uk_housing_drivers_monthly.csv'), [9] + [11] * 48)
table('Housing_Annual', 'UK housing drivers by calendar year', 'roll-up of Housing_Monthly (2026 partial; hmrc_months column)', D2('macro', 'housing', 'tidy', 'uk_housing_drivers_annual.csv'), [7] + [13] * 11)
table('House_Building', 'England permanent dwellings started and completed, by financial year', 'MHCLG Live Table 213', D2('macro', 'housing', 'tidy', 'england_house_building_financial_year.csv'), [12] + [13] * 9)
ws = table('Discount_Rate', 'Damodaran January 2026: European industry betas (selected industries)', 'Damodaran Online betaEurope.xls (updated 5 Jan 2026)', D2('macro', 'discount_rate', 'tidy', 'damodaran_beta_europe_selected_industries_jan2026.csv'), [14, 34] + [11] * 15)
table('Cost_of_Capital_EU', 'Damodaran January 2026: European industry cost of capital (selected industries)', 'Damodaran Online waccEurope.xls', D2('macro', 'discount_rate', 'tidy', 'damodaran_wacc_europe_selected_industries_jan2026.csv'), [14, 34] + [11] * 11)
table('EV_EBITDA_EU', 'Damodaran January 2026: European industry EV multiples (selected industries)', 'Damodaran Online vebitdaEurope.xls', D2('macro', 'discount_rate', 'tidy', 'damodaran_ev_ebitda_europe_selected_industries_jan2026.csv'), [16, 34] + [11] * 9)
table('Country_ERP', 'Damodaran January 2026: equity risk premiums by country (selected)', 'Damodaran Online ctryprem.xlsx (mature-market implied ERP 4.23% at start of 2026)', D2('macro', 'discount_rate', 'tidy', 'damodaran_country_erp_jan2026.csv'), [16, 22, 10, 12, 12, 12, 12, 12, 12])
table('Implied_ERP_US', 'Damodaran implied US equity risk premium by year', 'Damodaran Online histimpl.xls', D2('macro', 'discount_rate', 'tidy', 'damodaran_implied_erp_us_1960_2025.csv'), [7] + [11] * 18)

table('Zoopla_Impairment_Rates', 'Discount rates in Zoopla/Houseful goodwill impairment tests', 'Zephyr Midco 2 Ltd and Houseful Ltd accounts (Companies House)', R('competitors', 'houseful_zoopla_impairment_test_rates.csv'), [11, 32, 10, 10, 10, 11, 70, 45])
# full daily RMV history (Yahoo), with the bad 4 Feb 2010 print flagged
rows = list(csv.reader(open(R('device_data', 'prices', 'RMV_L.csv'))))
ws = sheet('RMV_Daily_Full', 'Rightmove daily prices 10 Mar 2006 - 1 Dec 2026 (GBp, split-adjusted)', 'Yahoo Finance chart API (query2 v8), pulled 1 Dec 2026; adj_close also adjusts for dividends', [12, 10, 10, 10, 10, 10, 14, 30])
header(ws, 4, rows[0] + ['flag'])
for i, row in enumerate(rows[1:], 5):
    put(ws, i, 1, dt.date.fromisoformat(row[0]), BLUE, 'yyyy-mm-dd')
    for j, v in enumerate(row[1:], 2):
        put(ws, i, j, float(v) if v not in ('', 'null') else None, BLUE, '#,##0.00' if j < 7 else '#,##0')
    if row[0] == '2010-02-04': put(ws, i, 8, 'bad print: open=high=low=close; exclude', BLACK)
    if row[0] == '2006-07-19': put(ws, i, 8, 'real: Government HIPs U-turn', BLACK)
    if row[0] == '2024-09-02': put(ws, i, 8, 'real: REA possible offer (+27.4%)', BLACK)

for w in wb.worksheets:
    w.sheet_view.showGridLines = False
wb.save(OUT)
print('saved', OUT, [w.title for w in wb.worksheets])
