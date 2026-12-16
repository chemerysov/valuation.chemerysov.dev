# Peer financial figures taken from each company's own reports and filings (not data vendors).
# Flow items are (latest full year, current year-to-date, same period a year earlier); LTM = FY + YTD - prior YTD.
# Where the latest report IS the full year, YTD and prior YTD are 0.
# Units: millions of reporting currency; EPS in currency units per share (not pence/cents); shares in millions.
exec(open(__import__('os').path.join(__import__('os').environ.get('VAL_DIR', '.'), 'scripts', 'peer_reports', 'us_sec.py')).read())

def us(tk, name, grp, close, reg, emp_date='31 Dec 2025'):
    d = US[tk]
    return dict(name=name, tk=tk, grp=grp, close=close, reg=reg, ccy='USD', fy_lab='FY Dec-2025', ytd_lab='9M to Sep-2026', ltm_end='30 Sep 2026',
                rev=d['rev'], op=d['op'], da=d['da'], ni=d['ni'], eps=d['eps'], ocf=d['ocf'], capex=d['capex'], cebitda=None, cebitda_lab='',
                cash=d['cash'], debt=d['debt'], lease=d['lease'], nonop=0, nci=0, shares=d['shares'], emp=d['emp'],
                bs_note=f"cash: {d['cash_note']}; debt: {d['debt_note']}; leases: {d['lease_note']}", sh_note=d['shares_note'], emp_note=d['emp_note'],
                src=f"{d['fy']}; {d['q']} (SEC EDGAR XBRL company facts and filing text)", flags='')

PEERS = [
 dict(name='REA Group', tk='REA.AX', grp='Property portals', close=1, reg=1, ccy='AUD', fy_lab='FY Jun-2026', ytd_lab='(latest report is the full year)', ltm_end='30 Jun 2026',
      rev=(1730.4, 0, 0), op=(957.5, 0, 0), da=(133.0, 0, 0), ni=(673.0, 0, 0), eps=(5.101, 0, 0), ocf=(771.4, 0, 0), capex=(140.7, 0, 0),
      cebitda=(1121.3, 0, 0), cebitda_lab='EBITDA from core operations excl. associates, continuing (ex India)',
      cash=365.6, debt=0.0, lease=75.6, nonop=51.2, nci=0, shares=130.859812, emp=1921,
      bs_note='cash 365.6; interest-bearing loans and borrowings 75.6 are lease liabilities (8.1 current + 67.5 non-current, note 9(k)); REA India held for sale: assets 84.4 less liabilities 33.2 = 51.2 treated as non-operating',
      sh_note='130,859,812 fully paid ordinary shares at 6 Jul 2026 (annual report, listing information)', emp_note='employee numbers, continuing basis, 30 Jun 2026 (historical results table)',
      src='Appendix 4E and 2026 Annual Report, ASX 6 Aug 2026 (announcements.asx.com.au/asxpdf/20260806/pdf/072gll4f7pt49b.pdf): revenue = total operating income (continuing), EBIT, D&A, profit and diluted EPS from continuing operations; FY26 results release (072glql0b10gc1.pdf) for core EBITDA',
      flags='operating cash flow includes India (discontinued)'),
 dict(name='Scout24', tk='G24.DE', grp='Property portals', close=1, reg=1, ccy='EUR', fy_lab='FY Dec-2025', ytd_lab='9M to Sep-2026', ltm_end='30 Sep 2026',
      rev=(649.561, 570.5, 483.8), op=(291.709, 287.7, 220.5), da=(49.620, 42.3, 36.3), ni=(240.043, 202.8, 190.5), eps=(3.33, 2.90, 2.64), ocf=(284.839, 0, 0), capex=(21.074, 0, 0),
      cebitda=(405.7, 344.7, 299.6), cebitda_lab='ordinary operating EBITDA',
      cash=44.2, debt=617.0, lease=40.0, nonop=0, nci=0, shares=67.37, emp=1201,
      bs_note='30 Sep 2026: cash 44.2; other financial liabilities 316.9 current + 300.1 non-current; lease liabilities 10.9 + 29.1 (company net debt 612.7)',
      sh_note='71,369,660 outstanding at 31 Dec 2025 (annual report note 4.12) less "over 4 million" shares bought back in 9M 2026 (Q3 statement); approximate',
      emp_note='average employees 2025 (annual report note 3.4); excludes Spanish portals bought in 2026',
      src='Annual Report 2025 (income statement, cash flow statement, notes); Group quarterly statement Q3/9M 2026, 4 Nov 2026 (scout24.com)',
      flags='9M EPS is basic (diluted not given); operating cash flow and capex are FY2025 because the Q3 statement has no cash flow statement'),
 dict(name='Hemnet', tk='HEM.ST', grp='Property portals', close=1, reg=1, ccy='SEK', fy_lab='FY Dec-2025', ytd_lab='9M to Sep-2026', ltm_end='30 Sep 2026',
      rev=(1526.8, 920.4, 1178.7), op=(673.8, 334.2, 544.0), da=(93.7, 71.6, 69.8), ni=(520.6, 251.0, 420.3), eps=(5.48, 2.74, 4.41), ocf=(598.1, 340.9, 523.7), capex=(25.7, 20.0, 19.8),
      cebitda=(767.5, 405.8, 613.8), cebitda_lab='EBITDA (company measure)',
      cash=162.8, debt=867.1, lease=13.2, nonop=0, nci=0, shares=89.436236, emp=174,
      bs_note='30 Sep 2026: cash 162.8; liabilities to credit institutions 597.1 non-current + 270.0 current; lease liabilities 3.4 + 9.8 (company net debt 717.5)',
      sh_note='89,436,236 outstanding at 30 Sep 2026 (3,189,110 held in treasury)', emp_note='employees at 30 Sep 2026',
      src='Interim report Q3 2026, 22 Oct 2026 (storage.mfn.se/756c70d9-d5ab-418d-b1be-c0392061788f/hemnet-quarterly-report-q3-2026-eng.pdf); report gives LTM figures directly',
      flags='D&A = EBITDA less operating profit; capex = investments in intangible plus tangible assets'),
 dict(name='Swiss Marketplace Group', tk='SMG.SW', grp='Property portals', close=1, reg=1, ccy='CHF', fy_lab='FY Dec-2025', ytd_lab='H1 to Jun-2026', ltm_end='30 Jun 2026',
      rev=(331.989, 179.757, 161.500), op=(89.316, 70.592, 37.451), da=(55.567, 28.612, 27.218), ni=(67.694, 56.417, 27.834), eps=(0.69, 0.57, 0.29), ocf=(140.498, 92.891, 81.718), capex=(33.870, 14.021, 15.587),
      cebitda=(180.161, 101.475, 87.639), cebitda_lab='Adjusted EBITDA (excludes IPO and other one-off costs)',
      cash=67.653, debt=229.878, lease=9.910, nonop=0, nci=0, shares=97.909402, emp=859,
      bs_note='30 Jun 2026: cash 67.653; financial liabilities 28.345 current + 201.533 non-current; lease liabilities 2.242 + 7.668; non-controlling interests negative (-6.7), ignored',
      sh_note='98,145,200 registered shares (annual report 2025) less 235,798 treasury shares at 30 Jun 2026', emp_note='FTEs at 31 Dec 2025 (annual report)',
      src='Half-Year Report 2026, 25 Aug 2026 (report.swissmarketplace.group/2026/hyr); Annual Report 2025 (report.swissmarketplace.group/2025/ar)',
      flags='FY2025 statutory EBITDA depressed by IPO costs'),
 us('Z', 'Zillow Group', 'Property portals', 0, 0),
 us('CSGP', 'CoStar Group', 'Property portals', 0, 0),
 dict(name='Auto Trader', tk='AUTO.L', grp='Car and jobs portals', close=1, reg=1, ccy='GBP', fy_lab='FY Mar-2026', ytd_lab='H1 to Sep-2026', ltm_end='30 Sep 2026',
      rev=(624.3, 313.4, 317.7), op=(392.7, 198.5, 200.1), da=(23.4, 11.2, 11.1), ni=(293.9, 143.6, 150.9), eps=(0.3407, 0.1805, 0.1721), ocf=(322.8, 165.7, 165.7), capex=(27.4, 0.5, 12.0),
      cebitda=None, cebitda_lab='',
      cash=15.0, debt=330.0, lease=43.2, nonop=0, nci=0, shares=767.729, emp=1239,
      bs_note='30 Sep 2026: cash 15.0; borrowings 330.0 (non-current); lease liabilities 42.8 + 0.4',
      sh_note='773,510k shares in issue at 30 Sep 2026 less 279,481 held by the ESOT and 5,501,335 in treasury (note 16)', emp_note='group headcount 31 Mar 2026 (FY2026 results)',
      src='Full year results for the year ended 31 March 2026 (RNS 21 May 2026); Half year results to 30 September 2026 (RNS 5 Nov 2026)',
      flags='D&A from the cash flow note (depreciation 8.2 + amortisation 15.2 for FY2026); capex = PPE plus intangibles'),
 dict(name='CAR Group', tk='CAR.AX', grp='Car and jobs portals', close=1, reg=1, ccy='AUD', fy_lab='FY Jun-2026', ytd_lab='(latest report is the full year)', ltm_end='30 Jun 2026',
      rev=(1253.427, 0, 0), op=(481.917, 0, 0), da=(185.352, 0, 0), ni=(313.692, 0, 0), eps=(0.828, 0, 0), ocf=(577.155, 0, 0), capex=(141.393, 0, 0),
      cebitda=(667.269, 0, 0), cebitda_lab='EBITDA line in the statutory income statement',
      cash=325.607, debt=1524.620, lease=77.154, nonop=0, nci=72.252, shares=378.858647, emp=2900,
      bs_note='30 Jun 2026: cash 325.607; borrowings 27.257 current + 1,497.363 non-current; lease liabilities 11.345 + 65.809; non-controlling interests (mainly webmotors minority) 72.252 at book value',
      sh_note='378,858,647 ordinary shares at 30 Jun 2026 (note 11)', emp_note='"employing more than 2,900 people" (annual report review)',
      src='Appendix 4E and Annual Report, ASX 10 Aug 2026 (announcements.asx.com.au/asxpdf/20260810/pdf/072l11wst9ddsq.pdf)',
      flags='operating profit = EBITDA less D&A (no EBIT line in the statement)'),
 dict(name='CarGurus', tk='CARG', grp='Car and jobs portals', close=0, reg=1, **{k: v for k, v in us('CARG', 'CarGurus', 'Car and jobs portals', 0, 1).items() if k not in ('name', 'tk', 'grp', 'close', 'reg')}),
 dict(name='Cars.com', tk='CARS', grp='Car and jobs portals', close=0, reg=1, **{k: v for k, v in us('CARS', 'Cars.com', 'Car and jobs portals', 0, 1).items() if k not in ('name', 'tk', 'grp', 'close', 'reg')}),
 dict(name='SEEK', tk='SEK.AX', grp='Car and jobs portals', close=0, reg=1, ccy='AUD', fy_lab='FY Jun-2026', ytd_lab='(latest report is the full year)', ltm_end='30 Jun 2026',
      rev=(1284.2, 0, 0), op=(367.9, 0, 0), da=(162.0, 0, 0), ni=(-306.5, 0, 0), eps=(-0.858, 0, 0), ocf=(397.7, 0, 0), capex=(151.7, 0, 0),
      cebitda=(529.9, 0, 0), cebitda_lab='EBITDA before significant items, continuing operations',
      cash=136.6, debt=1093.0, lease=170.4, nonop=1675.4, nci=0, shares=357.001901, emp=3091,
      bs_note='30 Jun 2026: cash 136.6; borrowings 1,093.0; lease liabilities 170.4; equity-accounted SEEK Growth Fund 1,503.1 and Zhaopin 172.3 treated as non-operating',
      sh_note='357,001,901 ordinary shares excluding 968,289 treasury shares at 30 Jun 2026 (note 16)', emp_note='workforce 3,091 excluding JobAdder and Sidekicker',
      src='Appendix 4E and statutory accounts, ASX 12 Aug 2026 (announcements.asx.com.au/asxpdf/20260812/pdf/072nm4gt83pqzq.pdf)',
      flags='operating profit = EBITDA before significant items less D&A (statutory EBIT not presented); statutory loss reflects Zhaopin impairment and Growth Fund losses; adjusted profit 199.1'),
 dict(name='Baltic Classifieds Group', tk='BCG.L', grp='Multi-category classifieds and marketplaces', close=1, reg=1, ccy='EUR', fy_lab='FY Apr-2026', ytd_lab='H1 to Oct-2026', ltm_end='31 Oct 2026',
      rev=(88.485, 50.120, 44.838), op=(60.367, 34.761, 31.087), da=(8.259, 4.159, 4.098), ni=(50.943, 27.366, 26.435), eps=(0.107, 0.065, 0.055), ocf=(60.365, 31.863, 30.628), capex=(0.581, 0.401, 0.386),
      cebitda=(68.626, 38.920, 35.185), cebitda_lab='EBITDA (operating profit plus D&A, company definition)',
      cash=33.031, debt=145.355, lease=1.432, nonop=0, nci=0, shares=407.639990, emp=163,
      bs_note='31 Oct 2026: cash 33.031; loans and borrowings 145.823 non-current + 0.964 current, of which lease liabilities 1.027 + 0.405',
      sh_note='410,776,870 shares in issue at 31 Oct 2026 less 3,136,880 held by the Employee Benefit Trust (note 11)', emp_note='FTEs at 30 Apr 2026 (annual report 2026, financial review)',
      src='Half year report to 31 October 2026, 3 Dec 2026 (balticclassifieds.com/static/results/bcg-half-year-report-2026.10.31.pdf); Annual Report 2026',
      flags=''),
 dict(name='Vend Marketplaces (Schibsted)', tk='VEND.OL', grp='Multi-category classifieds and marketplaces', close=0, reg=1, ccy='NOK', fy_lab='FY Dec-2025', ytd_lab='9M to Sep-2026', ltm_end='30 Sep 2026',
      rev=(6317, 4880, 4807), op=(1227, 1333, 993), da=(549, 414, 407), ni=(-676, -789, 1841), eps=(-3.13, -3.78, 8.09), ocf=(1816, 1631, 1122), capex=(498, 300, 362),
      cebitda=(2127, 1948, 1637), cebitda_lab='EBITDA (gross operating profit)',
      cash=3222, debt=2245, lease=499, nonop=11127, nci=47, shares=199.158939, emp=None,
      bs_note='30 Sep 2026: cash 3,222; interest-bearing borrowings 1,398 non-current + 847 current; lease liabilities 373 + 126; 14% stake in Adevinta at fair value 11,127 treated as non-operating; non-controlling interests 47',
      sh_note='210,911,811 shares after the 29 Jun 2026 capital reduction (company notice 30 Jun 2026) less 11,752,872 treasury shares at 30 Sep 2026 (Q3 report)', emp_note='',
      src='Q3 2026 Report and Q3 2026 Financials and Analytical Info, 27 Oct 2026 (kommunikasjon.ntb.no/ir-files/17847482/19118694/)',
      flags='profit and EPS from continuing operations swing with the Adevinta fair value, so trailing P/E is not meaningful'),
 dict(name='eBay', tk='EBAY', grp='Multi-category classifieds and marketplaces', close=0, reg=1, **{k: v for k, v in us('EBAY', 'eBay', '', 0, 1).items() if k not in ('name', 'tk', 'grp', 'close', 'reg')}),
]
for p in PEERS:
    if p['tk'] == 'EBAY':
        p['flags'] = 'net profit and EPS from continuing operations; long-term investments (2,171) not deducted'
    if p['tk'] == 'Z':
        p['flags'] = 'operating loss after share-based payments of 350 (LTM), so multiples of reported profit are not meaningful and Zillow is left out of the regressions; mortgage repurchase borrowings left out with the loans they fund'
    if p['tk'] == 'CSGP':
        p['flags'] = 'margins held down by Homes.com spending'

# ---------------------------------------------------------------- cash flow detail for free cash flow (added Dec 2026)
# lprin = lease principal paid; nint = net interest paid (paid less received, wherever the company classifies it);
# iocf = 1 if interest sits inside operating cash flow (so equity FCF already reflects it), 0 if in financing/investing;
# sbc = share-based payment expense; tax = statutory tax rate used to put interest on an after-tax basis.
# Tuples are (latest full year, current YTD, prior YTD) like the other flow items. Sources: the same reports, cash flow statements and notes.
CASHX = {
 'REA.AX': dict(lprin=(8.0, 0, 0), nint=(-13.9, 0, 0), iocf=1, sbc=(16.1, 0, 0), tax=0.30,
                cf_note='FY26 cash flow: interest received 19.0 and paid 5.1 inside operating cash flow; lease principal 8.0 (note 9 lease movements; "repayment of borrowings and leases" 8.0); share-based payments expense 16.1 incl. India'),
 'G24.DE': dict(ocf=(284.839, 120.665, 133.515), capex=(21.074, 15.725, 11.107), lprin=(11.324, 5.257, 6.058), nint=(3.507, 2.554, 1.718), iocf=0, sbc=(0.958, 0.003, 0.0), tax=0.30,
                cf_note='cash items are LTM to Jun 2026 (FY2025 + H1 2026 - H1 2025, half-year report p23) because the Q3 statement has no cash flow statement; interest paid in financing, interest received in investing; long-term incentives are mostly cash-settled and already inside operating cash flow'),
 'HEM.ST': dict(lprin=(12.5, 9.7, 9.4), nint=(19.1, 17.3, 16.1), iocf=1, sbc=(0, 0, 0), tax=0.206,
                cf_note='Q3 2026 report p12: "interest paid and received" inside operating cash flow; amortisation of lease liabilities in financing; share programmes are warrants bought at market value, so no IFRS 2 expense'),
 'SMG.SW': dict(lprin=(2.887, 1.459, 1.459), nint=(2.835, 1.092, 1.589), iocf=0, sbc=(2.707, 2.024, 0.239), tax=0.196,
                cf_note='Annual Report 2025 p80 and Half-Year Report 2026 p15: interest paid in financing (3.065 / 1.196 / 1.765) less interest received in investing (0.230 / 0.104 / 0.176); equity-settled share-based compensation from the cash flow statement'),
 'Z': dict(lprin=(0, 0, 0), nint=(-59, -25, -45), iocf=1, sbc=(390, 255, 295), tax=0.25,
           cf_note='US GAAP: interest and operating leases are reported inside operating cash flow; net interest paid = interest paid less "other income, net", which Zillow describes as primarily interest income on its cash, cash equivalents and investments: FY2025 cash paid for interest 18 (XBRL InterestPaidNet) less 77; for the nine months the 10-Q reports no cash paid for interest, so interest expense 16 / 13 stands in (18 for the full year, equal to the cash paid) less 41 / 58'),
 'CSGP': dict(lprin=(5, 4, 3), nint=(-110, -7, -97), iocf=1, sbc=(194, 112, 153), tax=0.25,
              cf_note='US GAAP: net interest income (XBRL InterestIncomeExpenseNonoperatingNet) inside operating cash flow; finance lease principal 5 / 4 / 3'),
 'AUTO.L': dict(lprin=(1.8, 0.4, 1.1), nint=(1.5, 3.4, -0.2), iocf=0, sbc=(9.2, 5.6, 6.0), tax=0.25,
                cf_note='FY2026 p107 and H1 FY27 p19: interest on borrowings paid in financing (2.8 / 3.8 / 0.6) less interest received in investing (1.3 / 0.4 / 0.8); share-based payments charge excluding NI (cash flow note)'),
 'CAR.AX': dict(lprin=(13.088, 0, 0), nint=(67.033, 0, 0), iocf=0, sbc=(4.814, 0, 0), tax=0.30,
                cf_note='FY2026 p81: interest paid 94.007 in financing less interest received 26.974 in investing; principal elements of lease payments 13.088; share-based payments expense 4.814 (note 26)'),
 'CARG': dict(lprin=(0.1, 0.1, 0.1), nint=(-8.6, -3.3, -7.0), iocf=1, sbc=(50.439, 39.633, 38.552), tax=0.25,
              cf_note='US GAAP: interest paid 0.6 / 0.5 / 0.5 less interest income 9.2 / 3.8 / 7.5 (XBRL), inside operating cash flow'),
 'CARS': dict(lprin=(0, 0, 0), nint=(30.0, 15.7, 17.1), iocf=1, sbc=(31.327, 20.254, 22.433), tax=0.25,
              cf_note='US GAAP: interest paid (XBRL InterestPaidNet) inside operating cash flow'),
 'SEK.AX': dict(lprin=(13.9, 0, 0), nint=(60.0, 0, 0), iocf=1, sbc=(29.3, 0, 0), tax=0.30,
                cf_note='FY2026 annual report, consolidated statement of cash flows: interest received 4.4 and interest paid 64.4, both inside operating cash flow, so net interest paid is 60.0; payments of lease liabilities 13.9; share-based payments 29.3 (note 9(a))'),
 'BCG.L': dict(lprin=(0.329, 0.197, 0.138), nint=(0.877, 2.166, 0.337), iocf=1, sbc=(0.266, 0.504, 0.542), tax=0.15,
               cf_note='H1 FY27 report p19: interest and commitment fees paid less interest received, both inside operating cash flow; payment of lease liabilities in financing; Lithuanian 15% rate'),
 'VEND.OL': dict(capex=(571, 346, 418), lprin=(168, 124, 126), nint=(42, 61, 21), iocf=1, sbc=(38, 0, 0), tax=0.22,
                 cf_note='Q3 2026 report p12: capex = development and purchase of intangible assets and PPE (same statement as operating cash flow); interest paid and received inside operating cash flow; principal portion of lease liabilities in financing; share-based payment 38 (FY2025 equity statement, used as LTM)'),
 'EBAY': dict(lprin=(0, 0, 0), nint=(-9, 1, -37), iocf=1, sbc=(607, 511, 448), tax=0.25,
              cf_note='US GAAP: interest paid 256 / 166 / 169 less interest income 265 / 165 / 206 (XBRL), inside operating cash flow'),
}
for p in PEERS:
    x = CASHX[p['tk']]
    for k, v in x.items():
        p[k] = v

# Each company's reconciliation of profit to operating cash flow, from the same cash flow statements and notes.
# p0 = the profit the reconciliation starts from; da_cf and sbc_cf = the depreciation and amortisation and the
# share-based payments the statement itself adds back, given here only where they differ from da and sbc above;
# adj = every other line of it.
# So p0 + da_cf + sbc_cf + adj gives operating cash flow. Tuples are (latest full year, current YTD, prior YTD); the
# lists are the statement's lines in its own order.
RECON = {
 'REA.AX': dict(p0=(519.3, 0, 0),
                adj=(sum([115.2, 19.4, -0.1, -4.5, 4.2, 6.4, -8.0, -48.2, 1.0, -15.4, 18.2, -23.6, 20.3, -10.1, 20.5]), 0, 0),
                da_cf=(140.7, 0, 0),
                rec_note='Annual Report 2026 note on the cash flow reconciliation: starts from profit for the year including India (discontinued); adds back D&A of 140.7, which includes India, against 133.0 in the income statement; impairment 115.2, associates 19.4, divestment gain -4.5, exchange differences and other non-cash items 10.5, changes in operating assets and liabilities including tax -45.3'),
 'G24.DE': dict(p0=(240.043, 131.682, 89.009),
                adj=(sum([-0.001, -3.260, 14.382, 40.545, 0.480, -8.332, -0.063, 39.297, -88.830]),
                     sum([-8.515, 6.260, 55.824, -0.450, -10.384, 6.393, -25.985, -62.284]),
                     sum([-0.001, -1.539, 9.525, 38.603, -0.189, -9.197, -2.141, 24.874, -39.592])),
                da_cf=(49.620, 28.120, 24.164),
                rec_note='Annual Report 2025 and Half-Year Report 2026 cash flow statements: earnings after tax; D&A as the statements add it back, for the half-years (28.120 and 24.164), since the D&A above covers the nine months to September; finance income and expenses, income tax expense, provisions and working capital, income taxes paid'),
 'HEM.ST': dict(p0=(673.8, 334.2, 544.0),
                adj=(sum([94.9 - 93.7, -19.1, -155.1, 3.6]), sum([72.0 - 71.6, -17.3, -99.1, 51.1]), sum([70.6 - 69.8, -16.1, -106.6, 31.8])),
                rec_note='Q3 2026 report cash flow statement: starts from operating profit; adjustments for items not included in cash flow less D&A (EBITDA less operating profit), interest paid and received, income tax paid, changes in working capital'),
 'SMG.SW': dict(p0=(68.027, 56.372, 28.161),
                adj=(sum([16.334, 4.955, -0.143, 7.085, -5.443, -0.413, -8.178]), sum([12.611, 1.609, -0.175, 1.046, -2.424, -0.481, -6.303]),
                     sum([6.229, 3.061, -0.041, 0.634, 18.358, 1.026, -3.167])),
                rec_note='Annual Report 2025 and Half-Year Report 2026 cash flow statements: profit after tax; income tax, financial result, other non-cash items, defined benefit plans, provisions, net working capital, income tax paid'),
 'Z': dict(p0=(23, -116, 20),
           adj=(sum([8, 21, 2, -9, 6, -45, -227, -82, -23, -11, 6, 31, 5, 7, 2]), sum([7, 19, -14, -32, -37, -163, -18, -12, 38, 246, 21, -16, 1]),
                sum([6, 16, -10, -53, -132, -67, -18, -9, 8, 32, 2, 7, 0])),
           rec_note='10-K 2025 and 10-Q Q3 2026 cash flow statements: net income; right-of-use and contract cost amortisation, impairment, bond discount, other; changes in operating assets and liabilities, including mortgage loans held for sale (-227 / -37 / -132)'),
 'CSGP': dict(p0=(7, 132, -40),
              adj=(sum([141, 30, 36, 32, -5, -28, -21, -152, -12, -31, -45, 21]), sum([93, 23, 40, 25, 12, -53, -12, -97, -6, -99, -4, -6, 30]),
                   sum([110, 22, 6, 26, -6, -32, -19, -117, 11, 0, -24, -21, 17])),
              rec_note='10-K 2025 and 10-Q Q3 2026 cash flow statements: net income; deferred commissions, non-cash lease expense, deferred taxes, credit losses, other; changes in operating assets and liabilities, including the litigation accrual (-99 in 2026)'),
 'AUTO.L': dict(p0=(293.9, 143.6, 150.9),
                adj=(sum([94.9, -4.1, -0.6, 0.6, 3.9, -0.8, -0.5, -0.5, 0.7, -2.3, 0.2, -95.2]), sum([47.6, -2.3, 0, 0, 7.3, 0.3, 0, -7.7, 7.9, 1.8, 0, -49.6]),
                     sum([48.4, -2.1, 0, 0.4, 0.8, 0, 0, -5.8, 7.0, -1.3, 0, -49.7])),
                rec_note='Half-year report FY27 note 15 (with the year to March 2026): profit after taxation; tax charge, joint ventures, net finance costs, other items, working capital; less income taxes paid from the cash flow statement'),
 'CAR.AX': dict(p0=(332.440, 0, 0),
                adj=(sum([0, -0.169, 58.228, 5.472, -7.268, -0.169, -1.463, -4.057, -2.535, 0.169, 20.487, -13.136, -1.961]), 0, 0),
                rec_note='FY2026 annual report, reconciliation of profit after income tax to net cash inflow from operating activities: profit for the year including non-controlling interests; adds back share-based payments of 5.765, against the 4.814 expense in note 26; net finance related costs 58.228 (interest is paid in financing), bad debts, other, operating assets and liabilities including tax',
                sbc_cf=(5.765, 0, 0)),
 'CARG': dict(p0=(155.903, 134.210, 106.105),
              adj=(sum([0, -0.404, -0.101, 25.887, 2.415, 0.515, 16.406, 32.552, 0.675, 0.338, -7.790, -19.240, 3.557, 0.336, 1.853, 3.593]),
                   sum([0.197, 0, 12.575, 2.143, 0.474, 14.510, 20.161, -7.383, 0, 14.790, -13.489, 1.948, 3.994, 2.091, -4.422]),
                   sum([-0.446, -0.101, 13.966, 2.047, 0.387, 11.986, 32.552, 3.404, 0.338, -8.452, -13.707, 4.227, -6.058, 1.933, 4.838])),
              rec_note='10-K 2025 and 10-Q Q3 2026 cash flow statements: consolidated net income; deferred taxes, impairments (32.552 / 20.161 / 32.552), contract cost amortisation, other; changes in operating assets and liabilities'),
 'CARS': dict(p0=(20.052, 35.580, 12.654),
              adj=(sum([11.450, 1.961, 1.911, -2.081, 0, 0, 2.354, 0.601, -2.259, -5.685, 0.880, -0.714]), sum([11.096, 2.418, 1.430, 1.675, 1.276, -6.106, 0.627, 4.852, -19.348, 10.495]),
                   sum([6.269, 1.501, 1.430, -1.440, 2.284, 4.057, -8.050, -0.320, -8.119, 6.446])),
              rec_note='10-K 2025 and 10-Q Q3 2026 cash flow statements: net income; deferred taxes, doubtful accounts, debt costs, currency, other; changes in operating assets and liabilities'),
 'BCG.L': dict(p0=(50.943, 27.366, 26.435),
               adj=(sum([-0.001, 7.656, 1.768, -0.031, -0.454, 0.710, 0.798, -8.672, 0.151, -1.028]), sum([0.001, 4.615, 2.780, 0, -0.887, 0.595, 0.268, -5.372, 0.193, -2.359]),
                    sum([-0.001, 4.094, 0.558, 0, -0.518, 0.370, 0.139, -4.752, 0.095, -0.432])),
               rec_note='Half-year report to October 2026 cash flow statement (with the year to April 2026): profit for the period; taxation, net finance costs, other items, working capital, tax paid, interest received and paid'),
 'VEND.OL': dict(p0=(-396 + 503, -482 + 844, 2056 + 448),
                 adj=(sum([60, -27, 41, 0, 151, -193, -197, 1291, -119]), sum([71, -11, -1, 13, 49, -110, -208, 1027, 2]), sum([34, -20, 31, 0, 125, -146, -308, -1344, -252])),
                 rec_note='Q3 2026 report cash flow statement: starts from profit before taxes of continuing and discontinued operations; net interest, pensions, associates, interest received and paid, taxes paid, non-operating gains and losses (1,291 / 1,027 / -1,344, mainly the Adevinta stake), working capital; adds back depreciation, amortisation and impairment of 700 / 438 / 497, including the discontinued operations, and has no line for share-based payments',
                 da_cf=(700, 438, 497), sbc_cf=(0, 0, 0)),
 'SEK.AX': dict(p0=(-371.1, 0, 0),
                adj=(sum([267.1, -0.6, 374.1, -3.6, 26.2, 5.0, 3.7, -81.4, -9.4, -10.2, 3.3, -2.9, 21.4, -6.9, -13.0, 16.0, -11.8, 0.5]), 0, 0),
                rec_note='FY2026 annual report note 9(a), reconciliation of profit for the year to net cash inflow from operating activities: loss for the year, including the Zhaopin impairment and the SEEK Growth Fund losses; share of results of equity-accounted investments 267.1, impairment 374.1, management and commitment fees paid under investing activities, tax benefits on the SEEK Growth Fund (-81.4) and Zhaopin (-9.4), derivatives, other items, changes in operating assets and liabilities including tax'),
 'EBAY': dict(p0=(2031, 1559, 1491),
              adj=(sum([-35, 396, -17, 44, 5, -153, 48, -4, -335, -985, -50]), sum([6, 393, 75, -40, -420, -27]), sum([-32, 273, 11, 6, -1090, -38])),
              rec_note='10-K 2025 and 10-Q Q3 2026 cash flow statements: net income including discontinued operations; discontinued income removed, transaction losses, deferred taxes, investments and warrants, changes in assets and liabilities, discontinued operating cash flow'),
}
for p in PEERS:
    p.update(RECON.get(p['tk'], {}))
    p.setdefault('da_cf', p['da']); p.setdefault('sbc_cf', p.get('sbc'))
