# Long-run annual history of the listed online classifieds peers, read from each company's own annual reports
# (PDFs saved in company_documents/peers/<Company>/, text copies in _text/).
# Units: millions of reporting currency. Cash outflows are positive numbers (capex, lease principal, interest paid).
# rev_p = the prior-year revenue as shown in the SAME report (so growth is like-for-like on that report's basis,
#         which removes the effect of later restatements and disposals).
# op = statutory operating profit (EBIT); ocf = net cash from operating activities as reported;
# capex = purchases of property, plant and equipment plus intangible assets (incl. capitalised development);
# lease = principal paid on lease liabilities (IFRS 16, zero before adoption because rent then sat inside OCF);
# intf = interest paid that the company classifies in FINANCING (must be deducted to reach equity free cash flow);
# sbc = share-based payment expense (equity-settled, excluding social charges).
# None = not read / not disclosed. 'src' = report and page of the main statement lines.

HIST = {}

HIST['AUTO'] = dict(name='Auto Trader', ccy='GBP', fye='March', note='UK car marketplace. FY2022-FY2026 include Autorama (bought Mar-2022). FY2021 hit by Covid free-advertising months.', rows=[
 # fy, rev, rev_p, op, ni, ocf, capex, lease, intf, sbc, src
 (2015, 255.9, None, 133.1, None, 140.1, 9.1, 0, 73.2, 3.7, 'AR2015 cash flow; AR2016 p86 prior column'),
 (2016, 281.6, 255.9, 169.6, 126.7, 164.1, 3.1, 0, 12.6, 2.3, 'AR2016 p86 income statement, p90 cash flow, p121 note'),
 (2017, 311.4, 281.6, 203.1, 154.7, 178.1, 3.7, 0, 7.6, 4.0, 'AR2017 income statement and cash flow'),
 (2018, 330.1, 311.4, 220.6, 171.3, 186.7, 2.9, 0, 6.7, 3.3, 'AR2018'),
 (2019, 355.1, 330.1, 243.7, 197.7, 213.2, 2.3, 0, 6.6, 4.7, 'AR2019'),
 (2020, 368.9, 355.1, 258.9, 205.1, 195.7, 1.5, 2.9, 6.4, 3.4, 'AR2020 p102 income statement, p106 cash flow, p133 note'),
 (2021, 262.8, 368.9, 161.2, 127.8, 124.7, 1.4, 2.5, 3.0, 3.3, 'AR2021'),
 (2022, 432.7, 262.8, 303.6, 244.7, 271.9, 2.8, 3.2, 1.5, 5.1, 'AR2022'),
 (2023, 500.2, 432.7, 277.6, 233.9, 266.9, 3.4, 2.9, 3.3, 5.8, 'AR2023; AR2024 p122 prior column'),
 (2024, 570.9, 500.2, 348.7, 256.9, 287.5, 3.8, 2.7, 3.4, 7.5, 'AR2024 p118 income statement, p122 cash flow, p163 five-year summary'),
 (2025, 601.1, 570.9, 376.8, 282.6, 304.6, 4.0, 2.5, 1.2, 9.7, 'AR2025 p128, p132'),
 (2026, 624.3, 601.1, 392.7, 293.9, 322.8, 27.4, 1.8, 2.8, 9.2, 'AR2026 p103 income statement, p107 cash flow, p128 note 28'),
])

HIST['REA'] = dict(name='REA Group', ccy='AUD', fye='June', note='Australian property portal. Revenue = revenue from continuing operations to FY2017, total operating income from FY2018 (financial services after franchisee commissions). FY2007-FY2011 from the FY2011 five-year table. Interest paid is reported inside operating cash flow.', rows=[
 (2007, 89.402, None, None, None, None, None, 0, 0, None, 'AR2011 five-year table (continuing)'),
 (2008, 133.562, 89.402, None, None, None, None, 0, 0, None, 'AR2011 five-year table'),
 (2009, 167.795, 133.562, 47.148, None, 31.797, 5.165, 0, 0, None, 'AR2009 income statement; AR2010 p39 prior column'),
 (2010, 194.335, 167.795, 70.899, 50.643, 60.943, 13.278, 0, 0, None, 'AR2010 p36, p39 cash flow'),
 (2011, 238.401, 194.335, 92.692, 67.505, 76.406, 20.974, 0, 0, None, 'AR2011; AR2012 p36/p39 prior column'),
 (2012, 277.613, 238.401, 110.798, 86.782, 96.855, 20.615, 0, 0, None, 'AR2012 p36, p39'),
 (2013, 336.460, 277.613, None, 109.746, 145.177, 21.837, 0, 0, None, 'AR2013 p35 cash flow'),
 (2014, 437.459, 336.460, None, 149.728, 183.581, 26.223, 0, 0, None, 'AR2014 p30, p32'),
 (2015, 522.920, 437.459, 283.073, 210.248, 191.355, 41.842, 0, 0, None, 'AR2015; AR2016 p54/p58 prior column'),
 (2016, 629.803, 522.920, 350.230, 253.280, 221.339, 40.030, 0, 0, 2.378, 'AR2016 p54 income statement, p58 cash flow'),
 (2017, 671.206, 579.059, 156.379, 206.333, 296.816, 54.155, 0, 0, 2.963, 'AR2017 (FY2016 restated to continuing 579.1); EBIT after iProperty impairment'),
 (2018, 807.678, 671.206, 390.474, 253.100, 326.345, 59.264, 0, 0, 2.213, 'AR2018 p59, p63'),
 (2019, 874.949, 807.678, 252.571, 105.278, 364.054, 67.961, 0, 0, 6.096, 'AR2019; AR2020 p59/p63 prior column (EBIT after impairment)'),
 (2020, 820.269, 874.949, 239.256, 112.585, 419.146, 73.353, None, 0, 4.931, 'AR2020 p59, p63 (lease principal not split from borrowings)'),
 (2021, 927.811, 820.269, 473.0, 312.983, 321.451, 66.935, 7.229, 0, 9.097, 'AR2021; AR2022 p61/p66 prior column; lease note'),
 (2022, 1160.2, 927.8, 554.8, 371.7, 487.6, 95.0, 8.9, 0, 10.4, 'AR2022 p61, p66; lease note 9'),
 (2023, 1183.2, 1160.2, 523.2, 344.7, 472.7, 117.6, 6.0, 0, 9.7, 'AR2023; AR2024 p70/p75 prior column'),
 (2024, 1452.8, 1183.2, 525.9, 293.3, 589.4, 125.0, 11.0, 0, 12.4, 'AR2024 p70, p75; lease note'),
 (2025, 1672.8, 1452.8, 950.1, 708.5, 675.4, 138.0, 8.8, 0, 16.9, 'AR2025; FY2026 report restates FY2025 revenue to 1,543.6 excluding REA India'),
 (2026, 1730.4, 1543.6, 957.5, 673.1, 771.4, 140.7, 8.0, 0, 16.1, 'AR2026 p88 income statement, p93 cash flow, lease note 9(k), share-based payments note'),
])

HIST['CAR'] = dict(name='CAR Group (carsales)', ccy='AUD', fye='June', note='Australian car marketplace, now also Brazil (webmotors, consolidated FY2023), US (Trader Interactive, FY2023-24), Korea, Chile. FY2023-FY2024 growth is mostly acquisitions. Interest paid is reported in financing activities.', rows=[
 (2009, 96.307, None, None, None, None, None, 0, None, None, 'AR2010 prior column'),
 (2010, 123.614, 96.307, None, 43.235, 50.445, 0.839, 0, 0.672, 0.319, 'AR2010 p43'),
 (2011, 153.497, 121.093, None, 58.260, 60.148, 0.710, 0, 0.002, 0.504, 'AR2011 p43'),
 (2012, 185.528, 153.497, None, 71.589, 74.212, 5.349, 0, 0.031, None, 'AR2012 p52'),
 (2013, 216.461, 185.528, None, 83.516, 90.751, 1.268, 0, 0.005, None, 'AR2013 p54'),
 (2014, 236.076, 216.461, None, 96.272, 98.693, 1.808, 0, 3.065, None, 'AR2014 p58'),
 (2015, 311.756, 235.603, 149.649, 107.167, 101.809, 1.741, 0, 8.843, None, 'AR2015 p42 (EBIT = EBITDA 154.3 less D&A 4.7)'),
 (2016, 344.010, 311.756, 162.783, 114.076, 122.606, 4.321, 0, 8.496, None, 'AR2016 p51, p54'),
 (2017, 372.114, 344.010, 166.531, 113.014, 124.776, 2.864, 0, 7.561, None, 'AR2017 p71'),
 (2018, 444.009, 372.114, 187.242, 188.207, 119.334, 8.762, 0, 10.120, None, 'AR2018 p94, p97 (includes Stratton, sold FY2019)'),
 (2019, 417.494, 376.863, None, 85.617, 158.066, 26.689, 5.934, 18.944, None, 'AR2019 (continuing, ex Stratton); AR2020 p77 prior column for cash items'),
 (2020, 395.585, 417.494, None, 116.953, 171.441, 33.588, 6.826, 14.828, None, 'AR2020 p77'),
 (2021, 427.164, 394.115, None, 131.212, 200.504, 33.350, 8.242, 11.343, None, 'AR2021; AR2022 p69 prior column'),
 (2022, 509.077, 427.164, 223.248, 161.454, 203.643, 48.273, 7.836, 10.175, None, 'AR2022 p65 (EBIT = EBITDA 269.9 less D&A 46.7), p69'),
 (2023, 781.236, 509.077, 293.345, 648.317, 299.262, 87.006, 10.137, 58.492, None, 'AR2023 p86 (profit includes gain on step acquisition of webmotors)'),
 (2024, 1098.724, 781.236, 413.082, 261.036, 458.788, 101.795, 12.646, 56.755, None, 'AR2024 p72, p76'),
 (2025, 1183.856, 1098.724, 448.945, 293.002, 520.131, 118.907, 12.272, 85.739, 4.465, 'AR2025 p69'),
 (2026, 1253.427, 1183.856, 481.917, 332.440, 577.155, 141.393, 13.088, 94.007, 4.814, 'AR2026 p77 income statement, p81 cash flow, note 26'),
])

HIST['G24'] = dict(name='Scout24', ccy='EUR', fye='December', note='German property portal (ImmoScout24). 2015-2018 are the group then including AutoScout24 (sold 2020); 2018-2025 continuing operations (property only). Interest paid is reported in financing activities.', rows=[
 (2015, 393.580, None, 101.318, None, 124.481, 19.267, 0, 37.610, None, 'AR2015 p100, p104 (group incl. AutoScout24)'),
 (2016, 442.110, 393.580, 141.301, 66.899, 154.885, 19.508, 0, None, None, 'AR2016 (group)'),
 (2017, 479.755, 442.110, 175.948, 110.898, 164.225, 22.790, 0, None, None, 'AR2017 p93, p97 (group)'),
 (2018, 318.248, None, 111.165, None, None, None, 0, None, None, 'AR2019 p116 prior column, continuing (ImmoScout24 only)'),
 (2019, 349.737, 318.248, 109.449, 63.517, 128.375, 16.022, 5.537, 11.247, None, 'AR2019 p116; AR2020 p98 restated continuing cash flow'),
 (2020, 353.822, 349.737, 146.755, 102.426, 130.943, 36.054, 5.487, 16.759, None, 'AR2020 p93 (profit or loss), p98-99 cash flow'),
 (2021, 389.042, 353.822, 137.737, 90.593, 142.567, 29.184, 7.772, 10.614, None, 'AR2021; AR2022 p89/p93 prior column'),
 (2022, 447.539, 389.042, 188.294, 123.531, 161.923, 29.602, 9.425, 3.674, None, 'AR2022 p89, p93-94'),
 (2023, 509.114, 447.539, 242.401, 178.758, 200.989, 24.329, 10.519, 3.793, 1.128, 'AR2023; AR2024 p115/p119 prior column'),
 (2024, 566.340, 509.114, 254.168, 162.125, 257.017, 24.909, 11.478, 3.853, 0.275, 'AR2024 p115, p119'),
 (2025, 649.561, 566.340, 291.709, 240.043, 284.839, 21.074, 11.324, 3.733, 0.958, 'AR2025 p117 income statement, p120 cash flow'),
])

HIST['HEM'] = dict(name='Hemnet', ccy='SEK', fye='December', note='Swedish property portal (owned by estate-agent bodies until 2016, General Atlantic 2016-2021, listed April 2021). Interest paid is reported inside operating cash flow.', rows=[
 (2017, 317.155, None, 12.952, None, None, None, 0, 0, None, 'AR2019 multi-year table'),
 (2018, 373.084, 317.155, 73.278, None, 91.004, 7.080, 0, 0, None, 'AR2019 p? prior column'),
 (2019, 444.394, 373.084, 98.695, None, 138.754, 10.815, 5.979, 0, None, 'AR2019 income statement and cash flow'),
 (2020, 544.079, 444.394, 110.516, None, 126.969, 7.005, 6.990, 0, None, 'AR2020'),
 (2021, 728.1, 544.1, 223.9, 156.5, 235.0, 7.0, 7.5, 0, None, 'AR2021 p? (operating profit after IPO costs)'),
 (2022, 889.2, 728.1, 377.5, 293.8, 356.0, 15.5, 6.5, 0, None, 'AR2022'),
 (2023, 1004.7, 889.2, 448.2, 338.7, 395.9, 38.8, 13.0, 0, None, 'AR2023'),
 (2024, 1394.6, 1004.7, 633.8, 481.4, 566.9, 23.5, 11.6, 0, None, 'AR2024'),
 (2025, 1526.8, 1394.6, 673.8, 520.6, 598.1, 25.7, 12.5, 0, None, 'AR2025; Q3 2026 report p12 full-year column'),
])

HIST['BCG'] = dict(name='Baltic Classifieds Group', ccy='EUR', fye='April', note='Baltic classifieds (auto, real estate, jobs, generalist). Listed July 2021. Interest paid is reported inside operating cash flow.', rows=[
 (2021, 42.268, None, 15.710, None, 16.696, 0.078, 0.339, 0, None, 'AR2022 prior column'),
 (2022, 50.959, 42.268, 13.616, 1.092, 20.828, 0.433, 0.305, 0, 1.612, 'AR2022 (IPO costs and refinancing in FY2022)'),
 (2023, 60.814, 50.959, 29.056, 23.215, 42.661, 0.251, 0.247, 0, 1.567, 'AR2023; FY2023 results announcement'),
 (2024, 72.067, 60.814, 38.337, 32.048, 51.198, 0.306, 0.305, 0, 2.165, 'AR2024; FY2024 results announcement'),
 (2025, 82.811, 72.067, 53.494, 44.756, 57.367, 0.353, 0.265, 0, 1.877, 'AR2025; FY2025 results announcement'),
 (2026, 88.485, 82.811, 60.367, 50.943, 60.365, 0.581, 0.329, 0, 0.266, 'AR2026; FY2026 results announcement'),
])

HIST['SMG'] = dict(name='Swiss Marketplace Group', ccy='CHF', fye='December', note='Swiss marketplaces (ImmoScout24.ch, Homegate, AutoScout24.ch, ricardo, anibis). Listed September 2025. Interest paid in FINANCING.', rows=[
 (2024, 290.879, None, 71.036, 61.422, 125.177, 32.059, 3.463, 1.632, 0.836, 'Annual Report 2025 p78/p80 prior column'),
 (2025, 331.989, 290.879, 89.316, 68.027, 140.498, 33.870, 2.887, 3.065, 2.707, 'Annual Report 2025 p78 income statement, p80 cash flow'),
])

# ---- US peers: SEC XBRL company facts (10-K annual values, latest filing wins), USD millions ----
import sys as _sys
import os as _os
_VAL = _os.environ.get('VAL_DIR') or _os.path.dirname(_os.path.dirname(_os.path.dirname(_os.path.abspath(__file__))))
_XB = _os.path.join(_VAL, 'company_documents', 'peers', 'US_SEC_filings', 'xbrl_companyfacts')
_sys.path.insert(0, _os.path.join(_VAL, 'scripts'))
from xbrl_annual import load as _xl, series as _xs, same_filing_prior as _xp
def _us(tk, files, name, note, start=2009):
    data = {}; pri = {}
    for fname in files:
        for e, t3 in _xp(_xl(f'{_XB}/{fname}_companyfacts_xbrl.json')).items(): pri.setdefault(e, t3)
    for fname in files:
        g = _xl(f'{_XB}/{fname}_companyfacts_xbrl.json')
        for k in ('rev', 'op', 'ni', 'ocf', 'ppe', 'sw', 'intang', 'sbc', 'finlease'):
            for e, v in _xs(g, k)[0].items():
                data.setdefault(k, {}).setdefault(e, v)
    ends = sorted(e for e in data['rev'] if int(e[:4]) >= start)
    rows = []
    prev = None
    for e in ends:
        y = int(e[:4]); g = lambda k: data.get(k, {}).get(e)
        capex = sum(x for x in (g('ppe'), g('sw'), g('intang')) if x)
        own = pri.get(e)
        rp = (g('rev') / (own[0] / own[1])) if own and own[1] else prev   # prior year on this year's basis (growth as in the year's own 10-K)
        rows.append((y, round(g('rev'), 3), round(rp, 3) if rp else None, g('op'), g('ni'), g('ocf'), round(capex, 3), g('finlease') or 0, 0, g('sbc'),
                     f'SEC 10-K for FY{y}, XBRL company facts (us-gaap tags)'))
        prev = g('rev')
    HIST[tk] = dict(name=name, ccy='USD', fye='December', note=note, rows=rows)
_us('CSGP', ['CSGP'], 'CoStar Group', 'Commercial property data and marketplaces, plus Homes.com since 2021 (heavy loss-making investment). Much of its growth came from buying other companies, among them LoopNet (2012) and Apartments.com (2014). Capex includes office buildings bought in 2021-2025.')
_us('Z', ['Z', 'ZINC'], 'Zillow Group', 'US property portal. 2015 Trulia merger. 2018-2021 Zillow Offers home-flipping inflated revenue and swung operating cash flow (inventory); 2019 revenue as first reported includes Homes.', start=2010)
_us('CARG', ['CARG'], 'CarGurus', 'US car marketplace. 2021-2023 include CarOffer (wholesale) revenue.', start=2015)
_us('CARS', ['CARS'], 'Cars.com', 'US car marketplace, spun off from TEGNA in 2017.', start=2015)
