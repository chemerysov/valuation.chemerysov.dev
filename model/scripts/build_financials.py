# Builds raw/fundamentals/rmv_annual_financials_2006_2025.csv
# 2012-2025 (and 2011, 2015 comparatives marked P) parsed in-browser from Investegate RNS final results statements.
# 2006-2010 transcribed by hand from fixed-width RNS text (2007, 2009, 2010 reports).
import csv
MATRIX = """item,2011,2012,2013,2014,2015,2016,2017,2018,2019,2020,2021,2022,2023,2024,2025
revenue,P97017,119365,139935,167012,P192129,219993,243273,267821,289320,205717,304886,332622,364316,389882,425129
admin_exp,P-34350,-36283,-42919,-44954,P-54954,-58346,-64972,-69231,-75590,-70575,-81193,P-91279,-106283,-133552,-137255
op_profit_pre_sbp,P69362,87533,103962,124592,P144271,166240,184365,203329,219710,P137521,230965,245412,264570,273916,297689
sbp_charge,P-2269,-2410,-2408,-2728,P-3765,-4142,-4836,-4320,-4911,P-2379,-4865,-4069,-6537,-8356,-9815
ni_on_sbp,P-4426,-2041,-4538,194,P-3331,-451,-1228,-419,-1069,,,,,,
op_profit,P62667,83082,97016,122058,P137175,161647,178301,198590,213730,135142,226100,241343,258033,256330,287874
fin_income,P182,240,142,109,P112,109,129,171,318,151,20,381,2227,2617,2634
fin_expense,P-121,-129,-143,-129,P-183,-209,-214,-491,-486,-478,-471,-442,-491,-547,-557
pbt,P62728,83193,97015,122038,P137104,161547,178216,198270,213562,134815,225649,241282,259769,258400,289951
tax_expense,P-16674,-20642,-22680,-25857,P-27636,-32005,-34120,-37815,-40473,-25040,-42555,-45601,-60618,-65687,-72884
profit_discontinued,P451,0,,,,,,,,,,,,,
net_income,P46505,62551,74335,96181,P109468,129542,144096,160455,173089,109775,183094,195681,199151,192713,217067
eps_basic_p,P44.37,61.3,74.11,97.7,P114.01,137.87,156.75,17.8,19.57,12.6,21.3,23.4,24.5,24.4,28.1
eps_diluted_p,P42.71,59.24,72.61,96.62,P112.74,136.41,155.15,17.69,19.49,12.57,21.3,23.4,24.4,24.3,28
dps_paid_in_year_p,P16,20,25,30,P38,46,54,6.1,6.8,0,,,,,
ppe,P1120,1757,1679,1580,P2239,2288,2709,15203,12802,13852,11990,10429,9385,8385,9510
intangibles,P1320,1616,1593,1565,P1383,3525,3290,2873,21954,22112,21141,22074,21842,36245,41130
deferred_tax_asset,P10684,9667,5635,4503,P6791,6942,5745,2798,2718,2843,2169,1460,2383,1449,1012
total_noncurrent_assets,P14791,14714,8907,7648,P10413,12755,11744,20874,37474,38807,35300,33963,33610,46079,51652
trade_receivables,P14990,18476,22838,24298,P27523,29924,35094,22479,23985,23450,23112,26614,31474,29001,32372
noncurrent_receivables,P1667,1674,0,,,,,,,,,,,,
cash,P21768,7082,6799,11205,P8418,13749,20930,15847,32117,96690,42985,35089,33641,35761,37223
total_current_assets,P36758,25558,29637,35503,P39941,47699,60069,42843,60672,121637,72277,67797,71263,72419,76529
total_assets,P51549,40272,38544,43151,P50354,60454,71813,63717,98146,160444,107577,101760,104873,118498,128181
trade_payables,P-20874,-23738,-24993,-27560,P-31618,-35796,-38888,-18081,-19516,-18925,-22757,-20874,-24737,-27036,-32568
tax_payable,P-6021,-8892,-4472,-12943,P-11863,-16256,-14693,-16753,-18930,0,,,,P0,-501
provisions_SUM,P0,-129,-164,-200,P-236,-360,-1049,-1095,-3170,-3635,-646,-829,-841,-853,-1717
total_current_liabilities,P-26895,-32630,-29465,-40503,P-43481,-52237,-54336,-38864,-42522,-23184,-27628,-25526,-29564,-32701,-40544
total_liabilities,P-26895,-32759,-29629,-40703,P-43717,-52412,-54630,-51133,-56806,-37299,-37045,-33597,-35517,-37636,-45883
net_assets,P24654,7513,8915,2448,P6637,8042,17183,12584,41340,123145,70532,68163,69356,80862,82298
share_capital,P1104,1059,1031,1000,P977,955,933,908,892,887,860,838,814,795,774
other_reserves,P328,373,401,432,P455,477,499,524,540,545,572,594,618,637,658
retained_earnings,P23222,6081,7483,1016,P5205,6610,15751,11152,39908,121713,69100,66731,67924,79430,80866
depreciation,P661,752,770,825,P934,1241,1311,3307,3114,3259,3448,3504,3424,3613,3937
amortisation,P279,327,407,368,P361,378,473,545,480,1011,991,1082,1560,2386,4391
sbp_noncash,P2269,2410,2408,2728,P3765,4142,4836,4320,4911,2102,3923,4179,5886,7439,8539
cfo_before_wc,P65970,86614,100601,125983,P142235,167450,185144,206769,222518,141494,234378,250108,268903,272768,305593
cash_generated_ops,P67711,86121,99163,125390,P143181,169250,183891,200428,221685,141448,236836,244166,268169,277617,308015
fin_expenses_paid,P-121,-129,-143,-129,P-183,-209,-214,-190,-198,-198,-209,-451,-479,-538,-535
tax_paid,P-14281,-14618,-16062,-17070,P-26869,-27807,-33187,-32798,-37263,-44959,-41611,-45622,-60979,-65809,-71181
cfo,P53309,71374,82958,108191,P116129,141234,150490,167440,184224,96291,195016,198093,206711,211270,236299
interest_received,P186,248,145,133,P117,134,94,118,259,160,23,305,1694,2404,2435
capex_ppe,P-361,-1431,-762,-727,P-1593,-1281,-1755,-1614,-543,-2308,-700,-835,-2018,-1055,-903
capex_intangibles,P-162,-624,-314,-343,P-179,-478,-441,-128,-236,-1169,-19,-2015,-1328,-8023,-9276
disposals,P4888,0,P0,1667,,,,,,,,,,,
cfi,P4551,-1807,-931,730,P-5655,-3739,-2099,-1624,-16147,824,-5699,-2589,-1652,-17226,-7744
dividends_paid,P-16777,-20439,-25126,-29490,P-36469,-43206,-49611,-54977,-59856,2,-64447,-67679,-71651,-74308,-78565
buyback_cancellation,P-48288,-66359,-60537,-73867,P-76071,-88083,-90809,-113528,-88583,-30125,-174369,-129981,-130000,-107441,-141095
buyback_costs,P-323,-482,-387,-472,P-615,-497,-757,-778,-619,-211,-1224,-933,-922,-804,-1021
option_proceeds,P6148,3027,3740,177,P401,373,728,601,898,716,766,482,594,735,770
cff,P-59240,-84253,-82310,-104515,P-113261,-132164,-141210,-170899,-151807,-32542,-243022,-203400,-206507,-191924,-227093
cash_end,P21768,7082,6799,11205,P8418,13749,20930,15847,32117,96690,42985,35089,33641,35761,37223
buyback_sip_ebt,,,P0,-863,P-507,-751,-761,-685,-2112,-765,-1284,-2898,-1998,-7325,-4036
money_market_deposits,,,,,P4000,4026,4045,4090,4141,0,5003,5047,5224,5482,5683
acquisitions,,,,,P0,-2088,0,P0,-15627,0,,,P0,-7552,0
acq_transaction_costs,,,,,P0,42,0,,,,,,,,
mmd_flow,,,,,P-4000,-26,,,P0,4141,-5003,-44,0,,
contract_assets,,,,,,,P0,427,429,334,120,454,759,1270,1251
lease_liabilities_SUM,,,,,,,P0,-13058,-12208,-12310,-11009,-9569,-7403,-6162,-7184
contract_liabilities,,,,,,,P0,-2146,-2111,-1570,-2633,-2325,-2536,-3168,-3485
lease_principal_paid,,,,,,,P0,-1532,-1535,-2159,-2464,-2391,-2530,-2781,-3146
deferred_tax_liability,,,,,,,,P0,-871,-859,0,,,,
tax_receivable,,,,,,,,,P0,1163,1057,593,165,905,0
other_income,,,,,,,,,,P0,2407,,,,
transaction_charges,,,,,,,,,,,,,P0,-9230,0
investment,,,,,,,,,,,,,P0,-3000,0"""

OLD = {  # hand transcribed, GBP 000 (pence for per-share)
 '2006': dict(revenue=33626, admin_exp=-19869, op_profit_pre_sbp=17530, sbp_charge=-2168, other_one_offs=-1605,
              op_profit=13757, op_profit_total_incl_discontinued=7089, fin_income=322, fin_expense=-66, pbt=13936,
              pbt_total_incl_discontinued=7268, tax_expense=-4917, profit_discontinued=-4675, net_income=4344,
              net_income_continuing=9019, eps_basic_p=3.55, eps_diluted_p=3.31, eps_basic_continuing_p=7.37,
              ppe=1375, intangibles=1471, deferred_tax_asset=1241, total_noncurrent_assets=4087, trade_receivables=2921,
              tax_receivable=163, cash=14881, total_current_assets=17965, total_assets=22052, trade_payables=-5835,
              provisions_SUM=-208, total_current_liabilities=-5931, total_liabilities=-6043, net_assets=16009,
              share_capital=1327, retained_earnings=14682, depreciation=385, amortisation=304, sbp_noncash=2168,
              cfo_before_wc=10892, cash_generated_ops=9791, tax_paid=1259, cfo=11049, interest_received=322,
              capex_ppe=-938, capex_intangibles=-249, cfi=-942, dividends_paid=-1861, option_proceeds=1055, cff=-806,
              cash_end=14881),
 '2007': dict(revenue=56712, admin_exp=-30285, op_profit_pre_sbp=30746, sbp_charge=-2331, ni_on_sbp=-298,
              other_one_offs=-1690, op_profit=26427, fin_income=891, fin_expense=-199, pbt=27119, tax_expense=-8472,
              net_income=18647, eps_basic_p=15.16, eps_diluted_p=14.19,
              ppe=2042, intangibles=7580, deferred_tax_asset=1336, total_noncurrent_assets=10958, trade_receivables=11202,
              tax_receivable=163, cash=11807, total_current_assets=23172, total_assets=34130, trade_payables=-14714,
              tax_payable=-4413, provisions_SUM=-173, deferred_consideration=-2328, deferred_tax_liability=-110,
              total_current_liabilities=-19257, total_liabilities=-21738, net_assets=12392, share_capital=1327,
              retained_earnings=10960, depreciation=503, amortisation=390, sbp_noncash=2331, cfo_before_wc=29581,
              cash_generated_ops=29860, tax_paid=-4250, cfo=25607, interest_received=891, capex_ppe=-1157,
              capex_intangibles=-643, acquisitions=-3177, cfi=-4086, dividends_paid=-6176, buyback_treasury=-19362,
              option_proceeds=943, cff=-24595, cash_end=11807),
 '2008': dict(revenue=74046, admin_exp=-34555, op_profit_pre_sbp=41004, sbp_charge=-1998, ni_on_sbp=240,
              other_one_offs=245, op_profit=39491, fin_income=630, fin_expense=-1955, pbt=38166, tax_expense=-12663,
              net_income=25503, eps_basic_p=22.49, eps_diluted_p=22.48, dps_paid_in_year_p=9.0,
              ppe=1883, intangibles=11123, deferred_tax_asset=164, total_noncurrent_assets=13170, trade_receivables=12627,
              cash=23059, total_current_assets=35686, total_assets=48856, borrowings=-39922, trade_payables=-12418,
              tax_payable=-5787, deferred_consideration=-6133, provisions_SUM=-13, deferred_tax_liability=-92,
              total_current_liabilities=-64273, total_liabilities=-64365, net_assets=-15509, share_capital=1201,
              other_reserves=231, retained_earnings=-16941, depreciation=648, amortisation=452, sbp_noncash=1998,
              cfo_before_wc=42589, cash_generated_ops=38671, fin_expenses_paid=-1480, tax_paid=-9972, cfo=27219,
              interest_received=667, capex_ppe=-491, capex_intangibles=-464, cfi=-287, dividends_paid=-10358,
              buyback_treasury=-11917, buyback_cancellation=-32840, buyback_costs=-287, debt_drawn_net=39550,
              cff=-15852, cash_end=22887),
 '2009': dict(revenue=64521, admin_exp=-27121, op_profit_pre_sbp=40606, sbp_charge=-1896, ni_on_sbp=-1310,
              op_profit=37400, fin_income=194, fin_expense=-1086, pbt=36508, tax_expense=-7420, profit_discontinued=939,
              net_income=30027, eps_basic_p=27.52, eps_diluted_p=27.18, dps_paid_in_year_p=10.0,
              ppe=1393, intangibles=14314, deferred_tax_asset=2722, total_noncurrent_assets=18429, trade_receivables=9421,
              cash=25893, total_current_assets=35314, total_assets=53743, borrowings=-22500, trade_payables=-13861,
              tax_payable=-5203, deferred_consideration=-8909, provisions_SUM=-6, deferred_tax_liability=-71,
              total_current_liabilities=-32979, total_liabilities=-50550, net_assets=3193, share_capital=1189,
              other_reserves=243, retained_earnings=1761, depreciation=646, amortisation=482, sbp_noncash=1896,
              cfo_before_wc=41828, cash_generated_ops=46245, fin_expenses_paid=-744, tax_paid=-10783, cfo=34718,
              interest_received=206, capex_ppe=-250, capex_intangibles=-28, cfi=-72, dividends_paid=-10894,
              minority_dividends=-870, buyback_cancellation=-5452, buyback_sip_ebt=-2401, buyback_costs=-56,
              option_proceeds=5408, debt_drawn_net=-17375, cff=-31640, cash_end=25893),
 '2010': dict(revenue=81556, admin_exp=-29490, op_profit_pre_sbp=56563, sbp_charge=-1846, ni_on_sbp=-2651,
              op_profit=52066, fin_income=171, fin_expense=8, pbt=52245, tax_expense=-13710, profit_discontinued=19467,
              net_income=58002, net_income_continuing=38535, eps_basic_p=53.69, eps_diluted_p=52.08,
              eps_basic_continuing_p=35.67, dps_paid_in_year_p=12.0,
              ppe=1488, intangibles=1463, deferred_tax_asset=6675, total_noncurrent_assets=11293, trade_receivables=11865,
              noncurrent_receivables=1000, cash=23148, total_current_assets=39450, total_assets=50743, borrowings=0,
              trade_payables=-15989, tax_payable=-6890, provisions_SUM=0, total_current_liabilities=-22879,
              total_liabilities=-22879, net_assets=27864, share_capital=1147, other_reserves=285, retained_earnings=26432,
              depreciation=575, amortisation=336, sbp_noncash=1846, cfo_before_wc=55980, cash_generated_ops=58835,
              fin_expenses_paid=-136, tax_paid=-12198, cfo=46501, interest_received=109, capex_ppe=-906,
              capex_intangibles=-245, disposals=13299, cfi=12257, dividends_paid=-12957, minority_dividends=-300,
              buyback_cancellation=-29358, buyback_costs=-206, option_proceeds=3893, debt_drawn_net=-22575,
              cff=-61503, cash_end=23148),
}
NOTES = {
 '2006': 'IS continuing ops (2007 report comparatives); other_one_offs = flotation costs; net income/EPS total incl. discontinued',
 '2007': 'own report; other_one_offs = capital reconstruction costs; dividends DPS paid n/a',
 '2008': 'from 2009 report, as reported INCLUDING Holiday Lettings (sold 2010); not restated to continuing',
 '2009': 'IS restated to continuing ops (2010 report); BS/CF as reported (total)',
 '2010': 'own report, continuing ops IS; Holiday Lettings disposal gain in discontinued',
 '2011': 'all values from 2012 report comparatives',
 '2015': 'FY2015 results RNS missing from Investegate; all values from 2016 report comparatives',
 '2018': 'IFRS 16 adopted early (leases on BS); IFRS 15 contract assets/liabilities',
 '2020': 'COVID year: 75% discount to partners Apr-Jul 2020; final 2019 dividend cancelled',
}
rows = list(csv.reader(MATRIX.splitlines()))
hdr = rows[0][1:]
data, src = {}, {}
for r in rows[1:]:
    k = r[0]
    for y, v in zip(hdr, r[1:]):
        if v == '':
            continue
        p = v.startswith('P')
        data.setdefault(k, {})[y] = float(v[1:] if p else v)
        src.setdefault(k, {})[y] = 'next-year comparative' if p else 'own report'
for y, d in OLD.items():
    for k, v in d.items():
        data.setdefault(k, {})[y] = float(v)
        src.setdefault(k, {})[y] = 'hand-transcribed'
years = [str(y) for y in range(2006, 2026)]
order = list(dict.fromkeys([r[0] for r in rows[1:]] + [k for d in OLD.values() for k in d]))
with open('data/fundamentals/rmv_annual_financials_2006_2025.csv', 'w', newline='') as f:
    w = csv.writer(f)
    w.writerow(['item'] + years)
    for k in order:
        w.writerow([k] + [('%g' % data[k][y]) if y in data.get(k, {}) else '' for y in years])
    w.writerow(['note'] + [NOTES.get(y, '') for y in years])
# integrity checks
def g(k, y): return data.get(k, {}).get(y)
bad = []
for y in years:
    ta, tl, na = g('total_assets', y), g('total_liabilities', y), g('net_assets', y)
    if None not in (ta, tl, na) and abs(ta + tl - na) > 1: bad.append(('BS', y, ta, tl, na))
    eq = sum(g(k, y) or 0 for k in ('share_capital', 'other_reserves', 'retained_earnings')) + (105 if y == '2007' else 0)
    if na is not None and g('share_capital', y) and abs(eq - na) > 1: bad.append(('EQ', y, eq, na))
    op, pbt = g('op_profit', y), g('pbt', y)
    fi, fe = g('fin_income', y) or 0, g('fin_expense', y) or 0
    if None not in (op, pbt) and y not in ('2006','2007') and abs(op + fi + fe - pbt) > 1: bad.append(('PBT', y, op, fi, fe, pbt))
    ni, tx = g('net_income', y), g('tax_expense', y)
    disc = g('profit_discontinued', y) or 0
    if None not in (ni, pbt, tx) and y != '2006' and abs(pbt + tx + disc - ni) > 1: bad.append(('NI', y, pbt, tx, disc, ni))
    pre, sb, nis, oo, tc, oi = (g(k, y) or 0 for k in ('op_profit_pre_sbp','sbp_charge','ni_on_sbp','other_one_offs','transaction_charges','other_income'))
    if g('op_profit_pre_sbp', y) and op and abs(pre + sb + nis + oo + tc - op) > 1 and y not in ('2021',): bad.append(('OP', y, pre, sb, nis, oo, tc, op))
print('checks failed:', bad)
print('items', len(order))
