import csv, sys, statistics as st
rows = list(csv.DictReader(open(sys.argv[1])))
def grp(o):
    o = o.lower()
    if o.startswith('granted'): return 'certified'
    if o in ('refused','refused/adjourned') or o.startswith('refused'): return 'refused'
    if 'not approved' in o: return 'pending'
    if 'carriage' in o: return 'lost carriage'
    if 'withdrawn' in o: return 'withdrawn pre-CPO'
    if 'stayed' in o: return 'stayed pre-CPO'
    return 'pending'
for r in rows: r['cpo_group'] = grp(r['cpo_outcome'])
out = []
def add(section, metric, value, n, note=''):
    out.append(dict(section=section, metric=metric, value=value, n=n, note=note)); 
def q(vals):
    vals = sorted(vals); n=len(vals)
    if not n: return ('', '', '')
    med = st.median(vals)
    if n < 4: return ('n<4', round(med,1), 'values=' + ','.join(str(round(v,1)) for v in vals))
    q1, _, q3 = st.quantiles(vals, n=4, method='inclusive')
    return (round(q1,1), round(med,1), round(q3,1))
def block(name, subset):
    n = len(subset)
    from collections import Counter
    c = Counter(r['cpo_group'] for r in subset)
    add(name, 'cases', n, n)
    for k in ['certified','refused','withdrawn pre-CPO','lost carriage','stayed pre-CPO','pending']:
        add(name, f'cpo_status: {k}', c.get(k,0), n)
    decided = [r for r in subset if r['cpo_group'] in ('certified','refused','withdrawn pre-CPO')]
    cert = [r for r in decided if r['cpo_group']=='certified']
    add(name, 'certification rate among decided (certified / certified+refused+withdrawn pre-CPO; carriage losers and stays excluded)', round(len(cert)/len(decided),3) if decided else '', len(decided))
    contested = [r for r in subset if r['cpo_group'] in ('certified','refused')]
    add(name, 'certification rate, certified vs refused only', round(sum(r['cpo_group']=='certified' for r in contested)/len(contested),3) if contested else '', len(contested))
    first_time = [r for r in cert if not any(x in r['cpo_outcome'] for x in ('after','revision','reformulation','conditional'))]
    add(name, 'share of certified that were certified at first attempt (unconditional)', round(len(first_time)/len(cert),3) if cert else '', len(cert))
    m = [float(r['months_to_cpo_decision']) for r in cert if r['months_to_cpo_decision']]
    add(name, 'months registration to CPO decision, certified (Q1/median/Q3)', '/'.join(map(str,q(m))), len(m))
    m2 = [float(r['months_to_cpo_decision']) for r in decided if r['cpo_group']=='refused' and r['months_to_cpo_decision']]
    add(name, 'months registration to CPO decision, refused (Q1/median/Q3)', '/'.join(map(str,q(m2))), len(m2))
    fo = Counter(r['final_outcome'].split(' (')[0] for r in cert)
    for k,v in sorted(fo.items()): add(name, f'certified cases by outcome: {k}', v, len(cert))
    resolved = [r for r in cert if r['final_outcome_date']]
    mf = [float(r['months_to_final']) for r in resolved if r['months_to_final']]
    add(name, 'months registration to final outcome, certified & resolved (Q1/median/Q3)', '/'.join(map(str,q(mf))), len(mf))
    trial = [r for r in cert if 'at trial' in r['final_outcome']]
    add(name, 'trial judgments: claimant wins / total', f"{sum('claimant win' in r['final_outcome'] for r in trial)}/{len(trial)}", len(trial))
    rec = [(r['short_name'], r['recovery_pct_of_claim_high']) for r in resolved if r['recovery_pct_of_claim_high'] != '']
    add(name, 'recovery as % of high claim value, resolved certified cases', '; '.join(f"{a}: {b}%" for a,b in rec), len(rec))
    openm = [float(r['months_open_as_at_2026_12_01']) for r in cert if r['months_open_as_at_2026_12_01']]
    add(name, 'certified & still open: months since registration (Q1/median/Q3)', '/'.join(map(str,q(openm))), len(openm))
block('All CAT collective proceedings (78)', rows)
block('Chapter II / Art 102 abuse claims', [r for r in rows if 'ChII' in r['legal_basis']])
block('Close Newman analogues (platform/pricing abuse, score 2)', [r for r in rows if r['newman_analogue_0to2']=='2'])
block('Business-class claims', [r for r in rows if 'business' in r['class_type'] or 'public' in r['class_type']])
with open(sys.argv[2],'w',newline='') as fh:
    w = csv.DictWriter(fh, fieldnames=['section','metric','value','n','note']); w.writeheader(); w.writerows(out)
for o in out: print(f"{o['section'][:28]:28} | {o['metric'][:95]:95} | {str(o['value'])[:120]} | n={o['n']}")
