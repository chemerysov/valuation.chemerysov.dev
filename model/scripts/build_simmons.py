import json, re, csv, sys
rows = json.load(open('/tmp/simm_rows.json'))
recs = []
for r in rows:
    page = r[0]; c = r[1:]
    if len(r) == 12:
        f = dict(no=c[0], date=c[1], parties=c[4], status=c[7], breach=c[8], issues=c[9], dates=c[10])
    elif len(r) == 14:
        f = dict(no=c[0], date=c[1], parties=c[4], status=c[7], breach=c[9], issues=c[11], dates=c[12])
    elif len(r) == 2:
        f = dict(no='', date='', parties='', status='', breach='', issues='', dates=c[0])
    else:
        continue
    if f['no'] == 'No.' or f['date'] == 'registered':
        continue
    if re.match(r'^\d+\.?$', f['no']):
        f['page'] = page; f['section'] = 'annex' if len(r) == 14 else 'main'
        recs.append(f)
    elif recs:
        for k in ('date','parties','status','breach','issues','dates'):
            if f[k]: recs[-1][k] = (recs[-1][k] + ' ' + f[k]).strip()
print(len(recs), sum(1 for x in recs if x['section']=='annex'))
def money(s):
    out=[]
    for m in re.finditer(r'(?:£|GBP\s?)\s?([\d.,]+)\s*(billion|bn|million|m\b)?(?:\s*(?:to|and|-|–)\s*£?\s?([\d.,]+)\s*(billion|bn|million|m\b)?)?', s):
        def val(n,u):
            try: v=float(n.replace(',',''))
            except: return None
            u=(u or '').lower()
            if u in ('billion','bn'): v*=1000
            elif u in ('million','m'): pass
            else: v/=1e6
            return v
        lo=val(m.group(1), m.group(2) or m.group(4)); hi=val(m.group(3), m.group(4)) if m.group(3) else None
        out.append((m.group(0).strip(), lo, hi))
    return out
for x in recs:
    m = re.search(r'(\d{4})/7/7/(\d{2})', x['parties'] + ' ' + x['date'])
    x['case_no'] = m.group(0) if m else ''
    x['money_mentions'] = ' | '.join(a for a,_,_ in money(x['issues']))
    cs = re.search(r'(?:approximately|around|c\.|some|over|up to)?\s*([\d,.]+\s*(?:million)?)\s+(?:UK\s+)?(?:consumers|members|businesses|individuals|people|persons|class members|app developers|merchants|landowners|drivers|customers|users|subscribers|households)', x['issues'])
    x['class_size_text'] = cs.group(0).strip() if cs else ''
keys = ['section','no','page','case_no','date','parties','status','breach','money_mentions','class_size_text','issues','dates']
with open(sys.argv[1],'w',newline='') as fh:
    w = csv.DictWriter(fh, fieldnames=keys); w.writeheader()
    for x in recs: w.writerow({k:x.get(k,'') for k in keys})
for x in recs: print(x['section'], x['no'], x['case_no'], x['date'][:18], '|', x['status'][:60], '|', x['money_mentions'][:80])
