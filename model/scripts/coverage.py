import csv, sys, collections, re
for f in sys.argv[1:]:
    rows=list(csv.DictReader(open(f)))
    files=sorted(set(r['file'] for r in rows))
    fields=['revenue','op_profit','net_income','ocf','capex_ppe','capex_int','lease_principal','interest_paid','da','amort','sbc','eps_diluted']
    print('=== '+f.split('/')[-1])
    for fn in sorted(set(r['file'] for r in rows)):
        have={k:sum(1 for r in rows if r['file']==fn and r['field']==k) for k in fields}
        print(re.sub(r'(_annual-report|\.txt|_consolidated-financial-statements)','',fn)[:34].ljust(34), ' '.join(f"{k[:6]}:{have[k]}" for k in fields))
