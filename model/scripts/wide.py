"""Summarise a long extract: one row per report, first matching value (current-year column) for each key field."""
import csv, sys, re
fields=['revenue','op_profit','net_income','eps_diluted','ocf','capex_ppe','capex_int','lease_principal','interest_paid','tax_paid','da','amort','sbc']
for f in sys.argv[1:]:
    rows=list(csv.DictReader(open(f)))
    print('=== '+f.split('/')[-1])
    print('report'.ljust(26)+''.join(k[:9].rjust(10) for k in fields))
    for fn in sorted(set(r['file'] for r in rows)):
        vals=[]
        for k in fields:
            rs=[r for r in rows if r['file']==fn and r['field']==k and (r['statement']!='REC' or k in ('da','amort','sbc'))]
            if k in ('capex_ppe','capex_int','lease_principal'):
                rs=[r for r in rs if r['statement']=='CF']
                v=sum(float(r['current']) for r in rs if r['current'] not in ('',)) if rs else None
            else:
                v=float(rs[0]['current']) if rs and rs[0]['current']!='' else None
            vals.append('' if v is None else (f'{v:,.1f}' if abs(v)<1000 else f'{v:,.0f}'))
        print(re.sub(r'(_annual-report|\.txt|_consolidated-financial-statements|annual_report_and_accounts|annual-report-and-accounts|_schibsted)','',fn)[:26].ljust(26)+''.join(v.rjust(10) for v in vals))
