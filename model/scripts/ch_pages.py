# Print the income-statement and staff-note pages (numeric lines only) from OCR'd accounts.
import re,sys
HDR=[('IS',r'(?:STATEMENT OF (?:COMPREHENSIVE )?INCOME|INCOME STATEMENT|PROFIT AND LOSS ACCOUNT|Statement of comprehensive income|Income statement|Profit and loss account|STATEMENT OF PROFIT OR LOSS|Statement of profit or loss)'),('STAFF',r'(?:Employee costs|Staff costs|STAFF COSTS|Employees and directors|EMPLOYEES)'),('EMP',r'average (?:monthly )?number of (?:persons|employees)')]
def run(f,which,maxlines=40):
    t=open(f,errors='ignore').read()
    parts=re.split(r'===== PAGE (\d+) =====',t)
    pages={int(parts[i]):parts[i+1] for i in range(1,len(parts),2)}
    print('######',f.split('/')[-1])
    for tag,p in HDR:
        if tag not in which: continue
        hits=[n for n,txt in pages.items() if re.search(p,txt)]
        # choose pages: for IS prefer page where 'Revenue' or 'Turnover' appears with numbers
        if tag=='IS':
            hits=[n for n in hits if re.search(r'^\s*(?:Revenue|Turnover)[^\n]*\d',pages[n],re.M)] or hits
            hits=hits[:2]
        else: hits=hits[-2:] if tag=='STAFF' else hits[:1]
        for n in hits:
            ls=[l.strip() for l in pages[n].split('\n') if re.search(r'\d{2,}',l) and len(l.strip())<140]
            print(f'  --{tag} p{n}: '+' | '.join(ls[:maxlines]))
if __name__=='__main__':
    which=sys.argv[2].split(',')
    for f in sys.argv[1:2][0].split(','): run(f,which)
