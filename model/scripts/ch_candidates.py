# Print candidate lines (with page numbers) for key figures in OCR'd Companies House accounts.
import re,sys
KEYS=[('revenue',r'^\s*(?:Turnover|Revenue)\b[^\n]*\d'),('op',r'^\s*Operating (?:profit|loss|\()[^\n]*\d'),('adj_ebitda',r'Adjusted EBITDA[^\n]*\d'),
('pbt',r'^\s*(?:Profit|Loss|\(Loss\)|Profit/\(loss\)|\(Loss\)/profit) (?:on ordinary activities )?before (?:taxation|tax)[^\n]*\d'),
('wages',r'^\s*Wages and salaries[^\n]*\d'),('staff_hdr',r'(?:Staff costs|Employee costs|staff costs)[^\n]{0,60}$'),
('emp_hdr',r'average (?:monthly )?number of (?:persons|employees|staff)'),('mkt',r'(?:[Mm]arketing|[Aa]dvertising) (?:costs|expenditure|spend|expense)[^\n]{0,80}\d'),
('cash',r'^\s*Cash at bank[^\n]*\d'),('dep',r'^\s*Depreciation[^\n]*\d'),('amort',r'^\s*Amortisation[^\n]*\d')]
def run(f,window=6,keys=None):
    t=open(f,errors='ignore').read()
    pages=[(m.start(),int(m.group(1))) for m in re.finditer(r'===== PAGE (\d+) =====',t)]
    def pg(pos):
        p=1
        for s,n in pages:
            if s<=pos: p=n
            else: break
        return p
    lines=t.split('\n'); offs=[];o=0
    for l in lines: offs.append(o); o+=len(l)+1
    print('######',f)
    for k,p in KEYS:
        if keys and k not in keys: continue
        n=0
        for i,l in enumerate(lines):
            if re.search(p,l,re.I if k in('staff_hdr','emp_hdr') else 0):
                w=window if k in('staff_hdr','emp_hdr') else 0
                seg=' / '.join(x.strip() for x in lines[i:i+1+w] if x.strip())
                print(f'  [{k} p{pg(offs[i])}] {seg[:260]}')
                n+=1
                if n>=3: break
if __name__=='__main__':
    keys=sys.argv[2].split(',') if len(sys.argv)>2 and sys.argv[2] else None
    for f in sys.argv[1].split(','): run(f,keys=keys)
