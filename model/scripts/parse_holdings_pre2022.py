# Parse Rightmove major-holdings notices 2006-2021 (Investegate text dumps) into a table.
import re,glob,csv,sys,os
SRC=sys.argv[1]; OUT=sys.argv[2]
def clean(s): return re.sub(r'\s+',' ',s or '').strip(' |:')
def pct(s):
    m=re.search(r'(\d{1,2}(?:\.\d+)?)\s*(?:%|per\s*cent)',s or '',re.I)
    return float(m.group(1)) if m else None
rows=[]
for f in sorted(glob.glob(os.path.join(SRC,'major_holdings_notifications_20[01]*.txt'))+glob.glob(os.path.join(SRC,'major_holdings_notifications_202[01].txt'))):
    for b in open(f,errors='ignore').read().split('==========')[1:]:
        lines=b.strip('\n').split('\n')
        head=lines[0].strip(); m=re.match(r'(\d{2} \w{3} \d{4}) \| (\w+) \| (\S+)',lines[1].strip())
        if not m: continue
        ann,src,url=m.groups(); body='\n'.join(lines[2:]); flat=clean(body)
        holder=thr_date=thr=prev=None; ptot=psh=pins=None; fmt=''
        if 'Total positions of person' in body or 'Details of person subject to the notification obligation' in body:
            fmt='TR1_2016+'
            mm=re.search(r'Details of person subject to the notification obligation[^\n]*\n\s*Name\s*(?:\|\s*([^\n]+)|\n\s*([^\n]+))',body); holder=clean(mm.group(1) or mm.group(2)) if mm else None
            mm=re.search(r'Date on which the threshold was crossed or reached[^\n|]*(?:\|\s*([^\n]+)|\n\s*([^\n]+))',body); thr_date=clean(mm.group(1) or mm.group(2)) if mm else None
            mm=re.search(r'Position of previous notification[^|\n]*\|\s*([^\n]*)',body); prev=(lambda p: p[2] if len(p)>=3 else p[-1])([x.strip() for x in clean(mm.group(1)).split('|')]) if mm else None
            if mm and re.search(r'less than|below',body.split('Resulting situation on the date')[1][:120] if 'Resulting situation on the date' in body else '',re.I): ptot='below threshold'
            mm=re.search(r'Resulting situation on the date[^|\n]*\|\s*([^|\n]*)\|\s*([^|\n]*)\|\s*([^|\n]*)',body)
            if mm:
                def fl(x):
                    try: return float(x.strip().rstrip('%').strip())
                    except: return None
                a,b_,c=[fl(x) for x in mm.groups()]
                if a is not None and c is not None and b_ is not None and abs(a+b_-c)>0.02: b_=round(c-a,4)
                if c is not None or a is not None: psh,pins,ptot=a,b_,(c if c is not None else a)
            mm=re.search(r'Full name of shareholder\(s\)[^\n]*\n\s*([^\n]+)',body)
        elif 'TR-1' in body or 'NOTIFICATION OF MAJOR INTEREST' in body.upper():
            fmt='TR1_2007-2016'
            mm=re.search(r'3\.\s*Full name of person\(s\) subject to (?:the)?\s*(?:notification)?(.{0,260}?)4\.\s*Full name',body,re.S)
            if mm:
                h=mm.group(1)
                h=re.sub(r'notification|obligation|:|\(?iii\)?|\|',' ',h,flags=re.I)
                h=re.sub(r'\bthe\b',' ',h)
                holder=clean(h)
            mm=re.search(r'5\.\s*Date of the transaction(.{0,200}?)6\.\s*Date on which',body,re.S)
            if mm:
                d=re.search(r'(\d{1,2}(?:st|nd|rd|th)?\s*(?:of\s*)?[A-Z][a-z]+,?\s*\d{4}|\d{1,2}[/.-]\d{1,2}[/.-]\d{2,4})',mm.group(1)); thr_date=clean(d.group(1)) if d else clean(re.sub(r'and date on|which the threshold is crossed|or reached|if different|\(v\)|v\b|:|\|',' ',mm.group(1)))[:40]
            mm=re.search(r'7\.\s*Threshold\(s\) that is/are crossed(.{0,200}?)8\.\s*Notified',body,re.S)
            if mm: thr=clean(re.sub(r'or\s*reached|reached|vi, vii|\(vi\)|:|\|',' ',mm.group(1)))[:80]
            mm=re.search(r'Total \(A\+B(?:\+C)?\)(.{0,400}?)(?:9\.\s*Chain|Chain of controlled)',body,re.S)
            if mm:
                seg=mm.group(1)
                m2=re.search(r'[\d,]{5,}\s*\|?\s*(\d{1,2}(?:\.\d+)?)\s*%?',seg)
                ps=re.findall(r'(\d{1,2}(?:\.\d+)?)\s*%',seg)
                if m2: ptot=float(m2.group(1))
                elif ps: ptot=float(ps[-1])
                elif re.search(r'[Bb]elow|[Nn]ot [Rr]eportable|[Ll]ess than',seg): ptot='below threshold'
        else:
            fmt='free_text'
            mm=re.search(r'(?:informed|notified|received (?:a )?notification)[^.]{0,60}?(?:by|from)\s+([A-Z][^,.;]{2,120}?)\s+(?:that|of|on|dated|,)',flat)
            holder=clean(mm.group(1)) if mm else None
            mm=re.search(r'(\d{1,2}(?:\.\d+)?)\s*(?:per\s*cent|%)',flat,re.I); ptot=float(mm.group(1)) if mm else None
            if ptot is None and re.search(r'below',flat,re.I): ptot='below threshold'
        if ptot is None and re.search(r'below\s*(?:the\s*)?\d+\s*%|gone below|fallen below|below 3',flat,re.I) and not re.search(r'\d{1,2}\.\d+\s*%',flat): ptot='below threshold'
        conf='high' if holder and ptot is not None else ('medium' if holder or ptot is not None else 'low')
        rows.append(dict(announced=ann,headline=head,format=fmt,holder=holder,threshold_date=thr_date,threshold_text=thr,pct_shares=psh,pct_instruments=pins,pct_total=ptot,previous_pct_total=prev,parse_confidence=conf,url=url))
with open(OUT,'w',newline='') as fh:
    w=csv.DictWriter(fh,fieldnames=list(rows[0].keys())); w.writeheader(); w.writerows(rows)
print(len(rows),'rows'); 
from collections import Counter; print(Counter(r['parse_confidence'] for r in rows)); print(Counter(r['format'] for r in rows))
