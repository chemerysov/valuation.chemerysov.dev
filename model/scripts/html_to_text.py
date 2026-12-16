"""Convert SEC 10-K/10-Q HTML (or .txt) filings to plain text, keeping table rows on one line.
Usage: python3 html_to_text.py <folder>  -> <folder>/_text/<name>.txt"""
import sys, os, re, html
from html.parser import HTMLParser
class P(HTMLParser):
    def __init__(s):
        super().__init__(); s.out=[]; s.skip=0
    def handle_starttag(s,t,a):
        if t in ('script','style'): s.skip+=1
        if t in ('tr','p','div','br','li','h1','h2','h3','h4','table'): s.out.append('\n')
        if t in ('td','th'): s.out.append(' | ')
    def handle_endtag(s,t):
        if t in ('script','style'): s.skip-=1
    def handle_data(s,d):
        if not s.skip and not d.startswith('<?xml'): s.out.append(d)
d=sys.argv[1]; od=os.path.join(d,'_text'); os.makedirs(od,exist_ok=True)
for f in sorted(os.listdir(d)):
    if not f.endswith(('.htm','.html','.txt')): continue
    o=os.path.join(od,os.path.splitext(f)[0]+'.txt')
    if os.path.exists(o) and os.path.getsize(o)>0: continue
    raw=open(os.path.join(d,f),encoding='utf-8',errors='ignore').read()
    if f.endswith('.txt') and '<html' not in raw[:5000].lower(): text=raw
    else:
        raw=re.sub(r'(?is)<ix:header>.*?</ix:header>','',raw)
        p=P(); p.feed(raw); text=''.join(p.out)
    text=html.unescape(text).replace('\xa0',' ')
    text=re.sub(r'[ \t]+',' ',text); text=re.sub(r'( \| )+',' | ',text); text=re.sub(r'\n\s*\n+','\n',text)
    open(o,'w').write(text)
    print(f, len(text))
