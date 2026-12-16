# usage: python3 _ch_rename.py <dest_dir> <prefix> <label1> <label2> ...   (labels in navigation order)
import sys, os, re, subprocess, glob
dest, prefix, labels = sys.argv[1], sys.argv[2], sys.argv[3:]
dl = os.path.expanduser('~/Downloads')
def name(i): return os.path.join(dl, 'companies_house_document.pdf' if i == 0 else f'companies_house_document ({i}).pdf')
os.makedirs(dest, exist_ok=True)
for i, lab in enumerate(labels):
    src = name(i)
    if not os.path.exists(src): print('MISSING', i, lab); continue
    try:
        txt = subprocess.run(['pdftotext', '-l', '3', src, '-'], capture_output=True, text=True, timeout=60).stdout
    except Exception: txt = ''
    yrs = sorted(set(re.findall(r'31 (?:December|January|March|September|June|July) (20\d\d)', txt)))
    out = os.path.join(dest, f'{prefix}_{lab}.pdf')
    os.rename(src, out)
    print(f'{i:2d} {lab:12s} {os.path.getsize(out):>9d}  years-in-text={yrs[:4]}  textchars={len(txt)}')
left = glob.glob(os.path.join(dl, 'companies_house_document*'))
print('leftover:', left)
