# carry_results.py <existing> <rebuilt> <out> [--subset]
# Copies the stored result of every formula from the existing workbook into the rebuilt one, which has none.
# Stops if a formula of the rebuilt workbook is missing from the existing one or differs from it, and, without
# --subset, if the existing workbook has a formula the rebuilt one lacks (the website's abridged copy has fewer).
# The existing workbook may be a copy of the rebuilt one that Excel recalculated and saved, which is how results are made after a formula changes.
import sys, re, zipfile
from xml.sax.saxutils import unescape
from openpyxl.formula.translate import Translator
src, new, out = sys.argv[1:4]
subset = '--subset' in sys.argv[4:]
CELL = re.compile(r'<c r="([A-Z]+\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
FORM = re.compile(r'<f([^>]*?)(?:/>|>(.*?)</f>)', re.S)
VAL = re.compile(r'<v>.*?</v>|<v\s*/>', re.S)
ENT = {'&quot;': '"', '&apos;': "'"}

def sheets(z):
    wbx = z.read('xl/workbook.xml').decode(); rel = z.read('xl/_rels/workbook.xml.rels').decode()
    rid = {re.search(r'name="([^"]+)"', t).group(1): re.search(r'r:id="([^"]+)"', t).group(1) for t in re.findall(r'<sheet [^>]*>', wbx)}
    tgt = {re.search(r'Id="([^"]+)"', t).group(1): re.search(r'Target="([^"]+)"', t).group(1) for t in re.findall(r'<Relationship [^>]*>', rel)}
    return {n: 'xl/' + tgt[r].lstrip('/').removeprefix('xl/') for n, r in rid.items()}

def formula(inner, ref, shared):
    """The formula of cell ref as (attributes, text). A formula Excel stores once for a block of cells (shared) is written out for each cell of the block."""
    m = FORM.search(inner or '')
    if not m: return None
    attrs = dict(re.findall(r'(\w+)="([^"]*)"', m.group(1))); text = unescape(m.group(2) or '', ENT)
    if attrs.get('t') == 'shared':
        if text: shared[attrs['si']] = (text, ref)      # the first cell of the block holds the text
        else:
            first, origin = shared[attrs['si']]
            text = Translator('=' + first, origin=origin).translate_formula(ref)[1:]
        attrs = {}
    return (tuple(sorted(attrs.items())), text)

zo, zn = zipfile.ZipFile(src), zipfile.ZipFile(new)
so, sn = sheets(zo), sheets(zn)
assert list(so) == list(sn), 'sheet names or order differ'
done = {}; total = 0
for name in sn:
    old = {}; shared_old = {}; shared_new = {}
    for m in CELL.finditer(zo.read(so[name]).decode()):
        f = formula(m.group(3), m.group(1), shared_old)
        if f: old[m.group(1)] = (f, re.search(r' t="(\w+)"', m.group(2)), VAL.search(m.group(3)))
    seen = set()
    def fill(m):
        ref, head, inner = m.groups()
        f = formula(inner, ref, shared_new)
        if not f: return m.group(0)
        assert ref in old, (name, ref, 'formula not in the existing workbook')
        fo, t, v = old[ref]
        assert fo == f, (name, ref, fo, f)
        seen.add(ref)
        head = re.sub(r' t="\w+"', '', head).rstrip()
        return f'<c r="{ref}"{head}{t.group(0) if t else ""}>{FORM.search(inner).group(0)}{v.group(0) if v else ""}</c>'
    done[sn[name]] = CELL.sub(fill, zn.read(sn[name]).decode())
    assert subset or seen == set(old), (name, 'formulas only in the existing workbook', sorted(set(old) - seen)[:5])
    total += len(seen)
with zipfile.ZipFile(out, 'w') as zw:
    for info in zn.infolist():
        zw.writestr(info, done[info.filename].encode() if info.filename in done else zn.read(info.filename), compress_type=info.compress_type)
print('stored results copied for', total, 'formulas')
