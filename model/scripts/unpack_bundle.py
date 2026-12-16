# Unpacks a .pdfbundle file (made in the browser: 'PDFBUNDLE' + 8-byte header length + JSON header + concatenated files)
# into company_documents/peers/<folder>/ and appends to that folder's index.csv (file, source URL, bytes, sha256).
import sys, json, os, hashlib, csv
src, dest = sys.argv[1], sys.argv[2]
os.makedirs(dest, exist_ok=True)
with open(src, 'rb') as f:
    data = f.read()
assert data[:9] == b'PDFBUNDLE', 'not a bundle'
hlen = int.from_bytes(data[9:13], 'big')
header = json.loads(data[17:17 + hlen].decode())
base = 17 + hlen
idx = os.path.join(dest, 'index.csv')
new = not os.path.exists(idx)
with open(idx, 'a', newline='') as fi:
    w = csv.writer(fi)
    if new: w.writerow(['file', 'source_url', 'bytes', 'sha256'])
    for h in header:
        blob = data[base + h['offset']: base + h['offset'] + h['size']]
        out = os.path.join(dest, h['name'])
        with open(out, 'wb') as g: g.write(blob)
        w.writerow([h['name'], h['url'], h['size'], hashlib.sha256(blob).hexdigest()])
        ok = blob[:5] in (b'%PDF-',) or h['name'].endswith(('.htm', '.html', '.txt', '.xlsx', '.zip'))
        print(('OK  ' if ok else 'CHK ') + h['name'], h['size'])
