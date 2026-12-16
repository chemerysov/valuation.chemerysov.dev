"""Verify a multi-block compact file: lines 'TICKER N=<n> CS=<cs>' followed by a line of 'YYMM[DD],value' tokens."""
import sys, re

def load_blocks(path):
    lines = open(path).read().splitlines()
    blocks = {}
    i = 0
    while i < len(lines):
        m = re.match(r"^(\S+) N=(\d+) CS=(-?\d+)$", lines[i].strip())
        if m:
            tick, n, cs = m.group(1), int(m.group(2)), int(m.group(3))
            toks = lines[i + 1].split()
            rows = [(t.split(",")[0], float(t.split(",")[1])) for t in toks]
            blocks[tick] = (rows, n, cs)
            i += 2
        else:
            i += 1
    return blocks

if __name__ == "__main__":
    allok = True
    for p in sys.argv[1:]:
        for t, (rows, n, cs) in load_blocks(p).items():
            got = round(sum(v * 100 for _, v in rows))
            keys = [k for k, _ in rows]
            ok = len(rows) == n and abs(got - cs) <= 1 and keys == sorted(keys) and len(set(keys)) == len(keys)
            allok &= ok
            print(f"{'OK ' if ok else 'BAD'} {t}: rows {len(rows)}/{n} cs {got}/{cs}")
    print("ALL OK" if allok else "SOME BAD")
