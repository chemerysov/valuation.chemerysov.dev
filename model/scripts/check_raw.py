"""Verify a compact price file: header 'LABEL N=<rows> CS=<sum of values*100>' then 'YYMMDD,value' tokens."""
import sys, re


def load(path):
    with open(path) as f:
        header = f.readline()
        body = f.read().split()
    m = re.search(r"N=(\d+) CS=(-?\d+)", header)
    n_exp, cs_exp = int(m.group(1)), int(m.group(2))
    rows = []
    for tok in body:
        d, v = tok.split(",")
        rows.append(("20" + d[:2] + "-" + d[2:4] + "-" + d[4:6], float(v)))
    cs = round(sum(round(v * 100) for _, v in rows))
    ok = len(rows) == n_exp and abs(cs - cs_exp) <= len(rows)  # allow tiny rounding drift
    dates = [d for d, _ in rows]
    ordered = dates == sorted(dates) and len(set(dates)) == len(dates)
    return rows, n_exp, cs_exp, cs, ok and ordered


if __name__ == "__main__":
    for p in sys.argv[1:]:
        rows, n, cse, cs, ok = load(p)
        print(f"{'OK ' if ok else 'BAD'} {p}: rows {len(rows)}/{n} checksum {cs}/{cse}")
