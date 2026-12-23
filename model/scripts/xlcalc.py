"""Small calculator for the workbook's formulas, to check a rebuilt file before Excel recalculates it.
   xlcalc.py test <xlsx with Excel's results>   compares every result with the one Excel stored
   from xlcalc import Book; b = Book(path); b.v('Assumptions', 'C8')"""
import sys, re, math, datetime as dt, statistics as st
import openpyxl
from openpyxl.formula import Tokenizer
from openpyxl.utils import column_index_from_string as ci
sys.setrecursionlimit(100000)

class Err(Exception):
    def __init__(s, c): s.c = c
class Arr(list): pass     # list of rows

def num(x):
    if x is None: return 0.0
    if isinstance(x, bool): return 1.0 if x else 0.0
    if isinstance(x, (int, float)): return x
    if isinstance(x, Err): raise x
    if isinstance(x, str):
        try: return float(x)
        except ValueError: raise Err('#VALUE!')
    raise Err('#VALUE!')
def txt(x):
    if x is None: return ''
    if isinstance(x, bool): return 'TRUE' if x else 'FALSE'
    if isinstance(x, (int, float)): return str(int(x)) if x == int(x) else repr(round(x, 15))
    return x
def serial(d):
    if isinstance(d, dt.datetime): return (d - dt.datetime(1899, 12, 30)).total_seconds() / 86400
    return (d - dt.date(1899, 12, 30)).days
def unserial(n): return dt.date(1899, 12, 30) + dt.timedelta(days=int(n))
def isnum(x): return isinstance(x, (int, float)) and not isinstance(x, bool)

def cmpk(x): return (0, x) if isnum(x) else (1, x.lower()) if isinstance(x, str) else (2, x)
def op2(o, a, b):
    for x in (a, b):
        if isinstance(x, Err): raise x
    if o == '&': return txt(a) + txt(b)
    if o in ('=', '<>', '<', '>', '<=', '>='):
        if a is None: a = '' if isinstance(b, str) else 0
        if b is None: b = '' if isinstance(a, str) else 0
        p, q = cmpk(a), cmpk(b)
        return {'=': p == q, '<>': p != q, '<': p < q, '>': p > q, '<=': p <= q, '>=': p >= q}[o]
    a, b = num(a), num(b)
    if o == '+': return a + b
    if o == '-': return a - b
    if o == '*': return a * b
    if o == '/':
        if b == 0: raise Err('#DIV/0!')
        return a / b
    if o == '^':
        if a == 0 and b == 0: raise Err('#NUM!')        # as Excel: 0 ^ 0 is an error
        try: r = a ** b
        except (ZeroDivisionError, OverflowError): raise Err('#NUM!')
        if isinstance(r, complex): raise Err('#NUM!')
        return r
def safe(f, *a):
    try: return f(*a)
    except Err as e: return e
def lift(f, *args):
    """f applied element by element where an argument is an array."""
    if not any(isinstance(a, Arr) for a in args): return f(*args)
    R = max(len(a) for a in args if isinstance(a, Arr)); C = max(len(a[0]) for a in args if isinstance(a, Arr))
    def g(a, i, j):
        if not isinstance(a, Arr): return a
        return a[i if len(a) > 1 else 0][j if len(a[0]) > 1 else 0]
    return Arr([[safe(f, *(g(a, i, j) for a in args)) for j in range(C)] for i in range(R)])
def flat(args):
    """Numbers of the arguments, as the statistical functions take them: in arrays only numbers count."""
    o = []
    for a in args:
        if isinstance(a, Arr):
            for row in a:
                for x in row:
                    if isinstance(x, Err): raise x
                    if isnum(x): o.append(x)
        else: o.append(num(a))
    return o
def items(a): return [x for row in a for x in row] if isinstance(a, Arr) else [a]
def pairs(ys, xs):
    o = []
    for y, x in zip(items(ys), items(xs)):
        for t in (x, y):
            if isinstance(t, Err): raise t
        if isnum(y) and isnum(x): o.append((y, x))
    return o
def reg(ys, xs):
    p = pairs(ys, xs); n = len(p)
    if n < 2: raise Err('#DIV/0!')
    my, mx = sum(a for a, _ in p) / n, sum(b for _, b in p) / n
    sxx = sum((b - mx) ** 2 for _, b in p); sxy = sum((b - mx) * (a - my) for a, b in p); syy = sum((a - my) ** 2 for a, _ in p)
    if sxx == 0: raise Err('#DIV/0!')
    return n, my, mx, sxx, sxy, syy
def quart(v, q):
    if not v: raise Err('#NUM!')
    v = sorted(v); k = (len(v) - 1) * q; f = math.floor(k)
    return v[f] if f + 1 >= len(v) else v[f] + (v[f + 1] - v[f]) * (k - f)
def crit(c):
    if isinstance(c, str):
        m = re.match(r'(<=|>=|<>|<|>|=)(.*)', c)
        o, t = (m.group(1), m.group(2)) if m else ('=', c)
        try: t = float(t)
        except ValueError: pass
    else: o, t = '=', c
    def f(x):
        if isinstance(x, Err): return False
        if isnum(t) and not isnum(x): return o == '<>'
        if isinstance(t, str) and not isinstance(x, str): return o == '<>' if t else x is None
        return op2(o, x, t)
    return f
def fmt(x, f):
    x = num(x)
    if re.search(r'[dmy]', f) and not re.search('[0#]', f):
        d = unserial(x); out = f
        for a, b in (('yyyy', f'{d:%Y}'), ('mmmm', '\1'), ('mmm', '\2'), ('mm', f'{d:%m}'), ('dd', f'{d:%d}'), ('d', str(d.day)), ('\1', f'{d:%B}'), ('\2', f'{d:%b}')): out = out.replace(a, b)
        return out
    m = re.match(r'^([^0#]*)([#,0]*\.?0*)(%?)([^0#]*)$', f.split(';')[0])
    if not m: raise Err('FORMAT ' + f)
    body = m.group(2); places = len(body.split('.')[1]) if '.' in body else 0
    if m.group(3): x *= 100
    from decimal import Decimal, ROUND_HALF_UP
    q = Decimal(repr(round(x, 12))).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
    s = f'{abs(q):,.{places}f}' if ',' in body else f'{abs(q):.{places}f}'
    return ('-' if q < 0 else '') + m.group(1).replace('"', '') + s + m.group(3) + m.group(4).replace('"', '')

def F_INDEX(a, r=1, c=None):
    r = int(num(r))
    if c is None and len(a) == 1: return a[0][r - 1]
    c = int(num(c)) if c is not None else 1
    if c == 0: return Arr([a[r - 1]])
    if r == 0: return Arr([[row[c - 1]] for row in a])
    return a[r - 1][c - 1]
def F_MATCH(v, a, t=1):
    L_ = items(a)
    if num(t) == 0:
        for i, x in enumerate(L_):
            if not isinstance(x, Err) and x is not None and op2('=', x, v): return i + 1
        raise Err('#N/A')
    k = None
    for i, x in enumerate(L_):
        if x is not None and op2('<=', x, v): k = i + 1
    if k is None: raise Err('#N/A')
    return k
def many(vals, crits):
    ok = None
    for rng, c in crits:
        f = crit(c); m = [f(x) for x in items(rng)]
        ok = m if ok is None else [a and b for a, b in zip(ok, m)]
    return ok if vals is None else [x for x, k in zip(items(vals), ok) if k and isnum(x)]
def mean(v):
    if not v: raise Err('#DIV/0!')
    return sum(v) / len(v)
def var(v):
    if len(v) < 2: raise Err('#DIV/0!')
    m = mean(v); return sum((x - m) ** 2 for x in v) / (len(v) - 1)
def sumproduct(*a):
    t = 0.0
    for tup in zip(*(items(x) for x in a)):
        p = 1.0
        for x in tup:
            if isinstance(x, Err): raise x
            p *= x if isnum(x) else 0.0
        t += p
    return t
def norminv(p): return st.NormalDist().inv_cdf(p)
def gammainc(a, x):
    """The regularized lower incomplete gamma function P(a, x): a series below a + 1, a continued fraction above (Numerical Recipes, ch. 6.2)."""
    if x <= 0: return 0.0
    lg = a * math.log(x) - x - math.lgamma(a)
    if x < a + 1:
        term = total = 1 / a; n = a
        while abs(term) > abs(total) * 1e-16:
            n += 1; term *= x / n; total += term
        return total * math.exp(lg)
    b = x + 1 - a; c = 1 / 1e-300; d = 1 / b; h = d; i = 1
    while True:
        an = -i * (i - a); b += 2
        d = an * d + b; d = 1e-300 if abs(d) < 1e-300 else d
        c = b + an / c; c = 1e-300 if abs(c) < 1e-300 else c
        d = 1 / d; delta = d * c; h *= delta; i += 1
        if abs(delta - 1) < 1e-16: break
    return 1 - math.exp(lg) * h
def chisqinv(p, k):
    """The value below which a chi-square variable with k degrees of freedom falls with probability p, by bisection."""
    if not 0 < p < 1 or k < 1: raise Err('#NUM!')
    lo, hi = 0.0, max(1.0, k * 10 + 100)
    for _ in range(200):
        mid = (lo + hi) / 2
        if gammainc(k / 2, mid / 2) < p: lo = mid
        else: hi = mid
    return (lo + hi) / 2
def covar(a, b):
    n, my, mx, sxx, sxy, syy = reg(a, b); return sxy / n
def steyx(a, b):
    n, my, mx, sxx, sxy, syy = reg(a, b); return math.sqrt((syy - sxy ** 2 / sxx) / (n - 2))
def med(v):
    if not v: raise Err('#NUM!')
    return st.median(v)
def ln(x):
    if x <= 0: raise Err('#NUM!')
    return math.log(x)
E1 = lambda f: lambda a: lift(lambda x: f(num(x)), a)
def andf(*a):
    v = [x for q in a for x in items(q) if x is not None]
    for x in v:
        if isinstance(x, Err): raise x
    return all(num(x) != 0 for x in v)
def orf(*a):
    v = [x for q in a for x in items(q) if x is not None]
    for x in v:
        if isinstance(x, Err): raise x
    return any(num(x) != 0 for x in v)
FN = dict(
    EXP=E1(math.exp), LN=E1(ln), SQRT=E1(lambda x: math.sqrt(x) if x >= 0 else (_ for _ in ()).throw(Err('#NUM!'))), ABS=E1(abs),
    ISNUMBER=lambda a: lift(isnum, a), N=lambda a: (lambda x: x if isnum(x) else (1 if x is True else 0))(items(a)[0]),
    MAX=lambda *a: max(flat(a), default=0), MIN=lambda *a: min(flat(a), default=0), SUM=lambda *a: math.fsum(flat(a)), AND=andf, OR=orf,
    NOT=lambda a: num(a) == 0, SUMPRODUCT=sumproduct, MEDIAN=lambda *a: med(flat(a)), DATE=lambda y, m, d: serial(dt.date(int(y), int(m), int(d))),
    INDEX=F_INDEX, MATCH=F_MATCH, SLOPE=lambda y, x: (lambda t: t[4] / t[3])(reg(y, x)), INTERCEPT=lambda y, x: (lambda t: t[1] - t[4] / t[3] * t[2])(reg(y, x)),
    AVERAGE=lambda *a: mean(flat(a)), QUARTILE=lambda a, q: quart(flat([a]), num(q) / 4), PERCENTILE=lambda a, q: quart(flat([a]), num(q)),
    COUNT=lambda *a: len([1 for q in a for x in items(q) if isnum(x)]), AVERAGEIFS=lambda v, *c: mean(many(v, list(zip(c[::2], c[1::2])))),
    SUMIFS=lambda v, *c: sum(many(v, list(zip(c[::2], c[1::2])))), COUNTIFS=lambda *c: sum(many(None, list(zip(c[::2], c[1::2])))), COUNTIF=lambda a, c: sum(many(None, [(a, c)])),
    STDEV=lambda *a: math.sqrt(var(flat(a))), VAR=lambda *a: var(flat(a)), VARP=lambda *a: (lambda v: var(v) * (len(v) - 1) / len(v))(flat(a)),
    COVAR=covar, TEXT=lambda x, f: fmt(x, f), RSQ=lambda y, x: (lambda t: t[4] ** 2 / (t[3] * t[5]))(reg(y, x)), STEYX=steyx,
    CORREL=lambda y, x: (lambda t: t[4] / math.sqrt(t[3] * t[5]))(reg(y, x)), YEAR=lambda n: unserial(num(n)).year, MONTH=lambda n: unserial(num(n)).month,
    PRODUCT=lambda *a: math.prod(flat(a)), NORMSINV=lambda p: norminv(num(p)), CHIINV=lambda p, k: chisqinv(1 - num(p), num(k)), COUNTA=lambda *a: len([1 for q in a for x in items(q) if x is not None and x != '']), ROUND=lambda x, n: float(fmt(x, '0' + ('.' + '0' * int(n) if n else ''))))

class Parser:
    """Turns one formula into a function of nothing."""
    def __init__(s, book, sheet, text):
        s.b, s.sh = book, sheet
        s.t = [t for t in Tokenizer(text).items if t.type != 'WHITE-SPACE']; s.i = 0
    def pk(s): return s.t[s.i] if s.i < len(s.t) else None
    LV = [('=', '<>', '<', '>', '<=', '>='), ('&',), ('+', '-'), ('*', '/'), ('^',)]
    def ex(s, lv=0):
        if lv == 5: return s.un()
        a = s.ex(lv + 1)
        while s.pk() and s.pk().type == 'OPERATOR-INFIX' and s.pk().value in s.LV[lv]:
            o = s.pk().value; s.i += 1; b = s.ex(lv + 1)
            a = (lambda a, b, o: lambda: lift(lambda x, y: op2(o, x, y), a(), b()))(a, b, o)
        return a
    def un(s):
        t = s.pk()
        if t.type == 'OPERATOR-PREFIX':
            s.i += 1; a = s.un()
            return (lambda: lift(lambda x: -num(x), a())) if t.value == '-' else a
        a = s.at()
        while s.pk() and s.pk().type == 'OPERATOR-POSTFIX':
            s.i += 1; a = (lambda a: lambda: lift(lambda x: num(x) / 100, a()))(a)
        return a
    def at(s):
        t = s.pk(); s.i += 1
        if t.type == 'PAREN': 
            a = s.ex(); s.i += 1; return a
        if t.type == 'FUNC':
            name = t.value[:-1].upper().replace('_XLFN.', ''); args = []
            while not (s.pk().type == 'FUNC' and s.pk().subtype == 'CLOSE'):
                if s.pk().type == 'SEP':
                    s.i += 1
                    if s.pk().type == 'SEP' or s.pk().subtype == 'CLOSE': args.append(lambda: None)
                    continue
                args.append(s.ex())
            s.i += 1
            if name == 'IF':
                c, a, b = args[0], args[1], args[2] if len(args) > 2 else (lambda: False)
                def f():
                    v = c()
                    if isinstance(v, Arr): return lift(lambda q, x, y: x if num(q) else y, v, a(), b())
                    return a() if num(v) else b()
                return f
            if name == 'IFERROR':
                def f():
                    try:
                        v = args[0]()
                        if isinstance(v, Err): raise v
                        return v
                    except Err: return args[1]()
                return f
            fn = FN[name]
            return lambda: fn(*(g() for g in args))
        if t.subtype == 'NUMBER': v = float(t.value); return lambda: v
        if t.subtype == 'TEXT': v = t.value[1:-1].replace('""', '"'); return lambda: v
        if t.subtype == 'LOGICAL': v = t.value == 'TRUE'; return lambda: v
        if t.subtype == 'RANGE':
            sh, ref = t.value.rsplit('!', 1) if '!' in t.value else (s.sh, t.value)
            sh = sh.strip("'"); p = re.findall(r'\$?([A-Z]+)\$?(\d+)', ref)
            (c1, r1), (c2, r2) = p[0], p[-1]; c1, c2, r1, r2 = ci(c1), ci(c2), int(r1), int(r2)
            if ':' not in ref:
                def f():
                    v = s.b.get(sh, r1, c1)
                    if isinstance(v, Err): raise v
                    return v
                return f
            return lambda: Arr([[s.b.get(sh, r, c) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)])
        raise ValueError((t.type, t.subtype, t.value))

class Book:
    def __init__(s, path):
        s.wb = openpyxl.load_workbook(path); s.cells = {}; s.memo = {}; s.busy = set()
        for ws in s.wb:
            for row in ws.iter_rows():
                for c in row:
                    v = c.value
                    if v is None: continue
                    if hasattr(v, 'text'): v = v.text if v.text.startswith('=') else '=' + v.text
                    if isinstance(v, (dt.date, dt.datetime)): v = serial(v)
                    s.cells[ws.title, c.row, c.column] = v
    def get(s, sh, r, c):
        k = (sh, r, c)
        if k in s.memo: return s.memo[k]
        v = s.cells.get(k)
        if isinstance(v, str) and v.startswith('='):
            if k in s.busy: raise RuntimeError(f'circular at {k}')
            s.busy.add(k)
            try: v = Parser(s, sh, v).ex()()
            except Err as e: v = e
            s.busy.discard(k)
            if isinstance(v, Arr): v = v[0][0]
            if v is None: v = 0
        s.memo[k] = v
        return v
    def v(s, sh, ref):
        m = re.match(r'\$?([A-Z]+)\$?(\d+)', ref); return s.get(sh, int(m[2]), ci(m[1]))
    def all(s):
        for k in s.cells: s.get(*k)
        return s

if __name__ == '__main__' and sys.argv[1] == 'test':
    b = Book(sys.argv[2]).all(); w = openpyxl.load_workbook(sys.argv[2], data_only=True); bad = n = 0
    for (sh, r, c), f in b.cells.items():
        if not (isinstance(f, str) and f.startswith('=')): continue
        x, y = b.memo[sh, r, c], w[sh].cell(r, c).value; n += 1
        if isinstance(y, (dt.date, dt.datetime)): y = serial(y)
        if isinstance(x, Err): x = x.c
        if y is None and x == '': continue
        ok = abs(x - y) <= 1e-9 * max(1, abs(x), abs(y)) if isnum(x) and isnum(y) else x == y
        if not ok:
            bad += 1
            if bad < 40: print(sh, w[sh].cell(r, c).coordinate, f[:110], '| here', x, '| Excel', y)
    print('formulas', n, 'different', bad)
