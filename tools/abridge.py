# /// script
# requires-python = ">=3.12"
# dependencies = ["openpyxl==3.1.5"]
# ///
"""Writes the copy of the valuation workbook that the site offers for download.

uv run tools/abridge.py <rightmove_valuation.xlsx> <out.xlsx>

Data whose licence does not allow it to be passed on is left out: the price
and index series on Price_Data and the past prices behind the shareholder
returns (Yahoo Finance, FTSE Russell), and the analysts' forecasts (Yahoo
Finance, Modular Finance). Every formula that reads them directly is
replaced by its result and filled grey, so that the betas, returns and
multiples calculated from them stay; every other formula stays, and the model
built on those figures still recalculates. The stored results are copied in
from the full workbook by the valuation project's carry_results.py, and its
xlcalc.py then recalculates every formula of the copy and must find each
result unchanged.
"""

import re
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl
from openpyxl.formula import Tokenizer
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries

src, out = (str(Path(p).expanduser().resolve()) for p in sys.argv[1:3])
wb = openpyxl.load_workbook(src)
values = openpyxl.load_workbook(src, data_only=True)

GREY = PatternFill("solid", fgColor="E7E6E6")
NONE = PatternFill(fill_type=None)
NOTE = "In this copy, the figures calculated directly from that data are stored as values and filled grey; the formulas that use them are kept."

removed: dict[str, set[tuple[int, int]]] = {}


def remove(sheet: str, cells):
    removed.setdefault(sheet, set()).update(cells)


def header_cols(ws, row, test):
    return [c for c in range(1, ws.max_column + 1) if isinstance(ws.cell(row, c).value, str) and test(ws.cell(row, c).value)]


# Price_Data: the share price and index series and the returns calculated from
# them; the gilt yields and Bank Rate (Bank of England) stay. Also the betas
# that Yahoo Finance publishes, shown for comparison.
pd = wb["Price_Data"]
head = next(r for r in range(1, 60) if pd.cell(r, 1).value == "Week ending")
series = header_cols(pd, head, lambda h: re.search(r"price|index|return", h, re.I) and not re.search(r"gilt|Bank Rate", h))
remove("Price_Data", {(r, c) for r in range(head + 1, pd.max_row + 1) for c in series if pd.cell(r, c).value is not None})
yahoo_beta = header_cols(pd, 9, lambda h: h.startswith("Beta published by Yahoo"))
remove("Price_Data", {(r, c) for r in range(10, 24) for c in yahoo_beta})

# Comps: the analysts' forecasts of every company, their calendar-year
# versions and the number of analysts. The multiples and growth rates
# calculated from them stay as values.
cp = wb["Comps"]
chead = next(r for r in range(1, 40) if cp.cell(r, 1).value == "Company")
fc = header_cols(cp, chead, lambda h: re.match(r"(Revenue|Earnings per share \(EPS\)) forecast|Forecast (revenue|earnings per share \(EPS\)), calendar|Number of analysts", h))
rows = [r for r in range(chead + 1, chead + 20) if cp.cell(r, 2).value]
remove("Comps", {(r, c) for r in rows for c in fc})
for r in range(1, cp.max_row + 1):
    if re.match(r"Rightmove (revenue|underlying earnings per share \(EPS\)) 2027, forecast of the analysts", str(cp.cell(r, 1).value)):
        remove("Comps", {(r, 4)})

# Market_History: Rightmove's and Auto Trader's consensus earnings, and the
# past prices behind the shareholder returns (and the index levels).
mh = wb["Market_History"]
for r in range(1, mh.max_row + 1):
    a = mh.cell(r, 1).value
    if isinstance(a, str) and (a.startswith("Rightmove earnings per share (EPS) 2026, consensus") or a.startswith("Auto Trader earnings per share (EPS), calendar")):
        remove("Market_History", {(r, 7)})
tsr = next(r for r in range(1, mh.max_row + 1) if mh.cell(r, 1).value == "Company" and str(mh.cell(r, 2).value).startswith("Price on"))
r = tsr + 1
while mh.cell(r, 1).value and not str(mh.cell(r, 1).value).startswith("Dates"):
    remove("Market_History", {(r, c) for c in (3, 4, 5) if mh.cell(r, c).value is not None})
    if "index" in str(mh.cell(r, 1).value):
        remove("Market_History", {(r, 2)})
    r += 1

# Checks: the lowest, highest and mean forecast of the analysts.
ck = wb["Checks"]
for r in range(1, ck.max_row + 1):
    if str(ck.cell(r, 1).value).find("forecast of the analysts") > 0:
        remove("Checks", {(r, 3), (r, 4), (r, 7)})
        ck.cell(r, 6).value = re.sub(r"^consensus mean [\d.]+; ", "", ck.cell(r, 6).value)

# Every formula that reads a removed figure becomes its result. Formulas that
# read those results stay formulas.
REF = re.compile(r"^(?:(?:'((?:[^']|'')+)'|([A-Za-z_][\w.]*))!)?(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)$")


def refs(sheet: str, formula: str):
    for t in Tokenizer(formula).items:
        if t.type != "OPERAND" or t.subtype != "RANGE":
            continue
        m = REF.match(t.value)
        if not m:
            raise SystemExit(f"{sheet}: reference not understood: {t.value} in {formula}")
        name = (m.group(1) or "").replace("''", "'") or m.group(2) or sheet
        c0, r0, c1, r1 = range_boundaries(m.group(3).replace("$", ""))
        yield name, (r0 or 1, c0 or 1, r1 or 1_048_576, c1 or 16_384)


def hits(sheet, box):
    cells = removed.get(sheet)
    if not cells:
        return False
    r0, c0, r1, c1 = box
    if (r1 - r0 + 1) * (c1 - c0 + 1) < len(cells):
        return any((r, c) in cells for r in range(r0, r1 + 1) for c in range(c0, c1 + 1))
    return any(r0 <= r <= r1 and c0 <= c <= c1 for r, c in cells)


kept = 0
frozen: set[tuple[str, int, int]] = set()
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if not (isinstance(c.value, str) and c.value.startswith("=")) or (c.row, c.column) in removed.get(ws.title, ()):
                continue
            # A formula whose result is empty text (a beta of a company with too
            # short a history) stays: its test fails before it reads the data.
            if values[ws.title].cell(c.row, c.column).value is not None and any(hits(s, box) for s, box in refs(ws.title, c.value)):
                frozen.add((ws.title, c.row, c.column))
            else:
                kept += 1

for sheet, r, c in frozen:
    cell = wb[sheet].cell(r, c)
    cell.value = values[sheet].cell(r, c).value
    cell.fill = GREY
for sheet, cells in removed.items():
    for r, c in cells:
        cell = wb[sheet].cell(r, c)
        cell.value = None
        cell.fill = NONE

# Texts that quote a forecast, and notes that say what the copy leaves out.
ay = header_cols(cp, chead, lambda h: h.startswith("Note"))
for c in ay or [51]:
    for r in rows:
        v = cp.cell(r, c).value
        if isinstance(v, str):
            cp.cell(r, c).value = re.sub(r" \(underlying earnings per share \(EPS\) [\d.]+p / [\d.]+p, (\d+ brokers)\)", r" (\1)", v)
pd["A2"].value += " This copy leaves out the price and index series, whose licences (Yahoo Finance, FTSE Russell) do not allow them to be passed on. " + NOTE
cp["A2"].value += " This copy leaves out the analysts' forecasts, whose licences (Yahoo Finance, Modular Finance) do not allow them to be passed on. " + NOTE
mh["A2"].value += " This copy leaves out the consensus forecasts and the past prices behind the shareholder returns, whose licences do not allow them to be passed on. " + NOTE
ck["A2"].value += " This copy leaves out the analysts' forecasts (Modular Finance); the results of their checks are stored as values."

bg = wb["Background"]
assert bg["A5"].value is None and bg["A3"].value.startswith("Valuation date")
bg["A5"].value = "Abridged copy, published with the website valuation.chemerysov.dev: share price and index series and analysts' forecasts are left out, as their licences require. Figures calculated from them are stored as values and filled grey; every other formula is kept."
bg["A5"].font = Font(name=bg["A3"].font.name, size=bg["A3"].font.size, italic=True)
bg["A5"].alignment = Alignment(wrap_text=True, vertical="center")
width = 0
last = 1
while width + (bg.column_dimensions[get_column_letter(last)].width or 8.43) <= 80 and last <= 14:
    width += bg.column_dimensions[get_column_letter(last)].width or 8.43
    last += 1
bg.merge_cells(start_row=5, start_column=1, end_row=5, end_column=last - 1)
bg.row_dimensions[5].height = 45

scripts = Path(src).resolve().parent / "scripts"
with tempfile.TemporaryDirectory() as tmp:
    raw = Path(tmp) / "raw.xlsx"
    wb.save(raw)
    subprocess.run([sys.executable, scripts / "carry_results.py", src, raw, out, "--subset"], check=True)
test = subprocess.run([sys.executable, scripts / "xlcalc.py", "test", out], capture_output=True, text=True, check=True, cwd=scripts).stdout
if not test.rstrip().endswith("different 0"):
    sys.exit(f"the copy does not recalculate to the full workbook's results:\n{test}")
print(f"left out {sum(len(c) for c in removed.values())} cells; {len(frozen)} formulas stored as values; {kept} formulas kept")
