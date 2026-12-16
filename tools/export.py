# /// script
# requires-python = ">=3.12"
# dependencies = ["openpyxl==3.1.5"]
# ///
"""Write the figures the site shows from the valuation workbook.

    uv run tools/export.py path/to/rightmove_valuation.xlsx

Rows are found by their labels, so the workbook's layout may change. A label
that is no longer there stops the export.
"""

import json
import sys
from pathlib import Path

from openpyxl import load_workbook

OUT = Path(__file__).resolve().parent.parent / "src" / "data" / "valuation.json"
FIRST_YEAR, LAST_YEAR = 2015, 2056
YEAR_COLS = range(3, 3 + LAST_YEAR - FIRST_YEAR + 1)


def row(ws, label, start=1, col=1):
    for r in range(start, ws.max_row + 1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and v.strip().startswith(label.strip()):
            return r
    sys.exit(f"{ws.title}: no row starting with {label!r} after row {start}")


def years(ws, label, start=1, digits=6):
    r = row(ws, label, start)
    return [None if ws.cell(r, c).value is None else round(ws.cell(r, c).value, digits) for c in YEAR_COLS]


def value(ws, label, col, start=1, digits=6):
    return round(ws.cell(row(ws, label, start), col).value, digits)


def scenario(ws, start):
    revenue = row(ws, "Total revenue", start)
    underlying = row(ws, "Underlying operating profit = revenue", start)
    operating = row(ws, "Operating profit = underlying operating profit", start)
    return {
        "revenue": years(ws, "Total revenue", start, 3),
        "revenueGrowth": years(ws, "  growth", revenue),
        "underlyingMargin": years(ws, "  as % of revenue", underlying),
        "operatingMargin": years(ws, "  as % of revenue", operating),
    }


def main(path):
    wb = load_workbook(path, data_only=True, read_only=False)
    res, val, bb = wb["Results"], wb["Valuation"], wb["Bear_and_Bull"]
    ass, mc, peers = wb["Assumptions"], wb["Monte_Carlo"], wb["Peer_History"]
    marks = [c.value for line in wb["Checks"].iter_rows() for c in line]

    header = row(val, "Revenue")
    labels = [val.cell(header, c).value for c in YEAR_COLS]
    if labels[0] != f"{FIRST_YEAR}A" or labels[-1] != f"{LAST_YEAR}E":
        sys.exit(f"Valuation: years run {labels[0]} to {labels[-1]}")

    f = lambda label: value(res, label, 6)
    field_top = row(res, "Method")
    field = []
    for r in range(field_top + 1, res.max_row + 1):
        name = res.cell(r, 1).value
        if not name:
            break
        field.append({
            "method": name.strip(),
            "low": round(res.cell(r, 6).value, 1),
            "high": round(res.cell(r, 7).value, 1),
            "basis": res.cell(r, 10).value,
        })

    sims = row(mc, "Simulation")
    col = next(c for c in range(1, mc.max_column + 1) if mc.cell(sims, c).value == "Value per share (pence)")
    runs = sorted(round(mc.cell(r, col).value, 1) for r in range(sims + 2, sims + 1002))

    portals_top = row(peers, "Year", row(peers, "1. UK property portals"))
    portals_2025 = row(peers, "2025", portals_top)

    data = {
        "valuationDate": "2026-12-04",
        "years": labels,
        "price": f("Share price"),
        "scenarios": {
            "bear": {"value": f("Discounted cash flow (DCF) value: Bear"), "weight": value(ass, "Weight of the Bear", 3)},
            "base": {"value": f("Discounted cash flow (DCF) value: Base"), "weight": value(ass, "Weight of the Base", 3)},
            "bull": {"value": f("Discounted cash flow (DCF) value: Bull"), "weight": value(ass, "Weight of the Bull", 3)},
        },
        "weighted": f("Probability-weighted discounted cash flow"),
        "newman": f("  less: expected cost of the Newman claim"),
        "standalone": f("Standalone value"),
        "bidProbability": f("  probability of a takeover offer"),
        "bidPrice": f("  assumed price of a takeover offer"),
        "expected": f("Expected value considering a chance"),
        "peerMean": f("Mean of six peer-multiple values"),
        "checks": {"pass": marks.count("OK"), "fail": marks.count("CHECK")},
        "field": field,
        "wacc": f("Weighted average cost of capital (WACC)"),
        "costOfEquity": f("  cost of equity"),
        "beta": f("  beta (Vasicek-adjusted)"),
        "riskFree": f("  risk-free rate"),
        "terminalGrowth": f("Terminal growth rate (g)"),
        "terminalShare": f("Terminal value as % of enterprise value"),
        "netCash": f("Net cash / (net debt) at 31 December 2026E"),
        "dilutedShares": value(mc, "Diluted shares at 31 December 2026E", 7, digits=1),
        "reverseGrowth": f("  growth at which the discounted cash flow (DCF) value would equal"),
        "baseGrowth": f("Growth of revenue a year, 2025A-2056E"),
        "ordinaryMargin": value(val, "Operating margin of an ordinary company", 3),
        "fade": value(val, "Fade of the excess operating margin a year", 3),
        "portals2025": {
            "rightmove": peers.cell(portals_2025, 2).value,
            "zoopla": peers.cell(portals_2025, 5).value,
            "onTheMarket": peers.cell(portals_2025, 8).value,
        },
        "base": scenario(val, 1),
        "bear": scenario(bb, row(bb, "Bear scenario")),
        "bull": scenario(bb, row(bb, "Bull scenario")),
        "monteCarlo": runs,
    }
    OUT.write_text(json.dumps(data, indent=1, ensure_ascii=False) + "\n")
    print(f"wrote {OUT.relative_to(Path.cwd()) if OUT.is_relative_to(Path.cwd()) else OUT}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    main(sys.argv[1])
