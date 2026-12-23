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
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

OUT = Path(__file__).resolve().parent.parent / "src" / "data" / "valuation.json"
FIRST, LAST = 2015, 2056  # year axis of Valuation and Bear_and_Bull, from column C
A_FIRST = 2006  # year axis of Assumptions, from column D


def num(x, digits=6):
    if isinstance(x, bool) or x is None:
        return None
    if isinstance(x, str):
        try:
            x = float(x)
        except ValueError:
            return None
    if isinstance(x, (int, float)):
        return round(x, digits)
    return None


class Sheet:
    def __init__(self, ws):
        self.ws = ws
        self.rows = [[c.value for c in row] for row in ws.iter_rows()]

    def cell(self, r, c):
        row = self.rows[r - 1] if r - 1 < len(self.rows) else []
        return row[c - 1] if c - 1 < len(row) else None

    def find(self, label, start=1, exact=False, col=1):
        want = label.strip()
        for r in range(start, len(self.rows) + 1):
            v = self.cell(r, col)
            if isinstance(v, str):
                text = v.strip()
                if (text == want) if exact else text.startswith(want):
                    return r
        sys.exit(f"{self.ws.title}: no row {'equal to' if exact else 'starting with'} {label!r} after row {start}")

    def value(self, label, col, start=1, exact=False, digits=6):
        v = num(self.cell(self.find(label, start, exact), col), digits)
        if v is None:
            sys.exit(f"{self.ws.title}: {label!r} has no number in column {col}")
        return v

    def text(self, label, col, start=1):
        return self.cell(self.find(label, start), col)

    def columns(self, row, *starts):
        """Columns of a header row, found by the start of each heading."""
        heads = {c: str(v).strip() for c, v in enumerate(self.rows[row - 1], 1) if v}
        out = []
        for start in starts:
            c = next((c for c, h in heads.items() if h.startswith(start)), None)
            if c is None:
                sys.exit(f"{self.ws.title}: row {row} has no heading starting with {start!r}")
            out.append(c)
        return out


def main(path):
    wb = load_workbook(path, data_only=True)
    S = {name: Sheet(wb[name]) for name in wb.sheetnames}
    res, val, bb, ass = S["Results"], S["Valuation"], S["Bear_and_Bull"], S["Assumptions"]
    mc, peers, comps, mh = S["Monte_Carlo"], S["Peer_History"], S["Comps"], S["Market_History"]
    tk, lit, chk = S["Takeover"], S["Litigation"], S["Checks"]

    header = val.find("Revenue")
    labels = [val.cell(header, c) for c in range(3, 3 + LAST - FIRST + 1)]
    if labels[0] != f"{FIRST}A" or labels[-1] != f"{LAST}E":
        sys.exit(f"Valuation: years run {labels[0]} to {labels[-1]}")

    def line(sheet, label, start=1, exact=False):
        r = sheet.find(label, start, exact)
        return [num(sheet.cell(r, c)) for c in range(3, 3 + LAST - FIRST + 1)]

    def scenario(sheet, start):
        rev = sheet.find("Total revenue", start)
        und = sheet.find("Underlying operating profit = revenue", start)
        op = sheet.find("Operating profit = underlying operating profit", start)
        fcf = sheet.find("Free cash flow to the firm = the mean", start)
        return {
            "revenue": line(sheet, "Total revenue", start),
            "revenueGrowth": line(sheet, "  growth", rev),
            "underlyingMargin": line(sheet, "  as % of revenue", und),
            "operatingMargin": line(sheet, "  as % of revenue", op),
            "fcf": line(sheet, "Free cash flow to the firm = the mean", start),
            "fcfMargin": line(sheet, "  as % of revenue", fcf),
            "pv": line(sheet, "Present value of free cash flow to the firm", start),
            "ev": sheet.value("Enterprise value = the two present values", 3, start),
            "pvExplicit": sheet.value("Present value of the free cash flow of 2027E-2056E", 3, start),
            "pvTerminal": sheet.value("Present value (PV) of the terminal value", 3, start),
            "terminalShare": sheet.value("Terminal value as % of enterprise value", 3, start),
            "equity": sheet.value("Equity value = enterprise value + net cash", 3, start),
            "perShare": sheet.value("Discounted cash flow (DCF) value per share = equity value", 3, start),
            "wacc": sheet.value("Weighted average cost of capital (WACC)", 3, start),
            "terminalGrowth": sheet.value("Terminal growth rate (g) of free cash flow after 2056", 3, start),
            "reverseChange": sheet.value("Answer: change in revenue growth", 3, start),
        }

    # Forecast drivers on Assumptions: a label row, a note row, then one row per scenario.
    def driver(label):
        r = ass.find(label, exact=True)
        out = {"label": label, "note": ass.cell(r + 1, 1)}
        for k in range(r + 1, r + 6):
            sc = ass.cell(k, 2)
            if sc in ("Bear", "Base", "Bull"):
                out[sc.lower()] = [num(ass.cell(k, c)) for c in range(4, 4 + LAST - A_FIRST + 1)]
        if "base" not in out:
            sys.exit(f"Assumptions: driver {label!r} has no Base row")
        return out

    def ass_years(label, start=1):
        r = ass.find(label, start)
        return [num(ass.cell(r, c)) for c in range(4, 4 + LAST - A_FIRST + 1)]

    # Results: the values and the range of each method.
    f = lambda label: res.value(label, 6)
    field_top = res.find("Method")
    field = []
    for r in range(field_top + 1, len(res.rows) + 1):
        name = res.cell(r, 1)
        if not name:
            break
        field.append({"method": name.strip(), "low": num(res.cell(r, 6), 1), "high": num(res.cell(r, 7), 1), "basis": res.cell(r, 10)})

    sims = mc.find("Simulation")
    vcol = next(c for c in range(1, len(mc.rows[sims - 1]) + 1) if mc.cell(sims, c) == "Value per share (pence)")
    runs = sorted(num(mc.cell(r, vcol), 1) for r in range(sims + 2, sims + 1002))
    mc_inputs = []
    for label, base_label, note_col in [
        ("Average revenue per advertiser (ARPA) growth, starting rate of the decay: standard deviation", "Average revenue per advertiser (ARPA) growth, starting rate of the decay: Base", 8),
        ("Decay rate k: standard deviation", "Decay rate k of average revenue per advertiser (ARPA) growth: Base", 8),
        ("Terminal growth rate: standard deviation", "Terminal growth rate: Base", 8),
        ("Growth of Agency advertisers a year: standard deviation", "Growth of Agency advertisers a year: Base", 8),
        ("Other operating costs as % of revenue: standard deviation", "Other operating costs as % of revenue: Base", 8),
        ("Weighted average cost of capital (WACC): standard deviation", "Weighted average cost of capital (WACC): Base", 8),
        ("Fade a year: standard deviation", "Fade of the excess operating margin a year: Base", 8),
    ]:
        mc_inputs.append({"name": base_label.split(": Base")[0], "base": mc.value(base_label, 7), "sd": mc.value(label, 7), "basis": mc.text(label, note_col)})

    # Peer_History section 1: the three UK portals.
    p1 = peers.find("Year", peers.find("1. UK property portals"))
    portals = []
    for r in range(p1 + 1, p1 + 20):
        y = peers.cell(r, 1)
        if not (isinstance(y, (int, float)) or (isinstance(y, str) and y.isdigit())):
            break
        portals.append({
            "year": int(y), "rightmove": num(peers.cell(r, 2)), "rightmoveMargin": num(peers.cell(r, 4)),
            "zoopla": num(peers.cell(r, 5)), "zooplaMargin": num(peers.cell(r, 7)),
            "onTheMarket": num(peers.cell(r, 8)), "onTheMarketMargin": num(peers.cell(r, 10)),
            "rightmoveShare": num(peers.cell(r, 12)),
        })

    # Peer_History section 2: each company-year with the growth of the year before.
    p2 = peers.find("Company", peers.find("2. Long-run history"))
    panel = []
    r = p2 + 1
    while isinstance(peers.cell(r, 1), str) and peers.cell(r, 4) is not None:
        panel.append({"company": peers.cell(r, 1), "year": int(peers.cell(r, 4)), "revenue": num(peers.cell(r, 5)), "growth": num(peers.cell(r, 7)), "margin": num(peers.cell(r, 9))})
        r += 1
    persistence = peers.find("A. Persistence of revenue growth")
    medians_top = peers.find("Company", peers.find("B. Medians by company"))
    medians = []
    for r in range(medians_top + 1, medians_top + 20):
        if not peers.cell(r, 1) or peers.cell(r, 3) is None:
            break
        medians.append({"company": peers.cell(r, 1), "years": int(peers.cell(r, 3)), "growth": num(peers.cell(r, 6)), "cagr": num(peers.cell(r, 7)), "ebitMargin": num(peers.cell(r, 8)), "fcfMargin": num(peers.cell(r, 9))})

    # Peer_History section 4: leaders of national online classifieds.
    l4 = peers.find("Market", peers.find("4. Leaders of online property"), exact=True)
    c_then, c_now, c_over, c_disp, c_years, c_src = peers.columns(l4, "Leader around 2010", "Leader in 2025", "Times the leader", "Leader in 2025 disputed", "Years observed", "Sources")
    leaders = []
    for r in range(l4 + 1, l4 + 40):
        if not peers.cell(r, 1) or num(peers.cell(r, c_years)) is None:
            break
        leaders.append({"market": peers.cell(r, 1), "then": peers.cell(r, c_then), "now": peers.cell(r, c_now), "overtakes": int(num(peers.cell(r, c_over))), "disputed": int(num(peers.cell(r, c_disp))), "years": int(num(peers.cell(r, c_years))), "source": peers.cell(r, c_src)})

    # Peer_History section 5: where the leaders of 2010 came from.
    l5 = peers.find("Market", peers.find("5. Where the leaders of 2010 came from"), exact=True)
    c_lead, c_by, c_print, c_adv, c_title, c_src5 = peers.columns(l5, "Leader around 2010", "Started by", "From a publisher of print", "Set up by the advertisers", "Leading print medium", "Sources")
    origins = []
    for r in range(l5 + 1, l5 + 40):
        if not peers.cell(r, 1) or num(peers.cell(r, c_print)) is None:
            break
        origins.append({"market": peers.cell(r, 1), "leader": peers.cell(r, c_lead), "startedBy": peers.cell(r, c_by), "print": int(num(peers.cell(r, c_print))), "advertisers": int(num(peers.cell(r, c_adv))), "title": int(num(peers.cell(r, c_title))), "source": peers.cell(r, c_src5)})
    s12 = ass.find("12. A technology shift")

    # Peer_History section 3: revenue per advertiser of Rightmove and Auto Trader.
    p3 = peers.find("Calendar year", peers.find("3. Growth in revenue per advertiser"))
    arpa = []
    for r in range(p3 + 1, p3 + 20):
        y = peers.cell(r, 1)
        if not (isinstance(y, (int, float)) or (isinstance(y, str) and y.isdigit())):
            break
        arpa.append({"year": int(y), "rightmove": num(peers.cell(r, 2)), "rightmoveGrowth": num(peers.cell(r, 3)), "autoTraderYear": peers.cell(r, 4), "autoTrader": num(peers.cell(r, 5)), "autoTraderGrowth": num(peers.cell(r, 6))})

    # Comps: one row per company.
    ch = comps.find("Company", comps.find("1. Multiples"))
    colof = {str(comps.cell(ch, c)).strip(): c for c in range(1, len(comps.rows[ch - 1]) + 1) if comps.cell(ch, c)}

    def ccol(start):
        k = next((k for k in colof if k.startswith(start)), None)
        if k is None:
            sys.exit(f"Comps: no column starting with {start!r}")
        return colof[k]

    cc = {k: ccol(s) for k, s in {
        "group": "Group", "closest": "Closest peer", "mcap": "Market capitalisation (GBP m)",
        "pfcf": "Price / free cash flow (FCF) after", "evufcf": "Enterprise value (EV) / unlevered free cash flow (FCF) after",
        "pe": "Price / earnings (P/E) on forecast", "evrev": "Enterprise value (EV) / forecast revenue 2027",
        "growth": "Forecast revenue growth, next year", "fcfMargin": "Unlevered free cash flow (FCF) after share-based payments as % of revenue",
        "beta": "Beta: weekly returns", "inReg": "Used in the regressions",
    }.items()}
    company_rows = []
    r = ch + 1
    while r < ch + 40:
        name = comps.cell(r, 1)
        if name and comps.cell(r, cc["group"]):
            company_rows.append({"company": name, **{k: (comps.cell(r, c) if k == "group" else num(comps.cell(r, c))) for k, c in cc.items()}})
        elif name and str(name).startswith("Enterprise value (EV) ="):
            break
        r += 1
    regs = []
    for label in ("Regression 1:", "Regression 2:", "Regression 3:"):
        rr = comps.find(label)
        regs.append({"name": comps.cell(rr, 1), "r2": comps.value("  R-squared", 4, rr), "fitted": comps.value("  fitted multiple for Ri", 4, rr)})
    method_top = comps.find("Method", comps.find("4. Rightmove value per s"))
    comp_values = []
    for r in range(method_top + 1, method_top + 20):
        if not comps.cell(r, 1) or comps.cell(r, 5) is None:
            break
        comp_values.append({"method": comps.cell(r, 1), "multiple": num(comps.cell(r, 4)), "value": num(comps.cell(r, 5), 1), "use": comps.cell(r, 7)})

    # Market_History.
    pe_top = mh.find("Year", mh.find("1. Rightmove's price / earning"))
    pe_hist = []
    for r in range(pe_top + 1, pe_top + 30):
        y = mh.cell(r, 1)
        if not (isinstance(y, (int, float)) or (isinstance(y, str) and y.isdigit())):
            break
        pe_hist.append({"year": int(y), "price": num(mh.cell(r, 2)), "eps": num(mh.cell(r, 3)), "pe": num(mh.cell(r, 4)), "earningsYield": num(mh.cell(r, 5)), "gilt": num(mh.cell(r, 6))})
    at_top = mh.find("Year", mh.find("2. Rightmove's price / earning"))
    c_rpe, c_ape, c_ratio = mh.columns(at_top, "Rightmove price / earnings", "Auto Trader price / earnings", "Rightmove's price / earnings (P/E) divi")
    vs_at = []
    for r in range(at_top + 1, at_top + 20):
        y = mh.cell(r, 1)
        if not (isinstance(y, (int, float)) or (isinstance(y, str) and y.isdigit())):
            break
        vs_at.append({"year": int(y), "rightmovePe": num(mh.cell(r, c_rpe)), "autoTraderPe": num(mh.cell(r, c_ape)), "ratio": num(mh.cell(r, c_ratio))})
    tsr_top = mh.find("Company", mh.find("3. Total shareholder returns"))
    tsr = []
    for r in range(tsr_top + 1, tsr_top + 20):
        if not mh.cell(r, 1) or mh.cell(r, 2) is None:
            break
        tsr.append({"company": mh.cell(r, 1), "y1": num(mh.cell(r, 6)), "y3": num(mh.cell(r, 7)), "y5": num(mh.cell(r, 8))})
    homes_top = mh.find("Year", mh.find("7. Homes sold"))
    homes = []
    for r in range(homes_top + 1, homes_top + 30):
        y = mh.cell(r, 1)
        if not (isinstance(y, (int, float)) or (isinstance(y, str) and y.isdigit())):
            break
        homes.append({"year": int(y), "revenueGrowth": num(mh.cell(r, 3)), "homes": num(mh.cell(r, 4)), "homesGrowth": num(mh.cell(r, 5)), "mortgageRate": num(mh.cell(r, 6))})
    gilt_top = mh.find("Decade", mh.find("9. Gilt yields and Ban"))
    gilts = []
    for r in range(gilt_top + 1, gilt_top + 20):
        d = mh.cell(r, 1)
        if not (isinstance(d, str) and d.endswith("s")):
            break
        gilts.append({"decade": d, "longGilt": num(mh.cell(r, 2)), "bankRate": num(mh.cell(r, 3)), "years": int(mh.cell(r, 4))})

    # Takeover.
    deals_top = tk.find("Deal", tk.find("Takeovers"))
    deals = []
    for r in range(deals_top + 1, deals_top + 30):
        if not tk.cell(r, 1) or tk.cell(r, 2) is None:
            break
        deals.append({"deal": tk.cell(r, 1), "month": tk.cell(r, 2), "currency": tk.cell(r, 3), "buyer": tk.cell(r, 4), "ev": num(tk.cell(r, 5)), "revenue": num(tk.cell(r, 6)), "evRevenue": num(tk.cell(r, 14)), "evUfcf": num(tk.cell(r, 15)), "premium": num(tk.cell(r, 16)), "leader": tk.cell(r, 17)})

    # Litigation: the possible outcomes.
    out_top = lit.find("Outcome", lit.find("Possible outcomes"))
    outcomes = []
    for r in range(out_top + 1, out_top + 20):
        name = lit.cell(r, 1)
        if not name or str(name).startswith("Total"):
            break
        outcomes.append({"outcome": name, "probability": num(lit.cell(r, 2)), "cash": num(lit.cell(r, 3)), "lowerFees": num(lit.cell(r, 4)), "years": num(lit.cell(r, 5)), "cost": num(lit.cell(r, 6)), "weighted": num(lit.cell(r, 7))})

    # Checks: each test with its group and result.
    test_top = chk.find("Test")
    checks, group = [], None
    for r in range(test_top + 1, len(chk.rows) + 1):
        name, result = chk.cell(r, 1), chk.cell(r, 5)
        if not name:
            continue
        if result in ("OK", "CHECK"):
            checks.append({"group": group, "test": name, "result": result})
        elif all(chk.cell(r, c) is None for c in range(2, 6)):
            group = name

    # Advertisers at 31 December, and money returned to shareholders.
    def hist(label, start=1):
        return line(val, label, start)[: 2025 - FIRST + 1]

    returns_top = val.find("Money returned to shareholders")
    adv_top = val.find("Advertisers at 31 December")

    s = res.value  # the Results sheet, by label
    data = {
        "valuationDate": "2026-12-04",
        "exported": datetime.now().strftime("%Y-%m-%d"),
        "years": labels,
        "price": f("Share price"),
        "scenarios": {
            "bear": {"value": f("Discounted cash flow (DCF) value: Bear"), "below": mc.value("Share of the 1,000 values below the Bear", 7)},
            "base": {"value": f("Discounted cash flow (DCF) value: Base")},
            "bull": {"value": f("Discounted cash flow (DCF) value: Bull"), "above": mc.value("Share of the 1,000 values above the Bull", 7)},
        },
        "expectedDcf": f("Expected discounted cash flow (DCF) value"),
        "implied": {
            "dcf": val.value("Discounted cash flow (DCF) value per share that the share price implies", 3),
            "growth": val.value("Revenue growth a year 2026E-2036E (compound annual growth rate (CAGR)) at that change", 3),
            "baseGrowth": val.value("Revenue growth a year 2026E-2036E (compound annual growth rate (CAGR)) in this scenario", 3),
            "wacc": val.value("Answer: weighted average cost of capital (WACC) at which", 3),
            "costOfEquity": val.value("  cost of equity at that weighted average cost of capital", 3),
            "erp": val.value("  equity risk premium at that cost of equity", 3),
            "fade": val.value("Answer: fade of the excess margin a year", 3),
            "fadeLeft": val.value("  part of the excess margin still left in 2056E at that fade", 3),
        },
        "shift": {
            "chance": ass.value("Chance that artificial intelligence (AI) assistants become the place", 3, s12),
            "changesMoved": int(ass.value("Earlier changes in where a search for a home or a car starts that moved the lead", 3, s12)),
            "changes": int(ass.value("Earlier changes of that kind", 3, s12)),
            "lossAll": ass.value("Chance that the leader of the old medium lost the lead", 3, s12),
            "lossTitles": ass.value("  the markets whose leading print medium was a national title", 3, s12),
            "loss": dict(zip(("bear", "base", "bull"), (ass.value("Chance that Rightmove loses the lead if the shift comes", c, s12) for c in (3, 4, 5)))),
            "firstYear": int(ass.value("First year of the shift in the forecast", 3, s12)),
            "lastYear": int(ass.value("Last year of the shift", 3, s12)),
            "joint": ass.value("Chance that Rightmove loses the lead to the shift by its last year", 3, s12),
            "value": val.value("Discounted cash flow (DCF) value per share in the shift", 3),
            "meanWithout": val.value("Mean of the 1,000 simulated values without a technology shift", 3),
            "cost": val.value("  what the chance of a technology shift takes off", 3),
            "runs": int(mc.value("  runs with a technology shift", 7)),
            "meanChange": mc.value("  mean change in value per share in those runs", 7),
            "impliedChance": val.value("Answer: chance of a technology shift at which the expected value equals the share price", 3),
            "impliedJoint": val.value("  chance at that answer that Rightmove loses the lead to the shift", 3),
            "markets": int(peers.value("Markets observed", 5, l5)),
            "fromPrint": int(peers.value("Leaders of 2010 that came from a publisher of print classifieds", 5)),
            "byAdvertisers": int(peers.value("Leaders of 2010 that the advertisers had set up", 5)),
            "newEntrants": int(peers.value("Leaders of 2010 that were new entrants", 5)),
            "lost": int(peers.value("Markets in which the lead passed from print publishers to others", 5)),
            "titles": int(peers.value("Markets whose leading print medium was a national title", 5)),
            "titlesLost": int(peers.value("  of which lost the lead", 5, l5)),
            "yearlyRate": peers.value("For comparison with section 4: the chance in all markets as a yearly rate", 5),
            "origins": origins,
        },
        "oneAtATime": (lambda top: [
            {"driver": mc.cell(r, 1), "low": num(mc.cell(r, 3)), "high": num(mc.cell(r, 4)), "valueLow": num(mc.cell(r, 5), 1), "valueHigh": num(mc.cell(r, 6), 1)}
            for r in range(top + 2, top + 9)])(mc.find("Value per share with one driver at its 10th or 90th percentile")),
        "takeRate": {
            "agentsRevenue": ass.value("Revenue of UK estate and letting agents, 2026", 3),
            "offices": ass.value("Offices of UK estate and letting agents, March 2026", 3),
            "perOffice": ass.value("Revenue of an average office", 3),
            "fee": ass.value("Rightmove's fees for one branch, 2026E", 3),
            "share": ass.value("Rightmove's fees as % of the revenue of an average office, 2026E", 3),
            "share2036": [ass.cell(ass.find("The same in 2036E, if the revenue of an office"), c) for c in (3, 4, 5)],
            "share2056": [ass.cell(ass.find("The same in 2056E, if the revenue of an office"), c) for c in (3, 4, 5)],
        },
        "balance": {
            "netAssets": line(val, "Net assets = property, plant and equipment"),
            "netCash": line(val, "Net cash / (net debt): cash and deposits less borrowings"),
            "returned": line(val, "Cash returned to shareholders = free cash flow to equity"),
        },
        # The analysts' forecasts may not be passed on: only whether Base is below their mean.
        "belowConsensus": {k: bool(chk.value(label, 2) < chk.value(label, 7)) for k, label in {
            "revenue2027": "Revenue (GBP m) 2027E", "revenue2028": "Revenue (GBP m) 2028E",
            "profit2027": "Underlying operating profit (GBP m) 2027E", "profit2028": "Underlying operating profit (GBP m) 2028E"}.items()},
        "newman": f("  less: expected cost of the Newman claim"),
        "standalone": f("Standalone value"),
        "bidProbability": f("  probability of a takeover offer"),
        "bidPrice": f("  assumed price of a takeover offer"),
        "expected": f("Expected value considering a chance"),
        "peerMean": f("Mean of six peer-multiple values"),
        "checks": {"pass": sum(c["result"] == "OK" for c in checks), "fail": sum(c["result"] == "CHECK" for c in checks), "list": checks},
        "field": field,
        "wacc": ass.value("Weighted average cost of capital (WACC) = (1 - debt %)", 3),
        "costOfEquity": f("  cost of equity"),
        "beta": f("  beta (Vasicek-adjusted)"),
        "riskFree": f("  risk-free rate"),
        "terminalGrowth": f("Terminal growth rate (g)"),
        "terminalShare": f("Terminal value as % of enterprise value"),
        "netCash": f("Net cash / (net debt) at 31 December 2026E"),
        "marketCap": f("Market capitalisation on diluted shares"),
        "dilutedShares": mc.value("Diluted shares at 31 December 2026E", 7, digits=3),
        "reverseGrowth": f("  growth at which the discounted cash flow (DCF) value would equal"),
        "baseGrowth": f("Growth of revenue a year, 2025A-2056E"),
        "conversionHistory": f("Free cash flow to the firm as % of operating profit, 2015A-2025A"),
        "conversion2027": f("Free cash flow to the firm as % of operating profit, 2027E"),
        "multiples": {
            "evToFcf": f("Enterprise value by the discounted cash flow (DCF) as a multiple"),
            "equityToFcfe": f("Equity value by the discounted cash flow (DCF) as a multiple"),
            "valueToEps": f("Discounted cash flow (DCF) value per share as a multiple"),
        },
        "crossChecks": {
            "fcfe": f("Base value per share, free cash flow to equity method"),
            "apv": f("Base value per share, adjusted present value"),
            "ronic": f("Base value per share if new investment after 2056"),
            "mcAbove": f("Monte Carlo: share of the 1,000 values above"),
            "peVsPeers": f("Rightmove's price / earnings (P/E) on 2027E profit versus"),
            "pfcfVsPeers": f("Rightmove's price / free cash flow (FCF) (after share-based payments) versus"),
            "evVsPeers": f("Rightmove's enterprise value (EV) / unlevered free cash flow (FCF) (after share-based payments) versus"),
            "peVsAutoTrader": f("Rightmove's price / earnings (P/E) divided by Auto Trader's, on 2026E"),
            "peVsAutoTraderMedian": f("  the same at year-ends, median of 2016-2025"),
        },
        "ordinaryMargin": val.value("Operating margin of an ordinary company", 3),
        "fade": val.value("Fade of the excess operating margin a year", 3),
        "fadeRange": {"low": ass.value("  80% confidence interval: lower end", 3, ass.find("11. Fade of the excess")), "high": ass.value("  higher end", 3, ass.find("11. Fade of the excess")), "halfLife": ass.value("Years in which the excess margin halves", 3)},
        "portals2025": next({"rightmove": p["rightmove"], "zoopla": p["zoopla"], "onTheMarket": p["onTheMarket"]} for p in portals if p["year"] == 2025),
        "base": scenario(val, 1),
        "bear": scenario(bb, bb.find("Bear scenario")),
        "bull": scenario(bb, bb.find("Bull scenario")),
        "lines": {
            "agencyAdvertisers": line(val, "Agency advertisers (branches), average over the year"),
            "agencyArpa": line(val, "Agency average revenue per advertiser (ARPA) without Rental Services"),
            "agencyRevenue": line(val, "Agency revenue (estate agents and letting agents)"),
            "developments": line(val, "New Homes advertisers (developments), average over the year"),
            "newHomesArpa": line(val, "New Homes average revenue per advertiser (ARPA) per development"),
            "newHomesRevenue": line(val, "New Homes revenue (housebuilders)"),
            "rentalRevenue": line(val, "Rental Services revenue"),
            "commercialRevenue": line(val, "Commercial Property revenue"),
            "mortgagesRevenue": line(val, "Mortgages revenue"),
            "dataRevenue": line(val, "Revenue from property data"),
            "newGrowthRevenue": line(val, "New Growth initiatives revenue"),
            "otherRevenue": line(val, "Other revenue (the four lines above)"),
            "employees": line(val, "Average number of employees"),
            "payrollPerEmployee": line(val, "Payroll per employee (GBP 000 a year)"),
            "payroll": line(val, "Payroll: wages"),
            "otherCosts": line(val, "Other operating costs (marketing"),
            "underlyingProfit": line(val, "Underlying operating profit = revenue"),
            "sbp": line(val, "Share-based payments", val.find("From underlying operating profit to operating profit")),
            "dst": line(val, "Digital Services Tax (DST): 2%"),
            "operatingProfit": line(val, "Operating profit = underlying operating profit"),
            "profitAfterTax": line(val, "Profit after tax", val.find("Profit after tax and earnings per share")),
            "underlyingEps": line(val, "Underlying basic earnings per share"),
            "fcfOperatingProfit": line(val, "Operating profit", val.find("Free cash flow to the firm")),
            "fcfTax": line(val, "less: tax on operating profit"),
            "fcfDa": line(val, "add: depreciation and amortisation", val.find("Free cash flow to the firm")),
            "fcfCapex": line(val, "less: property, plant and equipment (PPE) capital expenditure (capex)", val.find("Free cash flow to the firm")),
            "fcfCapDev": line(val, "less: capitalised development"),
            "fcfWorkingCapital": line(val, "add / (less): change in working capital"),
            "fcfLeases": line(val, "less: lease payments"),
            "fcfConversion": line(val, "  cash conversion: as % of operating profit"),
            "fcfe": line(val, "Free cash flow to equity = free cash flow to the firm"),
            "discountFactor": line(val, "Discount factor = 1 / (1 + weighted average cost of capital"),
            "dividends": hist("Dividends paid", returns_top),
            "buybacks": hist("Share buybacks (shares cancelled)", returns_top),
            "returnedShare": hist("  dividends and buybacks as % of free cash flow to equity", returns_top),
            "agencyBranches": hist("Agency: branches of estate agents and letting agents", adv_top),
            "developmentsAtYearEnd": hist("New Homes: housebuilders' developments", adv_top),
        },
        "dcf": {
            "excessLeft2056": val.value("Part of 2056E free cash flow that comes from the excess margin", 3),
            "fcf2057": val.value("Free cash flow in 2057", 3),
            "terminalValue": val.value("Terminal value at 31 December 2056", 3),
            "terminalMultiple": val.value("Terminal value as a multiple of 2057 free cash flow", 3),
            "evAtPrice": val.value("Enterprise value at that value", 3),
            "reverseChange": val.value("Answer: change in revenue growth", 3),
            "nopat2056": val.value("Operating profit after tax (net operating profit after tax (NOPAT)) 2056E", 3),
            "ronic": val.value("Implied return on new invested capital", 3),
            "unleveredBeta": val.value("Unlevered beta", 3),
            "taxShields": val.value("Present value (PV) of interest tax shields", 3),
            "plannedBorrowing": val.value("Planned borrowing from 2027", 3),
        },
        "ratios": {
            "cashTax": val.value("Income taxes paid as % of income tax charged", 3),
            "workingCapital": val.value("Cash tied up in working capital as % of the increase in revenue", 3),
            "capexShare": val.value("Property, plant and equipment (PPE) capital expenditure (capex) and capitalised development as", 3),
            "shareCash": val.value("Net cash spent on shares for employees as % of share-based payments", 3),
            "conversion": val.value("Free cash flow to the firm as % of operating profit (cash conversion)", 3),
            "returned": val.value("Dividends and buybacks as % of free cash flow to equity before share-based payments", 3),
            "acquisitions": val.value("Acquisitions as % of free cash flow to the firm", 3),
        },
        "drivers": {
            k: driver(label) for k, label in {
                "advertiserGrowth": "Agency advertisers: growth of the average number over the year",
                "developmentGrowth": "New Homes developments: growth of the average number over the year",
                "agencyArpaGrowth": "Agency average revenue per advertiser (ARPA) without Rental Services: growth",
                "newHomesArpaGrowth": "New Homes average revenue per advertiser (ARPA): growth",
                "rentalGrowth": "Rental Services: growth of revenue",
                "commercialGrowth": "Commercial Property: growth of revenue",
                "mortgagesGrowth": "Mortgages: growth of revenue",
                "newGrowth": "New Growth initiatives: revenue",
                "employeeGrowth": "Number of employees: growth of the average over the year",
                "payGrowth": "Payroll per employee: growth",
                "otherCosts": "Other operating costs (marketing, cloud and technology, offices, professional fees) as % of revenue",
                "sbp": "Share-based payments as % of revenue",
            }.items()
        },
        "toDecember": {
            "cashJune": ass.value("Cash at 30 June 2026 (the company reports", 3),
            "fcfH2": ass.value("Second half (H2) 2026E free cash flow", 3),
            "dividendOctober": ass.value("Dividend paid in October 2026", 3),
            "buybacksJuly": ass.value("Share buybacks in July 2026", 3),
            "buybacksAugNov": ass.value("Share buybacks in August-November 2026", 3),
            "buybacksDecember": ass.value("Share buybacks still to be made in December 2026", 3),
            "buybacksLateJune": ass.value("Share buybacks of late June 2026, paid for in July", 3),
            "expensesRate": ass.value("Stamp duty and broker expenses as % of the cost of buybacks", 3),
            "votingRights": ass.value("Total voting rights at 30 November 2026", 3),
            "trustShares": ass.value("Shares held by the two employee benefit trusts", 3),
            "dilution": ass.value("Dilutive effect of employee share awards", 3),
            "yahooShares": ass.value("For comparison: number of shares that Yahoo shows", 3),
        },
        "assumptions": {
            "advertiserGrowthHistory": ass.value("Agency branches: growth a year, 2013-2025", 3),
            "advertiserGrowthSd": ass.value("  standard deviation of the yearly changes", 3, ass.find("Agency branches: growth a year, 2013-2025")),
            "developmentGrowthHistory": ass.value("New Homes developments: growth a year, 2013-2025", 3),
            "agentOfficesGrowth": ass.value("For comparison: all offices of UK agents", 3),
            "branchesShare2025": ass_years("  Rightmove's Agency branches as % of them")[2025 - A_FIRST],
            "arpaRise2026": [ass.value("Rise in average revenue per advertiser (ARPA) over 2026, guidance: lower end", 3), ass.value("Rise in average revenue per advertiser (ARPA) over 2026, guidance: higher end", 3)],
            "arpaRise2027": [ass.value("Rise in average revenue per advertiser (ARPA) over 2027, guidance: lower end", 3), ass.value("Rise in average revenue per advertiser (ARPA) over 2027, guidance: higher end", 3)],
            "decay": {
                "rightmove": [ass.cell(ass.find("Decay rate k of Rightmove"), c) for c in (3, 4, 5)],
                "autoTrader": [ass.cell(ass.find("Decay rate k of Auto Trader"), c) for c in (3, 4, 5)],
                "used": [ass.cell(ass.find("Decay rate k used"), c) for c in (3, 4, 5)],
                "halfLife": [ass.cell(ass.find("Years in which the growth above the terminal growth rate halves"), c) for c in (3, 4, 5)],
                "slope": ass.value("  slope", 3, ass.find("Regression of each year's average revenue per advertiser")),
                "pairs": ass.value("  number of pairs", 3, ass.find("Regression of each year's average revenue per advertiser")),
                "se": ass.value("Standard error of the regression (standard deviation of the residuals)", 3, ass.find("Regression of each year's average revenue per advertiser")),
            },
            "sgaDecay": ass.value("Decay rate k of the three Strategic Growth Areas", 3),
            "sgaSlope": ass.value("  slope of that regression", 3),
            "reaShare": ass.value("REA Group: revenue of its financial services as % of the total", 3),
            "reaYears": ass.value("REA Group: years it took to reach that percentage", 3),
            "newGrowthPart": [ass.cell(ass.find("Part of REA Group's percentage"), c) for c in (3, 4, 5)],
            "employeeElasticity": [ass.value("Growth of employees for each 1% of revenue growth, 2007-2025", 3), ass.value("The same, 2014-2025", 3), ass.value("The same, by a regression on the yearly changes", 3)],
            "payGrowthHistory": ass.value("Rightmove payroll per employee: growth a year, 2008-2025", 3),
            "terminal": {k: ass.cell(ass.find("Terminal growth rate (g) of free cash flow after 2056"), c) for k, c in (("bear", 3), ("base", 4), ("bull", 5))},
            "nominalGdp": ass.value("UK nominal gross domestic product (GDP): growth a year, 1997-2025", 3),
            "realGdp": ass.value("UK real gross domestic product (GDP): growth a year, 1997-2025", 3),
            "cpi": ass.value("UK consumer prices index (CPI) inflation a year, 1997-2025", 3),
            "earnings": ass.value("UK average weekly earnings: growth a year, 2000-2025", 3),
            "productivity": ass.value("Long-run UK productivity growth a year expected by the Office for Budget Responsibility", 3),
            "riskFree": ass.value("Risk-free rate used", 3),
            "gilt20": ass.value("Yield of 20-year gilts, 27 November 2026 (par yield)", 3),
            "erpMature": ass.value("Premium for a mature stock market", 3),
            "erpCountry": ass.value("Country premium for the UK", 3),
            "gilt10": ass.value("Yield of 10-year gilts, 27 November 2026 (par yield)", 3),
            "defaultSpread": ass.value("Default spread of UK government debt", 3),
            "costOfEquityMature": ass.value("Cost of equity with the unadjusted gilt yield and the premium of a mature market", 3),
            "costOfEquityDouble": ass.value("Cost of equity with the unadjusted gilt yield and the country premium together", 3),
            "erp": ass.value("Equity risk premium used", 3),
            "betaOwn": ass.value("Rightmove against the FTSE All-Share (the broad UK market index), weekly returns over 5 years", 3),
            "betaSe": ass.value("  standard error", 3, ass.find("Rightmove against the FTSE All-Share (the broad UK market index), weekly returns over 5 years")),
            "betaR2": ass.value("  R-squared", 3, ass.find("Rightmove against the FTSE All-Share (the broad UK market index), weekly returns over 5 years")),
            "betaWindows": [
                {"name": n, "beta": ass.value(lbl, 3)} for n, lbl in (
                    ("FTSE All-Share, weekly, 2 years", "Rightmove against the FTSE All-Share, weekly returns over 2 years"),
                    ("FTSE All-Share, weekly, 5 years", "Rightmove against the FTSE All-Share (the broad UK market index), weekly returns over 5 years"),
                    ("FTSE 250, weekly, 5 years", "Rightmove against the FTSE 250 (UK mid-caps), weekly returns over 5 years"),
                    ("FTSE All-Share, weekly, 10 years", "Rightmove against the FTSE All-Share, weekly returns over 10 years"),
                    ("FTSE All-Share, weekly, since listing", "Rightmove against the FTSE All-Share, weekly returns since it was listed"),
                    ("FTSE All-Share, monthly, 5 years", "Rightmove against the FTSE All-Share, monthly returns over 5 years"),
                    ("FTSE All-Share, monthly, since listing", "Rightmove against the FTSE All-Share, monthly returns since it was listed"),
                )
            ],
            "rollingBetas": [
                {"to": ass.cell(r, 1).replace("  5 years to ", ""), "beta": num(ass.cell(r, 3))}
                for r in range(ass.find("Rightmove against the FTSE All-Share, weekly returns over the 5 years to each year-end") + 1, ass.find("Median of these betas"))
                if isinstance(ass.cell(r, 3), (int, float))
            ],
            "peerBetas": [
                {"company": ass.cell(r, 1).strip(), "beta": num(ass.cell(r, 3))}
                for r in range(ass.find("Betas of the closest peers") + 1, ass.find("Median beta of the closest peers"))
                if isinstance(ass.cell(r, 3), (int, float))
            ],
            "peerBetaMean": ass.value("Mean beta of the closest peers", 3),
            "vasicekWeight": ass.value("Weight of Rightmove's own beta in the Vasicek adjustment", 3),
            "blumeBeta": ass.value("Rightmove's 5-year beta moved one third of the way to 1", 3),
            "sonia": ass.value("Sterling Overnight Index Average (SONIA), 27 November 2026", 3),
            "costOfDebt": ass.value("Cost of debt before tax", 3),
            "costOfDebtAfterTax": ass.value("Cost of debt after tax", 3),
            "debtShare": ass.value("Debt as % of debt + equity", 3),
            "zooplaRate": ass.value("Zoopla: the rate before tax", 3),
            "damodaranWacc": ass.value("Weighted average cost of capital (WACC) of European internet software", 3),
            "waccBlume": ass.value("Weighted average cost of capital (WACC) with the Blume-adjusted beta", 3),
            "wacc20": ass.value("Weighted average cost of capital (WACC) with the yield of 20-year gilts", 3),
            "costOfEquityPeers": ass.value("Cost of equity with the median beta of the closest peers", 3),
        },
        "portals": portals,
        "arpaHistory": arpa,
        "panel": panel,
        "persistence": {
            "pairs": peers.value("number of pairs of consecutive years", 5, persistence),
            "slope": peers.value("slope b", 5, persistence),
            "intercept": peers.value("intercept a", 5, persistence),
            "k": peers.value("decay rate k", 5, persistence),
        },
        "peerMedians": medians,
        "establishedLeaders": {
            "years": peers.value("number of years used", 5),
            "growth": peers.value("revenue growth, median", 5),
            "fcfMargin": peers.value("Free cash flow (FCF) as % of revenue", 5, peers.find("C. Medians of long-established")),
            "fcfToEbit": peers.value("Free cash flow (FCF) as % of earnings", 5, peers.find("C. Medians of long-established")),
        },
        "leaders": {
            "markets": leaders,
            "overtakes": peers.value("Overtakes documented", 5),
            "marketYears": peers.value("Market-years observed", 5),
            "rate": peers.value("Yearly rate at which a leader lost the", 5),
            "low": peers.value("  80% confidence interval: lower end", 5, peers.find("4. Leaders of online property")),
            "high": peers.value("  higher end", 5, peers.find("4. Leaders of online property")),
            "rateIfDisputed": peers.value("For comparison: the rate if each dispu", 5),
        },
        "comps": {"companies": company_rows, "regressions": regs, "values": comp_values,
                  "epsLtm": comps.value("Rightmove earnings per share (EPS) as reported, last twelve months", 4)},
        "market": {"pe": pe_hist, "vsAutoTrader": vs_at, "tsr": tsr, "homes": homes, "gilts": gilts,
                   "homesCorrelation": mh.value("Correlation of the growth of r", 7),
                   "homesCorrelationExCovid": mh.value("The same without 2020 and 2021", 7),
                   "giltSensitivity": mh.value("Rightmove: change in share pri", 7),
                   "duration": mh.value("Duration: fall in the value pe", 7),
                   "giltMean": mh.value("Yield of long gilts, mean of 1900-2025", 7),
                   "giltAbove": mh.value("Part of the years 1900-2025 in which long gilts", 7)},
        "takeover": {
            "deals": deals,
            "medianMultiple": tk.value("Enterprise value (EV) / unleve", 6),
            "medianPremium": tk.value("Premium: median of the deals t", 6),
            "baseRate": tk.value("UK-listed companies that recei", 6),
            "twoYearRate": tk.value("Probability of an offer within", 6),
            "activism": tk.value("Factor for the activist invest", 6),
            "buyers": tk.value("Factor for the small number of", 6),
            "probability": tk.value("Probability of a firm offer wi", 6),
            "undisturbed": tk.value("Undisturbed price: the share p", 6),
            "firstEstimate": tk.value("First estimate = undisturbed p", 6),
            "reaProposal": tk.value("Second estimate: what that pro", 6),
            "bidPrice": tk.value("Assumed bid price = the mean o", 6),
            "breakEven": tk.value("Probability of a bid at which ", 6),
            "lbo": {
                "entryMultiple": tk.value("Entry multiple of that cash fl", 6),
                "leverage": tk.value("Debt as a multiple of that cas", 6),
                "interest": tk.value("Interest rate on the debt (Ste", 6),
                "moneyMultiple": tk.value("  as a multiple of sponsor equ", 6),
                "irr": tk.value("Sponsor internal rate of retur", 6),
            },
        },
        "litigation": {
            "claimed": lit.value("Amount claimed, with interest", 6),
            "certification": lit.value("Probability that the claim is ", 6),
            "settlement": lit.value("Probability that the two sides", 6),
            "settlementShare": lit.value("Payment in a settlement, as % ", 6),
            "lose": lit.value("Probability that Rightmove los", 6),
            "damagesShare": lit.value("Damages that Rightmove pays if", 6),
            "outcomes": outcomes,
            "expected": lit.value("Expected cost of the claim aft", 6),
            "perShare": lit.value("Expected cost for each Rightmo", 6),
            "trialProbability": lit.value("Probability that the case goes", 6),
            "worst": lit.value("Cost of the worst outcome, aft", 6),
            "worstPerShare": lit.value("  for each share", 6, lit.find("Cost of the worst outcome")),
        },
        "sensitivity": (lambda top: {
            "g": [num(val.cell(top, c)) for c in range(3, 8)],
            "rows": [{"wacc": num(val.cell(r, 2)), "values": [num(val.cell(r, c)) for c in range(3, 8)]} for r in range(top + 1, top + 8)],
        })(val.find("Weighted average cost of capital (WACC) (down the side)")),
        "claim": {
            "largeShare": lit.value("Part of that amount that belongs to about 200 large", 6),
            "optOut": lit.value("  if it is: probability of opt-out", 6),
            "hybrid": lit.value("  if it is: probability of a hybrid", 6),
            "optIn": lit.value("  if it is: probability of opt-in", 6),
            "leftHybrid": lit.value("Amount left in the claim as % of the amount claimed: hybrid", 6),
            "leftOptIn": lit.value("Amount left in the claim as % of the amount claimed: opt-in", 6),
            "opposingCosts": lit.value("Legal costs of the other side", 6),
            "ownCostsYear": lit.value("Rightmove's own legal costs a year", 6),
            "trialYears": lit.value("Years from the valuation date to the end of the case: decision at trial", 6),
            "settleYears": lit.value("Years from the valuation date to the end of the case: settlement", 6),
            "feesInPeriod": lit.value("Fees that the group paid in the years of the claim", 6),
            "claimedShareOfFees": lit.value("Part of those fees that the claim says was too much", 6),
            "lowerFeesPv": lit.value("Present value (PV) of lowering the listing fees", 6),
            "lowerFeesShareOfEv": lit.value("  that present value (PV) as % of the enterprise value", 6),
            "shareOfClaim": lit.value("  as % of the amount claimed", 6),
            "shareOfMarketCap": lit.value("  as % of market capitalisation", 6),
            "trialAndLose": lit.value("Probability that the case goes to trial and Rightmove loses", 6),
            "worstMultiple": lit.value("  as a multiple of the expected cost", 6),
            "over100m": lit.value("Probability that the claim costs more than GBP100m", 6),
            "wholePerShare": lit.value("For comparison: the whole GBP1.6bn claimed", 6),
        },
        "bid": {
            "premiumDeals": tk.value("Premium: number of deals that ", 6),
            "multipleDeals": tk.value("Enterprise value (EV) / unlevered free cash flow (FCF): number of deals", 6),
            "multipleLeaders": tk.value("Enterprise value (EV) / unlevered free cash flow (FCF): median of the market leaders", 6),
            "valueAtMedian": tk.value("Value per share at the median ", 6),
            "valueFromLeaders": tk.value("Value per share from similar l", 6),
            "priceVsUndisturbed": tk.value("Share price on the valuation date versus the undisturbed", 6),
            "impliedIfUndisturbed": tk.value("The same probability if the share without a bid", 6),
            "fees": tk.value("Transaction fees", 6),
            "totalPrice": tk.value("Total purchase price", 6),
            "debt": tk.value("Debt", 6, tk.find("Financing"), exact=True),
            "equity": tk.value("Sponsor equity", 6),
            "exitEv": tk.value("Exit enterprise value", 6),
        },
        "runStats": {
            "mean": mc.value("Mean value", 7, mc.find("Results")),
            "median": mc.value("Median value", 7, mc.find("Results")),
            "p10": mc.value("10th percentile", 7, mc.find("Results")),
            "p90": mc.value("90th percentile", 7, mc.find("Results")),
            "above": mc.value("Share of the 1,000 values above the share price", 7, mc.find("Results")),
            "swanson": mc.value("For comparison, without a technology shift: 30% x 10th percentile", 7),
            "medianWithoutShift": mc.value("  median without a technology shift", 7),
        },
        "monteCarlo": runs,
        "monteCarloInputs": mc_inputs,
    }
    OUT.write_text(json.dumps(data, indent=1, ensure_ascii=False, default=str) + "\n")
    print(f"wrote {OUT}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    main(sys.argv[1])
