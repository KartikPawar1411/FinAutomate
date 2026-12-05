"""Build the web slide deck and the one-pager / dashboard canvas from the values saved in FinAutomate.xlsm.

    pip install openpyxl
    python design/build_design.py        (from the repository root, after assembling the workbook)

Reads the saved results only (no VBA runs). All companies, filings, prices and FX rates are synthetic.
"""
import json
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "design"))

import corp_kit as K  # noqa: E402

wb = openpyxl.load_workbook(ROOT / "FinAutomate.xlsm", data_only=True, read_only=True)


def rows(sheet):
    """First-column label -> the rest of the row (first occurrence wins)."""
    out = {}
    for r in wb[sheet].iter_rows(values_only=True):
        if r and r[0] not in (None, ""):
            out.setdefault(r[0], list(r[1:]))
    return out


VS, DCF, QC, PG = rows("Valuation_Summary"), rows("DCF"), rows("Quality_Control"), rows("Peer_Group")
TC = list(wb["Trading_Comps"].iter_rows(values_only=True))
SETUP = rows("Valuation_Setup")
VX = json.loads((ROOT / "docs" / "valuation_excel_tests.json").read_text(encoding="utf-8-sig"))
SCALE = json.loads((ROOT / "docs" / "scale_excel.json").read_text(encoding="utf-8-sig"))

usd = lambda x: f"${x:,.2f}"  # noqa: E731
mx = lambda x: f"{x:.2f}x"  # noqa: E731
pc = lambda x, d=1: f"{x * 100:.{d}f}%"  # noqa: E731
m = lambda x: f"{x:,.1f}"  # noqa: E731
FOOT = "Synthetic demo data · values as saved by FinAutomate.xlsm · valuation date 31 Mar 2024 · not investment advice"

METHODS = ["EV / revenue", "EV / EBITDA", "EV / EBIT", "P/E"]
val = {k: VS[k][:3] for k in METHODS}
dcf_ps, wacc, tg = VS["DCF / share"][0], VS["DCF / share"][2], VS["Terminal growth"][0]
assert abs(dcf_ps - DCF["Per diluted share"][0]) < 1e-9 and abs(wacc - DCF["WACC"][0]) < 1e-12, "summary and DCF sheets disagree"
lo = min(v[0] for v in val.values())
hi = max(v[2] for v in val.values())
stats = {r[0]: r[1:8] for r in TC[1:5]}  # method -> peers, min, p25, median, p75, max, mean
peers = [k for k, v in PG.items() if k not in ("Issuer", "ACME") and v and v[0] == "Yes"]
grid_hdr = next(r for r in wb["DCF"].iter_rows(values_only=True) if r[0] is None and isinstance(r[1], float))
grid = [r for r in wb["DCF"].iter_rows(values_only=True) if isinstance(r[0], float) and isinstance(r[1], float) and r[0] < 0.2]
cells = [c for r in grid for c in r[1:6]]
qc = {k: QC[k][0] for k in ("Imported files", "Imported rows", "Accepted", "Quarantined", "Rejected", "Duplicate", "Superseded", "Deferred")}
assert qc["Imported rows"] == qc["Accepted"] + qc["Quarantined"] + qc["Rejected"] + qc["Duplicate"] + qc["Superseded"] + qc["Deferred"], "dispositions do not add up"
tie = [(k, v) for k, v in QC.items() if "|" in str(k)]
vx_pass = sum(t["passed"] is True for t in VX)
s50 = next(s for s in SCALE if s["rows"] == 50000)

val_rows = [[k, usd(a), usd(b), usd(c)] for k, (a, b, c) in val.items()] + [["DCF (growth terminal value)", "–", usd(dcf_ps), "–"]]
price_bars = [(k, val[k][1], usd(val[k][1]), "navy" if k == "EV / EBITDA" else "blue") for k in METHODS] + [("DCF", dcf_ps, usd(dcf_ps), "amber")]
peer_rows = [[p, mx(PG[p][5]), mx(PG[p][6]), mx(PG[p][7]), mx(PG[p][8])] for p in peers] + [
    ["Peer median"] + [mx(stats[k][3]) for k in METHODS]]
yrs = ["LTM", "F1", "F2", "F3", "F4", "F5"]
fc = lambda k: [m(x) if x is not None else "–" for x in DCF[k][:6]]  # noqa: E731
dcf_rows = [["Revenue"] + fc("Revenue"), ["EBITDA"] + fc("EBITDA"), ["Capital expenditures"] + fc("Capital expenditures"),
            ["Unlevered free cash flow"] + fc("Unlevered free cash flow"), ["PV of UFCF"] + fc("PV of UFCF")]
sens_rows = [[pc(r[0], 2)] + [usd(c) for c in r[1:6]] for r in grid]
qc_rows = [[k, str(qc[k])] for k in ("Imported rows", "Accepted", "Quarantined", "Rejected", "Duplicate")]
tie_rows = [[k.replace("periods.csv | ", "").replace("review_cases.csv | ", "Review cases · "), str(v[0]), m(v[2]), m(v[3])] for k, v in tie]
assert all(abs(v[4]) < 1e-9 for _, v in tie), "revenue tie-out difference"

slides = [
    {"type": "cover", "id": "cover", "eyebrow": "Excel / VBA platform · synthetic demo data",
     "title": ["FinAutomate", "Filings to valuation"],
     "lede": f"Import, validate and reconcile filings, then value ACME: comps median {usd(val['EV / EBITDA'][1])}, DCF {usd(dcf_ps)} a share",
     "tag": "Every company, filing, price and FX rate is invented for demonstration"},
    {"type": "kpi", "id": "summary", "eyebrow": "The platform in brief", "title": "One workbook from raw extracts to a checked valuation",
     "cards": [("Dated ledger", f"{qc['Accepted']} of {qc['Imported rows']}", f"rows accepted; {qc['Quarantined']} quarantined"),
               ("Annual filings", "20 of 21", "accepted; 1 rejected with a reason"),
               ("Ratios reconciled", "340 of 340", "against an independent Python calculation"),
               ("Excel assertions", f"{vx_pass} / {len(VX)}", "DCF, comps, sensitivities, file safety")],
     "points": ["Each row keeps its source file and row, record ID, batch ID and the SHA-256 of its source file.",
                "16 VBA modules, checked in CI against the code inside the workbook line by line.",
                f"Excel refresh at {s50['rows']:,} imported records: {s50['refresh_workbook_seconds']:.3f} s in one measured run."]},
    {"type": "table", "id": "valuation", "eyebrow": "ACME valuation, $ per diluted share", "title": f"Peer methods put ACME at {usd(lo)}–{usd(hi)}",
     "header": ["Method", "Low / P25", "Median", "High / P75"], "widths": [40, 20, 20, 20], "hl": 1, "rows": val_rows,
     "points": ["Each peer quartile multiple is applied to ACME's LTM metric and bridged from EV to equity per diluted share.",
                "Minority and preferred claims sit in the bridge; peer statistics exclude the target."]},
    {"type": "bars", "id": "methods", "eyebrow": "Median implied price by method", "title": f"The DCF, at {usd(dcf_ps)}, lands well below the comps",
     "rows": price_bars, "note": "The workbook shows the gap rather than blending it away: operating assumptions, terminal value and peer set are on the sheet for review."},
    {"type": "table", "id": "peers", "eyebrow": "Trading comparables, LTM to 31 Dec 2023", "title": f"Three synthetic peers, median {mx(stats['EV / EBITDA'][3])} EV/EBITDA",
     "header": ["Peer", "EV / revenue", "EV / EBITDA", "EV / EBIT", "P / E"], "widths": [28, 18, 18, 18, 18], "hl": len(peers), "rows": peer_rows,
     "points": ["Peers are selected on Peer_Group with a documented reason; a reviewer must record a review before an approval.",
                "LTM is rebuilt from four quarters, or FY + YTD − prior YTD, with signed source IDs on LTM_Reconciliation."]},
    {"type": "table", "id": "dcf", "eyebrow": "Five-year DCF, USD m", "title": f"{usd(dcf_ps)} a share at a {pc(wacc, 2)} WACC and {pc(tg)} growth",
     "header": [""] + yrs, "widths": [28, 12, 12, 12, 12, 12, 12], "hl": 3, "rows": dcf_rows,
     "points": [f"Revenue growth {pc(SETUP['Forecast revenue growth'][0])}, EBITDA margin {pc(SETUP['EBITDA margin'][0])}, end-year discounting; CAPM cost of equity {pc(DCF['CAPM cost of equity'][0], 2)}.",
                f"Enterprise value ${DCF['Enterprise value'][0]:,.2f}m; equity value ${DCF['Equity value'][0]:,.2f}m."]},
    {"type": "table", "id": "sensitivity", "eyebrow": "DCF sensitivity, $ per share", "title": f"WACC ±2pp and growth 1.5–3.5% span {usd(min(cells))}–{usd(max(cells))}",
     "header": ["WACC \\ g"] + [pc(g) for g in grid_hdr[1:6]], "widths": [20, 16, 16, 16, 16, 16], "hl": 2, "rows": sens_rows,
     "points": ["The centre cell matches the independent DCF calculation in the Excel-side tests."]},
    {"type": "split", "id": "quality", "eyebrow": "Data controls, dated ledger", "title": "Bad data is stopped before it reaches a model",
     "header": ["Disposition", "Rows"], "widths": [70, 30], "hl": 2, "rows": qc_rows,
     "side_cards": [("Conflict", "Quarantined"), ("Revenue reported as TBD", "Quarantined"),
                    ("Source vs normalised revenue", "0.0 difference"), ("Decision log", "Append-only")]},
    {"type": "points", "id": "method", "dark": True, "eyebrow": "How it is checked", "title": "Built to be checked, in CI and in Excel",
     "points": ["CI: VBA source lint, 340 annual ratio outputs, 30 ledger checks, a reproducible fixture and staged-table rebuilds.",
                f"Excel-side: the real VBA through import, duplicates, conflicts, PDF export and error paths; {vx_pass} of {len(VX)} valuation assertions.",
                "Information cutoff: financials must be published by the valuation date; the latest eligible revision wins.",
                "Demo data is synthetic; outputs are not audited analysis or investment recommendations."]},
]
K.deck(ROOT / "design" / "slides", "FinAutomate - Filings to valuation in Excel", slides, FOOT,
       [("Platform", "cover"), ("Valuation", "valuation"), ("DCF", "dcf"), ("Controls", "quality")])

kp = [("EV/EBITDA median", usd(val["EV / EBITDA"][1]), f"peer {mx(stats['EV / EBITDA'][3])}"), ("Comps range", f"${lo:.0f}–{hi:.0f}", "P25 to P75, four methods"),
      ("DCF", usd(dcf_ps), f"WACC {pc(wacc, 2)}"), ("Ledger", f"{qc['Accepted']} / {qc['Imported rows']}", f"{qc['Quarantined']} quarantined"),
      ("Ratios reconciled", "340 / 340", "independent check")]
onepager = {"page_title": "FinAutomate valuation one-pager", "h": 1220, "board": "Valuation one-pager", "eyebrow": "Excel / VBA platform · synthetic ACME case",
            "title": f"ACME: comps {usd(lo)}–{usd(hi)}, DCF {usd(dcf_ps)}",
            "subline": "Valuation date 31 Mar 2024 · LTM to 31 Dec 2023 · USD millions except per share · synthetic data",
            "rec_title": "Synthetic demo", "rec_lines": [("Data:", "every company, filing, price and FX rate is invented"), ("Use:", "demonstration, not advice")],
            "kpis": kp,
            "left": [{"title": "Implied price, $ per share", "table": (["Method", "P25", "Median", "P75"], val_rows[:4])},
                     {"title": "DCF, USD m", "table": (["", "LTM", "F1", "F5"], [[r[0], r[1], r[2], r[6]] for r in dcf_rows])}],
            "right": [{"title": "Median implied price by method", "bars": [(lab, x, d) for lab, x, d, _ in price_bars]},
                      {"title": "Peer multiples", "table": (["Peer", "EV / EBITDA", "P / E"], [[r[0], r[2], r[4]] for r in peer_rows])}],
            "risks_title": "Data controls",
            "risks": [("Imported rows", str(qc["Imported rows"]), "two files"), ("Accepted", str(qc["Accepted"]), "into the model"),
                      ("Quarantined", str(qc["Quarantined"]), "conflict and invalid"), ("Revenue tie-out", "0.0", "difference, every file")],
            "boxes": [("Checks", f"CI: VBA lint, 340 ratios, 30 ledger checks · Excel: {vx_pass} of {len(VX)} valuation assertions"),
                      ("Basis", "Peer quartiles bridged EV to equity per diluted share; five-year DCF with growth terminal value")],
            "foot": FOOT}
dash = {"page_title": "FinAutomate dashboard concept", "h": 1400, "board": "Platform dashboard concept", "brand": "FinAutomate · ACME", "tag": "Synthetic",
        "toggles": ["Valuation", "Annual review", "Ledger"], "toggle_label": "Workspace",
        "nav": ["Home", "Import", "Quality control", "Record lineage", "LTM", "Peer group", "Trading comps", "DCF", "Summary"],
        "side_note": ("Excel assertions", f"{vx_pass} of {len(VX)} pass", "DCF, comps, sensitivities and file safety"),
        "title": "Valuation summary", "subline": "ACME · valuation date 31 March 2024 · LTM to 31 December 2023 · synthetic data",
        "alert": ("3 records quarantined.", "A same-day restatement conflict and a revenue value of TBD wait for review."),
        "kpis": [("EV/EBITDA median", usd(val["EV / EBITDA"][1]), "$ per share"), ("Comps P25–P75", f"{lo:.0f}–{hi:.0f}", "$ per share"),
                 ("DCF", usd(dcf_ps), "$ per share"), ("WACC", pc(wacc, 2), f"g {pc(tg)}"),
                 ("Accepted rows", f"{qc['Accepted']}", f"of {qc['Imported rows']}"), ("Ratios", "340", "reconciled")],
        "chart": {"title": "Revenue, LTM and forecast", "sub": "USD m · LTM to Dec 2023, then five forecast years at 6.0% growth",
                  "labels": yrs, "ticks": yrs,
                  "series": [("LTM", [DCF["Revenue"][0]] + [0] * 5, K.NAVY), ("Forecast", [0] + DCF["Revenue"][1:6], K.BLUE)]},
        "rows": [[{"title": "Implied price, $ per share", "table": (["Method", "P25", "Median", "P75"], val_rows[:4])},
                  {"title": "Median implied price by method", "bars": [(lab, x, d) for lab, x, d, _ in price_bars]}],
                 [{"title": "Dispositions, dated ledger", "table": (["Disposition", "Rows"], qc_rows)},
                  {"title": "Revenue tie-out, source vs normalised", "table": (["Slice", "Rows", "Source", "Normalised"], tie_rows)}]],
        "foot": FOOT}
K.canvas(ROOT / "design" / "canvas", "FinAutomate - Valuation One-Pager and Dashboard Design", onepager, dash)
print("built")
