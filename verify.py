"""Step 3: prove the workbook computes what it should, in every scenario.

    ./venv/bin/python verify.py

1. Audit: on Forecast, DCF and Checks every number is a formula, except the labelled input cells.
2. Recalculate the workbook with the `formulas` engine (an Excel calculator in Python) for scenarios 1, 2 and 3.
3. Rebuild the same model in plain Python from data/costco.json and compare: forecast revenue and free cash flow
   for every year, enterprise value, value per share and all 25 sensitivity cells. Checks!C3 must pass in each.
Writes results/verify.json (the per-scenario outputs the write-up quotes).
"""
import json
import tempfile
from pathlib import Path

import formulas
from openpyxl import load_workbook

HERE = Path(__file__).parent
BOOK = HERE / "costco_model.xlsx"
ALLOWED_CONSTANTS = {("Forecast", "C4"), ("Forecast", "D4"), ("Forecast", "E4"), ("Forecast", "F4"), ("Forecast", "G4"), ("Forecast", "H4")} | \
    {("DCF", f"{c}23") for c in "CDEFG"} | {("DCF", f"B{r}") for r in range(24, 29)}


def audit():
    wb = load_workbook(BOOK)
    bad = []
    for name in ["Forecast", "DCF", "Checks"]:
        for row in wb[name].iter_rows():
            for c in row:
                if isinstance(c.value, (int, float)) and (name, c.coordinate) not in ALLOWED_CONSTANTS:
                    bad.append(f"{name}!{c.coordinate}")
    assert not bad, f"hard-coded numbers where formulas belong: {bad}"
    return sum(1 for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("="))


def calculate(scenario):
    wb = load_workbook(BOOK)
    wb["Inputs"]["C4"] = scenario
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "model.xlsx"
        wb.save(path)
        sol = formulas.ExcelModel().loads(str(path)).finish().calculate()
    cells = {}
    for k, v in sol.items():
        if "!" in k and ":" not in k:
            sheet, ref = k.split("]")[1].split("!")
            val = v.value[0][0] if hasattr(v, "value") else v
            cells[(sheet.strip("'").upper(), ref.upper())] = val
    return lambda sheet, ref: cells[(sheet.upper(), ref)]


def python_model(data, scenario, wacc=0.08, g=0.03):
    """The same model, independently: no spreadsheet involved."""
    it = {k: {int(y): v for y, v in d.items()} for k, d in data["items"].items()}
    rev, avg = it["revenue"], lambda f: sum(f(y) for y in (2023, 2024, 2025)) / 3
    gm, sga = avg(lambda y: 1 - it["cogs"][y] / rev[y]), avg(lambda y: it["sga"][y] / rev[y])
    tax = avg(lambda y: it["income_tax"][y] / it["pretax_income"][y])
    da, capex = avg(lambda y: it["d_and_a"][y] / rev[y]), avg(lambda y: it["capex"][y] / rev[y])
    nwc = lambda y: it["inventory"][y] + it["receivables"][y] - it["payables"][y]
    nwc_pct = avg(lambda y: nwc(y) / rev[y])
    g1 = (rev[2025] / rev[2022]) ** (1 / 3) - 1
    delta = {1: (0, 0, 0, 0), 2: (0.02, 0.01, 0.002, -0.001), 3: (-0.03, -0.015, -0.003, 0.002)}[scenario]
    g1, g5, gm, sga = g1 + delta[0], 0.04 + delta[1], gm + delta[2], sga + delta[3]
    revenue, fcf, prev_rev, prev_nwc = [], [], rev[2025], nwc(2025)
    for t in range(1, 6):
        r = prev_rev * (1 + g1 + (g5 - g1) * (t - 1) / 4)
        ebit = r * gm - r * sga
        w = r * nwc_pct
        fcf.append(ebit * (1 - tax) + r * da - r * capex - (w - prev_nwc))
        revenue.append(r)
        prev_rev, prev_nwc = r, w
    net_debt = it["debt_current"][2025] + it["debt_noncurrent"][2025] - it["cash"][2025] - it["short_term_investments"][2025]
    shares = it["diluted_shares"][2025]

    def per_share(w_, g_):
        ev = sum(f / (1 + w_) ** (t + 1) for t, f in enumerate(fcf)) + fcf[-1] * (1 + g_) / (w_ - g_) / (1 + w_) ** 5
        return ev, (ev - net_debt) / shares
    ev, ps = per_share(wacc, g)
    grid = [[per_share(w_, g_)[1] for g_ in (0.02, 0.025, 0.03, 0.035, 0.04)] for w_ in (0.07, 0.075, 0.08, 0.085, 0.09)]
    return {"revenue": revenue, "fcf": fcf, "ev": ev, "per_share": ps, "grid": grid}


def main():
    n_formulas = audit()
    data = json.loads((HERE / "data" / "costco.json").read_text())
    results = {"formulas_in_workbook": n_formulas, "scenarios": {}}
    close = lambda a, b: abs(a - b) <= 1e-9 * max(1.0, abs(b))
    for s, name in [(1, "Base"), (2, "Upside"), (3, "Downside")]:
        xl, py = calculate(s), python_model(data, s)
        assert xl("Checks", "C3") == "ALL CHECKS PASS", f"{name}: {xl('Checks', 'C3')}"
        for i, col in enumerate("DEFGH"):
            assert close(xl("Forecast", f"{col}6"), py["revenue"][i]), (name, "revenue", col)
            assert close(xl("Forecast", f"{col}16"), py["fcf"][i]), (name, "fcf", col)
        assert close(xl("DCF", "C11"), py["ev"]) and close(xl("DCF", "C17"), py["per_share"]), name
        for i in range(5):
            for j in range(5):
                assert close(xl("DCF", f"{'CDEFG'[j]}{24 + i}"), py["grid"][i][j]), (name, i, j)
        results["scenarios"][name] = {
            "fy2030_revenue": xl("Forecast", "H6"), "fy2030_fcf": xl("Forecast", "H16"),
            "enterprise_value": xl("DCF", "C11"), "equity_value": xl("DCF", "C15"), "per_share": xl("DCF", "C17"),
            "terminal_share": xl("DCF", "C18"), "fy2026_growth": xl("Forecast", "D5"), "fy2030_ebit_margin": xl("Forecast", "H17"),
            "grid_min": min(min(r) for r in py["grid"]), "grid_max": max(max(r) for r in py["grid"]),
        }
    (HERE / "results").mkdir(exist_ok=True)
    (HERE / "results" / "verify.json").write_text(json.dumps(results, indent=2) + "\n")
    for k, v in results["scenarios"].items():
        print(f"{k:9} FY2030 revenue {v['fy2030_revenue']:,.0f}  EV {v['enterprise_value']:,.0f}  per share ${v['per_share']:.2f}  "
              f"(terminal {v['terminal_share']:.0%}; grid ${v['grid_min']:.0f}-${v['grid_max']:.0f})")
    print(f"OK: {n_formulas} formulas; no hard-coded numbers outside inputs; workbook = Python model in all 3 scenarios "
          f"(revenue, FCF, EV, per share, 25 grid cells); Checks pass each time")


if __name__ == "__main__":
    main()
