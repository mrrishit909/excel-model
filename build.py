"""Step 2: write the Excel model: every number after the historical data is a live formula.

    ./venv/bin/python build.py      -> costco_model.xlsx

Sheets: Cover, Inputs (scenario switch + drivers), Historicals (SEC data + ratios), Forecast (FY2026-30),
DCF (valuation + sensitivity grid), Checks. Colours follow the usual modelling convention: blue = typed-in input
or source data, black = formula, green = link to another sheet.
"""
import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

HERE = Path(__file__).parent
OUT = HERE / "costco_model.xlsx"
BLUE, GREEN, BLACK = Font(color="0000FF"), Font(color="008000"), Font(color="000000")
BOLD, TITLE, HEAD = Font(bold=True), Font(bold=True, size=16), Font(bold=True, color="FFFFFF")
HEAD_FILL, INPUT_FILL = PatternFill("solid", fgColor="1F2937"), PatternFill("solid", fgColor="FFF7D6")
TOP = Border(top=Side(style="thin"))
NUM, PCT, USD = '#,##0;(#,##0)', '0.0%', '$#,##0.00'
HIST = ["C", "D", "E", "F", "G"]                       # FY2021..FY2025
FC = ["C", "D", "E", "F", "G"]                         # FY2026..FY2030 on the Forecast sheet


def header(ws, row, labels, first="B"):
    for i, text in enumerate(labels):
        c = ws.cell(row=row, column=ord(first) - 64 + i, value=text)
        c.font, c.fill, c.alignment = HEAD, HEAD_FILL, Alignment(horizontal="center" if i else "left")


def put(ws, ref, value, font=BLACK, fmt=None, fill=None):
    c = ws[ref]
    c.value, c.font = value, font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    return c


def cover(wb, data):
    ws = wb.active
    ws.title = "Cover"
    ws.column_dimensions["B"].width = 100
    lines = [
        ("Costco Wholesale: driver-based forecast and DCF", TITLE),
        ("A modelling exercise built from Costco's SEC filings. Not investment advice: there is no buy/sell view here.", None),
        ("", None),
        ("How to use", BOLD),
        ("1. Pick a scenario on Inputs!C4 (1 = Base, 2 = Upside, 3 = Downside). Every sheet recalculates.", None),
        ("2. Change any yellow cell on Inputs (WACC, terminal growth, long-run growth, scenario deltas).", None),
        ("3. Checks!C3 must say ALL CHECKS PASS.", None),
        ("", None),
        ("Colour key", BOLD),
        ("Blue = typed-in input or source data   ·   Black = formula   ·   Green = link to another sheet", None),
        ("", None),
        ("Sheets", BOLD),
        ("Inputs: scenario switch, valuation inputs and the drivers for each scenario", None),
        ("Historicals: FY2021-FY2025 from the SEC's XBRL data, with the ratios the drivers are built on", None),
        ("Forecast: FY2026-FY2030 income-statement items and unlevered free cash flow", None),
        ("DCF: discounted cash flow, enterprise and equity value, and a WACC x growth sensitivity grid", None),
        ("Checks: the model checks itself", None),
        ("", None),
        ("Source", BOLD),
        (f"SEC EDGAR XBRL company facts for {data['company']} (CIK {data['cik']}): {data['source']}", None),
        ("$ millions unless stated; fiscal years end around 31 August (FY2023 had 53 weeks).", None),
        ("Simplifications: end-of-year discounting, operating leases left out of net debt, interest income left out of EBIT.", None),
    ]
    for i, (text, font) in enumerate(lines, start=2):
        c = ws.cell(row=i, column=2, value=text)
        if font:
            c.font = font


def inputs(wb):
    ws = wb.create_sheet("Inputs")
    ws.column_dimensions["B"].width = 38
    for col in "CDEFGH":
        ws.column_dimensions[col].width = 13
    put(ws, "B2", "Inputs and scenario drivers", TITLE)
    put(ws, "B4", "Scenario (1 Base, 2 Upside, 3 Downside)", BOLD)
    put(ws, "C4", 1, BLUE, fill=INPUT_FILL)
    put(ws, "D4", '=CHOOSE(C4,"Base","Upside","Downside")')
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", showErrorMessage=True,
                        error="Enter 1, 2 or 3", prompt="1 = Base, 2 = Upside, 3 = Downside", showInputMessage=True)
    ws.add_data_validation(dv)
    dv.add("C4")

    put(ws, "B6", "Valuation", BOLD)
    put(ws, "B7", "WACC (discount rate)")
    put(ws, "C7", 0.08, BLUE, PCT, INPUT_FILL)
    put(ws, "B8", "Terminal growth after FY2030")
    put(ws, "C8", 0.03, BLUE, PCT, INPUT_FILL)

    header(ws, 10, ["Driver", "Base", "Upside", "Downside", "Live", "Upside Δ", "Downside Δ"])
    rows = [
        # label, base formula, upside delta, downside delta
        ("FY2026 revenue growth", "=Historicals!H27", 0.02, -0.03),
        ("FY2030 revenue growth (fades in a straight line)", 0.04, 0.01, -0.015),
        ("Gross margin", "=Historicals!H28", 0.002, -0.003),
        ("SG&A % of revenue", "=Historicals!H29", -0.001, 0.002),
        ("D&A % of revenue", "=Historicals!H32", 0, 0),
        ("Capex % of revenue", "=Historicals!H33", 0, 0),
        ("Net working capital % of revenue", "=Historicals!H35", 0, 0),
        ("Tax rate on operating income", "=Historicals!H31", 0, 0),
    ]
    for r, (label, base, up, down) in enumerate(rows, start=11):
        put(ws, f"B{r}", label)
        put(ws, f"C{r}", base, GREEN if isinstance(base, str) else BLUE, PCT, None if isinstance(base, str) else INPUT_FILL)
        put(ws, f"G{r}", up, BLUE, PCT, INPUT_FILL)
        put(ws, f"H{r}", down, BLUE, PCT, INPUT_FILL)
        put(ws, f"D{r}", f"=C{r}+G{r}", fmt=PCT)
        put(ws, f"E{r}", f"=C{r}+H{r}", fmt=PCT)
        put(ws, f"F{r}", f"=CHOOSE($C$4,C{r},D{r},E{r})", BOLD, PCT)
    put(ws, "B20", "Base margins and ratios are the FY2023-25 averages on Historicals; growth starts at the FY2022-25 CAGR.")
    ws["B20"].font = Font(italic=True, color="666666")
    ws.freeze_panes = "C5"
    for name, ref in [("Scenario", "$C$4"), ("WACC", "$C$7"), ("TerminalGrowth", "$C$8")]:
        wb.defined_names[name] = DefinedName(name, attr_text=f"Inputs!{ref}")


def historicals(wb, data):
    ws = wb.create_sheet("Historicals")
    ws.column_dimensions["B"].width = 34
    for col in "CDEFGH":
        ws.column_dimensions[col].width = 12
    put(ws, "B2", "Historicals ($ millions, fiscal years)", TITLE)
    header(ws, 3, ["", "FY2021", "FY2022", "FY2023", "FY2024", "FY2025", "3-yr avg"])
    items = data["items"]
    years = ["2021", "2022", "2023", "2024", "2025"]
    raw = {4: ("Revenue", "revenue"), 5: ("Cost of goods sold", "cogs"), 7: ("SG&A", "sga"),
           9: ("Operating income (reported)", "operating_income"), 10: ("Pretax income", "pretax_income"),
           11: ("Income tax", "income_tax"), 12: ("Net income", "net_income"), 13: ("D&A", "d_and_a"),
           14: ("Capex", "capex"), 15: ("Operating cash flow", "operating_cash_flow"), 16: ("Diluted shares (millions)", "diluted_shares"),
           18: ("Cash and equivalents", "cash"), 19: ("Short-term investments", "short_term_investments"),
           20: ("Debt, current", "debt_current"), 21: ("Debt, non-current", "debt_noncurrent"),
           22: ("Inventory", "inventory"), 23: ("Receivables", "receivables"), 24: ("Accounts payable", "payables")}
    for r, (label, key) in raw.items():
        put(ws, f"B{r}", label)
        for col, y in zip(HIST, years):
            put(ws, f"{col}{r}", items[key][y], BLUE, NUM)
    put(ws, "B6", "Gross profit", BOLD)
    put(ws, "B8", "Operating income (calculated)", BOLD)
    put(ws, "B17", "Balance sheet at year end", Font(italic=True, color="666666"))
    put(ws, "B26", "Ratios", BOLD)
    ratio_rows = {27: "Revenue growth", 28: "Gross margin", 29: "SG&A % of revenue", 30: "Operating margin",
                  31: "Tax rate (tax / pretax income)", 32: "D&A % of revenue", 33: "Capex % of revenue",
                  34: "Net working capital (inv + rec - pay)", 35: "NWC % of revenue"}
    for r, label in ratio_rows.items():
        put(ws, f"B{r}", label)
    for i, c in enumerate(HIST):
        put(ws, f"{c}6", f"={c}4-{c}5", BOLD, NUM)
        put(ws, f"{c}8", f"={c}6-{c}7", BOLD, NUM)
        if i:
            put(ws, f"{c}27", f"={c}4/{HIST[i - 1]}4-1", fmt=PCT)
        put(ws, f"{c}28", f"={c}6/{c}4", fmt=PCT)
        put(ws, f"{c}29", f"={c}7/{c}4", fmt=PCT)
        put(ws, f"{c}30", f"={c}8/{c}4", fmt=PCT)
        put(ws, f"{c}31", f"={c}11/{c}10", fmt=PCT)
        put(ws, f"{c}32", f"={c}13/{c}4", fmt=PCT)
        put(ws, f"{c}33", f"={c}14/{c}4", fmt=PCT)
        put(ws, f"{c}34", f"={c}22+{c}23-{c}24", fmt=NUM)
        put(ws, f"{c}35", f"={c}34/{c}4", fmt=PCT)
    put(ws, "H27", "=(G4/D4)^(1/3)-1", fmt=PCT)      # FY2022-25 compound annual growth
    for r in range(28, 34):
        put(ws, f"H{r}", f"=AVERAGE(E{r}:G{r})", fmt=PCT)
    put(ws, "H35", "=AVERAGE(E35:G35)", fmt=PCT)
    put(ws, "I27", "CAGR FY2022-25", Font(italic=True, color="666666"))
    ws.freeze_panes = "C4"


def forecast(wb):
    ws = wb.create_sheet("Forecast")
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 34
    for col in "CDEFGH":
        ws.column_dimensions[col].width = 12
    put(ws, "B2", "Forecast ($ millions)", TITLE)
    put(ws, "H2", "=Inputs!D4", GREEN)
    header(ws, 3, ["", "FY2025A", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030"], first="B")
    # actual year sits in column C here; forecast years in D..H
    labels = {4: "Year", 5: "Revenue growth", 6: "Revenue", 7: "Gross profit", 8: "SG&A", 9: "Operating income (EBIT)",
              10: "Tax on EBIT", 11: "NOPAT", 12: "D&A", 13: "Capex", 14: "Net working capital", 15: "Change in NWC",
              16: "Unlevered free cash flow", 17: "EBIT margin"}
    for r, label in labels.items():
        put(ws, f"B{r}", label, BOLD if r in (6, 9, 16) else BLACK)
    put(ws, "C4", 0)
    put(ws, "C6", "=Historicals!G4", GREEN, NUM)
    put(ws, "C14", "=Historicals!G34", GREEN, NUM)
    cols = ["D", "E", "F", "G", "H"]
    for i, c in enumerate(cols):
        prev = "C" if i == 0 else cols[i - 1]
        put(ws, f"{c}4", i + 1)
        put(ws, f"{c}5", f"=Inputs!$F$11+(Inputs!$F$12-Inputs!$F$11)*({c}4-1)/4", fmt=PCT)
        put(ws, f"{c}6", f"={prev}6*(1+{c}5)", BOLD, NUM)
        put(ws, f"{c}7", f"={c}6*Inputs!$F$13", fmt=NUM)
        put(ws, f"{c}8", f"={c}6*Inputs!$F$14", fmt=NUM)
        put(ws, f"{c}9", f"={c}7-{c}8", BOLD, NUM)
        put(ws, f"{c}10", f"={c}9*Inputs!$F$18", fmt=NUM)
        put(ws, f"{c}11", f"={c}9*(1-Inputs!$F$18)", fmt=NUM)
        put(ws, f"{c}12", f"={c}6*Inputs!$F$15", fmt=NUM)
        put(ws, f"{c}13", f"={c}6*Inputs!$F$16", fmt=NUM)
        put(ws, f"{c}14", f"={c}6*Inputs!$F$17", fmt=NUM)
        put(ws, f"{c}15", f"={c}14-{prev}14", fmt=NUM)
        put(ws, f"{c}16", f"={c}11+{c}12-{c}13-{c}15", BOLD, NUM)
        put(ws, f"{c}17", f"={c}9/{c}6", fmt=PCT)
        ws[f"{c}16"].border = TOP

    # chart data: revenue in $ billions, actual and forecast
    put(ws, "B20", "Chart data: revenue ($ billions)", BOLD)
    put(ws, "C20", "Actual", BOLD)
    put(ws, "D20", "Forecast", BOLD)
    years = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030"]
    for i, y in enumerate(years):
        put(ws, f"B{21 + i}", y)
        if i < 5:
            put(ws, f"C{21 + i}", f"=Historicals!{HIST[i]}4/1000", GREEN, "#,##0.0")
        else:
            put(ws, f"D{21 + i}", f"={cols[i - 5]}6/1000", fmt="#,##0.0")
    chart = BarChart()
    chart.title = "Revenue, $ billions"
    chart.grouping, chart.overlap = "clustered", 100             # one bar per year; colour says actual or forecast
    chart.add_data(Reference(ws, min_col=3, max_col=4, min_row=20, max_row=30), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=2, min_row=21, max_row=30))
    for series, color in zip(chart.series, ["1F4E79", "8FB8E8"]):
        series.graphicalProperties = GraphicalProperties(solidFill=color, ln=LineProperties(noFill=True))
    chart.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="D9D9D9"))
    chart.y_axis.delete = False
    chart.y_axis.scaling.min = 0                                 # bars start at zero, or growth looks bigger than it is
    chart.y_axis.numFmt = "0"
    chart.x_axis.delete = False
    chart.legend.position = "r"
    chart.height, chart.width = 8, 18
    ws.add_chart(chart, "F20")
    ws.freeze_panes = "C4"


def dcf(wb):
    ws = wb.create_sheet("DCF")
    ws.column_dimensions["B"].width = 34
    for col in "CDEFGH":
        ws.column_dimensions[col].width = 12
    put(ws, "B2", "Discounted cash flow ($ millions)", TITLE)
    put(ws, "H2", "=Inputs!D4", GREEN)
    header(ws, 3, ["", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030"])
    put(ws, "B4", "Unlevered free cash flow")
    put(ws, "B5", "Discount factor (end of year)")
    put(ws, "B6", "Present value")
    for c, f in zip(["C", "D", "E", "F", "G"], ["D", "E", "F", "G", "H"]):
        put(ws, f"{c}4", f"=Forecast!{f}16", GREEN, NUM)
        put(ws, f"{c}5", f"=1/(1+Inputs!$C$7)^Forecast!{f}4", fmt="0.0000")
        put(ws, f"{c}6", f"={c}4*{c}5", fmt=NUM)
    out = [
        (8, "Sum of present values", "=SUM(C6:G6)", NUM),
        (9, "Terminal value at FY2030", "=G4*(1+Inputs!C8)/(Inputs!C7-Inputs!C8)", NUM),
        (10, "Present value of terminal value", "=C9*G5", NUM),
        (11, "Enterprise value", "=C8+C10", NUM),
        (12, "Debt (FY2025)", "=Historicals!G20+Historicals!G21", NUM),
        (13, "Cash and short-term investments (FY2025)", "=Historicals!G18+Historicals!G19", NUM),
        (14, "Net debt", "=C12-C13", NUM),
        (15, "Equity value", "=C11-C14", NUM),
        (16, "Diluted shares (millions, FY2025)", "=Historicals!G16", NUM),
        (17, "Equity value per share ($)", "=C15/C16", USD),
        (18, "Terminal value share of enterprise value", "=C10/C11", PCT),
    ]
    for r, label, f, fmt in out:
        put(ws, f"B{r}", label, BOLD if r in (11, 15, 17) else BLACK)
        put(ws, f"C{r}", f, GREEN if "Historicals" in f else (BOLD if r in (11, 15, 17) else BLACK), fmt)

    put(ws, "B21", "Sensitivity: equity value per share ($)", BOLD)
    put(ws, "B22", "WACC (down) x terminal growth (across)", Font(italic=True, color="666666"))
    growth = [0.02, 0.025, 0.03, 0.035, 0.04]
    wacc = [0.07, 0.075, 0.08, 0.085, 0.09]
    for j, g in enumerate(growth):
        put(ws, f"{'CDEFG'[j]}23", g, BLUE, PCT, INPUT_FILL)
    for i, w in enumerate(wacc):
        r = 24 + i
        put(ws, f"B{r}", w, BLUE, PCT, INPUT_FILL)
        ws[f"B{r}"].alignment = Alignment(horizontal="right")
        for j in range(5):
            col = "CDEFG"[j]
            pv = "+".join(f"Forecast!{f}16/(1+$B{r})^{k + 1}" for k, f in enumerate("DEFGH"))
            tv = f"Forecast!H16*(1+{col}$23)/($B{r}-{col}$23)/(1+$B{r})^5"
            put(ws, f"{col}{r}", f"=({pv}+{tv}-$C$14)/$C$16", fmt=USD)


def checks(wb):
    ws = wb.create_sheet("Checks")
    ws.column_dimensions["B"].width = 72
    ws.column_dimensions["C"].width = 22
    put(ws, "B2", "Model checks", TITLE)
    put(ws, "B3", "Overall", BOLD)
    rows = [
        ("Operating income: calculated = reported, every year (to $1M)",
         "=MAX(ABS(Historicals!C8-Historicals!C9),ABS(Historicals!D8-Historicals!D9),ABS(Historicals!E8-Historicals!E9),"
         "ABS(Historicals!F8-Historicals!F9),ABS(Historicals!G8-Historicals!G9))<1"),
        ("Scenario is 1, 2 or 3", "=AND(Inputs!C4>=1,Inputs!C4<=3,INT(Inputs!C4)=Inputs!C4)"),
        ("WACC is above terminal growth", "=Inputs!C7>Inputs!C8"),
        ("Sensitivity grid's 8% / 3% cell = DCF result (when those are the live inputs)",
         "=IF(AND(Inputs!C7=0.08,Inputs!C8=0.03),ABS(DCF!E26-DCF!C17)<0.005,TRUE)"),
        ("Forecast revenue grows from FY2025 actual", "=Forecast!D6>0"),
        ("Equity value per share is a number", "=ISNUMBER(DCF!C17)"),
    ]
    for r, (label, f) in enumerate(rows, start=5):
        put(ws, f"B{r}", label)
        put(ws, f"C{r}", f)
    put(ws, "C3", f'=IF(AND(C5:C{4 + len(rows)}),"ALL CHECKS PASS","CHECK FAILED")', BOLD)
    # conditional-format fills need start/end colours (a plain fgColor fill shows nothing in Excel)
    red = PatternFill(start_color="F8D7DA", end_color="F8D7DA", fill_type="solid")
    green = PatternFill(start_color="D4EDDA", end_color="D4EDDA", fill_type="solid")
    ws.conditional_formatting.add("C3", CellIsRule(operator="equal", formula=['"CHECK FAILED"'], fill=red))
    ws.conditional_formatting.add("C3", CellIsRule(operator="equal", formula=['"ALL CHECKS PASS"'], fill=green))
    checks_range = f"C5:C{4 + len(rows)}"          # not C4: Excel treats a blank cell as FALSE
    ws.conditional_formatting.add(checks_range, CellIsRule(operator="equal", formula=["FALSE"], fill=red))
    ws.conditional_formatting.add(checks_range, CellIsRule(operator="equal", formula=["TRUE"], fill=green))


def main():
    data = json.loads((HERE / "data" / "costco.json").read_text())
    wb = Workbook()
    cover(wb, data)
    inputs(wb)
    historicals(wb, data)
    forecast(wb)
    dcf(wb)
    checks(wb)
    wb.save(OUT)
    print(f"wrote {OUT.name}")


if __name__ == "__main__":
    main()
