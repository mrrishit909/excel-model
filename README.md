# Costco: driver-based forecast and DCF in Excel

A real Excel workbook ([costco_model.xlsx](costco_model.xlsx)) that forecasts Costco's FY2026–FY2030 from its
own SEC filings and values the business with a discounted cash flow. Every number after the source data is a live
formula: change the scenario or any yellow input and the whole model recalculates.

**This is a modelling exercise, not investment advice.** It takes no view on whether to buy or sell anything,
and it doesn't compare its output with the share price.

Build log: https://mrrishit909.github.io/projects/excel-model/

## The workbook

| Sheet | What's on it |
|---|---|
| Cover | how to use it, colour key, sources, simplifications |
| Inputs | scenario switch (1 Base, 2 Upside, 3 Downside, with data validation), WACC, terminal growth, drivers per scenario |
| Historicals | FY2021–FY2025 from SEC XBRL (18 line items), gross profit, operating income check, ratios, 3-year averages |
| Forecast | revenue (growth fading in a straight line), gross profit, SG&A, EBIT, NOPAT, D&A, capex, working capital, free cash flow, chart |
| DCF | discount factors, present values, terminal value, enterprise → equity value per share, 5 × 5 WACC × growth grid |
| Checks | six self-checks and an overall ALL CHECKS PASS cell (green/red) |

Modelling conventions: blue = typed-in input or source data, black = formula, green = link to another sheet,
yellow fill = cells meant to be changed. Base-case drivers are formulas pointing at history (FY2023–25 averages;
growth starts at the FY2022–25 CAGR). Upside and downside are the base plus separate delta inputs.

## Steps

| Step | File | What it does |
|---|---|---|
| 1 | `download.py` → `data/costco.json` | five fiscal years from the SEC's XBRL company facts (latest filing wins) |
| 2 | `build.py` → `costco_model.xlsx` | writes the workbook with openpyxl: 231 formulas, named inputs, validation, conditional formatting, chart |
| 3 | `verify.py` | audits that no hard-coded numbers sit where formulas belong; recalculates all 3 scenarios with the `formulas` engine; matches an independent Python model on revenue, FCF, EV, value per share and all 25 grid cells |
| 4 | `excel_check.py` | opens the workbook in Microsoft Excel (macOS, AppleScript), switches scenarios, recalculates, and matches step 3 exactly |

## Run it

```
python3 -m venv venv && ./venv/bin/pip install openpyxl formulas
./venv/bin/python download.py && ./venv/bin/python build.py && ./venv/bin/python verify.py
./venv/bin/python excel_check.py     # only on a Mac with Microsoft Excel
```

## Results (illustrative assumptions: WACC 8%, terminal growth 3%)

| Scenario | FY2026 growth | FY2030 revenue | FY2030 EBIT margin | Enterprise value | Equity value per share | WACC × growth grid |
|---|---:|---:|---:|---:|---:|---:|
| Base | 6.6% | $356.6B | 3.6% | $104.1B | $255.29 | $194–$399 |
| Upside | 8.6% | $382.7B | 3.9% | $125.8B | $304.16 | $229–$479 |
| Downside | 3.6% | $320.1B | 3.1% | $73.4B | $186.33 | $143–$287 |

- **About 80% of the value is the terminal value** in every scenario. What happens after FY2030, and the discount
  rate, matter far more than the five forecast years; the grid shows how much.
- A thin-margin business is most sensitive to margins. On their own, the downside's margin assumptions (gross margin
  −0.3 pts, SG&A +0.2 pts) cost $53 per share; its much slower growth costs $21. In the upside it's $32 vs $15.

## What opening it in Excel caught

The Python checks passed from the start, but Excel itself showed four things they couldn't:
- false "inconsistent formula" warnings (fixed by writing NOPAT as EBIT × (1 − tax));
- a chart that coloured every bar differently and started its axis near $150B (now two series, zero baseline);
- conditional-format fills that didn't render (they need start/end colours);
- a blank cell turning red (Excel treats blank as FALSE).

## Data

SEC EDGAR XBRL company facts, Costco Wholesale Corp (CIK 0000909832), https://data.sec.gov/api/xbrl/companyfacts/CIK0000909832.json,
fiscal years ending 29 Aug 2021 – 31 Aug 2025 (FY2023 had 53 weeks).

## Simplifications and what's not done

- End-of-year discounting; operating leases left out of net debt; interest income left out of EBIT.
- Not a full three-statement model: no balance sheet or cash-flow statement forecast, so nothing has to balance.
- WACC and terminal growth are round illustrative inputs, not estimated from market data.
- The sensitivity grid uses explicit formulas, not an Excel data table.
