"""Step 1: Costco's last five fiscal years from the SEC's structured financial data (XBRL company facts).

    ./venv/bin/python download.py

Writes data/costco.json: one value per line item per fiscal year (FY2021-FY2025, $ millions; shares in millions),
taken from the 10-K filed for that year (latest filing wins if a number was restated).
"""
import json
import ssl
import urllib.request
from datetime import date
from pathlib import Path

HERE = Path(__file__).parent
CIK = "0000909832"                                         # Costco Wholesale Corp
UA = {"User-Agent": "Rishit Mathur rishitmathur1@gmail.com"}  # the SEC asks every client to identify itself
CTX = ssl.create_default_context(cafile="/etc/ssl/cert.pem")
YEARS = [2021, 2022, 2023, 2024, 2025]
FLOWS = {                                                  # line item -> XBRL tag (annual amounts)
    "revenue": "Revenues",
    "cogs": "CostOfGoodsAndServicesSold",
    "sga": "SellingGeneralAndAdministrativeExpense",
    "operating_income": "OperatingIncomeLoss",
    "pretax_income": "IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
    "income_tax": "IncomeTaxExpenseBenefit",
    "net_income": "NetIncomeLoss",
    "d_and_a": "DepreciationDepletionAndAmortization",
    "capex": "PaymentsToAcquirePropertyPlantAndEquipment",
    "operating_cash_flow": "NetCashProvidedByUsedInOperatingActivities",
    "diluted_shares": "WeightedAverageNumberOfDilutedSharesOutstanding",
}
STOCKS = {                                                 # line item -> XBRL tag (balances at year end)
    "cash": "CashAndCashEquivalentsAtCarryingValue",
    "short_term_investments": "ShortTermInvestments",
    "debt_current": "LongTermDebtCurrent",
    "debt_noncurrent": "LongTermDebtNoncurrent",
    "inventory": "InventoryNet",
    "receivables": "ReceivablesNetCurrent",
    "payables": "AccountsPayableCurrent",
}


def main():
    url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK}.json"
    facts = json.loads(urllib.request.urlopen(urllib.request.Request(url, headers=UA), context=CTX, timeout=60).read())["facts"]["us-gaap"]
    year_end = {}
    for f in facts["Revenues"]["units"]["USD"]:            # each fiscal year's end date, from the annual revenue facts
        span = (date.fromisoformat(f["end"]) - date.fromisoformat(f["start"])).days
        if f["form"] == "10-K" and 350 <= span <= 380 and date.fromisoformat(f["end"]).year in YEARS:
            year_end[date.fromisoformat(f["end"]).year] = f["end"]
    out = {"company": "Costco Wholesale Corporation", "cik": CIK, "source": url, "fiscal_year_end": year_end, "items": {}}
    for name, tag in {**FLOWS, **STOCKS}.items():
        unit = "shares" if name == "diluted_shares" else "USD"
        rows = facts[tag]["units"][unit]
        vals = {}
        for y, end in year_end.items():
            hits = [f for f in rows if f["end"] == end and f["form"] == "10-K" and
                    (name in STOCKS or 350 <= (date.fromisoformat(end) - date.fromisoformat(f["start"])).days <= 380)]
            assert hits, f"{tag} missing for FY{y}"
            vals[str(y)] = round(max(hits, key=lambda f: f["filed"])["val"] / 1e6, 3)
        out["items"][name] = vals
    (HERE / "data").mkdir(exist_ok=True)
    (HERE / "data" / "costco.json").write_text(json.dumps(out, indent=1) + "\n")
    for k, v in out["items"].items():
        print(f"{k:24} {v}")


if __name__ == "__main__":
    main()
