"""
Simulates Ridgeview State's source systems for the first quarter of the 2027-2028 fiscal year
(July 1 to September 30, 2027): the same period the Demo 2 owners reported on.

Run:  .venv/bin/python demo3_dashboard/simulate_source_data.py
Writes data/sample/current_year/: finance_monthly.csv, fundraising_monthly.csv, ticketing_events.csv

FICTIONAL SAMPLE DATA. Budgets are last year's monthly budgets plus 3 percent. Actuals follow the Demo 2
storylines, so the owner reports and the systems mostly agree. Two problems are planted for the dashboard:
  1. Football attendance: the ticketing system shows about 70 percent of capacity sold across the three
     September home games, while the goal owner reports 73.5 percent. The dashboard should flag the gap.
  2. Team Travel is running about 14 percent over budget. It is not in the strategic plan, so no goal
     owner is watching it. The dashboard should surface it anyway.
Also visible without planting: active donors keep falling in the fundraising system while the goal
owner has stopped reporting, so the system number is the only current one.
"""

from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "data/sample"
OUT = SRC / "current_year"
OUT.mkdir(exist_ok=True)
LABEL = "# FICTIONAL SAMPLE DATA. Invented for demonstrations of the CK1 Strategic Planning Intelligence Framework. Not a real school.\n"
rng = np.random.default_rng(2028)

ACTUAL_VS_BUDGET = {  # first-quarter actual as a share of budget
    # Premium Seating = the owner's October 1 projection ($1,081,800 of a $1,339,000 budget), so the
    # finance projection and the owner agree within the 1 percent rule and the dashboard can explain
    # why the goal is Green (recovering from where the year started) while the line is Red against budget.
    "Ticketing": 0.97, "Premium Seating": 1_081_800 / 1_339_000, "Donations": 1.01, "Sponsorship": 0.99,
    "Media Rights": 1.00, "Conference Distribution": 1.00, "Institutional Support": 1.00,
    "Salaries and Benefits": 1.01, "Scholarships": 1.00, "Team Travel": 1.14, "Operations": 0.98,
    "Revenue Share Allocation": 1.00,
}
REPORTED_MONTHS = {"2027-07", "2027-08", "2027-09"}


def save(df: pd.DataFrame, name: str) -> None:
    with open(OUT / name, "w") as f:
        f.write(LABEL)
        df.to_csv(f, index=False)


def finance() -> pd.DataFrame:
    prior = pd.read_csv(SRC / "finance_monthly.csv", comment="#")
    rows = []
    for _, r in prior.iterrows():
        y, m = map(int, r["month"].split("-"))
        month = f"{y + 1}-{m:02d}"
        budget = round(r["budget"] * 1.03, -2)
        actual = None
        if month in REPORTED_MONTHS:
            noise = rng.normal(0, 0.01)
            if r["line"] == "Premium Seating":
                noise = 0.0  # booked revenue tracks the owner's projection exactly
            actual = round(budget * (ACTUAL_VS_BUDGET[r["line"]] + noise), -2)
        rows.append({"month": month, "line": r["line"], "type": r["type"], "budget": budget, "actual": actual})
    return pd.DataFrame(rows)


def fundraising() -> pd.DataFrame:
    return pd.DataFrame([
        {"month": "2027-07", "gifts": 214, "gift_dollars": 441_200.0, "active_donors": 3262, "renewals": 241},
        {"month": "2027-08", "gifts": 201, "gift_dollars": 532_900.0, "active_donors": 3240, "renewals": 117},
        {"month": "2027-09", "gifts": 338, "gift_dollars": 690_400.0, "active_donors": 3198, "renewals": 226},
    ])


def ticketing() -> pd.DataFrame:
    return pd.DataFrame([
        {"sport": "Football", "event": "Home game 1", "date": "2027-09-04", "capacity": 24000, "tickets_sold": 16560, "premium_seats_sold": 842},
        {"sport": "Football", "event": "Home game 2", "date": "2027-09-18", "capacity": 24000, "tickets_sold": 16900, "premium_seats_sold": 861},
        {"sport": "Football", "event": "Home game 3", "date": "2027-09-25", "capacity": 24000, "tickets_sold": 17014, "premium_seats_sold": 870},
    ])


if __name__ == "__main__":
    save(finance(), "finance_monthly.csv")
    save(fundraising(), "fundraising_monthly.csv")
    save(ticketing(), "ticketing_events.csv")
    print(f"Wrote finance, fundraising and ticketing for July to September 2027 to {OUT.relative_to(ROOT)}")
