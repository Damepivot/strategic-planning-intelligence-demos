"""
Builds the FICTIONAL athletic department that all three demos share.

Run:  .venv/bin/python data/generate_department.py

Everything here is invented. The random "seed" below means the script makes the
exact same numbers every time, so the data can always be rebuilt.

A few problems are planted on purpose so the demos have something to catch
(see PLANTED_PROBLEMS at the bottom of this file).
"""

from pathlib import Path

import numpy as np
import pandas as pd

SEED = 2027
rng = np.random.default_rng(SEED)
OUT = Path(__file__).parent / "sample"
OUT.mkdir(exist_ok=True)
LABEL = "# FICTIONAL SAMPLE DATA. Invented for demonstrations of the CK1 Strategic Planning Intelligence Framework. Not a real school.\n"


def save(df: pd.DataFrame, name: str) -> None:
    """Write a CSV with the fictional-data label as the first line."""
    path = OUT / name
    with open(path, "w") as f:
        f.write(LABEL)
        df.to_csv(f, index=False)


# ---------------------------------------------------------------------------
# 1. The department
# ---------------------------------------------------------------------------
department = pd.DataFrame([{
    "university": "Ridgeview State University",
    "nickname": "Ravens",
    "conference": "Summit Valley Conference",
    "division": "Division I",
    "enrollment": 18400,
    "sport_programs": 16,
    "current_fiscal_year": "July 1, 2027 to June 30, 2028",
    "prior_fiscal_year": "July 1, 2026 to June 30, 2027",
    "athletic_director": "Morgan Hale",
}])
save(department, "department.csv")

# ---------------------------------------------------------------------------
# 2. Sports (department-level counts only, no individual student-athletes)
# ---------------------------------------------------------------------------
sports = [
    ("Football", "Men", 98), ("Men's Basketball", "Men", 15), ("Women's Basketball", "Women", 15),
    ("Baseball", "Men", 36), ("Softball", "Women", 24), ("Women's Volleyball", "Women", 18),
    ("Men's Soccer", "Men", 28), ("Women's Soccer", "Women", 30), ("Men's Track and Field", "Men", 40),
    ("Women's Track and Field", "Women", 44), ("Men's Cross Country", "Men", 14),
    ("Women's Cross Country", "Women", 16), ("Men's Golf", "Men", 9), ("Women's Golf", "Women", 9),
    ("Women's Tennis", "Women", 10), ("Women's Swimming and Diving", "Women", 28),
]
sa = pd.DataFrame(sports, columns=["sport", "gender", "participants"])
sa["graduation_success_rate_pct"] = rng.integers(78, 97, len(sa))
sa["team_grade_point_average"] = np.round(rng.uniform(2.85, 3.55, len(sa)), 2)
save(sa, "student_athlete_aggregate.csv")

# ---------------------------------------------------------------------------
# 3. Staff (invented people). These names become owners in the plan.
# ---------------------------------------------------------------------------
staff = pd.DataFrame([
    ("S01", "Morgan Hale", "Director of Athletics", "Leadership", "", 50),
    ("S02", "Priya Desai", "Deputy Director of Athletics", "Leadership", "S01", 45),
    ("S03", "Marcus Bell", "Senior Associate Director, External Relations", "Revenue", "S01", 45),
    ("S04", "Dana Okafor", "Chief Financial Officer, Athletics", "Finance", "S01", 45),
    ("S05", "Luis Romero", "Associate Director, Ticketing and Premium Seating", "Revenue", "S03", 40),
    ("S06", "Hannah Cho", "Associate Director, Development", "Fundraising", "S03", 40),
    ("S07", "Terrence Ward", "Senior Associate Director, Student-Athlete Development", "Student-Athlete Experience", "S02", 40),
    ("S08", "Elena Brooks", "Associate Director, Compliance", "Compliance", "S02", 40),
    ("S09", "Jordan Fields", "Director, Marketing and Fan Engagement", "Revenue", "S03", 40),
    ("S10", "Sam Whitaker", "Director, Facilities and Operations", "Operations", "S02", 40),
], columns=["staff_id", "name", "title", "area", "reports_to", "available_hours_per_week"])
# Committed hours this quarter. PLANTED PROBLEM: Hannah Cho is over capacity.
staff["committed_hours_per_week"] = [44, 40, 41, 38, 36, 52, 35, 33, 37, 34]
save(staff, "staff.csv")

# ---------------------------------------------------------------------------
# 4. Finance by month, prior fiscal year (budget vs actual, in dollars)
# ---------------------------------------------------------------------------
months = pd.period_range("2026-07", "2027-06", freq="M")
streams = {  # annual budget by revenue stream
    "Ticketing": 4_200_000, "Premium Seating": 1_300_000, "Donations": 6_800_000,
    "Sponsorship": 2_900_000, "Media Rights": 3_400_000, "Conference Distribution": 5_100_000,
    "Institutional Support": 19_500_000,
}
# How each stream spreads across the year (fall football, winter basketball, spring giving)
season = np.array([0.03, 0.08, 0.16, 0.15, 0.13, 0.10, 0.08, 0.07, 0.06, 0.05, 0.05, 0.04])
flat = np.full(12, 1 / 12)
rows = []
for stream, annual in streams.items():
    shape = season if stream in ("Ticketing", "Premium Seating", "Sponsorship") else flat
    for m, share in zip(months, shape / shape.sum()):
        budget = round(annual * share, -2)
        drift = rng.normal(1.0, 0.05)
        if stream == "Premium Seating":  # PLANTED PROBLEM: premium seating runs well under budget
            drift = rng.normal(0.80, 0.04)
        rows.append({"month": str(m), "line": stream, "type": "Revenue",
                     "budget": budget, "actual": round(budget * drift, -2)})
expenses = {"Salaries and Benefits": 18_700_000, "Scholarships": 11_200_000, "Team Travel": 3_100_000,
            "Operations": 4_400_000, "Revenue Share Allocation": 4_900_000}
for line, annual in expenses.items():
    for m in months:
        budget = round(annual / 12, -2)
        rows.append({"month": str(m), "line": line, "type": "Expense",
                     "budget": budget, "actual": round(budget * rng.normal(1.01, 0.03), -2)})
finance = pd.DataFrame(rows)
save(finance, "finance_monthly.csv")

# Annual summary. PLANTED PROBLEM: the Ticketing total does not match its monthly rows.
summary = finance.groupby(["line", "type"], as_index=False)[["budget", "actual"]].sum()
summary.loc[summary.line == "Ticketing", "actual"] += 185_000
save(summary, "finance_annual_summary.csv")

# ---------------------------------------------------------------------------
# 5. Ticketing by home event (football and basketball)
# ---------------------------------------------------------------------------
events = []
for i in range(6):
    cap = 24_000
    events.append({"sport": "Football", "event": f"Home game {i+1}", "capacity": cap,
                   "tickets_sold": int(cap * rng.uniform(0.58, 0.82)),
                   "premium_seats_sold": int(1_200 * rng.uniform(0.55, 0.75))})
for i in range(15):
    cap = 6_500
    events.append({"sport": "Men's Basketball", "event": f"Home game {i+1}", "capacity": cap,
                   "tickets_sold": int(cap * rng.uniform(0.45, 0.90)),
                   "premium_seats_sold": int(300 * rng.uniform(0.50, 0.85))})
save(pd.DataFrame(events), "ticketing_events.csv")

# ---------------------------------------------------------------------------
# 6. Fundraising by month (counts and dollars only, no donor names)
# ---------------------------------------------------------------------------
fund = pd.DataFrame({
    "month": [str(m) for m in months],
    "gifts": rng.integers(180, 620, 12),
    "gift_dollars": np.round(rng.uniform(300_000, 900_000, 12), -2),
    "active_donors": rng.integers(2_900, 3_400, 12),
    "renewals": rng.integers(90, 260, 12),
})
save(fund, "fundraising_monthly.csv")

# ---------------------------------------------------------------------------
# 7. Peer departments (invented) for the comparison snapshot
# ---------------------------------------------------------------------------
peers = pd.DataFrame([
    ("Ridgeview State University", 42_300_000, 3_150, 71, 88),
    ("Cedar Plains University", 48_900_000, 3_900, 78, 85),
    ("Eastbrook College", 39_700_000, 2_600, 64, 91),
    ("Northgate State University", 52_300_000, 4_400, 81, 84),
    ("Harbor City University", 43_100_000, 3_300, 69, 89),
], columns=["department", "operating_budget", "annual_donors", "football_attendance_pct", "graduation_success_rate_pct"])
save(peers, "peers.csv")

# ---------------------------------------------------------------------------
# 8. Last year's plan (for the year-in-review). PLANTED PROBLEM: donor goal missed.
# ---------------------------------------------------------------------------
prior_plan = pd.DataFrame([
    ("Grow ticket revenue", "Ticketing revenue", 4_200_000, "dollars", "Luis Romero"),
    ("Grow annual giving", "Active donors", 3_600, "donors", "Hannah Cho"),
    ("Sell out premium seating", "Premium seating revenue", 1_300_000, "dollars", "Luis Romero"),
    ("Academic excellence", "Department graduation success rate", 88, "percent", "Terrence Ward"),
], columns=["goal", "measure", "target", "unit", "owner"])
save(prior_plan, "prior_plan.csv")

# ---------------------------------------------------------------------------
# 9. Current vision and mission (plain text)
# ---------------------------------------------------------------------------
(OUT / "vision_mission.txt").write_text(
    "FICTIONAL SAMPLE DATA\n\n"
    "Vision: To be the model Division I program in the Summit Valley Conference, on the field, "
    "in the classroom and in the community.\n\n"
    "Mission: Ridgeview State Athletics develops student-athletes who compete for championships, "
    "graduate with purpose and represent the university with integrity.\n"
)

PLANTED_PROBLEMS = """
1. Ticketing annual total in finance_annual_summary.csv is $185,000 higher than its monthly rows.
2. Premium Seating actuals run about 20% under budget all year (an indicator out of range).
3. Hannah Cho (Development) is committed 52 hours a week against 40 available (over capacity).
4. Last year's donor goal (3,600 active donors) was missed (about 3,100 to 3,400 a month).
"""
(OUT / "PLANTED_PROBLEMS.txt").write_text("FICTIONAL SAMPLE DATA\n" + PLANTED_PROBLEMS)

print(f"Built {len(list(OUT.glob('*')))} files in {OUT}")
print(PLANTED_PROBLEMS)
