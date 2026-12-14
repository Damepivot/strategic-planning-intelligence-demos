"""
Second department test for Demo 3: does the dashboard work for a department it has never seen?

Run:  .venv/bin/python tests/second_department_demo3.py
(Runs tests/second_department.py and tests/second_department_demo2.py first if their outputs are missing.)

Lakeshore College differs from Ridgeview in three ways that matter here:
  1. Different goals. Ridgeview's goal 1.1 is premium seating; Lakeshore's is arena funding. Lakeshore gets its
     own copy of the KPI file: its goal links point at its own goals, and it adds one measure Ridgeview does not
     have (arena repair commitments). That is a spreadsheet edit, not a code change.
  2. Different systems. Lakeshore has a finance export and a fundraising export (capital commitments, no donor
     counts) but no ticketing or certified student-athlete file. Measures without data must show
     "Not connected" instead of crashing or inventing a number.
  3. Its own planted problems, which the dashboard must catch:
     - The arena owner reports $1.6 million committed on July 30, but the fundraising system has $1.25 million
       recorded through July 31 (likely pledges not yet entered). Expected: Check.
     - The sponsorship owner stopped reporting. The finance system's booked sponsorship is the only current
       number. Expected: Owner not reporting.
     - The collective agreement is blocked. Expected: listed as a Red goal.
  4. A broken file: a copy of the data with a ticketing export missing a column must show "File problem",
     not crash.
The demo code is not touched.
"""

import subprocess
import sys
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
PY = sys.executable
PROGRESS = ROOT / "outputs/demo2_lakeshore/progress_export.csv"
KPIS = ROOT / "data/lakeshore/kpi_definitions.csv"
OUT = ROOT / "outputs/demo3_lakeshore"

if not (ROOT / "outputs/demo1_lakeshore/objectives_export.csv").exists():
    subprocess.run([PY, str(ROOT / "tests/second_department.py")], check=True)
subprocess.run([PY, str(ROOT / "tests/second_department_demo2.py")], check=True, capture_output=True)

defs = pd.read_csv(ROOT / "demo3_dashboard/kpi_definitions.csv", dtype=str)
defs["linked_goal"] = ""          # Ridgeview's goal numbers mean nothing here
k05 = defs["kpi_id"] == "K05"     # Lakeshore watches sponsorship, not premium seating
defs.loc[k05, ["kpi", "calculation", "linked_goal", "owner", "why_it_matters"]] = [
    "Sponsorship revenue against budget", "line_vs_budget:Sponsorship", "2.1", "Associate Director, Corporate Partnerships",
    "Booked sponsorship so far against budget for the same months"]
defs = pd.concat([defs, pd.DataFrame([{
    "kpi_id": "K11", "kpi": "Arena repair commitments recorded", "source": "fundraising",
    "calculation": "cumulative:gift_dollars", "unit": "dollars", "better": "higher", "green_at": "100", "yellow_at": "90",
    "linked_goal": "1.1", "owner": "Senior Associate Director, Development",
    "why_it_matters": "Commitments recorded in the fundraising system against the goal's expected pace"}])])
defs.to_csv(KPIS, index=False)

r = subprocess.run([PY, str(ROOT / "demo3_dashboard/build_dashboard.py"), "--progress", str(PROGRESS),
                    "--data", str(ROOT / "data/lakeshore"), "--kpis", str(KPIS), "--out", str(OUT), "--approve", "auto"],
                   capture_output=True, text=True)
print(r.stdout[-2500:])
if r.returncode != 0:
    print(r.stderr[-2000:])
    sys.exit("FAIL: dashboard did not build")

hist = pd.read_csv(OUT / "kpi_history.csv")
page = (OUT / "kpi_dashboard.html").read_text()

# 4. broken file: same data, ticketing export missing a column
import shutil, tempfile  # noqa: E401,E402
tmp = Path(tempfile.mkdtemp())
shutil.copytree(ROOT / "data/lakeshore", tmp / "lakeshore")
(tmp / "lakeshore/current_year/ticketing_events.csv").write_text("sport,date,capacity\nBasketball,2027-07-20,4000\n")
b = subprocess.run([PY, str(ROOT / "demo3_dashboard/build_dashboard.py"), "--progress", str(PROGRESS),
                    "--data", str(tmp / "lakeshore"), "--kpis", str(KPIS), "--out", str(tmp / "out"), "--approve", "auto"],
                   capture_output=True, text=True)
broken_page = (tmp / "out/kpi_dashboard.html").read_text() if b.returncode == 0 else ""
checks = {
    "no Ridgeview names on the page": not any(n in page for n in ("Ridgeview", "Luis Romero", "Hannah Cho", "Jordan Fields")),
    "missing systems show Not connected": (hist["value"] == "Not connected").sum() >= 3,
    "arena commitments flagged Check (owner $1.6 million, system $1.25 million)": "Check" in page and "$1.25 million" in page,
    "quiet sponsorship owner flagged, finance number shown": "Owner not reporting" in page and "Sponsorship" in page,
    "blocked collective agreement listed": "collective" in page and "blocked" in page.lower(),
    "broken ticketing file reported, no crash": b.returncode == 0 and "File problem" in broken_page and "tickets_sold" in broken_page,
    "goals tracker measures still calculated": hist.loc[hist["kpi"] == "Strategic goals on track", "status"].iloc[0] != "No source",
    "staff measure uses Lakeshore's staff list": "Lakeshore College" in page,
}
for k, ok in checks.items():
    print(f"{'PASS' if ok else 'FAIL'}  {k}")
sys.exit(0 if all(checks.values()) else 1)
