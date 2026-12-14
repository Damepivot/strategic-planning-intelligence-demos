"""
Second department test for Demo 2: does the goals tracker work on a plan it has never seen?

Run:  .venv/bin/python tests/second_department_demo2.py
(Run tests/second_department.py first: it produces Lakeshore College's approved plan.)

Uses Lakeshore's objectives export from Demo 1, which looks different from Ridgeview's:
a $0 starting point, two yes or no goals whose starting point is "None", and a December due date.
Six weeks of updates are simulated, with the sponsorship owner (47 of 40 hours in Demo 1) going quiet.
The demo code is not touched.
"""

import subprocess
import sys
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from demo2_tracker.build_tracker import build  # noqa: E402

EXPORT = ROOT / "outputs/demo1_lakeshore/objectives_export.csv"
TRACKER = ROOT / "data/lakeshore/lakeshore_goals_tracker.xlsx"
WEEKS = [date(2027, 7, 9) + timedelta(weeks=i) for i in range(6)]

if not EXPORT.exists():
    sys.exit("Run tests/second_department.py first to produce Lakeshore's approved plan.")

owners = pd.read_csv(EXPORT, dtype=str).set_index("Objective number")["Owner"].to_dict()
rows = []
for i, wk in enumerate(WEEKS, start=1):
    rows.append((wk, "1.1", 400_000 * i, "", "No", ""))                       # arena funding, on pace
    if i <= 3:                                                                 # sponsorship owner goes quiet
        rows.append((wk, "2.1", 350_000 + 4_000 * i, "", "No", ""))
    rows.append((wk, "2.2", 0 if i < 4 else 10, "Shortlist of three companies by August 20." if i >= 3 else "",
                 "No", ""))
    rows.append((wk, "3.1", 10 * i, "", "Yes" if i == 6 else "No",
                 "Collective board meeting postponed" if i == 6 else ""))
updates = pd.DataFrame(rows, columns=["Week ending", "Goal number", "Current value", "Recovery plan", "Blocked", "Note"])
updates["Owner"] = updates["Goal number"].map(owners)

build(EXPORT, TRACKER, updates)
print(f"Built {TRACKER.relative_to(ROOT)} with {len(updates)} updates\n")
cmd = [sys.executable, str(ROOT / "demo2_tracker/run_demo2.py"), "--tracker", str(TRACKER),
       "--out", str(ROOT / "outputs/demo2_lakeshore"), "--approve", "auto"]
sys.exit(subprocess.run(cmd).returncode)
