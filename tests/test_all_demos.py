"""
Regression tests: every planted problem in all three demos is still caught, end to end.

Run:  .venv/bin/python tests/test_all_demos.py
Runs the full chain (run_all.py, auto approval), the raw intake, and all three second department tests,
then checks the outputs. Prints PASS or FAIL per check and exits non-zero on any failure.
"""

import subprocess
import sys
import tempfile
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
PY = sys.executable
OUT = ROOT / "outputs"
results = []


def check(name, ok):
    results.append((name, bool(ok)))


def run(args):
    return subprocess.run([PY, *args], cwd=ROOT, capture_output=True, text=True)


# ---- Demo 1, run 1: the raw intake must refuse to publish and name all three blockers ----
with tempfile.TemporaryDirectory() as tmp:
    r = run(["demo1_plan/run_demo1.py", "--intake", "demo1_plan/ridgeview_intake.xlsx", "--out", tmp, "--approve", "auto"])
    check("Demo 1: raw intake is refused (exit code 1)", r.returncode == 1)
    check("Demo 1: names the missing owner, due date and measure",
          all(s in r.stdout for s in ("has no owner", "has no due date", "has no measure")))
    check("Demo 1: nothing published from the raw intake", not (Path(tmp) / "strategic_plan.docx").exists())

# ---- The full chain ----
chain = run(["run_all.py", "--approve", "auto"])
check("Full chain: runs end to end with one command", chain.returncode == 0 and "DONE." in chain.stdout)

# ---- Demo 1, run 2 ----
report = (OUT / "demo1/plan_readiness_report.md").read_text()
export1 = pd.read_csv(OUT / "demo1/objectives_export.csv")
check("Demo 1: fixed intake publishes the plan", (OUT / "demo1/strategic_plan.docx").exists())
check("Demo 1: Finance flagged on the $185,000 ticketing mismatch", "off by $185,000" in report)
check("Demo 1: overloaded owner flagged (Hannah Cho, 52 of 40 hours)", "Hannah Cho" in report and "52 hours" in report)
check("Demo 1: exactly 2 alignment gaps left, both accepted on purpose", "Alignment gaps (" in report and
      report.count("- **Objectives, Objective 2.2") + report.count("- **Owners, Hannah Cho") == 2 and
      report.split("## Alignment gaps")[1].split("## Data checks")[0].count("- **") == 2)
check("Demo 1: exports all 7 objectives for Demo 2", len(export1) == 7)

# ---- Demo 2 ----
p = pd.read_csv(OUT / "demo2/progress_export.csv", dtype={"goal_number": str})
last = p[p["week_ending"] == "2027-10-01"]
aug20 = p[p["week_ending"] == "2027-08-20"].set_index("goal_number")
counts = last["status"].value_counts().to_dict()
check("Demo 2: October 1 is Green 5, Yellow 1, Red 1", counts == {"Green": 5, "Yellow": 1, "Red": 1})
check("Demo 2: premium seating Red with no plan on August 20", aug20.loc["1.1", "status"] == "Red")
check("Demo 2: Hannah Cho Red for no update in 7 weeks",
      last.set_index("goal_number").loc["2.1", "reason"] == "No update for 7 weeks.")
check("Demo 2: two missed September 30 checkpoints",
      (last["missed_checkpoints"].fillna("").str.contains("September 30")).sum() == 2)
check("Demo 2: weekly status published for October 1", (OUT / "demo2/weekly_status_2027-10-01.docx").exists())

# ---- Demo 3 ----
hist = pd.read_csv(OUT / "demo3/kpi_history.csv")
h = hist[hist["as_of"] == "2027-10-01"]
page = (OUT / "demo3/kpi_dashboard.html").read_text()
check("Demo 3: 10 measures, Green 3, Yellow 5, Red 2",
      len(h) == 10 and h["status"].value_counts().to_dict() == {"Red": 2, "Green": 3, "Yellow": 5})
check("Demo 3: football attendance mismatch flagged (72.5 reported, 70.1 in ticketing)",
      "reconcile" in page and "70.1 percent" in page and "72.5 percent" in page)
check("Demo 3: quiet donor owner, system number shown", "only current number" in page and "3,198" in page)
check("Demo 3: Team Travel over budget surfaced though no goal covers it",
      "Team Travel" in page and "No goal in the plan covers it" in page)
check("Demo 3: premium seating disagreement explained, not hidden", "Both are true" in page)
check("Demo 3: published with approval banner", "Approved for the President" in page and (OUT / "demo3/kpi_brief.docx").exists())

# ---- December 13 review: the three data problems stay fixed ----
plan_text = __import__("docx").Document(OUT / "demo1/strategic_plan.docx")
plan_text = "\n".join(par.text for par in plan_text.paragraphs)
check("Fix 1: graduation is not a strength at 88 percent; the plan uses the real 87.2 percent",
      "87.2 percent" in plan_text and "rate of 88 percent" not in plan_text)
check("Fix 1: owner's 88.4 percent against records' 87.2 percent is flagged, not Matches",
      "88.4 percent" in page and "Ask Terrence Ward to reconcile" in page)
check("Fix 1: one tolerance rule stated in Demo 1 and Demo 3",
      "within 1 percent of the source value" in report and "within 1 percent of the source value" in page)
check("Fix 1: Demo 1 shows the gap for every starting point it checks", "| Gap |" in report)
check("Fix 2: the plan does not quote a ticketing total Finance has not confirmed",
      "not quoted until Finance confirms" in plan_text and "$4,279,600 or" not in plan_text.replace("$4,464,600 or $4,279,600", ""))
logs = [pd.read_csv(OUT / f"demo{n}/approval_log.csv") for n in (1, 2, 3)]
check("Fix 3: no approval is dated before its data (all in the 2027 plan year, labeled demonstration run)",
      all(l["decision_date"].str.contains("2027").all() and l["decision_date"].str.contains("demonstration run").all() for l in logs)
      and "June 15, 2027 (demonstration run)" in plan_text and "2026" not in page.split("Approved for")[1][:120])
check("Name: every output carries the final framework name",
      "CK1 Strategic Planning Intelligence Framework" in plan_text and "CK1 Strategic Planning Intelligence Framework" in page)

# ---- Second departments ----
for name, script in (("Demo 1", "tests/second_department.py"), ("Demo 2", "tests/second_department_demo2.py"),
                     ("Demo 3", "tests/second_department_demo3.py")):
    r = run([script])
    check(f"{name}: second department (Lakeshore College) passes on the same code", r.returncode == 0)

width = max(len(n) for n, _ in results)
for name, ok in results:
    print(f"{'PASS' if ok else 'FAIL'}  {name}")
failed = [n for n, ok in results if not ok]
print(f"\n{len(results) - len(failed)} of {len(results)} checks passed.")
sys.exit(1 if failed else 0)
