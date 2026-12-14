"""
The whole operating system in one command: plan, weekly goals, monthly dashboard.

Run:  .venv/bin/python run_all.py            (stops at each approval gate for the Director of Athletics)
      .venv/bin/python run_all.py --approve auto   (approves automatically, for a recorded demonstration)

Steps, each feeding the next:
  1. Demo 1 checks the intake and publishes the strategic plan    -> outputs/demo1/objectives_export.csv
  2. Demo 2 builds the goals tracker from that export, loads the
     simulated quarter of owner updates and runs the weekly status -> outputs/demo2/progress_export.csv
  3. Demo 3 reads that export with the department's systems and
     publishes the dashboard                                        -> outputs/demo3/kpi_dashboard.html
If any step is not approved, the chain stops there: nothing downstream runs on an unapproved plan.

FICTIONAL SAMPLE DATA throughout.
"""

import argparse
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
PY = sys.executable


def step(title: str, args: list[str]) -> None:
    print(f"\n{'#' * 70}\n# {title}\n{'#' * 70}", flush=True)
    rc = subprocess.run([PY, *args], cwd=ROOT).returncode
    if rc != 0:
        sys.exit(f"\nStopped at: {title} (exit code {rc}). Nothing after this step ran.")


def main() -> None:
    ap = argparse.ArgumentParser(description="Run Demos 1, 2 and 3 end to end.")
    ap.add_argument("--approve", choices=["ask", "auto"], default="ask")
    a = ap.parse_args()
    gate = ["--approve", a.approve]

    step("Demo 1: strategic plan", ["demo1_plan/run_demo1.py", "--intake", "demo1_plan/ridgeview_intake_fixed.xlsx", *gate])
    step("Demo 2: build the goals tracker and load the simulated quarter", ["demo2_tracker/simulate_updates.py"])
    step("Demo 2: weekly status for October 1, 2027", ["demo2_tracker/run_demo2.py", "--week", "2027-10-01", *gate])
    step("Demo 3: current-year system exports", ["demo3_dashboard/simulate_source_data.py"])
    step("Demo 3: monthly dashboard", ["demo3_dashboard/build_dashboard.py", *gate])
    print("\nDONE. Plan, weekly status and dashboard are in outputs/demo1, outputs/demo2 and outputs/demo3.")
    if a.approve == "ask" and sys.platform == "darwin":  # live run: put the dashboard on screen
        subprocess.run(["open", str(ROOT / "outputs/demo3/kpi_dashboard.html")])


if __name__ == "__main__":
    main()
