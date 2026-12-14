"""
Demo 1: Strategic Plan Builder (Stage 1, Set the Direction, of the CK1 Strategic Planning Intelligence Framework).

One command:
    .venv/bin/python demo1_plan/run_demo1.py
Options:
    --intake  path to the filled intake workbook (default: demo1_plan/ridgeview_intake.xlsx)
    --data    folder of the department's data files (default: data/sample)
    --out     where outputs go (default: outputs/demo1)
    --approve ask (prompt in the terminal) or auto (approve automatically for a recorded demo)

What happens:
    1. Read the intake and the department's data.
    2. Check that the intake tells the full story (story_checks.py).
    3. If anything required is missing, write the gap report and STOP. Nothing publishes.
    4. Otherwise, show the story gaps and data notes at the approval gate.
    5. On approval: build the strategic plan, the one-page summary, and the objectives
       export that Demo 2 reads. Every decision goes in the approval log.
"""

import argparse
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from common.approvals import gate  # noqa: E402
from common.framework import plan_approval, TOLERANCE_TEXT
from demo1_plan.plan_document import build_plan  # noqa: E402
from demo1_plan.story_checks import load_data, load_intake, run_checks  # noqa: E402


def write_gap_report(results, intake_name: str, out: Path) -> Path:
    lines = ["# Plan Readiness Report (FICTIONAL SAMPLE DATA)", "", f"Intake checked: {intake_name}", "",
             f"Plan readiness: **{results.checks_passed} of {results.checks_total} checks passed**", "",
             f"Must fix (required before the plan can publish): **{len(results.blockers)}**  ",
             f"Alignment gaps (a finding the plan does not answer, or a part of the plan that is not supported or resourced; leadership fixes or accepts): **{len(results.story_gaps)}**  ",
             f"Data checks (numbers that do not line up): **{len(results.data_notes)}**", ""]
    for title, group in (("Must fix", results.blockers), ("Alignment gaps", results.story_gaps),
                         ("Data checks", results.data_notes)):
        lines += [f"## {title}", ""]
        if not group:
            lines += ["None.", ""]
            continue
        for f in group:
            lines += [f"- **{f.area}, {f.item}:** {f.message}  ", f"  Fix: {f.fix}"]
        lines.append("")
    lines += ["## How the plan responds to each finding", "", "| Type | Point | Answered by |", "|---|---|---|"]
    lines += [f"| {r['Type']} | {r['Point']} | {r['Addressed by']} |" for r in results.story_map]
    lines += ["", "## Starting points checked against the data", "", f"Rule: {TOLERANCE_TEXT}", "",
              "| Objective | Intake says | Data says | Gap | Verdict |", "|---|---|---|---|---|"]
    lines += [f"| {r['Objective']} | {r['Claimed']} | {r['Data says']} | {r.get('Gap', '')} | {r['Verdict']} |" for r in results.data_checks]
    path = out / "plan_readiness_report.md"
    path.write_text("\n".join(lines))
    return path


def main() -> int:
    ap = argparse.ArgumentParser(description="Build a strategic plan from an intake workbook.")
    ap.add_argument("--intake", default=str(ROOT / "demo1_plan/ridgeview_intake.xlsx"))
    ap.add_argument("--data", default=str(ROOT / "data/sample"))
    ap.add_argument("--out", default=str(ROOT / "outputs/demo1"))
    ap.add_argument("--approve", choices=["ask", "auto"], default="ask")
    args = ap.parse_args()

    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    intake = load_intake(Path(args.intake))
    data = load_data(Path(args.data))
    approver = intake["identity"].get("Approver") or (
        data["department"]["athletic_director"].iloc[0] if data.get("department") is not None else "Director of Athletics")

    print(f"Reading {Path(args.intake).name} ...")
    results = run_checks(intake, data)
    report = write_gap_report(results, Path(args.intake).name, out)
    print(f"Plan readiness: {results.checks_passed} of {results.checks_total} checks passed")
    print(f"Must fix: {len(results.blockers)} | Alignment gaps: {len(results.story_gaps)} | Data checks: {len(results.data_notes)}")
    print(f"Readiness report: {report}")

    if results.blockers:
        print("\nPLAN NOT PUBLISHED. Fix these and run again:")
        for f in results.blockers:
            print(f"  - {f.item}: {f.message}")
        return 1

    summary = [f"Priorities: {len(intake['Priorities'])} | Objectives: {len(intake['Objectives'])}",
               f"Alignment gaps to accept or fix: {len(results.story_gaps)}"]
    summary += [f"  - {f.item}: {f.message}" for f in results.story_gaps]
    summary.append(f"Data checks for Finance: {len(results.data_notes)}")
    summary += [f"  - {f.item}: {f.message}" for f in results.data_notes]
    decision = gate("Approve the strategic plan", "\n".join(summary), out / "approval_log.csv", approver, args.approve,
                    as_of=plan_approval())
    if decision != "approve":
        print(f"\nDecision was '{decision}'. Plan not published. Update the intake and run again.")
        return 2

    approval = {"approver": approver, "when": plan_approval()}
    plan, summ = build_plan(intake, results, approval, out)

    # Hand off to Demo 2: one row per approved objective
    o = intake["Objectives"].merge(intake["Priorities"][["Priority number", "Priority"]], on="Priority number", how="left")
    o.to_csv(out / "objectives_export.csv", index=False)

    print(f"\nPUBLISHED:\n  {plan}\n  {summ}\n  {out / 'objectives_export.csv'}\n  {out / 'approval_log.csv'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
