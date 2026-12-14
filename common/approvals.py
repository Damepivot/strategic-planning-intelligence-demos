"""
Approval gates: the script drafts, the Director of Athletics decides.

Every gate pauses, shows what is being approved, and records the decision
(approve, revise or reject) in an approval log. Nothing moves past a gate on its own.
"""

import csv
from datetime import datetime
from pathlib import Path

DECISIONS = ("approve", "revise", "reject")


def gate(name: str, summary: str, log_path: Path, approver: str, mode: str = "ask", as_of: str = "") -> str:
    """Pause for a decision. mode='ask' prompts in the terminal; mode='auto' approves (for recorded demos).
    as_of: the demonstration date of the decision (logged so no approval predates its data);
    the real date the script ran is kept in a separate column for the audit trail."""
    print("\n" + "=" * 70)
    print(f"APPROVAL GATE: {name}")
    print(f"Approver: {approver}")
    print("=" * 70)
    print(summary)
    print("-" * 70)

    if mode == "auto":
        decision, note = "approve", "Approved automatically for the demonstration run"
        print(f"Decision: {decision} ({note})")
    else:
        decision = ""
        while decision not in DECISIONS:
            decision = input("Decision (approve / revise / reject): ").strip().lower()
        note = input("Note for the log (optional): ").strip()

    log_path.parent.mkdir(parents=True, exist_ok=True)
    new = not log_path.exists()
    with open(log_path, "a", newline="") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["decision_date", "gate", "approver", "decision", "note", "script_run_on"])
        w.writerow([as_of or datetime.now().strftime("%B %-d, %Y"), name, approver, decision, note,
                    datetime.now().strftime("%Y-%m-%d %H:%M")])
    return decision
