"""
Builds the Demo 2 goals tracker workbook from the Demo 1 objectives export.

Run:  .venv/bin/python demo2_tracker/build_tracker.py
      (add --export path/to/objectives_export.csv for another department)

Writes demo2_tracker/goals_tracker.xlsx with:
  Start Here      instructions for owners
  Goals           one row per goal: owner, measure, starting point, target, due date, quarterly milestones
  Weekly Updates  the tab owners fill in every week (pale yellow cells)
  Status Rules    the Green / Yellow / Red rules in plain words (numbers come from status_rules.csv)

Client-facing rule: no abbreviations and no dashes in visible text.
"""

import argparse
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from demo2_tracker.tracker_core import GOAL_COLUMNS, QUARTER_ENDS, fmt, load_goals_from_demo1, load_rules  # noqa: E402

NAVY = PatternFill("solid", fgColor="1F3A5F")
INPUT = PatternFill("solid", fgColor="FFF8E1")
LOCKED = PatternFill("solid", fgColor="F2F4F7")
WHITE_BOLD = Font(bold=True, color="FFFFFF")
WRAP = Alignment(wrap_text=True, vertical="top")

UPDATE_COLUMNS = [("Week ending", 14), ("Goal number", 12), ("Owner", 20), ("Current value", 16),
                  ("Recovery plan", 50), ("Blocked", 10), ("Note", 50)]

START_HERE = [
    "GOALS TRACKER",
    "",
    "Every Friday, each owner adds one row per goal on the Weekly Updates tab. You never need to open any code.",
    "",
    "1. Week ending: the Friday date.",
    "2. Goal number: pick your goal from the list.",
    "3. Current value: where the measure stands today, as a plain number (1040000, not $1,040,000; 72, not 72 percent).",
    "   For a yes or no goal, such as a policy, enter how far along it is from 0 to 100.",
    "4. Recovery plan: only if you are behind. One sentence on what you will do and by when.",
    "5. Blocked: Yes if you cannot move forward without someone else. Say who in the Note.",
    "",
    "The script then colors every goal Green, Yellow or Red, lists what is overdue and writes the weekly status summary.",
    "Missing an update is not neutral: two weeks without one turns a goal Red.",
]


def header(ws, cols):
    for j, (h, w) in enumerate(cols, start=1):
        c = ws.cell(row=1, column=j, value=h)
        c.fill, c.font, c.alignment = NAVY, WHITE_BOLD, WRAP
        ws.column_dimensions[c.column_letter].width = w
    ws.freeze_panes = "A2"


def build(export_csv: Path, out: Path, updates: pd.DataFrame | None = None) -> Path:
    rules = load_rules()
    goals = load_goals_from_demo1(export_csv, rules["plan_start"])
    wb = Workbook()
    ws = wb.active
    ws.title = "Start Here"
    ws.column_dimensions["A"].width = 120
    for i, line in enumerate(START_HERE, start=1):
        c = ws.cell(row=i, column=1, value=line)
        c.alignment = WRAP
        if i == 1:
            c.font = Font(bold=True, size=14)

    # ---- Goals (built by the script from the approved plan) -----------
    g = wb.create_sheet("Goals")
    q_cols = [(f"Checkpoint {q.strftime('%B %-d, %Y')}", 18) for q in QUARTER_ENDS]
    widths = [12, 10, 30, 42, 18, 34, 14, 14, 14, 13, 13]
    header(g, list(zip(GOAL_COLUMNS, widths)) + q_cols)
    for i, goal in enumerate(goals, start=2):
        row = [goal.number, goal.priority_number, goal.priority, goal.goal, goal.owner, goal.measure, goal.unit,
               goal.start, goal.target, goal.start_date, goal.due]
        prev = goal.start_date
        for q in QUARTER_ENDS:
            if q < goal.due:
                row.append(fmt(goal.expected(q), goal.unit) if goal.start is not None else "Set after first update")
            elif prev < goal.due <= q:
                row.append(f"Target {fmt(goal.target, goal.unit)} due {goal.due.strftime('%B %-d')}")
            else:
                row.append("")
            prev = q
        for j, v in enumerate(row, start=1):
            c = g.cell(row=i, column=j, value=v)
            c.fill, c.alignment = LOCKED, WRAP
            if j in (10, 11):
                c.number_format = "mmmm d, yyyy"
            if j in (8, 9) and goal.unit == "dollars":
                c.number_format = "$#,##0"

    # ---- Weekly Updates (owners fill this in) --------------------------
    u = wb.create_sheet("Weekly Updates")
    header(u, UPDATE_COLUMNS)
    rows = [] if updates is None else updates[[c for c, _ in UPDATE_COLUMNS]].values.tolist()
    for i in range(max(len(rows), 60)):
        for j in range(len(UPDATE_COLUMNS)):
            c = u.cell(row=i + 2, column=j + 1)
            c.fill, c.alignment = INPUT, WRAP
            if i < len(rows) and rows[i][j] is not None and not (isinstance(rows[i][j], float) and pd.isna(rows[i][j])):
                c.value = rows[i][j]
            if j == 0:
                c.number_format = "mmmm d, yyyy"

    # ---- Status Rules (plain words) -------------------------------------
    s = wb.create_sheet("Status Rules")
    header(s, [("Color", 12), ("When", 100)])
    tol = int(rules["behind_tolerance"] * 100)
    for i, (color, when, fill) in enumerate([
        ("Green", f"On track: no more than {tol} percent of the full climb behind where the goal should be today.", "C6EFCE"),
        ("Yellow", "Behind pace, but the owner has written a recovery plan in the latest update.", "FFEB9C"),
        ("Red", f"Behind pace with no recovery plan, OR marked Blocked, OR no update for {rules['stale_weeks']} weeks.", "FFC7CE"),
    ], start=2):
        s.cell(row=i, column=1, value=color).fill = PatternFill("solid", fgColor=fill)
        s.cell(row=i, column=2, value=when).alignment = WRAP
    s.cell(row=6, column=1, value="Where the numbers live: demo2_tracker/status_rules.csv. Change them there; no code changes.")

    # ---- Dropdowns -------------------------------------------------------
    lists = wb.create_sheet("Lists")
    for i, goal in enumerate(goals, start=1):
        lists.cell(row=i, column=1, value=goal.number)
        lists.cell(row=i, column=2, value=goal.owner)
    lists.cell(row=1, column=3, value="Yes")
    lists.cell(row=2, column=3, value="No")
    lists.sheet_state = "hidden"
    for col, formula in (("B", f"Lists!$A$1:$A${len(goals)}"), ("C", f"Lists!$B$1:$B${len(goals)}"),
                         ("F", "Lists!$C$1:$C$2")):
        dv = DataValidation(type="list", formula1=formula, allow_blank=True)
        u.add_data_validation(dv)
        dv.add(f"{col}2:{col}1000")

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--export", default=str(ROOT / "outputs/demo1/objectives_export.csv"))
    ap.add_argument("--out", default=str(ROOT / "demo2_tracker/goals_tracker.xlsx"))
    a = ap.parse_args()
    print(f"Built {build(Path(a.export), Path(a.out))}")
