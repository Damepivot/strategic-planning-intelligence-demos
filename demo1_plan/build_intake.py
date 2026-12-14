"""
Builds the Demo 1 intake workbook: the form a Director of Athletics fills in.

Run:  .venv/bin/python demo1_plan/build_intake.py

Makes two files in demo1_plan/:
  intake_template.xlsx   blank, ready for any department
  ridgeview_intake.xlsx  filled in for the fictional Ridgeview State University,
                         with three gaps left ON PURPOSE for the checker to catch

Client-facing rule: no abbreviations and no dashes in the visible text.
"""

from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

HERE = Path(__file__).parent
STAFF = pd.read_csv(HERE.parent / "data/sample/staff.csv", comment="#")

NAVY = PatternFill("solid", fgColor="1F3A5F")
INPUT = PatternFill("solid", fgColor="FFF8E1")  # pale yellow = cells the leader fills in
WHITE_BOLD = Font(bold=True, color="FFFFFF")
WRAP = Alignment(wrap_text=True, vertical="top")

# Each tab: (name, [(column header, width)])
TABS = {
    "Identity": [("Field", 26), ("Your answer", 90)],
    "Situation Review": [("Type", 16), ("Point", 60), ("Evidence or opinion", 20), ("Source", 40)],
    "Priorities": [("Priority number", 16), ("Priority", 40), ("Why it matters", 60), ("Executive sponsor", 26)],
    "Objectives": [("Objective number", 18), ("Priority number", 16), ("Objective", 50), ("Owner", 24),
                   ("Due date", 14), ("Measure", 34), ("Starting point", 16), ("Target", 16)],
    "Initiatives": [("Initiative number", 18), ("Objective number", 18), ("Initiative", 50), ("Owner", 24),
                    ("Start", 14), ("Finish", 14), ("Budget", 14), ("Validation status", 20)],
}
IDENTITY_FIELDS = ["Department", "Plan years", "Mission", "Vision", "Core value 1", "Core value 2",
                   "Core value 3", "Core value 4"]

INSTRUCTIONS = [
    "STRATEGIC PLAN INTAKE",
    "",
    "Fill in the pale yellow cells on each tab. You never need to open or change any code.",
    "",
    "1. Identity: your department, plan years, mission, vision and core values.",
    "2. Situation Review: your strengths, weaknesses, opportunities and threats. Mark each point as evidence (backed by data) or opinion, and name the source.",
    "3. Priorities: three to five big priorities for the year.",
    "4. Objectives: under each priority, what will be achieved. Every objective needs an owner, a due date and a measure, or the plan will not publish.",
    "5. Initiatives: the projects that deliver each objective. New ideas are marked Pilot first before full funding.",
    "",
    "When you are done, save the file and run the plan builder. It will list anything missing before it builds your plan.",
]


def build(path: Path, data: dict | None) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Start Here"
    ws.column_dimensions["A"].width = 120
    for i, line in enumerate(INSTRUCTIONS, start=1):
        c = ws.cell(row=i, column=1, value=line)
        c.alignment = WRAP
        if i == 1:
            c.font = Font(bold=True, size=14)

    # A hidden list of staff names feeds the Owner dropdowns
    lists = wb.create_sheet("Lists")
    for i, name in enumerate(STAFF["name"], start=1):
        lists.cell(row=i, column=1, value=name)
    for i, v in enumerate(["Strength", "Weakness", "Opportunity", "Threat"], start=1):
        lists.cell(row=i, column=2, value=v)
    for i, v in enumerate(["Evidence", "Opinion"], start=1):
        lists.cell(row=i, column=3, value=v)
    for i, v in enumerate(["Pilot first", "Ready to fund"], start=1):
        lists.cell(row=i, column=4, value=v)
    lists.sheet_state = "hidden"
    n_staff = len(STAFF)

    for tab, cols in TABS.items():
        ws = wb.create_sheet(tab)
        for j, (header, width) in enumerate(cols, start=1):
            c = ws.cell(row=1, column=j, value=header)
            c.fill, c.font, c.alignment = NAVY, WHITE_BOLD, WRAP
            ws.column_dimensions[c.column_letter].width = width
        ws.freeze_panes = "A2"

        rows = (data or {}).get(tab, [])
        n_rows = max(len(rows), 12 if tab != "Identity" else len(IDENTITY_FIELDS))
        for i in range(n_rows):
            for j in range(len(cols)):
                c = ws.cell(row=i + 2, column=j + 1)
                c.fill, c.alignment = INPUT, WRAP
                if i < len(rows) and j < len(rows[i]) and rows[i][j] is not None:
                    c.value = rows[i][j]
                if isinstance(c.value, date):
                    c.number_format = "mmmm d, yyyy"
                if tab in ("Initiatives",) and cols[j][0] == "Budget":
                    c.number_format = "$#,##0"
        if tab == "Identity" and not rows:
            for i, f in enumerate(IDENTITY_FIELDS):
                ws.cell(row=i + 2, column=1, value=f)

        # Dropdowns so leaders pick from a list instead of typing
        def dropdown(col_name: str, formula: str) -> None:
            col = [h for h, _ in cols].index(col_name) + 1
            letter = ws.cell(row=1, column=col).column_letter
            dv = DataValidation(type="list", formula1=formula, allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(f"{letter}2:{letter}200")

        if tab in ("Objectives", "Initiatives"):
            dropdown("Owner", f"Lists!$A$1:$A${n_staff}")
        if tab == "Priorities":
            dropdown("Executive sponsor", f"Lists!$A$1:$A${n_staff}")
        if tab == "Situation Review":
            dropdown("Type", "Lists!$B$1:$B$4")
            dropdown("Evidence or opinion", "Lists!$C$1:$C$2")
        if tab == "Initiatives":
            dropdown("Validation status", "Lists!$D$1:$D$2")

    wb.move_sheet("Lists", offset=len(wb.sheetnames))
    wb.save(path)


# ---------------------------------------------------------------------------
# Ridgeview State's answers (fictional). Three gaps are left ON PURPOSE:
#   Objective 2.2 has no owner, Objective 3.1 has no due date, Objective 4.2 has no measure.
# ---------------------------------------------------------------------------
D = date
RIDGEVIEW = {
    "Identity": [
        ["Department", "Ridgeview State University Athletics (FICTIONAL SAMPLE DATA)"],
        ["Plan years", "July 1, 2027 to June 30, 2028"],
        ["Mission", "Ridgeview State Athletics develops student-athletes who compete for championships, "
                    "graduate with purpose and represent the university with integrity."],
        ["Vision", "To be the model Division I program in the Summit Valley Conference, on the field, "
                   "in the classroom and in the community."],
        ["Core value 1", "Integrity in every decision"],
        ["Core value 2", "Student-athletes first"],
        ["Core value 3", "Compete to win"],
        ["Core value 4", "One department, one budget"],
    ],
    "Situation Review": [
        ["Strength", "Graduation success rate of 88 percent, in line with or above most peers.",
         "Evidence", "student_athlete_aggregate.csv, peers.csv"],
        ["Strength", "Media rights and conference distribution came in on budget.",
         "Evidence", "finance_monthly.csv"],
        ["Weakness", "Premium seating revenue ran about 20 percent under budget all year.",
         "Evidence", "finance_monthly.csv"],
        ["Weakness", "Active donors stayed near 3,100 to 3,400, short of the 3,600 goal.",
         "Evidence", "fundraising_monthly.csv, prior_plan.csv"],
        ["Weakness", "Development staff are stretched across too many projects.",
         "Opinion", "Senior staff discussion"],
        ["Opportunity", "Football attendance trails two peers, so there is room to grow ticket revenue.",
         "Evidence", "peers.csv, ticketing_events.csv"],
        ["Opportunity", "Year two of revenue sharing rewards departments that plan allocation early.",
         "Opinion", "Director of Athletics"],
        ["Threat", "Institutional support may tighten as the university budget faces pressure.",
         "Opinion", "University budget office briefing"],
    ],
    "Priorities": [
        [1, "Grow premium and ticket revenue", "Premium seating missed budget by about 20 percent, and attendance trails peers.", "Marcus Bell"],
        [2, "Rebuild annual giving", "Donor counts missed last year's goal and fund every other priority.", "Marcus Bell"],
        [3, "Plan revenue sharing on purpose", "Year two allocation decisions shape every roster.", "Dana Okafor"],
        [4, "Protect the student-athlete experience", "Graduation success is a strength worth defending.", "Priya Desai"],
    ],
    "Objectives": [
        ["1.1", 1, "Raise premium seating revenue back to budget", "Luis Romero", D(2028, 6, 30),
         "Premium seating revenue", "$1,040,000", "$1,300,000"],
        ["1.2", 1, "Raise average football attendance", "Jordan Fields", D(2028, 1, 31),
         "Percent of football capacity sold", "70 percent", "78 percent"],
        ["2.1", 2, "Grow active donors", "Hannah Cho", D(2028, 6, 30),
         "Active donors", "3,250", "3,600"],
        ["2.2", 2, "Raise donor renewal rate", None, D(2028, 6, 30),  # GAP: no owner
         "Percent of last year's donors who give again", "To be set", "70 percent"],
        ["3.1", 3, "Approve a revenue sharing allocation policy by sport", "Dana Okafor", None,  # GAP: no due date
         "Policy approved by the Director of Athletics", "No policy", "Approved"],
        ["4.1", 4, "Keep the graduation success rate at or above 88 percent", "Terrence Ward", D(2028, 6, 30),
         "Department graduation success rate", "88 percent", "88 percent or higher"],
        ["4.2", 4, "Launch a career readiness program for student-athletes", "Terrence Ward", D(2028, 3, 31),
         None, None, None],  # GAP: no measure
    ],
    "Initiatives": [
        ["1.1.a", "1.1", "Premium seating renewal campaign with a loyalty tier", "Luis Romero",
         D(2027, 8, 1), D(2027, 11, 30), 40000, "Ready to fund"],
        ["1.2.a", "1.2", "Student section and family pricing at three football games", "Jordan Fields",
         D(2027, 8, 15), D(2027, 11, 30), 25000, "Pilot first"],
        ["2.1.a", "2.1", "First time donor campaign tied to the basketball season", "Hannah Cho",
         D(2027, 11, 1), D(2028, 3, 31), 15000, "Pilot first"],
        ["3.1.a", "3.1", "Allocation model built with each head coach", "Dana Okafor",
         D(2027, 7, 15), D(2027, 10, 31), 0, "Ready to fund"],
    ],
}

# The same intake after the leader fixes the three required gaps (for the "run it again" step)
import copy
FIXED = copy.deepcopy(RIDGEVIEW)
for row in FIXED["Objectives"]:
    if row[0] == "2.2":
        row[3] = "Marcus Bell"
    if row[0] == "3.1":
        row[4] = D(2027, 10, 31)
    if row[0] == "4.2":
        row[5], row[6], row[7] = "Student-athletes who complete the program", "0", "150"

if __name__ == "__main__":
    build(HERE / "intake_template.xlsx", None)
    build(HERE / "ridgeview_intake.xlsx", RIDGEVIEW)
    build(HERE / "ridgeview_intake_fixed.xlsx", FIXED)
    print("Built intake_template.xlsx, ridgeview_intake.xlsx and ridgeview_intake_fixed.xlsx")
    print("Gaps left on purpose: 2.2 no owner, 3.1 no due date, 4.2 no measure")
