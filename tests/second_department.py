"""
Second department test for Demo 1: does the plan builder work for a department it has never seen?

Run:  .venv/bin/python tests/second_department.py

Builds a different FICTIONAL department (Lakeshore College) with:
  - different priorities and different vocabulary (facilities, sponsorship, name image and likeness)
  - ONLY a department file and a staff list, the way a new client usually starts
Then runs the normal Demo 1 command on it. The demo code itself is not touched.
"""

import subprocess
import sys
from datetime import date
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
DATA = ROOT / "data/lakeshore"
OUT = ROOT / "outputs/demo1_lakeshore"
DATA.mkdir(parents=True, exist_ok=True)
LABEL = "# FICTIONAL SAMPLE DATA. Second test department for the CK1 demonstrations. Not a real school.\n"


def save(df, name):
    with open(DATA / name, "w") as f:
        f.write(LABEL)
        df.to_csv(f, index=False)


save(pd.DataFrame([{
    "university": "Lakeshore College", "nickname": "Herons", "conference": "Northshore Athletic Conference",
    "division": "Division I", "enrollment": 9200, "sport_programs": 14,
    "current_fiscal_year": "July 1, 2027 to June 30, 2028", "prior_fiscal_year": "July 1, 2026 to June 30, 2027",
    "athletic_director": "Alicia Moreno"}]), "department.csv")

save(pd.DataFrame([
    ("L01", "Alicia Moreno", "Director of Athletics", "Leadership", "", 50, 46),
    ("L02", "Grant Okoye", "Deputy Director of Athletics", "Leadership", "L01", 45, 39),
    ("L03", "Renee Castillo", "Associate Director, Facilities and Operations", "Operations", "L02", 45, 38),
    ("L04", "Tomas Becker", "Assistant Director, Corporate Partnerships", "Revenue", "L01", 40, 47),
    ("L05", "Imani Shaw", "Director of Compliance", "Compliance", "L02", 40, 34),
    ("L06", "Wesley Tran", "Business Manager", "Finance", "L01", 40, 36),
], columns=["staff_id", "name", "title", "area", "reports_to", "available_hours_per_week",
            "committed_hours_per_week"]), "staff.csv")

D = date
LAKESHORE = {
    "Identity": [
        ["Department", "Lakeshore College Athletics (FICTIONAL SAMPLE DATA)"],
        ["Plan years", "July 1, 2027 to June 30, 2028"],
        ["Mission", "Lakeshore Athletics builds competitors, graduates and citizens who make the college proud."],
        ["Vision", "The most respected small Division I program in the Northshore Athletic Conference."],
        ["Core value 1", "Character first"],
        ["Core value 2", "Earn it every day"],
        ["Core value 3", "Community over self"],
    ],
    "Situation Review": [
        ["Strength", "Women's sports attendance grew 30 percent in two years.", "Evidence", "Game day attendance reports"],
        ["Weakness", "The arena needs $12 million in repairs over five years.", "Evidence", "2027 facilities assessment"],
        ["Weakness", "The name, image and likeness collective works separately from department strategy.", "Opinion", "Director of Athletics"],
        ["Opportunity", "Local companies have asked about naming rights and sponsorship.", "Opinion", "Corporate partner meetings"],
        ["Threat", "Two conference rivals are building new practice facilities.", "Evidence", "Conference capital reports"],
    ],
    "Priorities": [
        [1, "Fix and fund the arena", "Repairs are overdue and rivals are investing in facilities.", "Renee Castillo"],
        [2, "Grow corporate sponsorship", "Local companies want in, and sponsorship can fund the arena.", "Tomas Becker"],
        [3, "Align the name, image and likeness collective with the department", "Two plans for the same student-athletes is one plan too many.", "Alicia Moreno"],
    ],
    "Objectives": [
        ["1.1", 1, "Commit funding for arena repairs", "Renee Castillo", D(2028, 6, 30),
         "Repair dollars committed", "$0", "$12,000,000"],
        ["2.1", 2, "Sign new corporate sponsorship deals", "Tomas Becker", D(2028, 6, 30),
         "Sponsorship revenue", "$350,000", "$600,000"],
        ["2.2", 2, "Sell arena naming rights", "Tomas Becker", D(2028, 3, 31),
         "Naming rights agreement signed", "None", "Approved"],
        ["3.1", 3, "Sign a working agreement with the collective", "Imani Shaw", D(2027, 12, 15),
         "Agreement signed by both boards", "None", "Approved"],
    ],
    "Initiatives": [
        ["1.1.a", "1.1", "Capital campaign quiet phase with ten lead donors", "Alicia Moreno",
         D(2027, 8, 1), D(2028, 2, 28), 30000, "Ready to fund"],
        ["2.1.a", "2.1", "Sponsorship packages for women's sports", "Tomas Becker",
         D(2027, 7, 15), D(2027, 10, 31), 8000, "Pilot first"],
        ["3.1.a", "3.1", "Quarterly meeting between department and collective leaders", "Imani Shaw",
         D(2027, 7, 1), D(2027, 9, 30), 0, "Ready to fund"],
    ],
}

if __name__ == "__main__":
    import demo1_plan.build_intake as bi
    bi.STAFF = pd.read_csv(DATA / "staff.csv", comment="#")  # the dropdowns use THIS department's staff
    intake = DATA / "lakeshore_intake.xlsx"
    bi.build(intake, LAKESHORE)
    print(f"Built {intake.relative_to(ROOT)}\n")
    cmd = [sys.executable, str(ROOT / "demo1_plan/run_demo1.py"), "--intake", str(intake),
           "--data", str(DATA), "--out", str(OUT), "--approve", "auto"]
    sys.exit(subprocess.run(cmd).returncode)
