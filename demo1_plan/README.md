# Demo 1: Strategic Plan Builder (FICTIONAL SAMPLE DATA)

**What it does:** turns a filled-in intake workbook into a finished strategic plan, a one-page summary and an objectives file for the goals tracker. It refuses to publish until the plan tells a complete story.

**Who it is for:** a Director of Athletics and senior staff. They only touch the spreadsheet.

## Run it
```
.venv/bin/python demo1_plan/build_intake.py          # (re)build the intake workbooks
.venv/bin/python demo1_plan/run_demo1.py             # run on the sample intake (stops on gaps)
.venv/bin/python demo1_plan/run_demo1.py --intake demo1_plan/ridgeview_intake_fixed.xlsx
```
Add `--approve auto` to skip the prompt for a recorded demonstration.

## What it checks
| Kind | Examples | Effect |
|---|---|---|
| Must fix | Objective with no owner, due date or measure; fewer than three priorities | Plan will not publish |
| Alignment gap | A weakness or threat nothing in the plan answers; a priority backed only by opinion; an objective with no initiative; an owner with no hours left; a target you cannot hit or miss | Shown at the approval gate; leadership fixes or accepts |
| Data check | A starting point that does not match the data; a source total that does not match its detail rows | Flagged for Finance |

The story checks read the qualitative text by tagging each line with topics (the word list in `topics.csv`) and following the thread from Situation Review to Priorities to Objectives to Initiatives to Owners. Add words to `topics.csv` to teach it new language.

## Outputs (`outputs/demo1/`)
`plan_readiness_report.md`, `strategic_plan.docx`, `plan_summary.docx`, `objectives_export.csv` (Demo 2 reads this), `approval_log.csv`.

## Ground rules
The script drafts; the Director of Athletics approves (logged). Fictional data only. No live connections. Never invents a number: anything without data is marked "Not checked."

## Using it for another department (tested Dec 7, 2026)
- `tests/second_department.py` builds a second fictional department (Lakeshore College) with different priorities and only a department file and a staff list, then runs the normal command. Result: 50 of 53 checks passed, 0 must fix, 3 real alignment gaps (an opinion-only priority, an objective with no initiative, an overloaded owner).
- New vocabulary goes in `demo1_plan/topics.csv` (one row per topic, words separated by semicolons). The first Lakeshore run showed 7 false gaps because words like arena, sponsorship and collective were missing; adding them to the topics list fixed it with no program changes.
- A leader can type "None" as a starting point; it is read as an answer, not a blank.
- Workflow and flowchart: `.venv/bin/python demo1_plan/workflow_doc.py` writes `outputs/demo1/demo1_workflow.docx` and `demo1_flowchart.png`.
