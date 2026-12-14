# SOP Log (case study Appendix A)

Add a row every time a finished part of the build creates a repeatable process.

| Date | Demo and part | Standard operating procedure | Steps written | Problem area |
|---|---|---|---|---|
| Dec 2, 2026 | Foundation: fictional department data | Build or refresh the department's sample data from one script | Yes (below) | Fragmented data |

## SOP 1: Build or refresh the department's data
1. Open the project folder.
2. Run `.venv/bin/python data/generate_department.py`.
3. Confirm the script reports 11 files in `data/sample`.
4. Read `PLANTED_PROBLEMS.txt` to know what the checks should catch.
5. Never edit the sample files by hand. Change the script and run it again, so the data can always be rebuilt.

| Dec 2, 2026 | Demo 1: intake workbook | Fill in the strategic plan intake | Yes (below) | Lack of strategy |

## SOP 2: Fill in the strategic plan intake (for the Director of Athletics or a designee)
1. Copy `demo1_plan/intake_template.xlsx` and rename it for your department.
2. Read the Start Here tab.
3. Fill in the pale yellow cells on Identity, Situation Review, Priorities, Objectives and Initiatives.
4. Pick owners and statuses from the dropdowns. Do not type names by hand.
5. Give every objective an owner, a due date and a measure. The plan will not publish without all three.
6. Mark every Situation Review point as evidence or opinion, and name the source.
7. Save the file and hand it to the plan builder (Demo 1 script).

| Dec 2, 2026 | Demo 1: plan builder | Check the intake and publish the strategic plan | Yes (below) | Lack of strategy; Fragmented data |

## SOP 3: Check the intake and publish the strategic plan
1. Save the completed intake workbook in `demo1_plan/`.
2. Run `.venv/bin/python demo1_plan/run_demo1.py --intake <your file>`.
3. Open `outputs/demo1/plan_readiness_report.md`.
4. If there are Blockers, the plan did not publish. Fix each one in the intake and run again.
5. Review the Story gaps and Data notes. Fix them, or decide to accept them.
6. At the approval gate, the Director of Athletics types approve, revise or reject and adds a note. The decision is logged.
7. On approval, send `strategic_plan.docx` and `plan_summary.docx` to senior staff. `objectives_export.csv` feeds the goals tracker (Demo 2).
8. Send every Data note to Finance before any of those figures are quoted.

## SOP 4: Run the plan builder for a new department (Dec 7, 2026)
1. Put the department's staff list (and any finance, ticketing or fundraising files) in its own data folder.
2. Build its intake with that staff list so the owner dropdowns match.
3. Run the plan builder pointed at the new intake and data folder.
4. Read the "How the plan responds" table. If a point the plan clearly answers shows "Not addressed", the topics list is missing that department's words: add them to topics.csv and run again.
Lesson: the first run on a second department produced 7 false alignment gaps from missing vocabulary. Moving the word list out of the code into topics.csv means the next department needs a spreadsheet edit, not a programmer.

## SOP 5: Weekly goals status (Demo 2, Dec 7, 2026)
1. After the plan is approved, build the tracker from the objectives export (one command).
2. Every Friday, each owner adds one row per goal: current value, a recovery plan if behind, Blocked yes or no.
3. Run the weekly status. The script colors each goal, lists what changed, what is Red and what is overdue.
4. The Director of Athletics approves the summary before it goes to senior staff (logged).
5. The progress export feeds the dashboard (Demo 3).
Lesson: the rule that mattered most was "no update for two weeks is Red." Without it, the overloaded owner from Demo 1 would have been judged on a seven-week-old number, and the summary would have blamed a missing recovery plan instead of the real problem: she stopped reporting.

## SOP 6: Monthly KPI dashboard (Demo 3, Dec 9, 2026)
1. At month end, Finance, Development and Ticketing save their exports (finance by month, fundraising by month, ticketing by event) to the department's `current_year` data folder.
2. Make sure the weekly goals status (Demo 2) has run for the latest week, so its progress export is current.
3. Run the dashboard. The script calculates every measure in `kpi_definitions.csv`, checks owner numbers against the systems and lists budget lines no goal covers.
4. Read "What needs attention" first. Each item names an owner.
5. At the approval gate, the Director of Athletics approves, revises or rejects. Until approved, the dashboard is marked DRAFT. The decision is logged.
6. On approval, send `kpi_brief.docx` to the President and senior staff and attach `kpi_dashboard.html`.
7. Owners reconcile every "Check" before the number is quoted anywhere, and report back at the next senior staff meeting.
8. For a new department: edit `linked_goal` in `kpi_definitions.csv` to that department's goal numbers (or leave it blank), and put owner roles, not names, in the owner column.
Lesson: the first version hardwired the sample school's goal numbers and staff names into the source checks. The second department test caught both: it would have compared arena funding to premium seating revenue and shown another school's staff. Moving the links and roles into the spreadsheet fixed it without code for the next school.
Addendum to SOP 5 (Dec 9, 2026): owners enter updates in the Google Sheet, not the local file. Before the weekly run, download the Sheet as Excel and run with `--tracker <download>`. Verified identical results.

## SOP 7: Run the whole system and prove it still works (Dec 9, 2026)
1. One command runs all three demos in order: `.venv/bin/python run_all.py`. It stops at each approval gate, and if any step is not approved nothing downstream runs.
2. After any change to a rule file, a template or the code, run `.venv/bin/python tests/test_all_demos.py`. It reruns everything for both fictional schools and checks that every planted problem is still caught (30 checks since December 13, 2026).
3. Only show a demo after the test prints "30 of 30 checks passed."
Lesson: closing Demo 1's avoidable gaps changed its plan text, and the full test confirmed Demos 2 and 3 still told the same story. Without it, every change means rereading three sets of outputs by hand.

| Dec 13, 2026 | All three demos: framework review | Make the numbers agree everywhere before anyone sees them | Yes (below) | Fragmented data |

## SOP 8: One tolerance rule and demonstration dates (Dec 13, 2026)
Trigger: the December 13 review found three numbers a Director of Athletics would catch.
1. Every comparison between a reported number and its source uses ONE rule, kept in one place (`common/framework.py`): within 1 percent of the source value matches; anything further is flagged and the gap is shown. Demo 1 (starting points) and Demo 3 (owner numbers against the systems) both read it. Never set a tolerance inside a single demo.
2. A number the readiness report says to confirm with Finance is never quoted anywhere else, including the plan's "Where last year left us" section. The plan shows both totals and says it is waiting on Finance.
3. A strength in the situation review must use the number the data shows (87.2 percent), not the goal (88 percent). A missed goal is not a strength.
4. Approvals are stamped with the date they would happen in the plan year (plan June 15, 2027; weekly status on the week it covers; dashboard four days after its data), labeled "demonstration run". The real date the script ran stays in the log's separate audit column.
5. Every file carries the final name, "CK1 Strategic Planning Intelligence Framework".
6. Run the full test (SOP 7). Seven new checks guard these fixes.
Lesson: the 5 percent rule in Demo 1 and the 3 percent rule in Demo 3 each looked reasonable alone. Together they let an owner's 88.4 percent pass as "Matches" against 87.2 percent while a smaller football gap was flagged. Tightening to one rule surfaced the graduation disagreement as a real reconciliation item, which is the job the dashboard exists to do. Changing a starting point also moved the premium seating projection, so the sample finance export was re-tied to the owner's projection to keep the "Green on the tracker, Red against budget" explanation honest.
