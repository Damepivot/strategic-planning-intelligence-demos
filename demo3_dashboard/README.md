# Demo 3: KPI Dashboard (FICTIONAL SAMPLE DATA)

**What it does:** reads the goals tracker export from Demo 2 and the department's own systems (finance, fundraising, ticketing, student-athlete records, staff list), calculates every measure in `kpi_definitions.csv`, checks the numbers goal owners report against the systems, lists anything off budget that no goal is watching, and publishes a one-page dashboard and a brief for the President and senior staff once the Director of Athletics approves.

**Who it is for:** the Director of Athletics and senior staff once a month. Nobody types numbers into it: it reads what Demo 2 and the systems already hold.

## Run it
```
.venv/bin/python demo3_dashboard/simulate_source_data.py   # sample systems for July to September 2027
.venv/bin/python demo3_dashboard/build_dashboard.py        # monthly run (prompts at the approval gate)
.venv/bin/python tests/second_department_demo3.py           # same code, a second department
```
Add `--approve auto` to skip the prompt for a recorded demonstration.

## What lives in spreadsheets, not code
| File | What a department changes there |
|---|---|
| `kpi_definitions.csv` | The measures, their thresholds for Green and Yellow, which plan goal each one checks (`linked_goal`), and the owner's role |
| `dashboard_rules.csv` | How far an owner's number can be from the system before it is flagged (3 percent), when a source is stale (45 days), and how far off budget a line must be to be listed even when no goal covers it (5 percent) |

A new department edits `linked_goal` to point at its own goal numbers, or leaves it blank. The second department test does exactly that.

## What the sample month shows (through October 1, 2027)
| Problem | Planted where | How the dashboard shows it |
|---|---|---|
| Football attendance: owner reports 73.5 percent, ticketing system shows 70.1 percent | `current_year/ticketing_events.csv` | Red measure plus "the two numbers do not agree, reconcile before either is quoted" |
| Active donors falling while the owner (Hannah Cho) has stopped reporting | Demo 2 storyline plus `current_year/fundraising_monthly.csv` | Red measure; the system number is called "the only current number"; chart shows owner reports drifting above the system |
| Premium seating is Green in the tracker but 15 percent under budget | Demo 2 goal design | Red measure with the reason the two disagree: the goal measures recovery, the measure is against budget |
| Team Travel 15 percent over budget, in no goal | `current_year/finance_monthly.csv` | Listed under "No goal in the plan covers it" and shown as a red bar |
| Two September 30 checkpoints missed | Demo 2 | Red measure naming both owners |

## Outputs (`outputs/demo3/`)
`kpi_dashboard.html` (one file, opens in any browser; DRAFT banner until approved), `kpi_brief.docx` (one page for the President), `kpi_history.csv` (one row per measure per run, so next month can show trends), `approval_log.csv`.

## How the three demos connect
Demo 1 `objectives_export.csv` → Demo 2 builds the tracker from it → Demo 2 `progress_export.csv` → Demo 3 reads it with the systems → the dashboard. Each step has its own approval gate.
