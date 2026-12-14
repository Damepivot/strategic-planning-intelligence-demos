# Strategic Planning Intelligence: three connected demonstrations

**All data is fictional.** Ridgeview State University and Lakeshore College are invented departments built to test the system. No real school, staff member or result appears anywhere.

## The problem
Most athletic departments don't have a technology problem. They have a direction, data, process and people problem that technology makes visible: plans with no owners, numbers that disagree between offices, procedures that live in people's heads, and tools nobody connects.

## What this is
Three Python tools that run as one chain, each answering one question, with a person approving every step:

| Demo | Question it answers | What it does |
|---|---|---|
| 1. Strategic plan builder | Where are we going, and who owns it? | Checks a planning intake (Excel), refuses to publish until every objective has an owner, a date and a measure, flags weaknesses the plan ignores, overloaded owners and numbers that don't match the department's data, then publishes the plan. |
| 2. Weekly goals tracker | Is each goal on pace this week? | Turns the approved plan into a weekly tracker. Green on pace, Yellow behind with a recovery plan, Red behind with no plan, blocked, or no update for two weeks. |
| 3. KPI dashboard | Can we trust the numbers we report? | Checks every owner-reported number against the finance, fundraising, ticketing and student-athlete systems under one tolerance rule (within 1 percent), flags budget lines no goal covers, and publishes a monthly page for the President. |

## Design principles
1. **Test the system, not just the tools.** Problems are planted in the fictional data; a demo only counts if the system catches them.
2. **Rules live in spreadsheets, not code.** Thresholds, word lists and KPI definitions are CSV files a department can edit.
3. **Fail closed.** Missing owners block publishing, silence turns a goal Red, a missing data source shows "Not connected" instead of a guess.
4. **A human approves every step**, and every decision is logged.
5. **Explainable over clever.** No model makes judgments; every flag traces to a readable rule, and data stays on the department's machine.

## Run it
```
python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
.venv/bin/python run_all.py                 # stops at each approval gate
.venv/bin/python run_all.py --approve auto  # recorded demonstration
.venv/bin/python tests/test_all_demos.py    # 30 regression checks across both fictional schools
```

## What it does not prove
No real department has used it, and no time or money saved has been measured. A real rollout would need IT, security and legal review, a data governance policy and named owners.

Built by Demilade Adelekun.
