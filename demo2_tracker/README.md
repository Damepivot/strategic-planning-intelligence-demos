# Demo 2: Annual Goals Tracker (FICTIONAL SAMPLE DATA)

**What it does:** turns the approved strategic plan (Demo 1's `objectives_export.csv`) into a year of goals with owners, quarterly checkpoints and a weekly Green / Yellow / Red status, then writes a one-page weekly summary for senior staff and a progress file for the Demo 3 dashboard.

**Who it is for:** goal owners fill in one row per goal each Friday on the Weekly Updates tab. The Director of Athletics approves the summary before it goes out. Nobody touches code.

## Run it
```
.venv/bin/python demo2_tracker/build_tracker.py        # blank tracker from the Demo 1 export
.venv/bin/python demo2_tracker/simulate_updates.py     # sample tracker with 13 weeks of updates (July 9 to October 1, 2027)
.venv/bin/python demo2_tracker/run_demo2.py            # weekly run on the latest week
.venv/bin/python demo2_tracker/run_demo2.py --week 2027-08-20
```
Add `--approve auto` to skip the prompt for a recorded demonstration.

## Status rules (numbers in `status_rules.csv`, not in code)
| Color | When |
|---|---|
| Green | Within 5 percent of the full climb of where the goal should be today |
| Yellow | Behind, but the latest update has a recovery plan |
| Red | Behind with no plan, OR marked Blocked, OR no update for 2 weeks |

"Where the goal should be" is a straight line from the starting point (July 1) to the target on the due date. Hold-the-line goals (starting point equals target) are behind only if they drop below the target. A goal with no starting point in the plan takes its first real update as the starting point. A missing update is never treated as good news.

## What the sample quarter shows
| Goal | Storyline | What the tracker does |
|---|---|---|
| 1.1 Premium seating | Falls behind in August | Red with no plan, Yellow once the owner adds one, Green after recovery |
| 2.1 Active donors | Owner (Hannah Cho, flagged in Demo 1 at 52 of 40 hours) stops updating | Red for no update, plus a missed September 30 checkpoint |
| 2.2 Donor renewal rate | No starting point in the plan | Red until the first value arrives, then on track |
| 3.1 Allocation policy | Blocked two weeks on legal review | Red while blocked, Yellow with a plan, missed September 30 checkpoint |
| 4.2 Career program | Zero until an August launch | Yellow with a launch plan, then ahead of pace |

## Outputs (`outputs/demo2/`)
`weekly_status_<date>.docx` and `.md` (counts, what changed, Red follow-ups, overdue, every goal, roll-ups by priority and owner), `progress_export.csv` (every goal, every week: Demo 3 reads this), `approval_log.csv`.

## Owners type in the Google Sheet
The tracker lives in Google Drive as a Sheet ("CK1 Demo 2: Ridgeview Goals Tracker, First Quarter (Fictional)"). Owners add their Friday rows there. At the weekly run, download it (File, Download, Microsoft Excel) and point `--tracker` at the download. Tested December 9, 2026: the Drive copy produced exactly the same 91 rows, colors and overdue checkpoints as the local file.
