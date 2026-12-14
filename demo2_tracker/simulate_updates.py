"""
Simulates the first quarter of weekly owner updates (July 9 to October 1, 2027) for Ridgeview State.

Run:  .venv/bin/python demo2_tracker/simulate_updates.py
Writes demo2_tracker/ridgeview_goals_tracker_q1.xlsx: the same tracker, with 13 weeks of updates filled in.

FICTIONAL SAMPLE DATA. Each goal follows a storyline so the status rules have something to catch:
  1.1 Premium seating     falls behind in August, owner adds a recovery plan (Yellow), recovers by late September
  1.2 Football attendance steady, slightly ahead (Green)
  2.1 Active donors       Hannah Cho (the owner Demo 1 flagged at 52 of 40 hours) stops updating in August (Red)
  2.2 Donor renewal rate  no starting point in the plan; the first real update sets it
  3.1 Allocation policy   blocked two weeks waiting on legal review, then behind with a plan; misses the September 30 checkpoint
  4.1 Graduation rate     a "hold the line" goal that stays at or above 88 percent
  4.2 Career program      zero until the program launches August 13, with a plan explaining why, then runs ahead
"""

import sys
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from demo2_tracker.build_tracker import build  # noqa: E402
from demo2_tracker.tracker_core import load_goals_from_demo1, load_rules  # noqa: E402

WEEKS = [date(2027, 7, 9) + timedelta(weeks=i) for i in range(13)]  # Fridays, July 9 to October 1


def rows():
    rules = load_rules()
    goals = {g.number: g for g in load_goals_from_demo1(ROOT / "outputs/demo1/objectives_export.csv", rules["plan_start"])}
    out = []

    def add(num, w, value, plan="", blocked="No", note=""):
        out.append({"Week ending": WEEKS[w - 1], "Goal number": num, "Owner": goals[num].owner,
                    "Current value": value, "Recovery plan": plan, "Blocked": blocked, "Note": note})

    # 1.1 Premium seating revenue (projected for the year)
    g = goals["1.1"]
    climb = g.target - g.start
    dev = {1: .01, 2: .01, 3: .01, 4: .01, 5: -.03, 6: -.04, 7: -.09, 8: -.10, 9: -.09, 10: -.07, 11: -.06, 12: -.03, 13: -.02}
    plan_11 = "Loyalty tier offer to 40 lapsed suite holders, calls done by September 10."
    for w in range(1, 14):
        v = round((g.expected(WEEKS[w - 1]) + dev[w] * climb) / 100) * 100
        add("1.1", w, v, plan=plan_11 if 8 <= w <= 11 else "",
            note="Two suite renewals slipped to next year." if w == 7 else "")

    # 1.2 Football attendance (percent of capacity sold, season tickets plus single games on sale)
    g = goals["1.2"]
    for w in range(1, 14):
        add("1.2", w, round((g.expected(WEEKS[w - 1]) + 0.02 * (g.target - g.start)) * 2) / 2)

    # 2.1 Active donors: Hannah Cho updates for six weeks, then goes quiet
    g = goals["2.1"]
    for w in range(1, 7):
        add("2.1", w, round(g.expected(WEEKS[w - 1]) - (0.02 if w < 5 else 0.04) * (g.target - g.start)))

    # 2.2 Donor renewal rate: no starting point in the plan
    g = goals["2.2"]
    add("2.2", 1, None, note="Renewal report from Advancement not ready yet.")
    for w in range(2, 14):
        add("2.2", w, round(61 + (g.target - 61) * (WEEKS[w - 1] - WEEKS[1]).days / (g.due - WEEKS[1]).days + 0.3, 1))

    # 3.1 Allocation policy (percent complete), due October 31
    g = goals["3.1"]
    value = 0
    for w in range(1, 14):
        if w <= 8:
            value = round(g.expected(WEEKS[w - 1]))
            add("3.1", w, value)
        elif w in (9, 10):
            add("3.1", w, value, blocked="Yes", note="Waiting on general counsel to review the allocation model")
        else:
            value += 3
            add("3.1", w, value, plan="Counsel review done. Two extra working sessions with head coaches the week of September 20.")

    # 4.1 Graduation success rate: hold at 88 percent or higher
    for w in range(1, 14):
        add("4.1", w, 88.4 if w >= 11 else 88.0, note="Fall cohort data received." if w == 11 else "")

    # 4.2 Career readiness program: launches August 13 (week 6)
    g = goals["4.2"]
    launch_plan = "Program launches August 13 with the fall semester; enrollment opens that week."
    for w in range(1, 14):
        if w < 6:
            add("4.2", w, 0, plan=launch_plan)
        elif w in (6, 7):
            add("4.2", w, 8 if w == 6 else 15, plan="Enrollment opened August 13. First cohort signing up now; second cohort opens September 1.")
        else:
            add("4.2", w, min(round((w - 5) * 7.5), g.target))
    return pd.DataFrame(out).sort_values(["Week ending", "Goal number"]).reset_index(drop=True)


if __name__ == "__main__":
    df = rows()
    path = build(ROOT / "outputs/demo1/objectives_export.csv", ROOT / "demo2_tracker/ridgeview_goals_tracker_q1.xlsx", df)
    print(f"Built {path} with {len(df)} weekly updates ({WEEKS[0]} to {WEEKS[-1]})")
