"""
Shared logic for Demo 2: reading goals from Demo 1, quarterly milestones, and the status rules.

Status rules (the numbers live in status_rules.csv, not in this file):
  Green   on track: within the tolerance of where the goal should be by now
  Yellow  behind, but the owner has entered a recovery plan
  Red     behind with no recovery plan, OR blocked, OR no update for too many weeks
An update that never arrives is treated as a problem, never as "no news is good news".
"""

import re
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd

HERE = Path(__file__).parent
QUARTER_ENDS = [date(2027, 9, 30), date(2027, 12, 31), date(2028, 3, 31), date(2028, 6, 30)]
YES_NO_TARGETS = ("approved", "complete", "completed", "launched", "signed")


def load_rules(path: Path = HERE / "status_rules.csv") -> dict:
    df = pd.read_csv(path)
    r = dict(zip(df["rule"], df["value"]))
    return {"behind_tolerance": float(r["behind_tolerance"]), "stale_weeks": int(float(r["stale_weeks"])),
            "plan_start": pd.Timestamp(r["plan_start"]).date()}


def first_number(text):
    m = re.search(r"\d[\d,]*\.?\d*", str(text or ""))
    return float(m.group().replace(",", "")) if m else None


def to_date(v):
    if v is None or (isinstance(v, float) and pd.isna(v)) or v == "":
        return None
    return pd.Timestamp(v).date()


@dataclass
class Goal:
    number: str
    priority_number: str
    priority: str
    goal: str
    owner: str
    measure: str
    unit: str            # dollars | percent | count | percent complete
    start: float | None  # None = starting point not set yet (set by the first update)
    target: float
    start_date: date
    due: date

    def expected(self, on: date, start: float | None = None, start_date: date | None = None) -> float | None:
        """Where the goal should be on a given day, on a straight line from start to target."""
        s = self.start if start is None else start
        sd = self.start_date if start_date is None else start_date
        if s is None:
            return None
        if on <= sd:
            return s
        if on >= self.due:
            return self.target
        frac = (on - sd).days / max((self.due - sd).days, 1)
        return s + (self.target - s) * frac

    def milestones(self) -> list[tuple[date, float | None]]:
        """Quarter-end checkpoints up to the due date, then the due date itself."""
        out = [(q, self.expected(q)) for q in QUARTER_ENDS if q < self.due]
        out.append((self.due, self.target))
        return out


def parse_goal(row, plan_start: date) -> Goal:
    start_raw, target_raw = str(row["Starting point"] or ""), str(row["Target"] or "")
    if target_raw.strip().lower() in YES_NO_TARGETS:
        unit, start, target = "percent complete", 0.0, 100.0
    else:
        unit = "dollars" if "$" in target_raw else ("percent" if "percent" in target_raw.lower() else "count")
        start, target = first_number(start_raw), first_number(target_raw)
    return Goal(number=str(row["Objective number"]), priority_number=str(row["Priority number"]),
                priority=row["Priority"], goal=row["Objective"], owner=row["Owner"], measure=row["Measure"],
                unit=unit, start=start, target=target, start_date=plan_start, due=to_date(row["Due date"]))


def load_goals_from_demo1(export_csv: Path, plan_start: date) -> list[Goal]:
    df = pd.read_csv(export_csv, dtype=str)
    df = df.where(pd.notna(df), None)
    return [parse_goal(r, plan_start) for _, r in df.iterrows()]


def fmt(v, unit) -> str:
    if v is None:
        return "not set"
    if unit == "dollars":
        return f"${v:,.0f}"
    if unit in ("percent", "percent complete"):
        return f"{v:.1f} percent" if v % 1 else f"{v:.0f} percent"
    return f"{v:,.0f}"


def assess(goal: Goal, updates: pd.DataFrame, as_of: date, rules: dict) -> dict:
    """Apply the status rules to one goal as of one day. `updates` holds only this goal's rows."""
    u = updates[updates["Week ending"] <= as_of].sort_values("Week ending")
    notes = [str(n) for n in u["Note"] if n] if "Note" in u else []
    u = u[u["Current value"].notna()]
    if u.empty:
        why = f"No value entered yet. Owner's note: {notes[-1]}" if notes else "No update has ever been entered."
        return {"status": "Red", "reason": why, "current": None, "expected": None,
                "last_update": None, "plan": "", "blocked": False}

    last = u.iloc[-1]
    start, start_date = goal.start, goal.start_date
    if start is None:  # the first update sets the starting point
        start, start_date = float(u.iloc[0]["Current value"]), u.iloc[0]["Week ending"]
    current = float(last["Current value"])
    expected = goal.expected(as_of, start, start_date)
    plan = str(last.get("Recovery plan") or "").strip()
    blocked = str(last.get("Blocked") or "").strip().lower() == "yes"
    weeks_silent = (as_of - last["Week ending"]).days // 7

    climb = abs(goal.target - start)
    if climb == 0:  # a "hold the line" goal, such as keeping a rate at 88 percent
        behind = current < goal.target
    else:
        behind = (expected - current) > rules["behind_tolerance"] * climb

    if weeks_silent >= rules["stale_weeks"]:
        status, reason = "Red", f"No update for {weeks_silent} weeks."
    elif blocked:
        status, reason = "Red", f"Blocked: {last.get('Note') or 'reason not given'}."
    elif behind and plan:
        status, reason = "Yellow", f"Behind pace, recovery plan in place: {plan}"
    elif behind:
        status, reason = "Red", "Behind pace with no recovery plan."
    else:
        status, reason = "Green", "On track."
    return {"status": status, "reason": reason, "current": current, "expected": expected, "start": start,
            "last_update": last["Week ending"], "plan": plan, "blocked": blocked}


def missed_milestones(goal: Goal, updates: pd.DataFrame, as_of: date, rules: dict) -> list[str]:
    """Checkpoints that have passed without being reached."""
    out = []
    u = updates[updates["Current value"].notna()].sort_values("Week ending")
    start = goal.start if goal.start is not None else (float(u.iloc[0]["Current value"]) if len(u) else None)
    for when, value in goal.milestones():
        if when > as_of or value is None or start is None:
            continue
        if goal.start is None and len(u):
            value = goal.expected(when, start, u.iloc[0]["Week ending"])
        seen = u[u["Week ending"] <= when + timedelta(days=6)]
        reached = float(seen.iloc[-1]["Current value"]) if len(seen) else None
        climb = abs(goal.target - start)
        if reached is None or value - reached > rules["behind_tolerance"] * max(climb, 1e-9):
            label = "due date" if when == goal.due else f"{when.strftime('%B %-d')} checkpoint"
            out.append(f"Missed the {label}: needed {fmt(value, goal.unit)} by then, "
                       f"reached {fmt(reached, goal.unit)}.")
    return out


def load_updates(path: Path) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name="Weekly Updates", dtype=object)
    df = df.dropna(how="all")
    df["Week ending"] = df["Week ending"].map(to_date)
    df["Goal number"] = df["Goal number"].map(lambda v: str(v).removesuffix(".0") if v is not None else None)
    df["Current value"] = pd.to_numeric(df["Current value"], errors="coerce")
    return df.where(pd.notna(df), None)


GOAL_COLUMNS = ["Goal number", "Priority number", "Priority", "Goal", "Owner", "Measure", "Unit",
                "Starting point", "Target", "Start date", "Due date"]


def load_goals_from_tracker(path: Path) -> list[Goal]:
    df = pd.read_excel(path, sheet_name="Goals", dtype=object).dropna(how="all")
    df = df.where(pd.notna(df), None)
    goals = []
    for _, r in df.iterrows():
        goals.append(Goal(number=str(r["Goal number"]).removesuffix(".0"), priority_number=str(r["Priority number"]),
                          priority=r["Priority"], goal=r["Goal"], owner=r["Owner"], measure=r["Measure"],
                          unit=r["Unit"], start=None if r["Starting point"] is None else float(r["Starting point"]),
                          target=float(r["Target"]), start_date=to_date(r["Start date"]), due=to_date(r["Due date"])))
    return goals
