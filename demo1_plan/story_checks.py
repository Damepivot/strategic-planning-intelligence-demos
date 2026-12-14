"""
Story checks: does the intake tell the full story of the program?

Two kinds of reading happen here.

1. REQUIRED FIELDS (Blockers). Every objective needs an owner, a due date and a measure.
   The plan will not publish while any of these are missing.

2. THE STORY (Story gaps). The intake should read like one connected argument:
      what is true (Situation Review)  ->  what we will do about it (Priorities)
      ->  how we will know (Objectives and measures)  ->  how it gets done (Initiatives and owners)
   The script reads the qualitative text, tags each line with the topics it talks about,
   and follows the thread. A weakness nobody acts on, a priority with no evidence behind it,
   or an owner with no hours left are all places where the story breaks.

3. DATA AGREEMENT (Data notes). Where the intake quotes a number, check it against the
   department's own data files. Never invent a number: if there is no data, say so.

Topic tagging uses a small, readable dictionary (TOPICS) instead of an AI model, so every
judgment can be explained line by line and works with no internet connection.
"""

import sys as _sys
from pathlib import Path as _P
_sys.path.insert(0, str(_P(__file__).resolve().parent.parent))
from common.framework import compare, gap_text  # noqa: E402
import re
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

# ---------------------------------------------------------------------------
# Topics: the words that signal what a line of text is about.
# The words live in topics.csv. Add a row or a word there to teach the checker new language.
# ---------------------------------------------------------------------------
TOPICS_FILE = Path(__file__).parent / "topics.csv"


def load_topics(path: Path = TOPICS_FILE) -> dict:
    """Read the topic dictionary from topics.csv, so a new department's language is added there, not in code."""
    df = pd.read_csv(path)
    return {row.iloc[0]: [w.strip().lower() for w in str(row.iloc[1]).split(";") if w.strip()]
            for _, row in df.iterrows()}


TOPICS = load_topics()


def topics_in(text) -> set:
    t = str(text or "").lower().replace(",", "")  # "name, image and likeness" matches "name image and likeness"
    return {topic for topic, words in TOPICS.items() if any(w in t for w in words)}


@dataclass
class Finding:
    severity: str      # Must fix | Alignment gap | Data check
    area: str          # where in the plan
    item: str          # which line
    message: str       # what is wrong, in plain words
    fix: str           # what to do about it


@dataclass
class Results:
    findings: list = field(default_factory=list)
    checks_total: int = 0
    checks_passed: int = 0
    story_map: list = field(default_factory=list)   # rows: point, type, addressed by
    data_checks: list = field(default_factory=list)  # rows: objective, claimed, data says, verdict
    year_review: list = field(default_factory=list)  # rows: goal, target, actual, result

    def check(self, passed: bool, finding: Finding | None = None) -> None:
        self.checks_total += 1
        if passed:
            self.checks_passed += 1
        elif finding:
            self.findings.append(finding)

    @property
    def blockers(self):
        return [f for f in self.findings if f.severity == "Must fix"]

    @property
    def story_gaps(self):
        return [f for f in self.findings if f.severity == "Alignment gap"]

    @property
    def data_notes(self):
        return [f for f in self.findings if f.severity == "Data check"]


# ---------------------------------------------------------------------------
# Loading
# ---------------------------------------------------------------------------
def _clean(df: pd.DataFrame) -> pd.DataFrame:
    df = df.dropna(how="all")
    return df.where(pd.notna(df), None)


def load_intake(path: Path) -> dict:
    raw = pd.read_excel(path, sheet_name=None, dtype=object, keep_default_na=False, na_values=[""])  # "None" typed by a leader is an answer, not a blank
    intake = {k: _clean(v) for k, v in raw.items() if k not in ("Start Here", "Lists")}
    ident = intake["Identity"]
    intake["identity"] = {r["Field"]: r["Your answer"] for _, r in ident.iterrows() if r["Field"]}
    for tab in ("Objectives", "Initiatives", "Priorities"):
        for col in intake[tab].columns:
            if "number" in col.lower():
                intake[tab][col] = intake[tab][col].map(_num)
    return intake


def _num(v):
    """Objective numbers come back as 1.1 or '1.1' or 1; normalize to text."""
    if v is None:
        return None
    s = str(v).strip()
    return s[:-2] if s.endswith(".0") else s


def load_data(folder: Path) -> dict:
    def csv(name):
        p = folder / name
        return pd.read_csv(p, comment="#") if p.exists() else None
    return {name.removesuffix(".csv"): csv(name) for name in [
        "department.csv", "staff.csv", "finance_monthly.csv", "finance_annual_summary.csv",
        "ticketing_events.csv", "fundraising_monthly.csv", "peers.csv", "prior_plan.csv",
        "student_athlete_aggregate.csv"]}


def blank(v) -> bool:
    """True for empty cells. Excel blanks can arrive as None, NaN or NaT, so check all three."""
    if v is None:
        return True
    if isinstance(v, str):
        return not v.strip()
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def first_number(text):
    """Pull the first number out of text like '$1,040,000' or '70 percent'. None if there is none."""
    m = re.search(r"\d[\d,]*\.?\d*", str(text or ""))
    return float(m.group().replace(",", "")) if m else None


# ---------------------------------------------------------------------------
# What the department's own data says (used for data agreement and the year in review)
# ---------------------------------------------------------------------------
def data_facts(data: dict) -> dict:
    facts = {}
    fin = data.get("finance_monthly")
    if fin is not None:
        facts["premium seating revenue"] = fin.loc[fin.line == "Premium Seating", "actual"].sum()
        facts["ticketing revenue"] = fin.loc[fin.line == "Ticketing", "actual"].sum()
    fund = data.get("fundraising_monthly")
    if fund is not None:
        facts["active donors"] = round(fund["active_donors"].mean())
    tix = data.get("ticketing_events")
    if tix is not None:
        fb = tix[tix.sport == "Football"]
        facts["football capacity"] = round(100 * fb.tickets_sold.sum() / fb.capacity.sum(), 1)
    sa = data.get("student_athlete_aggregate")
    if sa is not None:
        w = (sa.graduation_success_rate_pct * sa.participants).sum() / sa.participants.sum()
        facts["graduation success rate"] = round(w, 1)
    return facts


def fact_for(measure: str, facts: dict):
    m = str(measure or "").lower()
    for key, value in facts.items():
        if key in m:
            return key, value
    return None, None


# ---------------------------------------------------------------------------
# The checks
# ---------------------------------------------------------------------------
def run_checks(intake: dict, data: dict) -> Results:
    r = Results()
    situation = intake["Situation Review"]
    priorities = intake["Priorities"]
    objectives = intake["Objectives"]
    initiatives = intake["Initiatives"]
    staff = data.get("staff")
    staff_names = set(staff["name"]) if staff is not None else set()
    facts = data_facts(data)

    # ---- Identity -------------------------------------------------------
    for fld in ("Department", "Plan years", "Mission", "Vision"):
        r.check(not blank(intake["identity"].get(fld)),
                Finding("Must fix", "Identity", fld, f"{fld} is empty.", f"Fill in {fld} on the Identity tab."))
    values = [v for k, v in intake["identity"].items() if k.startswith("Core value") and not blank(v)]
    r.check(len(values) >= 3, Finding("Alignment gap", "Identity", "Core values",
            f"Only {len(values)} core values listed.", "List at least three core values."))

    # ---- Priorities: 3 to 5, each with at least one objective -----------
    n = len(priorities)
    r.check(3 <= n <= 5, Finding("Must fix", "Priorities", "Count",
            f"{n} priorities listed. A focused plan has three to five.", "Add or merge priorities to land between three and five."))
    for _, p in priorities.iterrows():
        objs = objectives[objectives["Priority number"] == p["Priority number"]]
        r.check(len(objs) > 0, Finding("Must fix", "Priorities", f"Priority {p['Priority number']}",
                f'"{p["Priority"]}" has no objectives under it.', "Add at least one objective for this priority."))

    # ---- Objectives: owner, due date, measure (the required fields) -----
    for _, o in objectives.iterrows():
        label = f"Objective {o['Objective number']}"
        for col, why in (("Owner", "Someone has to be accountable."),
                         ("Due date", "Without a date it never becomes urgent."),
                         ("Measure", "Without a measure nobody can tell if it worked.")):
            r.check(not blank(o[col]), Finding("Must fix", "Objectives", label,
                    f'"{o["Objective"]}" has no {col.lower()}. {why}',
                    f"Add a {col.lower()} for {label} on the Objectives tab."))
        if not blank(o["Owner"]) and staff_names:
            r.check(o["Owner"] in staff_names, Finding("Must fix", "Objectives", label,
                    f'Owner "{o["Owner"]}" is not on the staff list.', "Pick the owner from the dropdown."))

    # ---- Measurability: a target you can actually hit or miss -----------
    for _, o in objectives.iterrows():
        if blank(o["Measure"]):
            continue
        label = f"Objective {o['Objective number']}"
        tgt = str(o["Target"] or "")
        measurable = first_number(tgt) is not None or tgt.lower() in ("approved", "complete", "launched")
        r.check(measurable, Finding("Alignment gap", "Objectives", label,
                f'Target "{tgt or "blank"}" cannot be hit or missed.', "Give a number or a clear yes or no outcome."))
        start = str(o["Starting point"] or "").lower()
        r.check(not blank(o["Starting point"]) and "to be set" not in start,
                Finding("Alignment gap", "Objectives", label,
                        "No starting point, so progress cannot be shown.", "Record where this measure stands today."))

    # ---- The thread: every weakness and threat should be answered -------
    plan_topics_by_line = []
    for _, p in priorities.iterrows():
        plan_topics_by_line.append((f"Priority {p['Priority number']}", topics_in(" ".join(map(str, p.values)))))
    for _, o in objectives.iterrows():
        plan_topics_by_line.append((f"Objective {o['Objective number']}", topics_in(" ".join(map(str, o.values)))))

    for _, s in situation.iterrows():
        tops = topics_in(s["Point"])
        hits = [name for name, t in plan_topics_by_line if tops & t]
        r.story_map.append({"Type": s["Type"], "Point": s["Point"], "Basis": s["Evidence or opinion"],
                            "Addressed by": ", ".join(hits) if hits else "Not addressed"})
        if s["Type"] in ("Weakness", "Threat"):
            r.check(bool(hits), Finding("Alignment gap", "Situation Review", f'{s["Type"]}: {s["Point"].rstrip(".")}',
                    f'This {s["Type"].lower()} is named but no priority or objective answers it.',
                    "Add an objective that addresses it, or record why leadership accepts the risk."))
        if s["Type"] == "Opportunity":
            r.check(bool(hits), Finding("Alignment gap", "Situation Review", f'Opportunity: {s["Point"].rstrip(".")}',
                    "This opportunity is named but the plan does not pursue it.", "Pursue it or remove it."))
        r.check(not blank(s["Source"]), Finding("Alignment gap", "Situation Review", s["Point"].rstrip("."),
                "No source given.", "Name where this point comes from."))

    # ---- Each priority should stand on evidence, not only opinion -------
    evidence_topics = set().union(*[topics_in(s["Point"]) for _, s in situation.iterrows()
                                    if s["Evidence or opinion"] == "Evidence"] or [set()])
    for _, p in priorities.iterrows():
        tops = topics_in(" ".join(map(str, p.values)))
        r.check(bool(tops & evidence_topics), Finding("Alignment gap", "Priorities", f"Priority {p['Priority number']}",
                f'"{p["Priority"]}" rests on opinion only. Nothing marked as evidence supports it.',
                "Add a data point to the Situation Review, or label this priority a judgment call."))

    # ---- Delivery: each objective needs at least one initiative ---------
    covered = set(initiatives["Objective number"].dropna())
    for _, o in objectives.iterrows():
        r.check(o["Objective number"] in covered, Finding("Alignment gap", "Initiatives", f"Objective {o['Objective number']}",
                f'"{o["Objective"]}" has no initiative, so the plan does not say how it gets done.',
                "Add at least one initiative on the Initiatives tab."))

    # ---- Ownership: owners need the hours to deliver -------------------
    if staff is not None:
        cap = staff.set_index("name")
        owned = pd.concat([objectives["Owner"], initiatives["Owner"]]).dropna()
        for name in sorted(set(owned)):
            if name not in cap.index:
                continue
            avail, committed = cap.loc[name, "available_hours_per_week"], cap.loc[name, "committed_hours_per_week"]
            r.check(committed <= avail, Finding("Alignment gap", "Owners", name,
                    f"{name} owns {int((owned == name).sum())} plan items but is already committed "
                    f"{committed} hours a week against {avail} available.",
                    "Move an item to another owner or free up hours before the plan starts."))

    # ---- Data agreement: does the intake match the department's data? ---
    for _, o in objectives.iterrows():
        key, value = fact_for(o["Measure"], facts)
        claimed = first_number(o["Starting point"])
        if key is None or claimed is None:
            r.data_checks.append({"Objective": o["Objective number"], "Claimed": o["Starting point"] or "blank",
                                  "Data says": "No matching data file", "Verdict": "Not checked"})
            continue
        ok, gap = compare(claimed, value)  # the one tolerance rule shared with Demo 3
        shown = f"${value:,.0f}" if "revenue" in key else (f"{value} percent" if "rate" in key or "capacity" in key else f"{value:,}")
        r.data_checks.append({"Objective": o["Objective number"], "Claimed": o["Starting point"],
                              "Data says": shown, "Gap": f"{gap:.1f} percent",
                              "Verdict": "Matches" if ok else f"Does not match ({gap_text(gap)})"})
        r.check(ok, Finding("Data check", "Objectives", f"Objective {o['Objective number']}",
                f'Starting point "{o["Starting point"]}" does not match the data ({shown}); {gap_text(gap)}.',
                "Correct the starting point or explain the difference."))

    # ---- Source data integrity: do totals match their detail rows? -----
    summ, fin = data.get("finance_annual_summary"), data.get("finance_monthly")
    disputed = {}  # line -> (summary total, monthly total); never quoted until Finance confirms
    if summ is not None and fin is not None:
        detail = fin.groupby("line")["actual"].sum()
        for _, row in summ.iterrows():
            diff = row["actual"] - detail.get(row["line"], 0)
            if abs(diff) >= 1:
                disputed[str(row["line"]).lower()] = (row["actual"], detail.get(row["line"], 0))
            r.check(abs(diff) < 1, Finding("Data check", "Source data", f'{row["line"]} annual total',
                    f'The annual summary shows ${row["actual"]:,.0f} but the monthly rows add to '
                    f'${detail.get(row["line"], 0):,.0f} (off by ${diff:,.0f}).',
                    "Ask Finance which figure is right before it is quoted anywhere."))

    # ---- Year in review: last year's goals against what happened -------
    prior = data.get("prior_plan")
    if prior is not None:
        for _, g in prior.iterrows():
            key, value = fact_for(g["measure"], facts)
            if key is None:
                r.year_review.append({"Goal": g["goal"], "Target": g["target"], "Actual": "No data", "Result": "Not checked"})
                continue
            met = value >= g["target"]
            fmt = (lambda v: f"${v:,.0f}") if g["unit"] == "dollars" else (lambda v: f"{v:,.1f} percent" if g["unit"] == "percent" else f"{v:,.0f}")
            line = next((ln for ln in disputed if key.startswith(ln)), None)
            if line is not None:  # the readiness report says not to quote this total yet, so the plan does not either
                a, b = disputed[line]
                r.year_review.append({"Goal": g["goal"], "Target": fmt(g["target"]),
                                      "Actual": f"{fmt(a)} or {fmt(b)}",
                                      "Result": "Not quoted until Finance confirms which total is right"})
                continue
            r.year_review.append({"Goal": g["goal"], "Target": fmt(g["target"]), "Actual": fmt(value),
                                  "Result": "Met" if met else "Missed"})
    return r
