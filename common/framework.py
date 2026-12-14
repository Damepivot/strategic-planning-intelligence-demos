"""
Shared rules for all three demonstrations of the CK1 Strategic Planning Intelligence Framework.

1. The framework name, used on every document.
2. ONE tolerance rule for every data comparison in Demos 1 and 3 (December 13 review:
   "use one tolerance rule throughout all three demos").
3. Demonstration dates: approvals are stamped with the date they would happen in the
   fictional plan year, never the real date the script ran, so no approval predates its data.
"""

from datetime import date, timedelta

FRAMEWORK = "CK1 Strategic Planning Intelligence Framework"
DEMO_LABEL = f"FICTIONAL SAMPLE DATA. Demonstration run of the {FRAMEWORK}."

# ---- One tolerance rule -----------------------------------------------------
TOLERANCE_PCT = 1.0
TOLERANCE_TEXT = (f"A reported number matches its source only if it is within {TOLERANCE_PCT:g} percent "
                  "of the source value. Anything further away is flagged and the gap is shown.")


def compare(reported: float, source: float) -> tuple[bool, float]:
    """Return (matches, gap in percent of the source value). The same rule everywhere."""
    gap = 100 * abs(reported - source) / max(abs(source), 1e-9)
    return gap <= TOLERANCE_PCT + 1e-9, gap


def gap_text(gap: float) -> str:
    return f"{gap:.1f} percent off (rule: within {TOLERANCE_PCT:g} percent)"


# ---- Demonstration dates ----------------------------------------------------
PLAN_APPROVED = date(2027, 6, 15)          # plan year runs July 2027 to June 2028


def fmt(d: date) -> str:
    return d.strftime("%B %-d, %Y")


def stamp(d: date) -> str:
    return f"{fmt(d)} (demonstration run)"


def plan_approval() -> str:
    return stamp(PLAN_APPROVED)


def weekly_approval(week_ending: date) -> str:
    return stamp(week_ending)


def dashboard_approval(data_through: date) -> str:
    return stamp(data_through + timedelta(days=4))
