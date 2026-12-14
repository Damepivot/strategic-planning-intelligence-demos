"""
Demo 3: KPI Dashboard. The monthly run.

One command:
    .venv/bin/python demo3_dashboard/build_dashboard.py
Options:
    --progress  the Demo 2 progress export (default: outputs/demo2/progress_export.csv)
    --data      the department's data folder (default: data/sample). Current-year system files live in
                <data>/current_year/: finance_monthly.csv, fundraising_monthly.csv, ticketing_events.csv
    --kpis      the KPI definitions (default: demo3_dashboard/kpi_definitions.csv)
    --out       where outputs go (default: outputs/demo3)
    --approve   ask (prompt) or auto (approve automatically for a recorded demo)

What happens:
    1. Read the goals tracker export (Demo 2) and the department's source systems.
    2. Calculate every KPI in kpi_definitions.csv and color it with the thresholds in that file.
    3. Check owner-reported goal numbers against the source systems, and list anything off budget
       that no goal is watching.
    4. Approval gate: the Director of Athletics approves publishing to the President and senior staff (logged).
    5. Write the dashboard (HTML), a one-page brief (Word) and the KPI history file.

Client-facing rule: no abbreviations and no dashes in anything a reader sees.
"""

import argparse
import base64
import html
import io
import sys
from datetime import date, datetime
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import pandas as pd  # noqa: E402
from docx import Document  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Inches, Pt, RGBColor  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from common.approvals import gate  # noqa: E402
from common.framework import compare, dashboard_approval, DEMO_LABEL, TOLERANCE_TEXT

HERE = Path(__file__).resolve().parent
STATUS_COLOR = {"Green": "#2E7D4F", "Yellow": "#B8860B", "Red": "#B23A3A", "No source": "#7A7A7A"}
STATUS_FILL = {"Green": "C6EFCE", "Yellow": "FFEB9C", "Red": "FFC7CE", "No source": "E7E6E6"}
NAVY = "#1F3A5F"


# ---------------------------------------------------------------------------
# Loading
# ---------------------------------------------------------------------------
def read_csv(path: Path):
    return pd.read_csv(path, comment="#") if path.exists() else None


def load_rules() -> dict:
    r = pd.read_csv(HERE / "dashboard_rules.csv")
    return {k: float(v) for k, v in zip(r["rule"], r["value"])}


REQUIRED = {  # the columns each export must have; anything else in the file is ignored
    "department": ["university"],
    "staff": ["name", "available_hours_per_week", "committed_hours_per_week"],
    "athletes": ["participants", "graduation_success_rate_pct"],
    "finance": ["month", "line", "type", "budget", "actual"],
    "fundraising": ["month", "gift_dollars"],
    "ticketing": ["sport", "date", "capacity", "tickets_sold"],
}


def load_sources(data: Path) -> dict:
    cy = data / "current_year"
    paths = {"department": data / "department.csv", "staff": data / "staff.csv",
             "athletes": data / "student_athlete_aggregate.csv", "finance": cy / "finance_monthly.csv",
             "fundraising": cy / "fundraising_monthly.csv", "ticketing": cy / "ticketing_events.csv"}
    src, problems = {}, {}
    for key, path in paths.items():
        df = read_csv(path)
        if df is not None:
            missing = [c for c in REQUIRED[key] if c not in df.columns]
            if missing:
                problems[key] = f"{path.name} is missing the column(s) {', '.join(missing)}, so it was not used"
                df = None
        src[key] = df
    src["_problems"] = problems
    return src


def money(v: float) -> str:
    return f"${v / 1e6:,.2f} million" if abs(v) >= 1e6 else f"${v:,.0f}"


def month_end(m: str) -> date:
    p = pd.Period(m, freq="M")
    return p.end_time.date()


# ---------------------------------------------------------------------------
# KPI calculations. Each returns (score for the thresholds, value shown to the reader, detail) or None.
# ---------------------------------------------------------------------------
class Ctx:
    def __init__(self, progress, src, as_of):
        self.progress, self.src, self.as_of = progress, src, as_of
        self.week = progress[progress["week_ending"] == progress["week_ending"].max()]
        fin = src["finance"]
        if fin is not None:
            fin = fin.copy()
            fin["month_end"] = fin["month"].map(month_end)
            self.fin_done = fin[fin["actual"].notna() & (fin["month_end"] <= as_of)]
            self.fin_all = fin
        else:
            self.fin_done = self.fin_all = None
        fr = src["fundraising"]
        if fr is not None:
            fr = fr.copy()
            fr["month_end"] = fr["month"].map(month_end)
            fr = fr[fr["month_end"] <= as_of]
        self.fr_done = fr if fr is not None and not fr.empty else None

    def goal_at(self, number, when):
        """The goal's row from the owner update closest to a date (the latest week ending no more than 3 days after it)."""
        g = self.progress[self.progress["goal_number"].astype(str) == str(number)].copy()
        if g.empty:
            return None
        if when is not None:
            weeks = pd.to_datetime(g["week_ending"]).dt.date
            g = g[weeks <= when + pd.Timedelta(days=3)]
            if g.empty:
                return None
        return g.sort_values("week_ending").iloc[-1]

    def goal(self, number):
        g = self.week[self.week["goal_number"].astype(str) == str(number)]
        return None if g.empty else g.iloc[0]


def calc(name: str, ctx: Ctx, linked=None):
    s, fin = ctx.src, ctx.fin_done
    if name == "share_green":
        n, g = len(ctx.week), int((ctx.week["status"] == "Green").sum())
        return 100 * g / n, f"{g} of {n} Green", f"Yellow {int((ctx.week['status'] == 'Yellow').sum())}, Red {int((ctx.week['status'] == 'Red').sum())}"
    if name == "missed_checkpoints":
        m = ctx.week[ctx.week["missed_checkpoints"].fillna("") != ""] if "missed_checkpoints" in ctx.week else ctx.week.iloc[0:0]
        names = [f"{r.owner} on goal {r.goal_number}" for r in m.itertuples()]
        detail = (", ".join(names[:-1]) + " and " + names[-1] if len(names) > 1 else (names[0] if names else "None"))
        return len(m), str(len(m)), detail
    if name in ("revenue_vs_budget", "expense_vs_budget"):
        if fin is None or fin.empty:
            return None
        t = fin[fin["type"] == ("Revenue" if name == "revenue_vs_budget" else "Expense")]
        a, b = t["actual"].sum(), t["budget"].sum()
        return 100 * a / b, f"{100 * a / b:.1f} percent", f"{money(a)} against {money(b)} budgeted"
    if name.startswith("line_vs_budget:"):
        if fin is None or fin.empty:
            return None
        t = fin[fin["line"] == name.split(":", 1)[1]]
        a, b = t["actual"].sum(), t["budget"].sum()
        return 100 * a / b, f"{100 * a / b:.1f} percent", f"{money(a)} against {money(b)} budgeted"
    if name.startswith("capacity_pct:"):
        tk, sport = s["ticketing"], name.split(":", 1)[1]
        if tk is None:
            return None
        fb = tk[(tk["sport"] == sport) & (pd.to_datetime(tk["date"]).dt.date <= ctx.as_of)]
        if fb.empty:
            return None
        pct = 100 * fb["tickets_sold"].sum() / fb["capacity"].sum()
        g = ctx.goal(linked) if linked else None
        pace = float(g["expected"]) if g is not None and pd.notna(g["expected"]) else None
        score = 100 * pct / pace if pace else pct
        return score, f"{pct:.1f} percent sold", f"{len(fb)} home games, goal pace {pace:.1f} percent" if pace else f"{len(fb)} home games"
    if name.startswith("cumulative:"):
        col, fr = name.split(":", 1)[1], ctx.fr_done
        if fr is None or col not in fr.columns:
            return None
        v = float(fr[col].sum())
        g = ctx.goal_at(linked, fr["month_end"].max()) if linked else None
        pace = float(g["expected"]) if g is not None and pd.notna(g["expected"]) else None
        last = pd.Period(fr.iloc[-1]["month"], "M").strftime("%B")
        return (100 * v / pace if pace else 100), money(v), f"through {last}" + (f", goal pace {money(pace)}" if pace else "")
    if name == "active_donors_vs_pace":
        fr = ctx.fr_done
        if fr is None or "active_donors" not in fr.columns:
            return None
        last = fr.iloc[-1]
        g = ctx.goal(linked) if linked else None
        pace = float(g["expected"]) if g is not None and pd.notna(g["expected"]) else None
        v = float(last["active_donors"])
        score = 100 * v / pace if pace else 100
        return score, f"{v:,.0f}", f"{pd.Period(last['month'], 'M').strftime('%B')} month end, goal pace {pace:,.0f}" if pace else ""
    if name == "gift_dollars_vs_budget":
        fr = ctx.fr_done
        if fr is None or ctx.fin_all is None:
            return None
        months = set(fr["month"])
        b = ctx.fin_all[(ctx.fin_all["line"] == "Donations") & ctx.fin_all["month"].isin(months)]["budget"].sum()
        a = fr["gift_dollars"].sum()
        return 100 * a / b, f"{100 * a / b:.1f} percent", f"{money(a)} received against {money(b)} budgeted"
    if name == "graduation_success_rate":
        at = s["athletes"]
        if at is None:
            return None
        rate = (at["participants"] * at["graduation_success_rate_pct"]).sum() / at["participants"].sum()
        g = ctx.goal(linked) if linked else None
        tgt = float(g["target"]) if g is not None else rate
        return 100 * rate / tgt, f"{rate:.1f} percent", f"goal {tgt:.0f} percent, latest certified year"
    if name == "staff_over_capacity":
        st = s["staff"]
        if st is None:
            return None
        over = st[st["committed_hours_per_week"] > st["available_hours_per_week"]]
        detail = "; ".join(f"{r.name} {r.committed_hours_per_week} of {r.available_hours_per_week} hours" for r in over.itertuples()) or "None"
        return len(over), str(len(over)), detail
    raise ValueError(f"Unknown calculation '{name}' in kpi_definitions.csv")


def status(score, better, green_at, yellow_at) -> str:
    if better == "higher":
        return "Green" if score >= green_at else "Yellow" if score >= yellow_at else "Red"
    return "Green" if score <= green_at else "Yellow" if score <= yellow_at else "Red"


def build_kpis(defs, ctx):
    rows = []
    for d in defs.itertuples():
        linked = d.linked_goal if pd.notna(d.linked_goal) and str(d.linked_goal).strip() else None
        r = calc(d.calculation, ctx, linked)
        if r is None:
            rows.append({"kpi": d.kpi, "status": "No source", "value": "Not connected", "detail": f"No {d.source} file found",
                         "owner": d.owner, "linked_goal": d.linked_goal, "source": d.source, "score": None, "why": d.why_it_matters})
            continue
        score, value, detail = r
        g = ctx.goal(linked) if linked else None
        owner = g["owner"] if g is not None else d.owner
        rows.append({"kpi": d.kpi, "status": status(score, d.better, d.green_at, d.yellow_at), "value": value,
                     "detail": detail, "owner": owner, "linked_goal": d.linked_goal, "source": d.source,
                     "score": round(score, 1), "why": d.why_it_matters})
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# Verification, outside-the-plan watch list, freshness
# ---------------------------------------------------------------------------
def system_value(name: str, ctx: Ctx):
    """(value, system name, basis, formatter, as-of date) in the goal owner's units, or None."""
    s, fin, fr = ctx.src, ctx.fin_done, ctx.fr_done
    pct = lambda v: f"{v:.1f} percent"  # noqa: E731
    if name.startswith("line_vs_budget:") and fin is not None and not fin.empty:
        line = name.split(":", 1)[1]
        p = fin[fin["line"] == line]
        if p.empty:
            return None
        full = ctx.fin_all[ctx.fin_all["line"] == line]["budget"].sum()
        return (p["actual"].sum() / p["budget"].sum() * full, "finance system",
                "booked to date, projected to the full year", money, p["month_end"].max())
    if name.startswith("capacity_pct:") and s["ticketing"] is not None:
        tk, sport = s["ticketing"], name.split(":", 1)[1]
        g = tk[(tk["sport"] == sport) & (pd.to_datetime(tk["date"]).dt.date <= ctx.as_of)]
        if not g.empty:
            return (100 * g["tickets_sold"].sum() / g["capacity"].sum(), "ticketing system", "home games played so far",
                    pct, max(pd.to_datetime(g["date"]).dt.date))
    if name.startswith("cumulative:") and fr is not None and name.split(":", 1)[1] in fr.columns:
        return (float(fr[name.split(":", 1)[1]].sum()), "fundraising system", "recorded to date", money, fr["month_end"].max())
    if name == "active_donors_vs_pace" and fr is not None and "active_donors" in fr.columns:
        return float(fr.iloc[-1]["active_donors"]), "fundraising system", "latest month end", lambda v: f"{v:,.0f}", fr["month_end"].max()
    if name == "graduation_success_rate" and s["athletes"] is not None:
        at = s["athletes"]
        rate = (at["participants"] * at["graduation_success_rate_pct"]).sum() / at["participants"].sum()
        return rate, "student-athlete records", "latest certified year", pct, None
    return None


def verify(ctx, rules, defs):
    """Owner-reported goal numbers checked against the system of record. Links come from kpi_definitions.csv."""
    out = []
    for d in defs.itertuples():
        if pd.isna(d.linked_goal) or not str(d.linked_goal).strip():
            continue
        sv = system_value(d.calculation, ctx)
        if sv is None:
            continue
        value, system_name, basis, fmt, when = sv
        g = ctx.goal_at(d.linked_goal, when)  # compare the owner's number from the same date
        if g is None:
            continue
        owner_v = g["current"]
        now = ctx.goal(d.linked_goal)  # whether the owner is reporting is judged as of this week
        if pd.isna(owner_v):
            result = "No owner number"
        elif now is not None and "No update" in str(now["reason"]):
            result = "Owner not reporting"
        else:
            ok, gap = compare(owner_v, value)
            result = "Matches" if ok else "Check"
        out.append({"goal_number": str(g["goal_number"]), "goal": f"{g['goal_number']} {g['goal']}", "owner": g["owner"],
                    "goal_status": g["status"], "owner_reported": "" if pd.isna(owner_v) else fmt(owner_v),
                    "system": fmt(value), "system_name": system_name, "system_label": f"{system_name}, {basis}",
                    "result": result, "reason": now["reason"] if result == "Owner not reporting" else g["reason"]})
    return pd.DataFrame(out)


def outside_plan(ctx, defs, rules):
    """Budget lines off by more than the watch threshold that no KPI or goal already covers."""
    if ctx.fin_done is None or ctx.fin_done.empty:
        return []
    covered = {c.split(":", 1)[1] for c in defs["calculation"] if c.startswith("line_vs_budget:")}
    out = []
    for (line, typ), t in ctx.fin_done.groupby(["line", "type"]):
        if line in covered:
            continue
        pct = 100 * (t["actual"].sum() / t["budget"].sum() - 1)
        bad = pct < -rules["watch_line_over_pct"] if typ == "Revenue" else pct > rules["watch_line_over_pct"]
        if bad:
            word = "over" if pct > 0 else "under"
            out.append(f"{line} ({typ.lower()}) is {abs(pct):.0f} percent {word} budget so far "
                       f"({money(t['actual'].sum())} against {money(t['budget'].sum())}). No goal in the plan covers it.")
    return out


def freshness(ctx, rules):
    s, rows = ctx.src, []

    def add(name, latest, note=""):
        if latest is None:
            rows.append((name, "Not connected", "No file found"))
            return
        age = (ctx.as_of - latest).days
        flag = "Stale" if age > rules["stale_source_days"] else "Current"
        rows.append((name, flag, f"Latest record {latest.strftime('%B %-d, %Y')}{note}"))

    add("Goals tracker (Demo 2)", date.fromisoformat(str(ctx.progress["week_ending"].max())))
    add("Finance system", max(ctx.fin_done["month_end"]) if ctx.fin_done is not None and not ctx.fin_done.empty else None)
    add("Fundraising system", ctx.fr_done["month_end"].max() if ctx.fr_done is not None else None)
    add("Ticketing system", max(pd.to_datetime(s["ticketing"]["date"]).dt.date) if s["ticketing"] is not None else None)
    rows.append(("Student-athlete records", "Annual" if s["athletes"] is not None else "Not connected",
                 "Latest certified year, updated once a year" if s["athletes"] is not None else "No file found"))
    rows.append(("Staff list", "As provided" if s["staff"] is not None else "Not connected", "Hours as entered by the department"))
    names = {"finance": "Finance system", "fundraising": "Fundraising system", "ticketing": "Ticketing system",
             "staff": "Staff list", "athletes": "Student-athlete records", "department": "Department file"}
    for key, msg in s.get("_problems", {}).items():
        rows = [r for r in rows if r[0] != names[key]] + [(names[key], "File problem", msg)]
    return rows


def attention(kpis, ver, outside, progress_week):
    """One item per problem. A source check on a goal is folded into that goal's measure."""
    items, used = [], set()
    vmap = {r.goal_number: r for r in ver.itertuples()} if not ver.empty else {}
    for r in kpis[kpis["status"] == "Red"].itertuples():
        text = f"{r.kpi} is Red: {r.value} ({r.detail}). Owner: {r.owner}."
        v = vmap.get(str(r.linked_goal)) if pd.notna(r.linked_goal) else None
        if v is not None:
            used.add(v.goal_number)
            if v.result == "Check":
                text += (f" The owner reports {v.owner_reported} in the goals tracker, so the two numbers do not agree. "
                         f"Reconcile before either is quoted.")
            elif v.result == "Owner not reporting":
                text += f" The owner has not updated goal {v.goal_number} in the tracker ({v.reason.rstrip('.').lower()}), so the {v.system_name} is the only current number."
            elif v.goal_status == "Green":
                text += (f" Goal {v.goal_number} is Green in the tracker because it measures progress from where the "
                         f"year started, not against budget. Both are true: on its recovery path, still under budget.")
        items.append(text)
    for v in vmap.values():
        if v.goal_number in used or v.result not in ("Check", "Owner not reporting"):
            continue
        if v.result == "Check":
            items.append(f"Goal {v.goal}: the owner reports {v.owner_reported}, the {v.system_name} {'show' if v.system_name.endswith('records') else 'shows'} {v.system} "
                         f"({v.system_label.split(', ', 1)[1]}). Ask {v.owner} to reconcile before the number is quoted.")
        else:
            items.append(f"Goal {v.goal}: {v.owner} has stopped reporting ({str(v.reason).rstrip('.').lower()}), "
                         f"so the {v.system_name} is the only current number: {v.system}.")
            used.add(v.goal_number)  # one item per problem: the tracker's Red for this goal is the same story
    covered = used | {str(x) for x in kpis.loc[kpis["status"] == "Red", "linked_goal"].dropna()}
    for g in progress_week[progress_week["status"] == "Red"].itertuples():
        if str(g.goal_number) not in covered:
            items.append(f"Goal {g.goal_number} {g.goal} is Red in the goals tracker: {str(g.reason)[:1].lower() + str(g.reason)[1:].rstrip('.')}. Owner: {g.owner}.")
    return items + outside


# ---------------------------------------------------------------------------
# Charts (inline SVG so the dashboard is one file)
# ---------------------------------------------------------------------------
def svg(fig) -> str:
    buf = io.StringIO()
    fig.savefig(buf, format="svg", bbox_inches="tight")
    plt.close(fig)
    s = buf.getvalue()
    return s[s.find("<svg"):]


def style(ax):
    for sp in ("top", "right"):
        ax.spines[sp].set_visible(False)
    ax.tick_params(colors="#333333", labelsize=8)


def chart_status_trend(progress):
    t = progress.groupby(["week_ending", "status"]).size().unstack(fill_value=0)
    t = t.reindex(columns=["Green", "Yellow", "Red"], fill_value=0)
    labels = [pd.Timestamp(w).strftime("%b %-d") for w in t.index]
    fig, ax = plt.subplots(figsize=(6.2, 2.6))
    bottom = [0] * len(t)
    for c in t.columns:
        ax.bar(labels, t[c], bottom=bottom, color=STATUS_COLOR[c], label=c, width=0.7)
        bottom = [b + v for b, v in zip(bottom, t[c])]
    ax.set_ylabel("Goals", fontsize=8)
    ax.legend(fontsize=7, frameon=False, ncol=3, loc="upper center", bbox_to_anchor=(0.5, 1.18))
    plt.xticks(rotation=45, ha="right")
    style(ax)
    return svg(fig)


def chart_budget(ctx, rules):
    if ctx.fin_done is None or ctx.fin_done.empty:
        return "<p class='sub'>No finance file connected.</p>"
    g = ctx.fin_done.groupby(["line", "type"])[["actual", "budget"]].sum().reset_index()
    g["pct"] = 100 * g["actual"] / g["budget"]
    g = g.sort_values(["type", "pct"])
    thr = rules["watch_line_over_pct"]

    def col(r):
        off = r.pct - 100
        bad = off < -thr if r.type == "Revenue" else off > thr
        return STATUS_COLOR["Red"] if bad else "#5B7DB1"
    fig, ax = plt.subplots(figsize=(6.2, 3.4))
    ax.barh([f"{r.line} ({r.type.lower()})" for r in g.itertuples()], g["pct"], color=[col(r) for r in g.itertuples()])
    ax.axvline(100, color="#333333", lw=1)
    ax.set_xlim(min(80, g["pct"].min() - 2), max(120, g["pct"].max() + 2))
    ax.set_xlabel("Actual as a percent of budget, fiscal year to date", fontsize=8)
    style(ax)
    return svg(fig)


def chart_donors(ctx, goal_no):
    fr, prog = ctx.src["fundraising"], ctx.progress
    g = prog[prog["goal_number"].astype(str) == str(goal_no)].copy() if goal_no else prog.iloc[0:0]
    if fr is None or fr.empty:
        return "<p class='sub'>No fundraising file connected.</p>"
    if g.empty:
        g = pd.DataFrame(columns=["week_ending", "expected", "current", "reason"])
        return ""
    g["week_ending"] = pd.to_datetime(g["week_ending"])
    fig, ax = plt.subplots(figsize=(6.2, 2.6))
    ax.plot(g["week_ending"], g["expected"], color="#999999", ls="--", lw=1.2, label="Goal pace")
    rep = g[~g["reason"].str.contains("No update", na=False)]
    ax.plot(rep["week_ending"], rep["current"], "o-", color=NAVY, ms=3, lw=1.2, label="Owner reported")
    ax.plot([pd.Timestamp(month_end(m)) for m in fr["month"]], fr["active_donors"], "s-", color=STATUS_COLOR["Red"],
            ms=4, lw=1.2, label="Fundraising system")
    ax.set_ylabel("Active donors", fontsize=8)
    ax.legend(fontsize=7, frameon=False)
    ax.xaxis.set_major_formatter(matplotlib.dates.DateFormatter("%b %-d"))
    style(ax)
    return svg(fig)


# ---------------------------------------------------------------------------
# Outputs
# ---------------------------------------------------------------------------
CSS = """
:root{--ink:#1d2430;--muted:#5d6675;--line:#dfe3ea;--bg:#f6f7f9;--card:#fff;--navy:#1F3A5F}
*{box-sizing:border-box}body{margin:0;font-family:-apple-system,Segoe UI,Calibri,Arial,sans-serif;color:var(--ink);background:var(--bg)}
.wrap{max-width:1100px;margin:0 auto;padding:24px 16px 48px}
.tag{font-size:11px;color:var(--muted);letter-spacing:.04em;text-transform:uppercase}
h1{font-size:24px;margin:4px 0 2px;color:var(--navy)}h2{font-size:16px;margin:28px 0 10px;color:var(--navy)}
.sub{color:var(--muted);font-size:13px}
.banner{margin:14px 0;padding:10px 14px;border-radius:8px;font-size:13px}
.ok{background:#e8f3ec;border:1px solid #bcdcc8}.draft{background:#fdf1e6;border:1px solid #f0cfae}
.tiles{display:grid;grid-template-columns:repeat(auto-fill,minmax(190px,1fr));gap:10px}
.tile{background:var(--card);border:1px solid var(--line);border-left:5px solid #999;border-radius:8px;padding:10px 12px}
.tile .k{font-size:12px;color:var(--muted)}.tile .v{font-size:20px;font-weight:600;margin:4px 0}.tile .d{font-size:11px;color:var(--muted)}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:12px}@media(max-width:820px){.grid2{grid-template-columns:1fr}}
.card{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:12px;overflow-x:auto}
.card svg{max-width:100%;height:auto}
table{border-collapse:collapse;width:100%;font-size:12px}th,td{text-align:left;padding:6px 8px;border-bottom:1px solid var(--line);vertical-align:top}
th{color:var(--muted);font-weight:600}.pill{display:inline-block;padding:1px 8px;border-radius:10px;color:#fff;font-size:11px}
ol li{margin:6px 0;font-size:13px}.foot{margin-top:28px;font-size:11px;color:var(--muted)}
@media print{body{background:#fff}.grid2{grid-template-columns:1fr 1fr}.card,.tile,tr{break-inside:avoid}h2{break-after:avoid}}
"""

RESULT_COLOR = {"Matches": "Green", "Check": "Red", "Owner not reporting": "Red", "No owner number": "Yellow"}


def pill(text, status):
    return f'<span class="pill" style="background:{STATUS_COLOR.get(status, "#7A7A7A")}">{html.escape(text)}</span>'


def write_html(dept, as_of, kpis, ver, outside, items, fresh, charts, out, approval):
    e = html.escape
    tiles = "".join(
        f'<div class="tile" style="border-left-color:{STATUS_COLOR[r.status]}"><div class="k">{e(r.kpi)}</div>'
        f'<div class="v">{e(r.value)}</div><div class="d">{pill(r.status, r.status)} {e(r.detail)}</div></div>'
        for r in kpis.itertuples())
    banner = (f'<div class="banner ok">Approved for the President and senior staff by the {e(approval["approver"])} '
              f'on {e(approval["when"])}.</div>' if approval else
              '<div class="banner draft">DRAFT. Not yet approved by the Director of Athletics. Do not distribute.</div>')
    att = "".join(f"<li>{e(i)}</li>" for i in items) or "<li>Nothing needs attention this month.</li>"
    vrows = "".join(f"<tr><td>{e(r.goal)}</td><td>{e(r.owner)}</td><td>{e(r.owner_reported)}</td><td>{e(r.system)}"
                    f"<br><span class='sub'>{e(r.system_label)}</span></td><td>{pill(r.result, RESULT_COLOR[r.result])}</td></tr>"
                    for r in ver.itertuples()) if not ver.empty else "<tr><td colspan=5>No goals linked to a source system.</td></tr>"
    krows = "".join(f"<tr><td>{e(r.kpi)}</td><td>{pill(r.status, r.status)}</td><td>{e(r.value)}</td><td>{e(r.detail)}</td>"
                    f"<td>{e(r.owner)}</td><td>{e(r.source)}</td></tr>" for r in kpis.itertuples())
    frows = "".join(f"<tr><td>{e(a)}</td><td>{e(b)}</td><td>{e(c)}</td></tr>" for a, b, c in fresh)
    counts = kpis["status"].value_counts()
    doc = f"""<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{e(dept)} Key Performance Indicators</title><style>{CSS}</style></head><body><div class="wrap">
<div class="tag">Fictional sample data. Demonstration run of the CK1 Strategic Planning Intelligence Framework</div>
<h1>{e(dept)} Athletics: Key Performance Indicators</h1>
<div class="sub">Fiscal year to date through {as_of.strftime('%B %-d, %Y')}. {counts.get('Green', 0)} Green, {counts.get('Yellow', 0)} Yellow, {counts.get('Red', 0)} Red of {len(kpis)} measures.</div>
{banner}
<h2>What needs attention</h2><div class="card"><ol>{att}</ol></div>
<h2>Scorecard</h2><div class="tiles">{tiles}</div>
<h2>Trends</h2><div class="grid2">
<div class="card"><b>Strategic goals by status, week by week</b>{charts['trend']}</div>
<div class="card"><b>Active donors: owner reports, the fundraising system and the goal pace</b>{charts['donors']}</div></div>
<div class="card" style="margin-top:12px"><b>Budget lines, fiscal year to date</b> <span class="sub">Red bars are more than the watch threshold off budget</span>{charts['budget']}</div>
<h2>Do the reported numbers match the systems?</h2><div class="card"><table>
<tr><th>Goal</th><th>Owner</th><th>Owner reported</th><th>Source system</th><th>Result</th></tr>{vrows}</table></div>
<h2>Every measure</h2><div class="card"><table><tr><th>Measure</th><th>Status</th><th>Value</th><th>Detail</th><th>Owner</th><th>Source</th></tr>{krows}</table></div>
<h2>Where the numbers come from</h2><div class="card"><table><tr><th>Source</th><th>Status</th><th>Detail</th></tr>{frows}</table></div>
<div class="foot">Built automatically from the goals tracker (Demo 2) and the department's finance, fundraising, ticketing, student-athlete and staff files.
Measures and thresholds live in kpi_definitions.csv and dashboard_rules.csv, not in code. Demonstration run. {e(TOLERANCE_TEXT)}</div>
</div></body></html>"""
    path = out / "kpi_dashboard.html"
    path.write_text(doc)
    return path


def shade(cell, hex_fill):
    tc = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tc.append(shd)


def write_brief(dept, as_of, kpis, items, out, approval):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = sec.bottom_margin = Inches(0.5)
    sec.left_margin = sec.right_margin = Inches(0.6)
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9.5)
    tag = doc.add_paragraph(DEMO_LABEL)
    tag.runs[0].font.size, tag.runs[0].font.color.rgb = Pt(7), RGBColor(0x66, 0x66, 0x66)
    r = doc.add_paragraph().add_run(f"{dept} Athletics: Monthly Key Performance Indicator Brief")
    r.bold, r.font.size, r.font.color.rgb = True, Pt(15), RGBColor(0x1F, 0x3A, 0x5F)
    doc.add_paragraph(f"Fiscal year to date through {as_of.strftime('%B %-d, %Y')}. Approved by the "
                      f"{approval['approver']} on {approval['when']}.").runs[0].italic = True
    h = doc.add_paragraph().add_run("What needs attention")
    h.bold = True
    for i in items[:6]:
        doc.add_paragraph(i, style="List Number")
    h = doc.add_paragraph().add_run("Scorecard")
    h.bold = True
    t = doc.add_table(rows=1, cols=4)
    t.style = "Table Grid"
    for c, txt in zip(t.rows[0].cells, ("Measure", "Status", "Value", "Owner")):
        c.text = txt
        c.paragraphs[0].runs[0].bold = True
    for k in kpis.itertuples():
        cells = t.add_row().cells
        cells[0].text, cells[1].text, cells[2].text, cells[3].text = k.kpi, k.status, k.value, k.owner
        shade(cells[1], STATUS_FILL[k.status])
    doc.add_paragraph("The full dashboard, with trends and source checks, comes with this brief as a web page and a PDF.")
    path = out / "kpi_brief.docx"
    doc.save(path)
    return path


def write_history(as_of, kpis, out):
    snap = kpis[["kpi", "status", "value", "score"]].copy()
    snap.insert(0, "as_of", as_of.isoformat())
    path = out / "kpi_history.csv"
    if path.exists():
        old = pd.read_csv(path)
        snap = pd.concat([old[old["as_of"] != as_of.isoformat()], snap])
    snap.to_csv(path, index=False)
    return path


def write_pdf(html_path: Path):
    """A PDF copy for Drive and email, printed by Chrome if it is installed. Skipped quietly if not."""
    import shutil
    import subprocess
    chrome = next((c for c in ("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
                               shutil.which("google-chrome"), shutil.which("chromium")) if c and Path(c).exists()), None)
    if not chrome:
        return None
    pdf = html_path.with_suffix(".pdf")
    subprocess.run([chrome, "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
                    f"--print-to-pdf={pdf}", html_path.resolve().as_uri()], capture_output=True, timeout=120)
    return pdf if pdf.exists() else None


def main() -> int:
    ap = argparse.ArgumentParser(description="Monthly KPI dashboard run.")
    ap.add_argument("--progress", default=str(ROOT / "outputs/demo2/progress_export.csv"))
    ap.add_argument("--data", default=str(ROOT / "data/sample"))
    ap.add_argument("--kpis", default=str(HERE / "kpi_definitions.csv"))
    ap.add_argument("--out", default=str(ROOT / "outputs/demo3"))
    ap.add_argument("--approve", choices=["ask", "auto"], default="ask")
    a = ap.parse_args()

    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    progress = pd.read_csv(a.progress, dtype={"goal_number": str})
    src = load_sources(Path(a.data))
    dept = src["department"].iloc[0]["university"] if src["department"] is not None else "Department"
    as_of = date.fromisoformat(str(progress["week_ending"].max()))
    rules, defs = load_rules(), pd.read_csv(a.kpis, dtype={"linked_goal": str})

    ctx = Ctx(progress, src, as_of)
    kpis = build_kpis(defs, ctx)
    ver = verify(ctx, rules, defs)
    outside = outside_plan(ctx, defs, rules)
    items = attention(kpis, ver, outside, ctx.week)
    fresh = freshness(ctx, rules)
    charts = {"trend": chart_status_trend(progress), "budget": chart_budget(ctx, rules), "donors": chart_donors(ctx, next((x for c, x in zip(defs["calculation"], defs["linked_goal"]) if c == "active_donors_vs_pace" and pd.notna(x)), None))}

    counts = kpis["status"].value_counts()
    print(f"{dept}, through {as_of}: Green {counts.get('Green', 0)} | Yellow {counts.get('Yellow', 0)} | "
          f"Red {counts.get('Red', 0)} | No source {counts.get('No source', 0)}")
    draft = write_html(dept, as_of, kpis, ver, outside, items, fresh, charts, out, None)
    print(f"Draft dashboard: {draft}")

    decision = gate("Publish the monthly KPI dashboard to the President and senior staff",
                    "\n".join(f"{n}. {i}" for n, i in enumerate(items, 1)) or "Nothing needs attention.",
                    out / "approval_log.csv", "Director of Athletics", a.approve,
                    as_of=dashboard_approval(as_of))
    if decision != "approve":
        print(f"Decision was '{decision}'. Not published. The draft is marked DRAFT at {draft}")
        return 2
    approval = {"approver": "Director of Athletics", "when": dashboard_approval(as_of)}
    final = write_html(dept, as_of, kpis, ver, outside, items, fresh, charts, out, approval)
    brief = write_brief(dept, as_of, kpis, items, out, approval)
    hist = write_history(as_of, kpis, out)
    pdf = write_pdf(final)
    print(f"\nPUBLISHED:\n  {final}\n  {brief}" + (f"\n  {pdf}" if pdf else "") + f"\nHISTORY:\n  {hist}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
