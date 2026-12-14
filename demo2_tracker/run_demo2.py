"""
Demo 2: Annual Goals Tracker. The weekly run.

One command:
    .venv/bin/python demo2_tracker/run_demo2.py
Options:
    --tracker  the tracker workbook (default: demo2_tracker/ridgeview_goals_tracker_q1.xlsx)
    --week     the Friday to report on, YYYY-MM-DD (default: the latest week with updates)
    --out      where outputs go (default: outputs/demo2)
    --approve  ask (prompt) or auto (approve automatically for a recorded demo)

What happens:
    1. Read the goals and every weekly update from the tracker.
    2. Apply the status rules (status_rules.csv) to each goal, this week and last week.
    3. Roll up by priority and by owner; list what changed, what is Red and what is overdue.
    4. Approval gate: the Director of Athletics approves sending the summary to senior staff (logged).
    5. Write the weekly status summary (Word + Markdown) and the progress export Demo 3 reads.
"""

import argparse
import sys
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
from common.approvals import gate  # noqa: E402
from common.framework import weekly_approval
from demo2_tracker.tracker_core import (assess, fmt, load_goals_from_tracker, load_rules,  # noqa: E402
                                        load_updates, missed_milestones)

ORDER = {"Red": 0, "Yellow": 1, "Green": 2}
FILL = {"Green": "C6EFCE", "Yellow": "FFEB9C", "Red": "FFC7CE"}
NAVY = RGBColor(0x1F, 0x3A, 0x5F)


def evaluate(goals, updates, week, rules):
    rows = []
    for g in goals:
        gu = updates[updates["Goal number"] == g.number]
        now, prev = assess(g, gu, week, rules), assess(g, gu, week - timedelta(days=7), rules)
        rows.append({"goal": g, "now": now, "prev": prev, "missed": missed_milestones(g, gu, week, rules)})
    return rows


def worst(statuses):
    return min(statuses, key=lambda s: ORDER[s]) if statuses else "Green"


def summary_lines(rows, week):
    counts = {c: sum(r["now"]["status"] == c for r in rows) for c in ("Green", "Yellow", "Red")}
    changed = [r for r in rows if r["now"]["status"] != r["prev"]["status"]]
    red = [r for r in rows if r["now"]["status"] == "Red"]
    overdue = [r for r in rows if r["missed"]]
    return counts, changed, red, overdue


def write_markdown(rows, week, out: Path) -> Path:
    counts, changed, red, overdue = summary_lines(rows, week)
    L = [f"# Weekly Goals Status: week ending {week.strftime('%B %-d, %Y')} (FICTIONAL SAMPLE DATA)", "",
         f"**Green {counts['Green']} · Yellow {counts['Yellow']} · Red {counts['Red']}** of {len(rows)} goals", ""]
    L += ["## What changed since last week", ""]
    L += [f"- {r['goal'].number} {r['goal'].goal}: {r['prev']['status']} to **{r['now']['status']}**. {r['now']['reason']}"
          for r in changed] or ["- No status changes."]
    L += ["", "## Red: needs follow-up this week", ""]
    L += [f"- **{r['goal'].number} {r['goal'].goal}** ({r['goal'].owner}): {r['now']['reason']}" for r in red] or ["- None."]
    L += ["", "## Overdue", ""]
    L += [f"- **{r['goal'].number}** ({r['goal'].owner}): {m}" for r in overdue for m in r["missed"]] or ["- Nothing overdue."]
    L += ["", "## Every goal", "", "| Goal | Owner | Status | Now | On pace this week | Why |", "|---|---|---|---|---|---|"]
    for r in sorted(rows, key=lambda r: (ORDER[r["now"]["status"]], r["goal"].number)):
        g, n = r["goal"], r["now"]
        L.append(f"| {g.number} {g.goal} | {g.owner} | {n['status']} | {fmt(n['current'], g.unit)} | "
                 f"{fmt(n['expected'], g.unit)} | {n['reason']} |")
    L += ["", "## By priority", "", "| Priority | Goals | Status |", "|---|---|---|"]
    for pnum in sorted({r["goal"].priority_number for r in rows}):
        pr = [r for r in rows if r["goal"].priority_number == pnum]
        L.append(f"| {pnum}. {pr[0]['goal'].priority} | {len(pr)} | {worst([r['now']['status'] for r in pr])} |")
    L += ["", "## By owner", "", "| Owner | Goals | Green | Yellow | Red |", "|---|---|---|---|---|"]
    for owner in sorted({r["goal"].owner for r in rows}):
        orow = [r["now"]["status"] for r in rows if r["goal"].owner == owner]
        L.append(f"| {owner} | {len(orow)} | {orow.count('Green')} | {orow.count('Yellow')} | {orow.count('Red')} |")
    path = out / f"weekly_status_{week.isoformat()}.md"
    path.write_text("\n".join(L))
    return path


def shade(cell, hex_fill):
    tc = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tc.append(shd)


def write_docx(rows, week, out: Path, approval: dict) -> Path:
    counts, changed, red, overdue = summary_lines(rows, week)
    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10)
    tag = doc.add_paragraph("FICTIONAL SAMPLE DATA. Demonstration run of the CK1 Strategic Planning Intelligence Framework (weekly goals tracker).")
    tag.runs[0].font.size, tag.runs[0].font.color.rgb = Pt(8), RGBColor(0x66, 0x66, 0x66)
    h = doc.add_heading(f"Weekly Goals Status: week ending {week.strftime('%B %-d, %Y')}", level=1)
    for run in h.runs:
        run.font.color.rgb = NAVY
    p = doc.add_paragraph()
    p.add_run(f"Green {counts['Green']}   Yellow {counts['Yellow']}   Red {counts['Red']}").bold = True
    p.add_run(f"   of {len(rows)} goals")

    doc.add_heading("What changed since last week", level=2)
    for r in changed or [None]:
        doc.add_paragraph("No status changes." if r is None else
                          f"{r['goal'].number} {r['goal'].goal}: {r['prev']['status']} to {r['now']['status']}. "
                          f"{r['now']['reason']}", style="List Bullet")
    doc.add_heading("Red: needs follow-up this week", level=2)
    for r in red or [None]:
        doc.add_paragraph("None." if r is None else f"{r['goal'].number} {r['goal'].goal} ({r['goal'].owner}): "
                          f"{r['now']['reason']}", style="List Bullet")
    doc.add_heading("Overdue", level=2)
    items = [f"{r['goal'].number} ({r['goal'].owner}): {m}" for r in overdue for m in r["missed"]]
    for m in items or ["Nothing overdue."]:
        doc.add_paragraph(m, style="List Bullet")

    doc.add_heading("Every goal", level=2)
    t = doc.add_table(rows=1, cols=5)
    t.style = "Light Grid Accent 1"
    for i, hd in enumerate(["Goal", "Owner", "Status", "Now / on pace this week", "Why"]):
        t.rows[0].cells[i].text = hd
    for r in sorted(rows, key=lambda r: (ORDER[r["now"]["status"]], r["goal"].number)):
        g, n = r["goal"], r["now"]
        c = t.add_row().cells
        c[0].text, c[1].text, c[2].text = f"{g.number} {g.goal}", g.owner, n["status"]
        c[3].text = f"{fmt(n['current'], g.unit)} / {fmt(n['expected'], g.unit)}"
        c[4].text = n["reason"]
        shade(c[2], FILL[n["status"]])
    for row in t.rows:
        for cell in row.cells:
            for par in cell.paragraphs:
                for run in par.runs:
                    run.font.size = Pt(8.5)

    doc.add_heading("By priority", level=2)
    t2 = doc.add_table(rows=1, cols=3)
    t2.style = "Light Grid Accent 1"
    for i, hd in enumerate(["Priority", "Goals", "Status (worst goal)"]):
        t2.rows[0].cells[i].text = hd
    for pnum in sorted({r["goal"].priority_number for r in rows}):
        pr = [r for r in rows if r["goal"].priority_number == pnum]
        s = worst([r["now"]["status"] for r in pr])
        c = t2.add_row().cells
        c[0].text, c[1].text, c[2].text = f"{pnum}. {pr[0]['goal'].priority}", str(len(pr)), s
        shade(c[2], FILL[s])

    doc.add_heading("By owner", level=2)
    t3 = doc.add_table(rows=1, cols=5)
    t3.style = "Light Grid Accent 1"
    for i, hd in enumerate(["Owner", "Goals", "Green", "Yellow", "Red"]):
        t3.rows[0].cells[i].text = hd
    for owner in sorted({r["goal"].owner for r in rows}):
        st = [r["now"]["status"] for r in rows if r["goal"].owner == owner]
        c = t3.add_row().cells
        for i, v in enumerate([owner, len(st), st.count("Green"), st.count("Yellow"), st.count("Red")]):
            c[i].text = str(v)
    doc.add_paragraph()
    doc.add_paragraph(f"Approved for senior staff by {approval['approver']} on {approval['when']}.").runs[0].italic = True
    path = out / f"weekly_status_{week.isoformat()}.docx"
    doc.save(path)
    return path


def export_progress(goals, updates, rules, through: date, out: Path) -> Path:
    """Every goal, every week: what Demo 3 reads."""
    recs = []
    weeks = sorted({w for w in updates["Week ending"].dropna() if w <= through})
    for w in weeks:
        for g in goals:
            gu = updates[updates["Goal number"] == g.number]
            a = assess(g, gu, w, rules)
            missed = missed_milestones(g, gu, w, rules)
            pct = None
            if a["current"] is not None and g.target:
                pct = round(100 * a["current"] / g.target, 1)
            recs.append({"week_ending": w, "goal_number": g.number, "priority_number": g.priority_number,
                         "priority": g.priority, "goal": g.goal, "owner": g.owner, "measure": g.measure, "unit": g.unit,
                         "current": a["current"], "expected": None if a["expected"] is None else round(a["expected"], 2),
                         "target": g.target, "percent_of_target": pct, "status": a["status"], "reason": a["reason"],
                         "missed_checkpoints": " | ".join(missed)})
    path = out / "progress_export.csv"
    pd.DataFrame(recs).to_csv(path, index=False)
    return path


def main() -> int:
    ap = argparse.ArgumentParser(description="Weekly goals status run.")
    ap.add_argument("--tracker", default=str(ROOT / "demo2_tracker/ridgeview_goals_tracker_q1.xlsx"))
    ap.add_argument("--week")
    ap.add_argument("--out", default=str(ROOT / "outputs/demo2"))
    ap.add_argument("--approve", choices=["ask", "auto"], default="ask")
    a = ap.parse_args()

    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    rules = load_rules()
    goals = load_goals_from_tracker(Path(a.tracker))
    updates = load_updates(Path(a.tracker))
    if updates.empty:
        print("No weekly updates yet. Owners add rows on the Weekly Updates tab, then run this again.")
        return 1
    week = date.fromisoformat(a.week) if a.week else max(updates["Week ending"].dropna())

    rows = evaluate(goals, updates, week, rules)
    counts, changed, red, overdue = summary_lines(rows, week)
    md = write_markdown(rows, week, out)
    print(f"Week ending {week}: Green {counts['Green']} | Yellow {counts['Yellow']} | Red {counts['Red']}")
    print(f"Changed: {len(changed)} | Red: {len(red)} | Overdue: {sum(len(r['missed']) for r in overdue)}")
    print(f"Draft summary: {md}")

    lines = [f"{r['goal'].number} {r['goal'].owner}: {r['now']['status']}. {r['now']['reason']}"
             for r in rows if r["now"]["status"] != "Green"]
    owner_by_title = "Director of Athletics"
    decision = gate("Send the weekly status summary to senior staff", "\n".join(lines) or "All goals Green.",
                    out / "approval_log.csv", owner_by_title, a.approve,
                    as_of=weekly_approval(week))
    if decision != "approve":
        print(f"Decision was '{decision}'. Summary not sent. Draft kept at {md}")
        return 2
    docx = write_docx(rows, week, out, {"approver": owner_by_title, "when": weekly_approval(week)})
    exp = export_progress(goals, updates, rules, week, out)
    print(f"\nSENT TO SENIOR STAFF:\n  {docx}\n  {md}\nFOR DEMO 3:\n  {exp}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
