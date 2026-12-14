"""
Turns the approved intake into the strategic plan (Word) and a one-page summary (Word).

Client-facing rule: no abbreviations and no dashes in anything a reader sees.
"""

from datetime import date, datetime
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, RGBColor

NAVY = RGBColor(0x1F, 0x3A, 0x5F)
GREY = RGBColor(0x66, 0x66, 0x66)


def _date(v) -> str:
    if v is None:
        return ""
    if isinstance(v, (datetime, date, pd.Timestamp)):
        return pd.Timestamp(v).strftime("%B %-d, %Y")
    return str(v)


def _table(doc, headers, rows, widths=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Light Grid Accent 1"
    for i, h in enumerate(headers):
        t.rows[0].cells[i].text = h
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = "" if v is None else str(v)
    for row in t.rows:
        for c in row.cells:
            for p in c.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(9)
    return t


def _base(title: str, subtitle: str) -> Document:
    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10.5)
    tag = doc.add_paragraph("FICTIONAL SAMPLE DATA. Demonstration run of the CK1 Strategic Planning Intelligence Framework (strategic plan builder).")
    tag.runs[0].font.size, tag.runs[0].font.color.rgb = Pt(8), GREY
    h = doc.add_heading(title, level=0)
    for run in h.runs:
        run.font.color.rgb = NAVY
    doc.add_paragraph(subtitle).runs[0].italic = True
    return doc


def summary_page(doc, intake, results, approval):
    ident = intake["identity"]
    doc.add_heading("The Plan on One Page", level=1)
    doc.add_paragraph(f"Mission: {ident.get('Mission', '')}")
    doc.add_paragraph(f"Vision: {ident.get('Vision', '')}")
    doc.add_heading("Our priorities this year", level=2)
    objs = intake["Objectives"]
    for _, p in intake["Priorities"].iterrows():
        n = len(objs[objs["Priority number"] == p["Priority number"]])
        doc.add_paragraph(f"{p['Priority']} (sponsor: {p['Executive sponsor']}, {n} objective{'' if n == 1 else 's'})", style="List Number")
    doc.add_heading("Where last year left us", level=2)
    for row in results.year_review:
        doc.add_paragraph(f"{row['Goal']}: {row['Result'][0].lower() + row['Result'][1:]} (target {row['Target']}, actual {row['Actual']})",
                          style="List Bullet")
    doc.add_heading("Plan readiness", level=2)
    doc.add_paragraph(
        f"Plan readiness: {results.checks_passed} of {results.checks_total} checks passed. "
        f"Open alignment gaps accepted by leadership: {len(results.story_gaps)}. Data checks for Finance: {len(results.data_notes)}.")
    doc.add_paragraph(f"Approved by {approval['approver']} on {approval['when']}.")


def build_plan(intake, results, approval, out_dir: Path) -> tuple[Path, Path]:
    ident = intake["identity"]
    dept = ident.get("Department", "Athletics Department")
    years = ident.get("Plan years", "")

    # ---------------- Full plan ----------------
    doc = _base(f"{dept}", f"Strategic Plan, {years}")
    summary_page(doc, intake, results, approval)
    doc.add_page_break()

    doc.add_heading("1. Who We Are", level=1)
    doc.add_paragraph(f"Mission: {ident.get('Mission', '')}")
    doc.add_paragraph(f"Vision: {ident.get('Vision', '')}")
    doc.add_paragraph("Core values:")
    for k, v in ident.items():
        if k.startswith("Core value") and v:
            doc.add_paragraph(str(v), style="List Bullet")

    doc.add_heading("2. Where We Stand", level=1)
    doc.add_paragraph("Every point is labeled as evidence (backed by the department's data) or opinion, with its source.")
    sit = intake["Situation Review"]
    _table(doc, ["Type", "Point", "Basis", "Source"],
           sit[["Type", "Point", "Evidence or opinion", "Source"]].values.tolist())

    doc.add_heading("Last year's goals", level=2)
    _table(doc, ["Goal", "Target", "Actual", "Result"],
           [[r["Goal"], r["Target"], r["Actual"], r["Result"]] for r in results.year_review])

    doc.add_heading("3. How the Plan Responds", level=1)
    doc.add_paragraph("Each strength, weakness, opportunity and threat, and the part of the plan that answers it.")
    _table(doc, ["Type", "Point", "Answered by"],
           [[r["Type"], r["Point"], r["Addressed by"]] for r in results.story_map])

    doc.add_heading("4. Priorities and Objectives", level=1)
    objs, inits = intake["Objectives"], intake["Initiatives"]
    for _, p in intake["Priorities"].iterrows():
        doc.add_heading(f"Priority {p['Priority number']}: {p['Priority']}", level=2)
        doc.add_paragraph(f"Why it matters: {p['Why it matters']}")
        doc.add_paragraph(f"Executive sponsor: {p['Executive sponsor']}")
        rows = []
        for _, o in objs[objs["Priority number"] == p["Priority number"]].iterrows():
            rows.append([o["Objective number"], o["Objective"], o["Owner"], _date(o["Due date"]),
                         o["Measure"], o["Starting point"], o["Target"]])
        _table(doc, ["Number", "Objective", "Owner", "Due", "Measure", "Starting point", "Target"], rows)
        mine = inits[inits["Objective number"].isin([r[0] for r in rows])]
        if len(mine):
            doc.add_paragraph("Initiatives:").runs[0].bold = True
            _table(doc, ["Number", "Initiative", "Owner", "Start", "Finish", "Budget", "Status"],
                   [[i["Initiative number"], i["Initiative"], i["Owner"], _date(i["Start"]), _date(i["Finish"]),
                     f"${float(i['Budget']):,.0f}" if i["Budget"] is not None else "", i["Validation status"]]
                    for _, i in mine.iterrows()])

    doc.add_heading("5. Budget by Priority", level=1)
    rows, total = [], 0
    for _, p in intake["Priorities"].iterrows():
        ids = objs.loc[objs["Priority number"] == p["Priority number"], "Objective number"]
        b = inits.loc[inits["Objective number"].isin(ids), "Budget"].dropna().astype(float).sum()
        total += b
        rows.append([p["Priority"], f"${b:,.0f}"])
    rows.append(["Total initiative budget", f"${total:,.0f}"])
    _table(doc, ["Priority", "Initiative budget"], rows)
    doc.add_paragraph("University budget authority and compliance review still apply to every figure in this plan.").runs[0].italic = True

    doc.add_heading("6. Open Items Leadership Accepted", level=1)
    if results.story_gaps or results.data_notes:
        _table(doc, ["Type", "Item", "What is open", "Next step"],
               [[f.severity, f.item, f.message, f.fix] for f in results.story_gaps + results.data_notes])
    else:
        doc.add_paragraph("None.")

    doc.add_heading("7. Review Schedule", level=1)
    for q in ("September 30", "December 31", "March 31", "June 30"):
        doc.add_paragraph(f"Quarterly review on or before {q}.", style="List Bullet")

    plan_path = out_dir / "strategic_plan.docx"
    doc.save(plan_path)

    # ---------------- One-page summary ----------------
    s = _base(f"{dept}", f"Strategic Plan Summary, {years}")
    summary_page(s, intake, results, approval)
    summary_path = out_dir / "plan_summary.docx"
    s.save(summary_path)
    return plan_path, summary_path
