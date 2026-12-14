"""
Builds the Demo 3 one-page workflow (Word) and its flowchart (PNG).

Run:  .venv/bin/python demo3_dashboard/workflow_doc.py
Writes outputs/demo3/demo3_flowchart.png and outputs/demo3/demo3_workflow.docx

Client-facing rule: no abbreviations and no dashes in anything a reader sees.
"""

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import matplotlib.pyplot as plt  # noqa: E402
from docx import Document  # noqa: E402
from docx.shared import Inches, Pt, RGBColor  # noqa: E402
from matplotlib.patches import FancyBboxPatch  # noqa: E402

from demo1_plan.workflow_doc import GATE, INK, NAVY, PERSON, SCRIPT, arrow, box, diamond  # noqa: E402

OUT = ROOT / "outputs/demo3"
OUT.mkdir(parents=True, exist_ok=True)


def flowchart(path: Path) -> Path:
    fig, ax = plt.subplots(figsize=(7.2, 6.6), dpi=200)
    ax.set_xlim(0, 10.5)
    ax.set_ylim(0, 10.8)
    ax.axis("off")
    cx = 4.2
    box(ax, cx, 10.1, 4.6, 0.75, "1. Month end: Finance, Development and\nTicketing save their exports to the data folder", PERSON)
    box(ax, cx, 8.95, 4.6, 0.75, "2. Script reads the goals tracker (Demo 2)\nand every system file", SCRIPT)
    box(ax, cx, 7.8, 4.6, 0.75, "3. Script calculates each measure and colors\nit with the thresholds in the spreadsheet", SCRIPT)
    box(ax, cx, 6.55, 4.6, 0.95, "4. Script checks owner numbers against the\nsystems and lists budget lines no goal\nis watching", SCRIPT)
    diamond(ax, cx, 4.95, 3.6, 1.45, "5. Approval gate:\nDirector of Athletics\napproves?")
    box(ax, cx, 3.3, 4.6, 0.9, "6. Script publishes the dashboard and the\none page brief, and saves this month\nto the history file", SCRIPT)
    box(ax, cx, 1.95, 4.6, 0.75, "7. Owners reconcile flagged numbers and\nreport back at the next senior staff meeting", PERSON)
    box(ax, 8.4, 8.95, 2.7, 0.75, "Owner or analyst\nfixes the source", PERSON)

    arrow(ax, cx, 9.72, cx, 9.33)
    arrow(ax, cx, 8.57, cx, 8.18)
    arrow(ax, cx, 7.42, cx, 7.03)
    arrow(ax, cx, 6.07, cx, 5.68)
    arrow(ax, cx, 4.22, cx, 3.76, "Approve", lx=0.55)
    arrow(ax, cx, 2.85, cx, 2.33)
    ax.plot([cx + 1.8, 9.95, 9.95], [4.95, 4.95, 8.95], color=NAVY, lw=1.3)
    arrow(ax, 9.95, 8.95, 9.76, 8.95)
    ax.text(7.95, 5.15, "Revise", fontsize=8, color=NAVY, fontweight="bold", ha="center")
    arrow(ax, 7.05, 8.95, cx + 2.3, 8.95)
    ax.plot([cx - 2.3, 0.35, 0.35], [1.95, 1.95, 10.1], color=NAVY, lw=1.3)
    arrow(ax, 0.35, 10.1, cx - 2.3, 10.1)
    ax.text(0.5, 5.4, "Next\nmonth", fontsize=8, color=NAVY, fontweight="bold")
    ax.text(9.9, 2.9, "Every decision is\nwritten to the\napproval log", fontsize=7.8, color=NAVY, ha="right", style="italic")
    ax.text(9.9, 6.9, "Measures and\nthresholds live in a\nspreadsheet, not\nin code", fontsize=7.8, color=NAVY, ha="right", style="italic")
    for i, (fill, label) in enumerate(((PERSON, "A person does this"), (SCRIPT, "The script does this"),
                                       (GATE, "A decision point"))):
        ax.add_patch(FancyBboxPatch((0.15 + i * 3.15, 0.15), 0.35, 0.3, boxstyle="round,pad=0.01", fc=fill, ec=NAVY))
        ax.text(0.6 + i * 3.15, 0.3, label, fontsize=8, va="center", color=INK)
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)
    return path


SIX = [
    ("What triggers it", "Month end, once Finance, Development and Ticketing have closed the month and saved their "
                         "exports. It can also run any week the Director of Athletics wants a fresh view."),
    ("What goes in", "The goals tracker export from Demo 2, the finance, fundraising and ticketing exports for the "
                     "current fiscal year, the latest certified student-athlete records and the staff list."),
    ("Steps and who does each", "Offices save their exports. The script calculates the measures, checks owner numbers "
                                "against the systems and drafts the dashboard. The Director of Athletics approves. "
                                "Owners reconcile anything flagged."),
    ("Where a person must approve", "Step 5. The dashboard stays marked DRAFT and nothing reaches the President until "
                                    "the Director of Athletics approves it, and every decision is written to the approval log."),
    ("What comes out", "A one file dashboard with trends and source checks, a one page brief for the President and "
                       "senior staff, and a history file so next month can show the trend."),
    ("How we know it works", "Tested on the same simulated quarter as Demo 2 with planted problems. It caught an "
                             "attendance number that did not match the ticketing system, a donor count the owner "
                             "stopped reporting, and a travel line 15 percent over budget that no goal covered. A second "
                             "department with fewer systems ran on the same code with one spreadsheet edit."),
]


def workflow_doc(png: Path) -> Path:
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = sec.bottom_margin = Inches(0.5)
    sec.left_margin = sec.right_margin = Inches(0.6)
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(9)
    tag = doc.add_paragraph("FICTIONAL SAMPLE DATA. Demonstration run of the CK1 Strategic Planning Intelligence Framework.")
    tag.runs[0].font.size, tag.runs[0].font.color.rgb = Pt(7), RGBColor(0x66, 0x66, 0x66)
    h = doc.add_paragraph()
    r = h.add_run("Demo 3 Workflow: Key Performance Indicator Dashboard")
    r.bold, r.font.size, r.font.color.rgb = True, Pt(15), RGBColor(0x1F, 0x3A, 0x5F)
    doc.add_paragraph("The plan and the weekly goals meet the department's own systems. Leaders see one page that says "
                      "what is on track, what does not add up and what nobody is watching.").runs[0].italic = True
    t = doc.add_table(rows=1, cols=2)
    t.style = "Light Grid Accent 1"
    t.rows[0].cells[0].text, t.rows[0].cells[1].text = "Workflow question", "Answer"
    for q, a in SIX:
        cells = t.add_row().cells
        cells[0].text, cells[1].text = q, a
        cells[0].paragraphs[0].runs[0].bold = True
    doc.add_paragraph()
    doc.add_picture(str(png), width=Inches(5.5))
    path = OUT / "demo3_workflow.docx"
    doc.save(path)
    return path


if __name__ == "__main__":
    png = flowchart(OUT / "demo3_flowchart.png")
    print(f"Built {png}\nBuilt {workflow_doc(png)}")
