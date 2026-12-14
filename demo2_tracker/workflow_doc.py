"""
Builds the Demo 2 one-page workflow (Word) and its flowchart (PNG).

Run:  .venv/bin/python demo2_tracker/workflow_doc.py
Writes outputs/demo2/demo2_flowchart.png and outputs/demo2/demo2_workflow.docx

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

OUT = ROOT / "outputs/demo2"
OUT.mkdir(parents=True, exist_ok=True)


def flowchart(path: Path) -> Path:
    fig, ax = plt.subplots(figsize=(7.2, 6.6), dpi=200)
    ax.set_xlim(0, 10.5)
    ax.set_ylim(0, 10.8)
    ax.axis("off")
    cx = 4.2
    box(ax, cx, 10.1, 4.6, 0.75, "1. Script builds the tracker from the approved\nplan: goals, owners, quarterly checkpoints", SCRIPT)
    box(ax, cx, 8.95, 4.6, 0.75, "2. Every Friday, each owner enters one row\nper goal: value, recovery plan, blocked", PERSON)
    box(ax, cx, 7.8, 4.6, 0.75, "3. Script applies the status rules:\nGreen, Yellow or Red for every goal", SCRIPT)
    box(ax, cx, 6.55, 4.6, 0.95, "4. Script drafts the weekly summary: what\nchanged, what is Red, what is overdue,\nroll ups by priority and owner", SCRIPT)
    diamond(ax, cx, 4.95, 3.6, 1.45, "5. Approval gate:\nDirector of Athletics\napproves?")
    box(ax, cx, 3.3, 4.6, 0.9, "6. Script sends the summary to senior staff\nand exports progress for the dashboard\n(Demo 3)", SCRIPT)
    box(ax, cx, 1.95, 4.6, 0.75, "7. Owners of Red and overdue goals\nfollow up before next Friday", PERSON)
    box(ax, 8.4, 8.95, 2.7, 0.75, "Owner corrects\nthe update", PERSON)

    arrow(ax, cx, 9.72, cx, 9.33)
    arrow(ax, cx, 8.57, cx, 8.18)
    arrow(ax, cx, 7.42, cx, 7.03)
    arrow(ax, cx, 6.07, cx, 5.68)
    arrow(ax, cx, 4.22, cx, 3.76, "Approve", lx=0.55)
    arrow(ax, cx, 2.85, cx, 2.33)
    ax.plot([cx + 1.8, 9.95, 9.95], [4.95, 4.95, 8.95], color=NAVY, lw=1.3)  # revise -> owner corrects
    arrow(ax, 9.95, 8.95, 9.76, 8.95)
    ax.text(7.95, 5.15, "Revise", fontsize=8, color=NAVY, fontweight="bold", ha="center")
    arrow(ax, 7.05, 8.95, cx + 2.3, 8.95)
    ax.plot([cx - 2.3, 0.35, 0.35], [1.95, 1.95, 8.95], color=NAVY, lw=1.3)  # weekly loop
    arrow(ax, 0.35, 8.95, cx - 2.3, 8.95)
    ax.text(0.5, 5.4, "Next\nFriday", fontsize=8, color=NAVY, fontweight="bold")
    ax.text(9.9, 2.9, "Every decision is\nwritten to the\napproval log", fontsize=7.8, color=NAVY, ha="right", style="italic")
    ax.text(9.9, 6.9, "Rules live in a\nspreadsheet, not\nin code", fontsize=7.8, color=NAVY, ha="right", style="italic")
    for i, (fill, label) in enumerate(((PERSON, "A person does this"), (SCRIPT, "The script does this"),
                                       (GATE, "A decision point"))):
        ax.add_patch(FancyBboxPatch((0.15 + i * 3.15, 0.15), 0.35, 0.3, boxstyle="round,pad=0.01", fc=fill, ec=NAVY))
        ax.text(0.6 + i * 3.15, 0.3, label, fontsize=8, va="center", color=INK)
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)
    return path


SIX = [
    ("What triggers it", "Every Friday, after owners enter their updates. The tracker itself is built once, when the "
                         "strategic plan is approved."),
    ("What goes in", "The approved goals from the strategic plan, and one row per goal per week from each owner: "
                     "the current value, a recovery plan if behind, and whether the goal is blocked."),
    ("Steps and who does each", "The script builds the tracker. Owners enter updates. The script applies the status "
                                "rules and drafts the summary. The Director of Athletics approves. Owners of Red goals "
                                "follow up."),
    ("Where a person must approve", "Step 5. The summary does not reach senior staff until the Director of Athletics "
                                    "approves it, and every decision is written to the approval log."),
    ("What comes out", "A one page weekly status summary (what changed, what is Red, what is overdue, roll ups by "
                       "priority and owner) and a progress file the dashboard reads."),
    ("How we know it works", "Tested on a full simulated quarter, 13 weeks of updates. Every planted problem was "
                             "caught in the week it happened: a goal falling behind, an owner who stopped updating, a "
                             "blocked goal and two missed September checkpoints. A second department ran on the same "
                             "code."),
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
    r = h.add_run("Demo 2 Workflow: Annual Goals Tracker")
    r.bold, r.font.size, r.font.color.rgb = True, Pt(15), RGBColor(0x1F, 0x3A, 0x5F)
    doc.add_paragraph("The approved plan becomes a year of goals. Owners report every Friday, the script colors each "
                      "goal and flags what needs attention, and senior staff get one page once the Director of "
                      "Athletics approves it.").runs[0].italic = True
    t = doc.add_table(rows=1, cols=2)
    t.style = "Light Grid Accent 1"
    t.rows[0].cells[0].text, t.rows[0].cells[1].text = "Workflow question", "Answer"
    for q, a in SIX:
        cells = t.add_row().cells
        cells[0].text, cells[1].text = q, a
        cells[0].paragraphs[0].runs[0].bold = True
    doc.add_paragraph()
    doc.add_picture(str(png), width=Inches(5.5))
    path = OUT / "demo2_workflow.docx"
    doc.save(path)
    return path


if __name__ == "__main__":
    png = flowchart(OUT / "demo2_flowchart.png")
    print(f"Built {png}\nBuilt {workflow_doc(png)}")
