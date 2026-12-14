"""
Builds the Demo 1 one-page workflow (Word) and its flowchart (PNG).

Run:  .venv/bin/python demo1_plan/workflow_doc.py
Writes outputs/demo1/demo1_flowchart.png and outputs/demo1/demo1_workflow.docx

Client-facing rule: no abbreviations and no dashes in anything a reader sees.
"""

from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.patches import FancyBboxPatch, Polygon  # noqa: E402
from docx import Document  # noqa: E402
from docx.shared import Inches, Pt, RGBColor  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "outputs/demo1"
OUT.mkdir(parents=True, exist_ok=True)

NAVY, GOLD, GREY, INK = "#1F3A5F", "#C9A227", "#E9EEF4", "#1B1B1B"
PERSON, SCRIPT, GATE = "#FFF4D6", "#E3ECF7", "#FBE3E3"


def box(ax, x, y, w, h, text, fill, edge=NAVY):
    ax.add_patch(FancyBboxPatch((x - w / 2, y - h / 2), w, h, boxstyle="round,pad=0.02,rounding_size=0.08",
                                fc=fill, ec=edge, lw=1.4))
    ax.text(x, y, text, ha="center", va="center", fontsize=8.6, color=INK, wrap=True)


def diamond(ax, x, y, w, h, text):
    ax.add_patch(Polygon([(x, y + h / 2), (x + w / 2, y), (x, y - h / 2), (x - w / 2, y)],
                         closed=True, fc=GATE, ec=NAVY, lw=1.4))
    ax.text(x, y, text, ha="center", va="center", fontsize=8.4, color=INK)


def arrow(ax, x1, y1, x2, y2, label=None, lx=0.0, ly=0.0, curve=0.0):
    ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                arrowprops=dict(arrowstyle="-|>", color=NAVY, lw=1.3, connectionstyle=f"arc3,rad={curve}"))
    if label:
        ax.text((x1 + x2) / 2 + lx, (y1 + y2) / 2 + ly, label, fontsize=8, color=NAVY, fontweight="bold",
                ha="center", va="center")


def flowchart(path: Path) -> Path:
    fig, ax = plt.subplots(figsize=(7.2, 6.4), dpi=200)
    ax.set_xlim(0, 10.5)
    ax.set_ylim(0, 10.6)
    ax.axis("off")
    cx = 4.2
    box(ax, cx, 9.9, 4.6, 0.75, "1. Director of Athletics fills in the\nintake workbook (yellow cells only)", PERSON)
    box(ax, cx, 8.75, 4.6, 0.75, "2. Script reads the intake and the\ndepartment's data files", SCRIPT)
    box(ax, cx, 7.6, 4.6, 0.75, "3. Script runs the readiness checks:\nmust fix, alignment gaps, data checks", SCRIPT)
    diamond(ax, cx, 6.25, 3.4, 1.35, "4. Anything\nmarked Must fix?")
    box(ax, 8.35, 6.25, 2.9, 1.05, "Script writes the readiness\nreport and stops.\nNothing publishes.", SCRIPT)
    diamond(ax, cx, 4.55, 3.6, 1.45, "5. Approval gate:\nDirector of Athletics\napproves?")
    box(ax, cx, 2.9, 4.6, 0.9, "6. Script builds the strategic plan,\nthe one page summary and the\nobjectives export for Demo 2", SCRIPT)
    box(ax, cx, 1.55, 4.6, 0.75, "7. Leadership shares the plan.\nFinance resolves the data checks.", PERSON)
    box(ax, 8.35, 9.9, 2.9, 0.75, "Leader fixes the intake\nand runs it again", PERSON)

    arrow(ax, cx, 9.52, cx, 9.13)
    arrow(ax, cx, 8.37, cx, 7.98)
    arrow(ax, cx, 7.22, cx, 6.93)
    arrow(ax, cx + 1.7, 6.25, 6.9, 6.25, "Yes", ly=0.18)
    arrow(ax, cx, 5.57, cx, 5.28, "No", lx=0.3)
    arrow(ax, cx, 3.82, cx, 3.36, "Approve", lx=0.55)
    arrow(ax, cx, 2.45, cx, 1.93)
    arrow(ax, 8.35, 6.78, 8.35, 9.52)                     # stop -> leader fixes
    # revise or reject: around the right edge, clear of the stop box
    ax.plot([cx + 1.8, 10.15, 10.15], [4.55, 4.55, 9.9], color=NAVY, lw=1.3)
    arrow(ax, 10.15, 9.9, 9.82, 9.9)
    ax.text(7.95, 4.75, "Revise or reject", fontsize=8, color=NAVY, fontweight="bold", ha="center")
    arrow(ax, 6.9, 9.9, cx + 2.3, 9.9)                    # back to step 1
    ax.text(9.9, 2.9, "Every decision is\nwritten to the\napproval log", fontsize=7.8, color=NAVY, ha="right",
            style="italic")

    for i, (fill, label) in enumerate(((PERSON, "A person does this"), (SCRIPT, "The script does this"),
                                       (GATE, "A decision point"))):
        ax.add_patch(FancyBboxPatch((0.15 + i * 3.15, 0.15), 0.35, 0.3, boxstyle="round,pad=0.01", fc=fill, ec=NAVY))
        ax.text(0.6 + i * 3.15, 0.3, label, fontsize=8, va="center", color=INK)
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)
    return path


SIX = [
    ("What triggers it", "The yearly planning cycle, before the fiscal year starts, or any time leadership updates the plan."),
    ("What goes in", "The intake workbook (identity, situation review, priorities, objectives, initiatives) and the "
                     "department's data files. Only the staff list is required. Finance, ticketing, fundraising, peer "
                     "and prior plan files add more checks when they exist."),
    ("Steps and who does each", "The Director of Athletics fills in the intake. The script reads it, checks it and "
                                "writes the readiness report. The leader fixes anything marked must fix. The Director "
                                "of Athletics approves. The script builds the plan."),
    ("Where a person must approve", "Step 5. Nothing publishes until the Director of Athletics chooses approve, revise "
                                    "or reject, and the choice is written to the approval log."),
    ("What comes out", "The strategic plan, a one page summary, the plan readiness report, the approval log and the "
                       "objectives export that feeds the Demo 2 goals tracker."),
    ("How we know it works", "Tested on two fictional departments. With three planted gaps, the plan refused to "
                             "publish and named all three. Once fixed, it published with 98 of 101 checks passed and two gaps "
                             "leadership accepted on purpose. A "
                             "second department with different priorities and only a staff list runs on the same "
                             "code: its new vocabulary went into the topics list, not the program."),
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
    r = h.add_run("Demo 1 Workflow: Strategic Plan Builder")
    r.bold, r.font.size, r.font.color.rgb = True, Pt(15), RGBColor(0x1F, 0x3A, 0x5F)
    doc.add_paragraph("A leader fills in one workbook. The script checks that the plan holds together, stops if "
                      "anything required is missing, and builds the finished plan once the Director of Athletics "
                      "approves.").runs[0].italic = True
    t = doc.add_table(rows=1, cols=2)
    t.style = "Light Grid Accent 1"
    t.rows[0].cells[0].text, t.rows[0].cells[1].text = "Workflow question", "Answer"
    for q, a in SIX:
        cells = t.add_row().cells
        cells[0].text, cells[1].text = q, a
        cells[0].paragraphs[0].runs[0].bold = True
        cells[0].width, cells[1].width = Inches(1.6), Inches(5.6)
    doc.add_paragraph()
    doc.add_picture(str(png), width=Inches(5.6))
    path = OUT / "demo1_workflow.docx"
    doc.save(path)
    return path


if __name__ == "__main__":
    png = flowchart(OUT / "demo1_flowchart.png")
    print(f"Built {png}\nBuilt {workflow_doc(png)}")
