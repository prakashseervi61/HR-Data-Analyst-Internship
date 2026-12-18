from __future__ import annotations

import json
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "outputs" / "dashboard"
REPORTS = ROOT / "reports"
REPORTS.mkdir(parents=True, exist_ok=True)

spec = json.loads((OUT / "dashboard_spec.json").read_text(encoding="utf-8"))
metrics = pd.read_csv(OUT / "dashboard_metrics.csv")
DOCX = REPORTS / "Week_3_HR_Dashboard_Report.docx"

NAVY = RGBColor(0x1F, 0x38, 0x64)
BLUE = RGBColor(0x2E, 0x5C, 0x9A)
GREY = RGBColor(0x59, 0x59, 0x59)

doc = Document()
normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(10.5)
for name, size in [("Heading 1", 15), ("Heading 2", 12)]:
    st = doc.styles[name]
    st.font.name = "Calibri"
    st.font.size = Pt(size)
    st.font.bold = True
    st.font.color.rgb = NAVY if name == "Heading 1" else BLUE

sec = doc.sections[0]
sec.left_margin = sec.right_margin = Cm(2.0)
sec.top_margin = Cm(1.8)
sec.bottom_margin = Cm(2.0)


def para(text="", *, bold=False, italic=False, size=None, color=None, align=None):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    if size:
        r.font.size = Pt(size)
    if color:
        r.font.color.rgb = color
    if align is not None:
        p.alignment = align
    return p


def table(headers, rows, widths=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    for i, h in enumerate(headers):
        cell = t.rows[0].cells[i]
        cell.text = ""
        run = cell.paragraphs[0].add_run(str(h))
        run.bold = True
        run.font.size = Pt(8.5)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            run = cells[i].paragraphs[0].add_run(str(val))
            run.font.size = Pt(8.5)
    if widths:
        for i, width in enumerate(widths):
            t.columns[i].width = Cm(width)
            for cell in t.columns[i].cells:
                cell.width = Cm(width)
    return t


para()
para(
    "Week 3: Data Visualization & Reporting",
    bold=True,
    size=22,
    color=NAVY,
    align=WD_ALIGN_PARAGRAPH.CENTER,
)
para(
    "HR Workforce Dashboard — Design, Metrics, Interpretations and Recommendations",
    size=12,
    color=GREY,
    align=WD_ALIGN_PARAGRAPH.CENTER,
)
para()
table(
    ["Item", "Detail"],
    [
        ("Prepared for", "Data Analytics Internship — Week 3 Task"),
        (
            "Deliverables",
            "Interactive HTML dashboard, static PNG dashboard, metrics CSV/JSON, Word report",
        ),
        ("Data source", spec["source"]["cleaned_dataset"]),
        ("Statistics source", spec["source"]["statistics"]),
        ("Report date", spec["date"]),
    ],
    [4.0, 12.5],
)
para()
para(
    "This report explains the dashboard submitted for Week 3. Every number in the dashboard "
    "and in this document is generated from the Week 1 cleaned dataset and the Week 2 "
    "statistical outputs. The dataset is simulated, so the findings demonstrate method rather "
    "than describing a real employer.",
    italic=True,
    size=9,
    color=GREY,
)
doc.add_page_break()

doc.add_heading("1. Executive Summary", level=1)
para(
    "The dashboard turns the HR analysis into a single visual view of workforce size, "
    "attrition, overtime, pay, department structure, satisfaction and correlation. Its "
    "principal message is that overtime and low job satisfaction are the clearest actionable "
    "attrition signals, while pay differences are largely structural across departments. The "
    "visual design was chosen so a non-technical HR reader can identify the headline patterns "
    "in under a minute, then use hover labels and annotations to understand the evidence behind "
    "them."
)
for line in [
    "Attrition rate: 15.6% of employees left; overtime rate: 27.1%.",
    "Median monthly income is Rs 83,730, below the mean of Rs 88,292 because of a right-skewed pay distribution.",
    "Employees working overtime leave at roughly twice the rate of employees who do not.",
    "Performance and job satisfaction are positively associated (r = 0.40).",
    "Department explains about 24% of pay variance; department is not significantly related to attrition.",
]:
    doc.add_paragraph(line, style="List Bullet")

doc.add_heading("2. Visual Design Rationale", level=1)
para(
    "The dashboard uses a three-row, two-column grid. Row one answers the operational questions "
    "first: who leaves and who works overtime, and how pay differs by department. Row two shows "
    "behavioural relationships and departmental attrition. Row three shows distribution shape "
    "and the correlation structure. This order moves from direct HR levers to explanatory context."
)
para(
    "Colour is functional, not decorative. Blue represents stayed employees or mean values, "
    "orange represents attrition or negative association, teal represents the fitted "
    "relationship, and grey is used for source notes. Labels state the unit directly on each "
    "axis (INR, %, rating). Legends are placed horizontally at the top of the interactive "
    "version and repeated in the static caption. Annotations identify the single takeaway for "
    "each chart, so the reader is never left to infer the significance of a pattern."
)
para(
    "Interactivity is deliberately limited to hover details, legends and responsive layout. The "
    "static PNG keeps the same visual grammar for Word and GitHub preview. No 3-D effects, "
    "decorative gradients or dual axes are used, because they distort comparison. The full "
    "617-employee scatter is retained with transparency rather than aggregated away, so the "
    "reader can see the spread behind the fitted line."
)

doc.add_heading("3. Metric Definitions", level=1)
para(
    "The table below defines every KPI shown on the dashboard. Units and sources are recorded "
    "in `dashboard_metrics.csv`, which is committed alongside the dashboard."
)
table(
    ["Metric", "Value", "Unit", "Meaning"],
    [
        [str(r.metric), str(r.value), str(r.unit), str(r.interpretation)]
        for r in metrics.itertuples()
    ],
    [4.6, 2.2, 2.6, 7.0],
)

doc.add_heading("4. Chart-by-Chart Interpretation", level=1)
for idx, chart in enumerate(spec["charts"], start=1):
    doc.add_heading(f"4.{idx} {chart['title']}", level=2)
    para(f"What it shows: {chart['title']}.", bold=True)
    para(f"How to read it — legend: {chart['legend']}.")
    para(f"Interpretation / annotation: {chart['annotation']}")

doc.add_page_break()
doc.add_heading("5. Dashboard Image", level=1)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.add_run().add_picture(str(OUT / "hr_workforce_dashboard_static.png"), width=Cm(17.0))
para(
    "Figure 1 — Static version of the interactive dashboard. Source is the committed HR analysis pipeline.",
    italic=True,
    size=8,
    color=GREY,
)

doc.add_heading("6. Key Insights and Recommendations", level=1)
recs = [
    "Prioritise overtime review. Overtime is associated with double the attrition rate and lower satisfaction; it is a controllable workload condition.",
    "Use satisfaction as a leading indicator. Its correlation with performance (r = 0.40) and its link to attrition make pulse surveys valuable if followed by action.",
    "Run pay reviews by department and role. Department explains roughly 24% of pay variance; education and gender do not explain income in this dataset.",
    "Support early-tenure employees. Tenure is protective in the Week 2 logistic model, so onboarding and first-year support are sensible retention levers.",
    "Do not over-interpret department attrition. Differences are small and not statistically significant; avoid targeting departments on this evidence alone.",
]
for rec in recs:
    doc.add_paragraph(rec, style="List Bullet")

doc.add_heading("7. Limitations and Responsible Use", level=1)
for line in [
    "The data is simulated. The charts demonstrate the reporting method; effect sizes do not describe a real organisation.",
    "Association is not causation. Overtime and satisfaction may share underlying causes such as staffing levels or management quality.",
    "The pay distribution is right-skewed; the median is the preferred typical-pay figure.",
    "The dashboard is a monitoring view, not a causal model. Week 4 adds a formal predictive model with a held-out test set.",
]:
    doc.add_paragraph(line, style="List Bullet")

doc.add_heading("8. Reproducibility and Deliverables", level=1)
para("Run the following from the Week 3 folder to rebuild every output:")
for cmd in [
    "python scripts/build_dashboard.py",
    "python scripts/build_report_docx.py",
    "python tests/check_outputs.py",
    "python tests/check_report.py",
]:
    p = doc.add_paragraph()
    r = p.add_run(cmd)
    r.font.name = "Consolas"
    r.font.size = Pt(8.5)
table(
    ["File", "Purpose"],
    [
        (
            "scripts/build_dashboard.py",
            "Builds HTML dashboard, PNG dashboard, metrics CSV and spec JSON",
        ),
        ("scripts/build_report_docx.py", "Builds this Word report"),
        ("outputs/dashboard/hr_workforce_dashboard.html", "Self-contained interactive dashboard"),
        ("outputs/dashboard/hr_workforce_dashboard_static.png", "Static dashboard for Word/GitHub"),
        ("outputs/dashboard/dashboard_metrics.csv", "Machine-readable KPI table"),
        ("outputs/dashboard/dashboard_spec.json", "Charts, legends and annotations source of truth"),
        ("reports/Week_3_Dashboard_Description.txt", "200+ word portal description"),
    ],
    [7.2, 9.8],
)
para()
para(
    "End of report. Generated from committed Week 2 statistics and dashboard artifacts.",
    italic=True,
    size=8,
    color=GREY,
)

doc.save(DOCX)
print(f"Week 3 Word report written to {DOCX}")
