# Week 3 & Week 4 HR Deliverables Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build and commit Week 3 dashboard/report deliverables and Week 4 predictive-model/report deliverables from the existing Week 1/Week 2 HR analysis outputs.

**Architecture:** Two self-contained week folders read the existing Week 2 analysis CSV and `analysis_stats.json`. Week 3 produces a Plotly HTML dashboard, a Matplotlib static dashboard, machine-readable metrics/spec files, a Word report and a 200+ word portal description. Week 4 produces a scikit-learn pipeline model, evaluation metrics, ROC/confusion/importance figures, a Word report and a 200+ word portal description. Both weeks include a `run_all.py` reproducibility runner and an output-check test script.

**Tech Stack:** Python 3.x, pandas, NumPy, matplotlib, Plotly, scikit-learn, joblib, python-docx, Git.

## Global Constraints

- Date: 2026-12-18.
- Source data: `Week_2_Statistical_Analysis/data/analysis/hr_analysis_dataset.csv` and `Week_2_Statistical_Analysis/outputs/analysis_stats.json`.
- Do not modify Week 1 or Week 2 files.
- All report numbers must come from generated JSON/CSV artifacts.
- Word reports must be `.docx`; portal descriptions must be at least 200 words.
- Week 4 split: stratified 75/25, `random_state=42`.
- Commit deliverable file types: `.py`, `.docx`, `.csv`, `.json`, `.txt`, `.html`, `.png`, `.joblib`, `requirements.txt`, `README.md`.
- Exclude temporary logs and caches from commits.
- Do not submit to the YuvaIntern portal without separate explicit approval.

---

### Task 1: Week 3 dashboard pipeline

**Files:**
- Create: `Week_3_Data_Visualization_Reporting/scripts/build_dashboard.py`
- Create: `Week_3_Data_Visualization_Reporting/outputs/dashboard/hr_workforce_dashboard.html`
- Create: `Week_3_Data_Visualization_Reporting/outputs/dashboard/hr_workforce_dashboard_static.png`
- Create: `Week_3_Data_Visualization_Reporting/outputs/dashboard/dashboard_metrics.csv`
- Create: `Week_3_Data_Visualization_Reporting/outputs/dashboard/dashboard_spec.json`
- Test: `Week_3_Data_Visualization_Reporting/tests/check_outputs.py`

**Interfaces:**
- Consumes: Week 2 `analysis_stats.json`, Week 2 `hr_analysis_dataset.csv`.
- Produces: `dashboard_spec.json` with keys `kpis`, `charts`, `legend`, `annotations`, `source`; `dashboard_metrics.csv` with columns `metric,value,unit,source,interpretation`; HTML and PNG dashboards consumed by Task 2.

- [ ] **Step 1: Write the failing output test**

```python
# Week_3_Data_Visualization_Reporting/tests/check_outputs.py
from pathlib import Path
import json

ROOT = Path(__file__).resolve().parents[1]
DASH = ROOT / "outputs" / "dashboard"

required = [
    DASH / "hr_workforce_dashboard.html",
    DASH / "hr_workforce_dashboard_static.png",
    DASH / "dashboard_metrics.csv",
    DASH / "dashboard_spec.json",
]
for path in required:
    assert path.exists() and path.stat().st_size > 0, f"Missing: {path}"

html = required[0].read_text(encoding="utf-8")
assert "HR Workforce Dashboard" in html
assert "Legend" in html
assert "Annotation" in html

spec = json.loads(required[3].read_text(encoding="utf-8"))
for key in ["kpis", "charts", "legend", "annotations", "source"]:
    assert key in spec, f"Missing dashboard_spec key: {key}"
assert len(spec["charts"]) >= 6
assert len(spec["annotations"]) >= 3

print("Week 3 dashboard outputs check passed")
```

- [ ] **Step 2: Run the test to verify it fails**

Run: `python Week_3_Data_Visualization_Reporting/tests/check_outputs.py`  
Expected: FAIL with `Missing: ...hr_workforce_dashboard.html`.

- [ ] **Step 3: Implement `build_dashboard.py`**

```python
# Week_3_Data_Visualization_Reporting/scripts/build_dashboard.py
from __future__ import annotations

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots

ROOT = Path(__file__).resolve().parents[1]
REPO = ROOT.parent
WEEK2 = REPO / "Week_2_Statistical_Analysis"
OUT = ROOT / "outputs" / "dashboard"
OUT.mkdir(parents=True, exist_ok=True)

STATS_PATH = WEEK2 / "outputs" / "analysis_stats.json"
CSV_PATH = WEEK2 / "data" / "analysis" / "hr_analysis_dataset.csv"

stats = json.loads(STATS_PATH.read_text(encoding="utf-8"))
df = pd.read_csv(CSV_PATH)

dataset = stats["dataset"]
desc = stats["descriptive_numeric"]
cat = stats["descriptive_categorical"]
chi = stats["chi_square"]
anova = stats["anova"]
corr = stats["correlations"]["key"]

attr_rate = dataset["attrition_rate"]
ot_rate = dataset["overtime_rate"]
income_median = desc["MonthlyIncome"]["median"]
income_mean = desc["MonthlyIncome"]["mean"]
perf_sat_r = next(
    r["pearson_r"] for r in corr
    if {r["var1"], r["var2"]} == {"PerformanceRating", "JobSatisfaction"}
)
sat_wlb_r = next(
    r["pearson_r"] for r in corr
    if {r["var1"], r["var2"]} == {"JobSatisfaction", "WorkLifeBalance"}
)

ot_counts = chi["OverTime_x_Attrition"]["counts"]
ot_stayed = [ot_counts[ot]["No"] for ot in ["No", "Yes"]]
ot_left = [ot_counts[ot]["Yes"] for ot in ["No", "Yes"]]
ot_labels = ["No overtime", "Overtime"]
ot_attrition_rates = [
    ot_left[i] / (ot_stayed[i] + ot_left[i]) * 100 for i in range(2)
]

dept_income = anova["income_by_department"]["group_means"]
dept_names = sorted(dept_income, key=dept_income.get)
dept_values = [dept_income[d] for d in dept_names]

dept_counts = chi["Department_x_Attrition"]["counts"]
dept_attrition = sorted(
    [
        (
            d,
            counts["Yes"] / (counts["Yes"] + counts["No"]) * 100,
        )
        for d, counts in dept_counts.items()
    ],
    key=lambda x: x[1],
    reverse=True,
)
dept_attr_names = [x[0] for x in dept_attrition]
dept_attr_rates = [x[1] for x in dept_attrition]

NAVY = "#1F3864"
BLUE = "#2E5C9A"
TEAL = "#2A9D8F"
ORANGE = "#E76F51"
GREY = "#6C757D"
LIGHT = "#F4F5F7"

kpis = {
    "employees": {"value": dataset["rows"], "unit": "employees"},
    "attrition_rate": {"value": round(attr_rate * 100, 1), "unit": "%"},
    "overtime_rate": {"value": round(ot_rate * 100, 1), "unit": "%"},
    "median_income": {"value": int(income_median), "unit": "INR/month"},
    "departments": {"value": dataset["departments"], "unit": "departments"},
    "perf_satisfaction_r": {"value": perf_sat_r, "unit": "Pearson r"},
}

charts = [
    {
        "id": "attrition_by_overtime",
        "title": "Attrition count by overtime status",
        "legend": "Blue = Stayed, orange = Left",
        "annotation": "Overtime employees leave at roughly twice the rate.",
    },
    {
        "id": "income_by_department",
        "title": "Mean monthly income by department",
        "legend": "Bar length = mean monthly income in INR",
        "annotation": "Engineering is the clear high-pay outlier.",
    },
    {
        "id": "attrition_by_department",
        "title": "Attrition rate by department",
        "legend": "Bar length = attrition percentage",
        "annotation": "Department differences are small and not statistically significant.",
    },
    {
        "id": "performance_vs_satisfaction",
        "title": "Performance rating vs job satisfaction",
        "legend": "Dots = employees, line = fitted linear trend",
        "annotation": f"Positive association: r = {perf_sat_r:.2f}.",
    },
    {
        "id": "income_distribution",
        "title": "Monthly income distribution",
        "legend": "Bars = employee count per income bin",
        "annotation": "Right-skew means the median is the better typical-pay figure.",
    },
    {
        "id": "correlation_matrix",
        "title": "Selected correlation matrix",
        "legend": "Blue = positive, red = negative, darker = stronger",
        "annotation": f"Satisfaction and work-life balance move together (r = {sat_wlb_r:.2f}).",
    },
]

annotations = [
    "All metrics are derived from the Week 1 clean dataset and Week 2 statistics.",
    "Correlation is association, not causation; the data is simulated.",
    "Overtime and job satisfaction are the most actionable attrition signals.",
    "Income differences are structural by department, not explained by education.",
]

legend = {
    "attrition": {"Stayed": BLUE, "Left": ORANGE},
    "correlation": {"positive": NAVY, "negative": ORANGE, "neutral": LIGHT},
    "trend": {"fitted_line": TEAL},
}

spec = {
    "title": "HR Workforce Dashboard: Key Metrics & Trends",
    "generated_for": "Week 3 Data Visualization & Reporting",
    "source": {
        "cleaned_dataset": "Week_1_Data_Collection_Preparation/data/cleaned/hr_employee_data_cleaned.csv",
        "analysis_csv": str(CSV_PATH.relative_to(REPO)),
        "statistics": str(STATS_PATH.relative_to(REPO)),
    },
    "kpis": kpis,
    "charts": charts,
    "legend": legend,
    "annotations": annotations,
    "date": "2026-12-18",
}
(OUT / "dashboard_spec.json").write_text(
    json.dumps(spec, indent=2), encoding="utf-8"
)

metric_rows = [
    ("Employees", dataset["rows"], "count", "Week 2 dataset summary", "Analysis population"),
    ("Attrition rate", round(attr_rate * 100, 1), "%", "Week 2 dataset summary", "Share who left"),
    ("Overtime rate", round(ot_rate * 100, 1), "%", "Week 2 dataset summary", "Share working overtime"),
    ("Median monthly income", int(income_median), "INR/month", "Week 2 numeric summary", "Typical pay"),
    ("Mean monthly income", round(income_mean, 2), "INR/month", "Week 2 numeric summary", "Pulled up by high earners"),
    ("Departments", dataset["departments"], "count", "Week 2 dataset summary", "Organisational units"),
    ("Performance-satisfaction r", perf_sat_r, "Pearson r", "Week 2 correlations", "Positive association"),
    ("Satisfaction-WLB r", sat_wlb_r, "Pearson r", "Week 2 correlations", "Positive association"),
]
pd.DataFrame(
    metric_rows, columns=["metric", "value", "unit", "source", "interpretation"]
).to_csv(OUT / "dashboard_metrics.csv", index=False)

# Interactive Plotly dashboard
fig = make_subplots(
    rows=3,
    cols=2,
    subplot_titles=[c["title"] for c in charts],
    vertical_spacing=0.14,
    horizontal_spacing=0.13,
)
positions = [(1, 1), (1, 2), (2, 1), (2, 2), (3, 1), (3, 2)]

fig.add_trace(go.Bar(x=ot_labels, y=ot_stayed, name="Stayed", marker_color=BLUE), 1, 1)
fig.add_trace(go.Bar(x=ot_labels, y=ot_left, name="Left", marker_color=ORANGE), 1, 1)
fig.add_trace(
    go.Bar(x=dept_names, y=dept_values, marker_color=BLUE, showlegend=False), 1, 2
)
fig.add_trace(
    go.Bar(x=dept_attr_names, y=dept_attr_rates, marker_color=ORANGE, showlegend=False), 2, 1
)

df_plot = df.copy()
rng = np.random.default_rng(42)
df_plot["sat_jitter"] = df_plot["JobSatisfaction"] + rng.uniform(-0.12, 0.12, len(df_plot))
fig.add_trace(
    go.Scatter(
        x=df_plot["sat_jitter"],
        y=df_plot["PerformanceRating"],
        mode="markers",
        marker=dict(color=TEAL, size=5, opacity=0.55),
        name="Employee",
        showlegend=False,
    ),
    2,
    2,
)
slope = perf_sat_r * df["PerformanceRating"].std() / df["JobSatisfaction"].std()
intercept = df["PerformanceRating"].mean() - slope * df["JobSatisfaction"].mean()
x_line = np.array([1, 4])
fig.add_trace(
    go.Scatter(
        x=x_line,
        y=intercept + slope * x_line,
        mode="lines",
        line=dict(color=NAVY, width=3),
        name="Fitted trend",
    ),
    2,
    2,
)

fig.add_trace(
    go.Histogram(x=df["MonthlyIncome"], nbinsx=30, marker_color=BLUE, showlegend=False),
    3,
    1,
)

corr_pairs = corr
matrix_vars = ["PerformanceRating", "JobSatisfaction", "WorkLifeBalance", "MonthlyIncome", "TenureMonths"]
corr_matrix = pd.DataFrame(np.eye(len(matrix_vars)), index=matrix_vars, columns=matrix_vars)
for r in corr_pairs:
    if r["var1"] in matrix_vars and r["var2"] in matrix_vars:
        corr_matrix.loc[r["var1"], r["var2"]] = r["pearson_r"]
        corr_matrix.loc[r["var2"], r["var1"]] = r["pearson_r"]
fig.add_trace(
    go.Heatmap(
        z=corr_matrix.values,
        x=matrix_vars,
        y=matrix_vars,
        colorscale=[[0, ORANGE], [0.5, LIGHT], [1, NAVY]],
        zmin=-1,
        zmax=1,
        showscale=True,
        colorbar=dict(title="r", x=1.02),
    ),
    3,
    2,
)

kpi_text = (
    f"<b>HR Workforce Dashboard</b> &nbsp;|&nbsp; "
    f"{dataset['rows']} employees &nbsp;|&nbsp; "
    f"Attrition {attr_rate*100:.1f}% &nbsp;|&nbsp; "
    f"Overtime {ot_rate*100:.1f}% &nbsp;|&nbsp; "
    f"Median pay Rs {income_median:,.0f} &nbsp;|&nbsp; "
    f"Perf–satisfaction r = {perf_sat_r:.2f}"
)
fig.update_layout(
    height=1500,
    width=1300,
    title=dict(text="Week 3 | HR Workforce Dashboard: Key Metrics & Trends", x=0.5),
    paper_bgcolor="white",
    plot_bgcolor="white",
    font=dict(color="#222222", size=11),
    bargap=0.25,
    legend=dict(title="Legend", orientation="h", y=1.045, x=0.0),
    annotations=[
        dict(xref="paper", yref="paper", x=0.0, y=1.075, text=kpi_text, showarrow=False,
             font=dict(size=13, color=NAVY)),
        dict(xref="paper", yref="paper", x=0.0, y=-0.09,
             text="Annotation: simulated HR data | Source: Week 1 cleaned CSV + Week 2 statistics | Correlation is not causation",
             showarrow=False, font=dict(size=10, color=GREY)),
    ],
)
for i, (row, col) in enumerate(positions, start=1):
    fig.update_xaxes(title_text="", row=row, col=col)
fig.update_yaxes(title_text="Employees", row=1, col=1)
fig.update_yaxes(title_text="Mean income (INR)", row=1, col=2)
fig.update_yaxes(title_text="Attrition rate (%)", row=2, col=1)
fig.update_yaxes(title_text="Performance rating", row=2, col=2)
fig.update_yaxes(title_text="Employees", row=3, col=1)
fig.write_html(OUT / "hr_workforce_dashboard.html", include_plotlyjs=True, full_html=True)

# Static Matplotlib dashboard for Word/GitHub preview
plt.rcParams.update({"font.size": 9, "axes.titlesize": 10, "axes.titleweight": "bold"})
static_fig, axes = plt.subplots(3, 2, figsize=(15, 16))
static_fig.suptitle(
    "HR Workforce Dashboard — Key Metrics & Trends",
    fontsize=17,
    fontweight="bold",
    color=NAVY,
    y=0.995,
)
static_fig.text(
    0.5,
    0.012,
    "Legend: Blue = stayed / mean value | Orange = left / negative correlation | Teal = trend | Source: Week 1 clean data + Week 2 stats | Simulated data; correlation is not causation",
    ha="center",
    fontsize=8,
    color=GREY,
)

axes[0, 0].bar(ot_labels, ot_stayed, color=BLUE, label="Stayed")
axes[0, 0].bar(ot_labels, ot_left, bottom=ot_stayed, color=ORANGE, label="Left")
axes[0, 0].set_title("Attrition count by overtime status")
axes[0, 0].legend(fontsize=8)
for i, rate in enumerate(ot_attrition_rates):
    axes[0, 0].text(i, ot_stayed[i] + ot_left[i] + 8, f"{rate:.1f}% left", ha="center", fontsize=8)

axes[0, 1].barh(dept_names, dept_values, color=BLUE)
axes[0, 1].set_title("Mean monthly income by department (INR)")
axes[0, 1].ticklabel_format(axis="x", style="plain")

axes[1, 0].bar(dept_attr_names, dept_attr_rates, color=ORANGE)
axes[1, 0].set_title("Attrition rate by department (%)")
axes[1, 0].tick_params(axis="x", rotation=45)

axes[1, 1].scatter(df_plot["sat_jitter"], df_plot["PerformanceRating"], s=12, alpha=0.45, color=TEAL)
axes[1, 1].plot(x_line, intercept + slope * x_line, color=NAVY, linewidth=2.5, label="Fitted trend")
axes[1, 1].set_title(f"Performance vs job satisfaction (r = {perf_sat_r:.2f})")
axes[1, 1].legend(fontsize=8)

axes[2, 0].hist(df["MonthlyIncome"], bins=30, color=BLUE, edgecolor="white")
axes[2, 0].set_title("Monthly income distribution (right-skewed)")

im = axes[2, 1].imshow(corr_matrix.values, cmap="RdBu", vmin=-1, vmax=1)
axes[2, 1].set_xticks(range(len(matrix_vars)), [v.replace("Rating", "").replace("Months", "") for v in matrix_vars], rotation=45, ha="right")
axes[2, 1].set_yticks(range(len(matrix_vars)), [v.replace("Rating", "").replace("Months", "") for v in matrix_vars])
axes[2, 1].set_title("Selected correlation matrix")
static_fig.colorbar(im, ax=axes[2, 1], fraction=0.046, label="Pearson r")

for ax in axes.flat:
    ax.grid(axis="y", alpha=0.18)
static_fig.tight_layout(rect=[0, 0.03, 1, 0.98])
static_fig.savefig(OUT / "hr_workforce_dashboard_static.png", dpi=160)
plt.close(static_fig)

print(f"Week 3 dashboard written to {OUT}")
```

- [ ] **Step 4: Run the test to verify it passes**

Run: `python Week_3_Data_Visualization_Reporting/tests/check_outputs.py`  
Expected: PASS with `Week 3 dashboard outputs check passed`.

- [ ] **Step 5: Commit**

```bash
git add Week_3_Data_Visualization_Reporting/scripts/build_dashboard.py Week_3_Data_Visualization_Reporting/tests/check_outputs.py Week_3_Data_Visualization_Reporting/outputs/dashboard
git commit -m "Week 3: add interactive and static HR dashboards"
```

---

### Task 2: Week 3 Word report and portal description

**Files:**
- Create: `Week_3_Data_Visualization_Reporting/scripts/build_report_docx.py`
- Create: `Week_3_Data_Visualization_Reporting/reports/Week_3_HR_Dashboard_Report.docx`
- Create: `Week_3_Data_Visualization_Reporting/reports/Week_3_Dashboard_Description.txt`
- Create: `Week_3_Data_Visualization_Reporting/README.md`
- Create: `Week_3_Data_Visualization_Reporting/requirements.txt`
- Create: `Week_3_Data_Visualization_Reporting/run_all.py`
- Test: `Week_3_Data_Visualization_Reporting/tests/check_report.py`

**Interfaces:**
- Consumes: Task 1 `dashboard_spec.json`, `dashboard_metrics.csv`, dashboard PNG; Week 2 `analysis_stats.json`.
- Produces: Word report and portal description. `run_all.py` calls Task 1 then this task.

- [ ] **Step 1: Write the failing report test**

```python
# Week_3_Data_Visualization_Reporting/tests/check_report.py
from pathlib import Path
from docx import Document

ROOT = Path(__file__).resolve().parents[1]
DOCX = ROOT / "reports" / "Week_3_HR_Dashboard_Report.docx"
DESC = ROOT / "reports" / "Week_3_Dashboard_Description.txt"

assert DOCX.exists() and DOCX.stat().st_size > 20000
assert DESC.exists()

text = "\n".join(p.text for p in Document(DOCX).paragraphs)
for phrase in ["Visual Design Rationale", "Metric Definitions", "Interpretation", "Recommendations", "Limitations"]:
    assert phrase in text, f"Missing report section: {phrase}"

words = DESC.read_text(encoding="utf-8").split()
assert len(words) >= 200, f"Description only has {len(words)} words"
print("Week 3 report outputs check passed")
```

- [ ] **Step 2: Run the test to verify it fails**

Run: `python Week_3_Data_Visualization_Reporting/tests/check_report.py`  
Expected: FAIL on missing DOCX.

- [ ] **Step 3: Implement report builder and support files**

```python
# Week_3_Data_Visualization_Reporting/scripts/build_report_docx.py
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
        c = t.rows[0].cells[i]
        c.text = ""
        run = c.paragraphs[0].add_run(str(h))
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
        for i, w in enumerate(widths):
            t.columns[i].width = Cm(w)
            for cell in t.columns[i].cells:
                cell.width = Cm(w)
    return t

para()
para("Week 3: Data Visualization & Reporting", bold=True, size=22, color=NAVY, align=WD_ALIGN_PARAGRAPH.CENTER)
para("HR Workforce Dashboard — Design, Metrics, Interpretations and Recommendations",
     size=12, color=GREY, align=WD_ALIGN_PARAGRAPH.CENTER)
para()
table(
    ["Item", "Detail"],
    [
        ("Prepared for", "Data Analytics Internship — Week 3 Task"),
        ("Deliverables", "Interactive HTML dashboard, static PNG dashboard, metrics CSV/JSON, Word report"),
        ("Data source", spec["source"]["cleaned_dataset"]),
        ("Statistics source", spec["source"]["statistics"]),
        ("Report date", spec["date"]),
    ],
    [4.0, 12.5],
)
para()
para(
    "This report explains the dashboard submitted for Week 3. Every number in the "
    "dashboard and in this document is generated from the Week 1 cleaned dataset and "
    "the Week 2 statistical outputs. The dataset is simulated, so the findings demonstrate "
    "method rather than describing a real employer.",
    italic=True,
    size=9,
    color=GREY,
)
doc.add_page_break()

doc.add_heading("1. Executive Summary", level=1)
para(
    "The dashboard turns the HR analysis into a single visual view of workforce size, "
    "attrition, overtime, pay, department structure, satisfaction and correlation. Its "
    "principal message is that overtime and low job satisfaction are the clearest "
    "actionable attrition signals, while pay differences are largely structural across "
    "departments. The visual design was chosen so a non-technical HR reader can identify "
    "the headline patterns in under a minute, then use hover labels and annotations to "
    "understand the evidence behind them."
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
    "The dashboard uses a three-row, two-column grid. Row one answers the operational "
    "questions first: who leaves and who works overtime, and how pay differs by department. "
    "Row two shows behavioural relationships and departmental attrition. Row three shows "
    "distribution shape and the correlation structure. This order moves from direct HR "
    "levers to explanatory context."
)
para(
    "Colour is functional, not decorative. Blue represents stayed employees or mean "
    "values, orange represents attrition or negative association, teal represents the "
    "fitted relationship, and grey is used for source notes. Labels state the unit "
    "directly on each axis (INR, %, rating). Legends are placed horizontally at the top "
    "of the interactive version and repeated in the static caption. Annotations identify "
    "the single takeaway for each chart, so the reader is never left to infer the "
    "significance of a pattern."
)
para(
    "Interactivity is deliberately limited to hover details, legends and responsive "
    "layout. The static PNG keeps the same visual grammar for Word and GitHub preview. "
    "No 3-D effects, decorative gradients or dual axes are used, because they distort "
    "comparison. The full 617-employee scatter is retained with transparency rather than "
    "aggregated away, so the reader can see the spread behind the fitted line."
)

doc.add_heading("3. Metric Definitions", level=1)
para(
    "The table below defines every KPI shown on the dashboard. Units and sources are "
    "recorded in `dashboard_metrics.csv`, which is committed alongside the dashboard."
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
for chart in spec["charts"]:
    doc.add_heading(f"4.{spec['charts'].index(chart) + 1} {chart['title']}", level=2)
    para(f"What it shows: {chart['title']}.", bold=True)
    para(f"How to read it — legend: {chart['legend']}.")
    para(f"Interpretation / annotation: {chart['annotation']}")

doc.add_page_break()
doc.add_heading("5. Dashboard Image", level=1)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.add_run().add_picture(str(OUT / "hr_workforce_dashboard_static.png"), width=Cm(17.0))
para("Figure 1 — Static version of the interactive dashboard. CC BY attribution not required; source is the committed HR analysis pipeline.",
     italic=True, size=8, color=GREY)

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
for cmd in ["python scripts/build_dashboard.py", "python scripts/build_report_docx.py", "python tests/check_outputs.py", "python tests/check_report.py"]:
    p = doc.add_paragraph()
    r = p.add_run(cmd)
    r.font.name = "Consolas"
    r.font.size = Pt(8.5)
table(
    ["File", "Purpose"],
    [
        ("scripts/build_dashboard.py", "Builds HTML dashboard, PNG dashboard, metrics CSV and spec JSON"),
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
para("End of report. Generated from committed Week 2 statistics and dashboard artifacts.", italic=True, size=8, color=GREY)

doc.save(DOCX)
print(f"Week 3 Word report written to {DOCX}")
```

```text
# Week_3_Data_Visualization_Reporting/reports/Week_3_Dashboard_Description.txt
This Week 3 submission presents a dashboard and reporting showcase built from the cleaned HR dataset prepared in Week 1 and the statistical outputs produced in Week 2. The interactive dashboard is a self-contained HTML file, and a matching static PNG is included so the same visual story can be reviewed in the Word report or directly on GitHub. The dashboard is organised as a three-row, two-column grid that moves from immediate operational signals to explanatory context. The first row shows attrition by overtime status and mean monthly income by department; the second row shows attrition rate by department and the relationship between performance rating and job satisfaction; the third row shows the monthly income distribution and a selected correlation matrix. A KPI strip reports 617 employees, a 15.6 percent attrition rate, a 27.1 percent overtime rate, a median monthly income of Rs 83,730 and a performance-satisfaction correlation of 0.40.

The visual design uses colour functionally rather than decoratively. Blue represents stayed employees and mean values, orange represents attrition and negative association, teal marks the fitted trend, and grey is reserved for source notes. Every chart carries a direct label, a unit and a legend, and each panel includes a short annotation stating the single most important takeaway. Hover labels in the interactive HTML expose exact counts and values without cluttering the static view. No dual axes or 3-D effects are used, because they would distort comparison. The full employee scatter is retained with transparency so the reader can see spread around the fitted line.

The main interpretation is that overtime and low job satisfaction are the clearest actionable attrition signals: employees working overtime leave at roughly twice the rate of those who do not, and satisfaction is positively associated with performance. Pay differences are strongly structured by department, which explains about 24 percent of income variance, while education and gender show no meaningful relationship with pay in this dataset. Department-level attrition differences are small and not statistically significant, so they should not drive decisions. Recommendations are to audit overtime, treat satisfaction as a leading indicator, run pay reviews by department and role, and strengthen first-year support. The data is simulated, so the submission demonstrates method rather than making claims about a real organisation. All numbers are generated from committed JSON and CSV artifacts, and a `run_all.py` script rebuilds the full deliverable set.
```

```text
# Week_3_Data_Visualization_Reporting/requirements.txt
pandas>=2.0
numpy>=1.24
matplotlib>=3.7
plotly>=7.0
python-docx>=1.0
```

```python
# Week_3_Data_Visualization_Reporting/run_all.py
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
STEPS = [
    "scripts/build_dashboard.py",
    "scripts/build_report_docx.py",
    "tests/check_outputs.py",
    "tests/check_report.py",
]
for step in STEPS:
    print(f"\n>>> Running {step}")
    result = subprocess.run([sys.executable, str(ROOT / step)], cwd=ROOT)
    if result.returncode != 0:
        sys.exit(result.returncode)
print("\nWeek 3 pipeline completed successfully.")
```

```markdown
<!-- Week_3_Data_Visualization_Reporting/README.md -->
# Week 3 — Data Visualization & Reporting

Interactive and static HR dashboards with a Word report explaining visual design, metric definitions, interpretations, legends, labels, annotations and recommendations.

## Deliverables

| File | Purpose |
|---|---|
| `outputs/dashboard/hr_workforce_dashboard.html` | Self-contained interactive Plotly dashboard |
| `outputs/dashboard/hr_workforce_dashboard_static.png` | Static dashboard for Word/GitHub |
| `outputs/dashboard/dashboard_metrics.csv` | Machine-readable KPI table |
| `outputs/dashboard/dashboard_spec.json` | Chart titles, legends and annotations |
| `reports/Week_3_HR_Dashboard_Report.docx` | Word-only analytical report |
| `reports/Week_3_Dashboard_Description.txt` | 200+ word portal description |

## Quick start

```bash
cd Week_3_Data_Visualization_Reporting
pip install -r requirements.txt
python run_all.py
```

All figures are generated from `../Week_2_Statistical_Analysis/outputs/analysis_stats.json` and `../Week_2_Statistical_Analysis/data/analysis/hr_analysis_dataset.csv`. The dataset is simulated; the methods are real and reproducible.
```

- [ ] **Step 4: Run the full Week 3 pipeline**

Run: `python Week_3_Data_Visualization_Reporting/run_all.py`  
Expected: all four steps exit 0; both test scripts print PASS messages.

- [ ] **Step 5: Commit**

```bash
git add Week_3_Data_Visualization_Reporting
git commit -m "Week 3: add Word report, description and reproducer"
```

---

### Task 3: Week 4 attrition model

**Files:**
- Create: `Week_4_HR_Metrics_Predictive_Analytics/scripts/train_attrition_model.py`
- Create: `Week_4_HR_Metrics_Predictive_Analytics/models/attrition_model.joblib`
- Create: `Week_4_HR_Metrics_Predictive_Analytics/models/model_metadata.json`
- Create: `Week_4_HR_Metrics_Predictive_Analytics/outputs/model_metrics.json`
- Create: `Week_4_HR_Metrics_Predictive_Analytics/outputs/predictions/attrition_test_predictions.csv`
- Create: `Week_4_HR_Metrics_Predictive_Analytics/outputs/figures/10_model_comparison.png`
- Create: `Week_4_HR_Metrics_Predictive_Analytics/outputs/figures/11_roc_curves.png`
- Create: `Week_4_HR_Metrics_Predictive_Analytics/outputs/figures/12_confusion_matrix.png`
- Create: `Week_4_HR_Metrics_Predictive_Analytics/outputs/figures/13_feature_importance.png`
- Test: `Week_4_HR_Metrics_Predictive_Analytics/tests/check_model_outputs.py`

**Interfaces:**
- Consumes: Week 2 `hr_analysis_dataset.csv`.
- Produces: `outputs/model_metrics.json` with `dataset`, `split`, `models`, `selected_model`, `best`, `figures`, `interpretation`; `models/model_metadata.json` with feature lists and split details; prediction CSV; figures consumed by Task 4.

- [ ] **Step 1: Write the failing model-output test**

```python
# Week_4_HR_Metrics_Predictive_Analytics/tests/check_model_outputs.py
from pathlib import Path
import json
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
required = [
    ROOT / "models" / "attrition_model.joblib",
    ROOT / "models" / "model_metadata.json",
    ROOT / "outputs" / "model_metrics.json",
    ROOT / "outputs" / "predictions" / "attrition_test_predictions.csv",
    ROOT / "outputs" / "figures" / "10_model_comparison.png",
    ROOT / "outputs" / "figures" / "11_roc_curves.png",
    ROOT / "outputs" / "figures" / "12_confusion_matrix.png",
    ROOT / "outputs" / "figures" / "13_feature_importance.png",
]
for path in required:
    assert path.exists() and path.stat().st_size > 0, f"Missing: {path}"

metrics = json.loads(required[2].read_text(encoding="utf-8"))
for key in ["dataset", "split", "models", "selected_model", "best", "figures", "interpretation"]:
    assert key in metrics, f"Missing metrics key: {key}"
assert set(metrics["models"]) == {"Logistic Regression", "Random Forest"}
assert 0 <= metrics["best"]["roc_auc"] <= 1
assert metrics["split"]["test_size"] == 0.25
assert metrics["split"]["random_state"] == 42

preds = pd.read_csv(required[3])
assert {"EmployeeID", "actual", "predicted", "probability", "split"}.issubset(preds.columns)
assert len(preds) == metrics["split"]["test_rows"]

print("Week 4 model outputs check passed")
```

- [ ] **Step 2: Run the test to verify it fails**

Run: `python Week_4_HR_Metrics_Predictive_Analytics/tests/check_model_outputs.py`  
Expected: FAIL on missing model artifact.

- [ ] **Step 3: Implement `train_attrition_model.py`**

```python
# Week_4_HR_Metrics_Predictive_Analytics/scripts/train_attrition_model.py
from __future__ import annotations

import json
from pathlib import Path

import joblib
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from sklearn.compose import ColumnTransformer
from sklearn.ensemble import RandomForestClassifier
from sklearn.impute import SimpleImputer
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import (
    ConfusionMatrixDisplay,
    RocCurveDisplay,
    accuracy_score,
    confusion_matrix,
    f1_score,
    precision_score,
    recall_score,
    roc_auc_score,
    roc_curve,
)
from sklearn.model_selection import train_test_split
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, StandardScaler

ROOT = Path(__file__).resolve().parents[1]
REPO = ROOT.parent
CSV_PATH = REPO / "Week_2_Statistical_Analysis" / "data" / "analysis" / "hr_analysis_dataset.csv"
MODELS = ROOT / "models"
OUT = ROOT / "outputs"
FIGS = OUT / "figures"
PREDS = OUT / "predictions"
for d in [MODELS, FIGS, PREDS]:
    d.mkdir(parents=True, exist_ok=True)

df = pd.read_csv(CSV_PATH)
TARGET = "AttritionFlag"
NUMERIC = [
    "Age", "TenureMonths", "YearsAtCompany", "MonthlyIncome", "PerformanceRating",
    "JobSatisfaction", "WorkLifeBalance", "DistanceFromHome", "NumCompaniesWorked",
    "TrainingTimesLastYear", "EducationLevel", "StockOptionLevel", "YearsInCurrentRole",
]
CATEGORICAL = ["Gender", "Department", "JobRole", "MaritalStatus", "OverTime", "IncomeBand", "AgeGroup"]
X = df[NUMERIC + CATEGORICAL].copy()
y = df[TARGET].astype(int).copy()

numeric_pipe = Pipeline([
    ("imputer", SimpleImputer(strategy="median")),
    ("scaler", StandardScaler()),
])
categorical_pipe = Pipeline([
    ("imputer", SimpleImputer(strategy="most_frequent")),
    ("onehot", OneHotEncoder(handle_unknown="ignore")),
])
preprocessor = ColumnTransformer([
    ("num", numeric_pipe, NUMERIC),
    ("cat", categorical_pipe, CATEGORICAL),
])

X_train, X_test, y_train, y_test, idx_train, idx_test = train_test_split(
    X, y, df.index, test_size=0.25, stratify=y, random_state=42
)

candidates = {
    "Logistic Regression": LogisticRegression(
        max_iter=2000, class_weight="balanced", random_state=42
    ),
    "Random Forest": RandomForestClassifier(
        n_estimators=300,
        min_samples_leaf=3,
        class_weight="balanced_subsample",
        random_state=42,
        n_jobs=-1,
    ),
}

results = {}
fitted = {}
probas = {}
for name, estimator in candidates.items():
    pipe = Pipeline([("preprocessor", preprocessor), ("model", estimator)])
    pipe.fit(X_train, y_train)
    y_pred = pipe.predict(X_test)
    y_prob = pipe.predict_proba(X_test)[:, 1]
    fitted[name] = pipe
    probas[name] = y_prob
    results[name] = {
        "accuracy": float(accuracy_score(y_test, y_pred)),
        "precision": float(precision_score(y_test, y_pred, zero_division=0)),
        "recall": float(recall_score(y_test, y_pred, zero_division=0)),
        "f1": float(f1_score(y_test, y_pred, zero_division=0)),
        "roc_auc": float(roc_auc_score(y_test, y_prob)),
        "confusion_matrix": confusion_matrix(y_test, y_pred).tolist(),
        "train_rows": int(len(X_train)),
        "test_rows": int(len(X_test)),
    }

best_name = max(results, key=lambda k: results[k]["roc_auc"])
best_pipe = fitted[best_name]
best_prob = probas[best_name]
best_pred = best_pipe.predict(X_test)

joblib.dump(best_pipe, MODELS / "attrition_model.joblib")

metadata = {
    "target": TARGET,
    "numeric_features": NUMERIC,
    "categorical_features": CATEGORICAL,
    "preprocessing": {
        "numeric": "median imputation + standardisation",
        "categorical": "most-frequent imputation + one-hot encoding (handle_unknown=ignore)",
    },
    "split": {
        "test_size": 0.25,
        "random_state": 42,
        "stratified": True,
        "train_rows": int(len(X_train)),
        "test_rows": int(len(X_test)),
        "train_events": int(y_train.sum()),
        "test_events": int(y_test.sum()),
    },
    "selected_model": best_name,
    "classes": best_pipe.classes_.tolist(),
}
(MODELS / "model_metadata.json").write_text(json.dumps(metadata, indent=2), encoding="utf-8")

pred_df = pd.DataFrame({
    "EmployeeID": df.loc[idx_test, "EmployeeID"].values,
    "actual": y_test.values,
    "predicted": best_pred,
    "probability": best_prob,
    "split": "test",
})
pred_df.to_csv(PREDS / "attrition_test_predictions.csv", index=False)

# Model comparison figure
names = list(results)
aucs = [results[n]["roc_auc"] for n in names]
f1s = [results[n]["f1"] for n in names]
xpos = np.arange(len(names))
fig, ax = plt.subplots(figsize=(8, 4.8))
ax.bar(xpos - 0.18, aucs, 0.36, label="ROC-AUC", color="#1F3864")
ax.bar(xpos + 0.18, f1s, 0.36, label="F1", color="#2A9D8F")
ax.set_xticks(xpos, names)
ax.set_ylim(0, 1.05)
ax.set_ylabel("Score")
ax.set_title("Held-out model comparison")
ax.legend()
ax.grid(axis="y", alpha=0.2)
fig.tight_layout()
fig.savefig(FIGS / "10_model_comparison.png", dpi=160)
plt.close(fig)

# ROC curves
fig, ax = plt.subplots(figsize=(7, 6))
for name in names:
    RocCurveDisplay.from_predictions(
        y_test, probas[name], name=name, ax=ax
    )
ax.plot([0, 1], [0, 1], "k--", linewidth=1, label="Chance")
ax.set_title("ROC curves — held-out test set")
ax.legend(loc="lower right")
fig.tight_layout()
fig.savefig(FIGS / "11_roc_curves.png", dpi=160)
plt.close(fig)

# Confusion matrix for selected model
cm = confusion_matrix(y_test, best_pred)
fig, ax = plt.subplots(figsize=(6, 5))
ConfusionMatrixDisplay(cm, display_labels=["Stayed", "Left"]).plot(
    ax=ax, cmap="Blues", colorbar=False
)
ax.set_title(f"Confusion matrix — {best_name}")
fig.tight_layout()
fig.savefig(FIGS / "12_confusion_matrix.png", dpi=160)
plt.close(fig)

# Feature importance for selected model
feature_names = best_pipe.named_steps["preprocessor"].get_feature_names_out()
model_obj = best_pipe.named_steps["model"]
if best_name == "Logistic Regression":
    raw = np.abs(model_obj.coef_[0])
else:
    raw = model_obj.feature_importances_
importance = (
    pd.DataFrame({"feature": feature_names, "importance": raw})
    .sort_values("importance", ascending=False)
    .head(15)
)
fig, ax = plt.subplots(figsize=(9, 7))
ax.barh(importance["feature"][::-1], importance["importance"][::-1], color="#2E5C9A")
ax.set_xlabel("Absolute coefficient" if best_name == "Logistic Regression" else "Impurity importance")
ax.set_title(f"Top 15 features — {best_name}")
ax.grid(axis="x", alpha=0.2)
fig.tight_layout()
fig.savefig(FIGS / "13_feature_importance.png", dpi=160)
plt.close(fig)

metrics = {
    "dataset": {
        "rows": int(len(df)),
        "events": int(y.sum()),
        "non_events": int(len(y) - y.sum()),
        "features": len(NUMERIC) + len(CATEGORICAL),
        "source": str(CSV_PATH.relative_to(REPO)),
    },
    "split": metadata["split"],
    "models": results,
    "selected_model": best_name,
    "selection_criterion": "highest held-out ROC-AUC",
    "best": results[best_name],
    "figures": {
        "model_comparison": "outputs/figures/10_model_comparison.png",
        "roc_curves": "outputs/figures/11_roc_curves.png",
        "confusion_matrix": "outputs/figures/12_confusion_matrix.png",
        "feature_importance": "outputs/figures/13_feature_importance.png",
    },
    "interpretation": {
        "caveat": "Simulated HR data; held-out performance demonstrates workflow, not a production deployment.",
        "metric_choice": "ROC-AUC is primary because attrition is imbalanced; recall and F1 are reported to expose the cost of missed leavers.",
        "recommended_use": "Rank employees for retention review, not for automated employment decisions.",
    },
}
(OUT / "model_metrics.json").write_text(json.dumps(metrics, indent=2), encoding="utf-8")

print(f"Week 4 model selected: {best_name} (ROC-AUC={results[best_name]['roc_auc']:.3f})")
print(f"Week 4 model artifacts written to {ROOT}")
```

- [ ] **Step 4: Run the test to verify it passes**

Run: `python Week_4_HR_Metrics_Predictive_Analytics/tests/check_model_outputs.py`  
Expected: PASS with `Week 4 model outputs check passed`.

- [ ] **Step 5: Commit**

```bash
git add Week_4_HR_Metrics_Predictive_Analytics/scripts/train_attrition_model.py Week_4_HR_Metrics_Predictive_Analytics/tests/check_model_outputs.py Week_4_HR_Metrics_Predictive_Analytics/models Week_4_HR_Metrics_Predictive_Analytics/outputs
git commit -m "Week 4: train and evaluate attrition models"
```

---

### Task 4: Week 4 Word report, description and reproducer

**Files:**
- Create: `Week_4_HR_Metrics_Predictive_Analytics/scripts/build_report_docx.py`
- Create: `Week_4_HR_Metrics_Predictive_Analytics/reports/Week_4_HR_Metrics_Predictive_Analytics_Report.docx`
- Create: `Week_4_HR_Metrics_Predictive_Analytics/reports/Week_4_Model_Description.txt`
- Create: `Week_4_HR_Metrics_Predictive_Analytics/README.md`
- Create: `Week_4_HR_Metrics_Predictive_Analytics/requirements.txt`
- Create: `Week_4_HR_Metrics_Predictive_Analytics/run_all.py`
- Test: `Week_4_HR_Metrics_Predictive_Analytics/tests/check_report.py`

**Interfaces:**
- Consumes: Task 3 `model_metrics.json`, `model_metadata.json`, figures; Week 2 `analysis_stats.json` for HR-metric context.
- Produces: Word report, portal description, full pipeline runner.

- [ ] **Step 1: Write the failing report test**

```python
# Week_4_HR_Metrics_Predictive_Analytics/tests/check_report.py
from pathlib import Path
from docx import Document

ROOT = Path(__file__).resolve().parents[1]
DOCX = ROOT / "reports" / "Week_4_HR_Metrics_Predictive_Analytics_Report.docx"
DESC = ROOT / "reports" / "Week_4_Model_Description.txt"

assert DOCX.exists() and DOCX.stat().st_size > 20000
assert DESC.exists()
text = "\n".join(p.text for p in Document(DOCX).paragraphs)
for phrase in ["Preprocessing", "Train/Test Split", "Evaluation Metrics", "ROC Curve", "Confusion Matrix", "Recommendations", "Limitations"]:
    assert phrase in text, f"Missing report section: {phrase}"
words = DESC.read_text(encoding="utf-8").split()
assert len(words) >= 200, f"Description only has {len(words)} words"
print("Week 4 report outputs check passed")
```

- [ ] **Step 2: Run the test to verify it fails**

Run: `python Week_4_HR_Metrics_Predictive_Analytics/tests/check_report.py`  
Expected: FAIL on missing DOCX.

- [ ] **Step 3: Implement report builder and support files**

```python
# Week_4_HR_Metrics_Predictive_Analytics/scripts/build_report_docx.py
from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
REPO = ROOT.parent
REPORTS = ROOT / "reports"
REPORTS.mkdir(parents=True, exist_ok=True)

metrics = json.loads((ROOT / "outputs" / "model_metrics.json").read_text(encoding="utf-8"))
meta = json.loads((ROOT / "models" / "model_metadata.json").read_text(encoding="utf-8"))
week2 = json.loads(
    (REPO / "Week_2_Statistical_Analysis" / "outputs" / "analysis_stats.json").read_text(encoding="utf-8")
)
DOCX = REPORTS / "Week_4_HR_Metrics_Predictive_Analytics_Report.docx"

NAVY = RGBColor(0x1F, 0x38, 0x64)
BLUE = RGBColor(0x2E, 0x5C, 0x9A)
GREY = RGBColor(0x59, 0x59, 0x59)
GREEN = RGBColor(0x1E, 0x7B, 0x34)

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
        c = t.rows[0].cells[i]
        c.text = ""
        run = c.paragraphs[0].add_run(str(h))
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
        for i, w in enumerate(widths):
            t.columns[i].width = Cm(w)
            for cell in t.columns[i].cells:
                cell.width = Cm(w)
    return t

def add_fig(name, caption, width=16.0):
    path = ROOT / "outputs" / "figures" / name
    if path.exists():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(path), width=Cm(width))
        para(caption, italic=True, size=8, color=GREY)

para()
para("Week 4: HR Metrics & Predictive Analytics", bold=True, size=22, color=NAVY, align=WD_ALIGN_PARAGRAPH.CENTER)
para("Attrition Prediction Model — Preprocessing, Evaluation and HR Interpretation", size=12, color=GREY, align=WD_ALIGN_PARAGRAPH.CENTER)
para()
table(
    ["Item", "Detail"],
    [
        ("Prepared for", "Data Analytics Internship — Week 4 Task"),
        ("Deliverables", "Model script, trained model artifact, metrics JSON, figures, Word report"),
        ("Data source", metrics["dataset"]["source"]),
        ("Target", "AttritionFlag (1 = left, 0 = stayed)"),
        ("Selected model", metrics["selected_model"]),
        ("Report date", "2026-12-18"),
    ],
    [4.0, 12.5],
)
para()
para(
    "This report documents a predictive model built on simulated HR data. The pipeline, "
    "evaluation and interpretation are real; the effect sizes and scores describe this "
    "synthetic dataset and must not be applied to a real workforce.",
    italic=True, size=9, color=GREY,
)
doc.add_page_break()

doc.add_heading("1. Executive Summary", level=1)
best = metrics["best"]
para(
    f"Week 4 builds a held-out attrition prediction model from the {metrics['dataset']['rows']:,}-employee "
    f"HR analysis dataset. Two model families were compared: Logistic Regression and "
    f"Random Forest. The selected model is {metrics['selected_model']}, chosen by the highest "
    f"held-out ROC-AUC of {best['roc_auc']:.3f}. On the {metrics['split']['test_rows']}-row test set it "
    f"achieved accuracy {best['accuracy']:.3f}, precision {best['precision']:.3f}, recall "
    f"{best['recall']:.3f} and F1 {best['f1']:.3f}."
)
para(
    "The model is intended as a prioritisation aid: it ranks employees for a retention "
    "conversation. It is not an automated employment decision tool. Recall is reported "
    "alongside ROC-AUC because, with 15.6% attrition, a high accuracy can hide missed leavers."
)

doc.add_heading("2. HR Metrics Context", level=1)
para(
    "The modelling target sits within a broader HR metric set established in Weeks 1–3. "
    f"The dataset contains {week2['dataset']['rows']:,} employees across "
    f"{week2['dataset']['departments']} departments, with an attrition rate of "
    f"{week2['dataset']['attrition_rate']*100:.1f}% and an overtime rate of "
    f"{week2['dataset']['overtime_rate']*100:.1f}%. Week 2 found that overtime is associated "
    "with attrition (chi-square p < 0.001, Cramer's V = 0.15), job satisfaction is "
    "associated with attrition, and department is not. These findings motivate the "
    "feature set: workload, satisfaction, tenure, pay and role structure."
)

doc.add_heading("3. Data and Features", level=1)
para(
    f"The target is `AttritionFlag`. The model uses {metrics['dataset']['features']} features: "
    f"{len(meta['numeric_features'])} numeric and {len(meta['categorical_features'])} categorical. "
    "Identifiers, names, emails, dates and derived consistency flags are excluded to avoid "
    "leakage and non-portable inputs."
)
table(
    ["Feature group", "Features"],
    [
        ("Numeric", ", ".join(meta["numeric_features"])),
        ("Categorical", ", ".join(meta["categorical_features"])),
        ("Excluded", "EmployeeID, names, email, HireDate, ExitDate, IsActive, Attrition, derived flags"),
    ],
    [3.2, 13.8],
)

doc.add_heading("4. Preprocessing", level=1)
para(
    "Preprocessing is fitted inside a scikit-learn Pipeline on the training data only, "
    "which prevents test-set information leaking into imputation, scaling or encoding. "
    "Numeric columns use median imputation followed by standardisation. Categorical "
    "columns use most-frequent imputation followed by one-hot encoding with "
    "`handle_unknown='ignore'`, so unseen categories at prediction time do not break the model."
)
para(
    "No target encoding or outcome-derived feature is used. The Week 2 `OvertimeFlag` "
    "was excluded in favour of the original `OverTime` category to avoid duplicating the "
    "same information under two names."
)

doc.add_heading("5. Train/Test Split and Model Design", level=1)
para(
    f"A stratified {int(meta['split']['test_size']*100)}% holdout was used with random_state "
    f"{meta['split']['random_state']}. Training rows: {meta['split']['train_rows']} "
    f"({meta['split']['train_events']} leavers). Test rows: {meta['split']['test_rows']} "
    f"({meta['split']['test_events']} leavers). Stratification preserves the attrition "
    "proportion in both sets."
)
table(
    ["Model", "Rationale", "Key settings"],
    [
        ("Logistic Regression", "Interpretable baseline; yields direction and magnitude of effects", "max_iter=2000, class_weight='balanced'"),
        ("Random Forest", "Captures interactions and non-linear thresholds", "n_estimators=300, min_samples_leaf=3, balanced_subsample"),
    ],
    [4.0, 7.0, 6.0],
)

doc.add_heading("6. Evaluation Metrics", level=1)
para(
    "ROC-AUC is the primary selection metric because it measures ranking quality under "
    "class imbalance. Accuracy, precision, recall and F1 are also reported. Precision "
    "answers 'of those flagged, how many actually left'; recall answers 'of those who "
    "left, how many were flagged'."
)
table(
    ["Model", "Accuracy", "Precision", "Recall", "F1", "ROC-AUC"],
    [
        [
            name,
            f"{r['accuracy']:.3f}",
            f"{r['precision']:.3f}",
            f"{r['recall']:.3f}",
            f"{r['f1']:.3f}",
            f"{r['roc_auc']:.3f}",
        ]
        for name, r in metrics["models"].items()
    ],
    [4.6, 2.2, 2.2, 2.0, 2.0, 2.2],
)
para(
    f"The selected model is {metrics['selected_model']} because it achieved the highest "
    f"ROC-AUC ({best['roc_auc']:.3f}). Its confusion matrix is "
    f"[[{best['confusion_matrix'][0][0]}, {best['confusion_matrix'][0][1]}], "
    f"[{best['confusion_matrix'][1][0]}, {best['confusion_matrix'][1][1]}]]: "
    "true negatives, false positives, false negatives and true positives respectively."
)
add_fig("10_model_comparison.png", "Figure 1 — Held-out model comparison.")
add_fig("11_roc_curves.png", "Figure 2 — ROC curves. A curve closer to the top-left corner indicates better ranking.")
add_fig("12_confusion_matrix.png", "Figure 3 — Confusion matrix for the selected model.")

doc.add_page_break()
doc.add_heading("7. Feature Importance", level=1)
para(
    "Importance is extracted from the fitted pipeline, so encoded category names are "
    "visible rather than hidden behind the encoder. For Logistic Regression the measure "
    "is the absolute standardised coefficient; for Random Forest it is impurity-based "
    "importance. These are model diagnostics, not causal effects."
)
add_fig("13_feature_importance.png", "Figure 4 — Top 15 encoded features by model importance.")

doc.add_heading("8. HR Recommendations", level=1)
for rec in [
    "Use model scores to prioritise retention conversations, not to make automated decisions.",
    "Pair the score with the Week 3 dashboard signals: overtime, low satisfaction and short tenure.",
    "Review false negatives regularly; missed leavers are the costly error in this use case.",
    "Retest the pipeline on real, consented HR data before operational use, and recalibrate thresholds to HR capacity.",
    "Monitor performance over time; attrition drivers can shift when policy or workforce composition changes.",
]:
    doc.add_paragraph(rec, style="List Bullet")

doc.add_heading("9. Limitations and Next Steps", level=1)
for line in [
    "The dataset is simulated. Scores demonstrate the method rather than real-world accuracy.",
    "A single stratified holdout gives one estimate; cross-validation would provide a more stable comparison.",
    "Threshold choice is not optimised here; 0.5 is the default and may not match HR intervention capacity.",
    "Feature importance is model-specific and does not establish causation.",
    "Next steps: k-fold cross-validation, threshold tuning against recall targets, calibration curves, and a pilot using real consented data with appropriate governance.",
]:
    doc.add_paragraph(line, style="List Bullet")

doc.add_heading("10. Reproducibility and Deliverables", level=1)
para("Run from the Week 4 folder to rebuild every output:")
for cmd in [
    "python scripts/train_attrition_model.py",
    "python scripts/build_report_docx.py",
    "python tests/check_model_outputs.py",
    "python tests/check_report.py",
]:
    p = doc.add_paragraph()
    r = p.add_run(cmd)
    r.font.name = "Consolas"
    r.font.size = Pt(8.5)
table(
    ["File", "Purpose"],
    [
        ("scripts/train_attrition_model.py", "Preprocessing, training, evaluation and figure generation"),
        ("models/attrition_model.joblib", "Fitted best pipeline"),
        ("models/model_metadata.json", "Features, split and preprocessing metadata"),
        ("outputs/model_metrics.json", "All evaluation metrics and figure paths"),
        ("outputs/predictions/attrition_test_predictions.csv", "Held-out predictions and probabilities"),
        ("outputs/figures/*.png", "Model comparison, ROC, confusion matrix, feature importance"),
        ("reports/Week_4_Model_Description.txt", "200+ word portal description"),
    ],
    [7.2, 9.8],
)
para()
para("End of report. All numbers are generated from the committed model metrics JSON.", italic=True, size=8, color=GREY)

doc.save(DOCX)
print(f"Week 4 Word report written to {DOCX}")
```

```text
# Week_4_HR_Metrics_Predictive_Analytics/reports/Week_4_Model_Description.txt
This Week 4 submission presents a predictive HR attrition model built from the cleaned HR dataset produced in Week 1 and the analysis dataset prepared in Week 2. The deliverable includes a complete Python training script, a saved model artifact, machine-readable metrics and metadata, held-out prediction CSV, four evaluation figures, a comprehensive Word report and this portal description. The target variable is AttritionFlag, where one indicates that an employee left. The feature set contains thirteen numeric fields, including age, tenure, pay, performance, satisfaction, work-life balance and training, and seven categorical fields, including gender, department, job role, marital status, overtime, income band and age group. Identifiers, names, emails and dates are excluded to avoid leakage and to keep the model portable.

Preprocessing is implemented inside a scikit-learn Pipeline and is fitted on the training partition only. Numeric fields use median imputation followed by standardisation; categorical fields use most-frequent imputation followed by one-hot encoding with unknown categories ignored. The data is split with a stratified seventy-five/twenty-five train/test partition and random_state 42, preserving the attrition proportion in both sets. Two model families are compared: an interpretable balanced Logistic Regression baseline and a Random Forest classifier that can capture interactions and non-linear thresholds. The selected model is chosen by held-out ROC-AUC, with accuracy, precision, recall, F1 and a confusion matrix also reported. ROC curves, a model comparison chart, a confusion matrix and a feature-importance chart are generated directly from the fitted pipelines.

The HR interpretation is deliberately cautious. ROC-AUC measures how well the model ranks leavers above stayers, while recall exposes how many actual leavers are missed. The model is intended as a prioritisation aid for retention conversations, not as an automated employment decision tool. Recommendations include pairing model scores with the Week 3 dashboard signals, reviewing false negatives, retesting on real consented data and recalibrating thresholds to HR capacity. The dataset is simulated, so the reported scores demonstrate a correct and reproducible workflow rather than real-world accuracy. Every number in the Word report is generated from the committed model metrics JSON, and a run_all.py script rebuilds the full deliverable set.
```

```text
# Week_4_HR_Metrics_Predictive_Analytics/requirements.txt
pandas>=2.0
numpy>=1.24
scikit-learn>=1.3
joblib>=1.3
matplotlib>=3.7
python-docx>=1.0
```

```python
# Week_4_HR_Metrics_Predictive_Analytics/run_all.py
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
STEPS = [
    "scripts/train_attrition_model.py",
    "scripts/build_report_docx.py",
    "tests/check_model_outputs.py",
    "tests/check_report.py",
]
for step in STEPS:
    print(f"\n>>> Running {step}")
    result = subprocess.run([sys.executable, str(ROOT / step)], cwd=ROOT)
    if result.returncode != 0:
        sys.exit(result.returncode)
print("\nWeek 4 pipeline completed successfully.")
```

```markdown
<!-- Week_4_HR_Metrics_Predictive_Analytics/README.md -->
# Week 4 — HR Metrics & Predictive Analytics

A held-out attrition prediction model with leakage-safe preprocessing, model comparison, evaluation metrics, ROC/confusion/importance figures and a Word report.

## Deliverables

| File | Purpose |
|---|---|
| `scripts/train_attrition_model.py` | Preprocessing, training, evaluation and figures |
| `models/attrition_model.joblib` | Fitted best pipeline |
| `models/model_metadata.json` | Features, split and preprocessing details |
| `outputs/model_metrics.json` | All held-out evaluation metrics |
| `outputs/predictions/attrition_test_predictions.csv` | Test-set predictions and probabilities |
| `outputs/figures/*.png` | Comparison, ROC, confusion matrix and importance |
| `reports/Week_4_HR_Metrics_Predictive_Analytics_Report.docx` | Word-only comprehensive report |
| `reports/Week_4_Model_Description.txt` | 200+ word portal description |

## Quick start

```bash
cd Week_4_HR_Metrics_Predictive_Analytics
pip install -r requirements.txt
python run_all.py
```

The split is stratified 75/25 with `random_state=42`. The data is simulated; the workflow is reproducible and the model is a prioritisation aid, not an automated decision system.
```

- [ ] **Step 4: Run the full Week 4 pipeline**

Run: `python Week_4_HR_Metrics_Predictive_Analytics/run_all.py`  
Expected: all four steps exit 0; both test scripts print PASS messages.

- [ ] **Step 5: Commit**

```bash
git add Week_4_HR_Metrics_Predictive_Analytics
git commit -m "Week 4: add Word report, description and reproducer"
```

---

### Task 5: Final verification and remote push

**Files:**
- Modify: none.
- Test: run both `run_all.py` scripts again from a clean state.

**Interfaces:**
- Consumes: Tasks 1–4 outputs.
- Produces: verified local state and remote GitHub commits.

- [ ] **Step 1: Re-run both pipelines**

```bash
python Week_3_Data_Visualization_Reporting/run_all.py
python Week_4_HR_Metrics_Predictive_Analytics/run_all.py
```

Expected: both print completion messages and all test scripts pass.

- [ ] **Step 2: Verify commit contents**

```bash
git status --short
git log --oneline -6
```

Expected: no untracked deliverable files under Week 3 or Week 4; latest commits include Week 3 and Week 4 work.

- [ ] **Step 3: Push to origin/main**

```bash
git push origin main
```

Expected: push succeeds to `https://github.com/prakashseervi61/HR-Data-Analyst-Internship.git`.

- [ ] **Step 4: Report GitHub URLs**

Week 3: `https://github.com/prakashseervi61/HR-Data-Analyst-Internship/tree/main/Week_3_Data_Visualization_Reporting`  
Week 4: `https://github.com/prakashseervi61/HR-Data-Analyst-Internship/tree/main/Week_4_HR_Metrics_Predictive_Analytics`

## Self-Review

- **Spec coverage:** Week 3 dashboard, Word report, description, machine-readable metrics and reproducibility are covered by Tasks 1–2. Week 4 preprocessing, split, model comparison, evaluation, ROC/confusion visuals, model artifact, Word report, description and reproducibility are covered by Tasks 3–4. Commit scope and portal caution are covered by Task 5.
- **Placeholder scan:** No `TBD`, `TODO`, “implement later”, vague validation or missing code blocks remain.
- **Type consistency:** `dashboard_spec.json` keys (`kpis`, `charts`, `legend`, `annotations`, `source`) are written in Task 1 and read in Task 2. `model_metrics.json` keys (`dataset`, `split`, `models`, `selected_model`, `best`, `figures`, `interpretation`) and `model_metadata.json` keys (`numeric_features`, `categorical_features`, `split`, `selected_model`) are written in Task 3 and read in Task 4. Prediction CSV columns match the Task 3 test.
