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
    r["pearson_r"]
    for r in corr
    if {r["var1"], r["var2"]} == {"PerformanceRating", "JobSatisfaction"}
)
sat_wlb_r = next(
    r["pearson_r"]
    for r in corr
    if {r["var1"], r["var2"]} == {"JobSatisfaction", "WorkLifeBalance"}
)

ot_counts = chi["OverTime_x_Attrition"]["counts"]
ot_stayed = [ot_counts[ot]["No"] for ot in ["No", "Yes"]]
ot_left = [ot_counts[ot]["Yes"] for ot in ["No", "Yes"]]
ot_labels = ["No overtime", "Overtime"]
ot_attrition_rates = [ot_left[i] / (ot_stayed[i] + ot_left[i]) * 100 for i in range(2)]

dept_income = anova["income_by_department"]["group_means"]
dept_names = sorted(dept_income, key=dept_income.get)
dept_values = [dept_income[d] for d in dept_names]

dept_counts = chi["Department_x_Attrition"]["counts"]
dept_attrition = sorted(
    [
        (d, counts["Yes"] / (counts["Yes"] + counts["No"]) * 100)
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
(OUT / "dashboard_spec.json").write_text(json.dumps(spec, indent=2), encoding="utf-8")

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

matrix_vars = [
    "PerformanceRating",
    "JobSatisfaction",
    "WorkLifeBalance",
    "MonthlyIncome",
    "TenureMonths",
]
corr_matrix = pd.DataFrame(np.eye(len(matrix_vars)), index=matrix_vars, columns=matrix_vars)
for r in corr:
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
    f"<b>HR Workforce Dashboard</b> | "
    f"{dataset['rows']} employees | "
    f"Attrition {attr_rate*100:.1f}% | "
    f"Overtime {ot_rate*100:.1f}% | "
    f"Median pay Rs {income_median:,.0f} | "
    f"Perf-satisfaction r = {perf_sat_r:.2f}"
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
        dict(
            xref="paper",
            yref="paper",
            x=0.0,
            y=1.075,
            text=kpi_text,
            showarrow=False,
            font=dict(size=13, color=NAVY),
        ),
        dict(
            xref="paper",
            yref="paper",
            x=0.0,
            y=-0.09,
            text="Annotation: simulated HR data | Source: Week 1 cleaned CSV + Week 2 statistics | Correlation is not causation",
            showarrow=False,
            font=dict(size=10, color=GREY),
        ),
    ],
)
for row, col in positions:
    fig.update_xaxes(title_text="", row=row, col=col)
fig.update_yaxes(title_text="Employees", row=1, col=1)
fig.update_yaxes(title_text="Mean income (INR)", row=1, col=2)
fig.update_yaxes(title_text="Attrition rate (%)", row=2, col=1)
fig.update_yaxes(title_text="Performance rating", row=2, col=2)
fig.update_yaxes(title_text="Employees", row=3, col=1)
fig.write_html(
    OUT / "hr_workforce_dashboard.html",
    include_plotlyjs=True,
    full_html=True,
    div_id="hr_workforce_dashboard",
)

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
    axes[0, 0].text(
        i, ot_stayed[i] + ot_left[i] + 8, f"{rate:.1f}% left", ha="center", fontsize=8
    )

axes[0, 1].barh(dept_names, dept_values, color=BLUE)
axes[0, 1].set_title("Mean monthly income by department (INR)")
axes[0, 1].ticklabel_format(axis="x", style="plain")

axes[1, 0].bar(dept_attr_names, dept_attr_rates, color=ORANGE)
axes[1, 0].set_title("Attrition rate by department (%)")
axes[1, 0].tick_params(axis="x", rotation=45)

axes[1, 1].scatter(
    df_plot["sat_jitter"], df_plot["PerformanceRating"], s=12, alpha=0.45, color=TEAL
)
axes[1, 1].plot(
    x_line, intercept + slope * x_line, color=NAVY, linewidth=2.5, label="Fitted trend"
)
axes[1, 1].set_title(f"Performance vs job satisfaction (r = {perf_sat_r:.2f})")
axes[1, 1].legend(fontsize=8)

axes[2, 0].hist(df["MonthlyIncome"], bins=30, color=BLUE, edgecolor="white")
axes[2, 0].set_title("Monthly income distribution (right-skewed)")

im = axes[2, 1].imshow(corr_matrix.values, cmap="RdBu", vmin=-1, vmax=1)
short_labels = [
    v.replace("Rating", "").replace("Months", "").replace("WorkLife", "WLB")
    for v in matrix_vars
]
axes[2, 1].set_xticks(range(len(matrix_vars)), short_labels, rotation=45, ha="right")
axes[2, 1].set_yticks(range(len(matrix_vars)), short_labels)
axes[2, 1].set_title("Selected correlation matrix")
static_fig.colorbar(im, ax=axes[2, 1], fraction=0.046, label="Pearson r")

for ax in axes.flat:
    ax.grid(axis="y", alpha=0.18)
static_fig.tight_layout(rect=[0, 0.03, 1, 0.98])
static_fig.savefig(OUT / "hr_workforce_dashboard_static.png", dpi=160)
plt.close(static_fig)

print(f"Week 3 dashboard written to {OUT}")
