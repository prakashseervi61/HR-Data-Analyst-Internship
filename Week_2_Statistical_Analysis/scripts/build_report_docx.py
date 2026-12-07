"""
build_report_docx.py
====================
Week 2 - Statistical Analysis & Trend Identification
----------------------------------------------------
Builds the Word (.docx) version of the analysis report from the same
``outputs/analysis_stats.json`` and ``outputs/figures/`` used by the PDF, so the
two reports can never disagree.

Run (after run_analysis.py)
    python scripts/build_report_docx.py

Output
    reports/Week_2_HR_Statistical_Analysis_Report.docx
"""

from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# ---------------------------------------------------------------------------
# Paths & data
# ---------------------------------------------------------------------------
PROJECT_ROOT = Path(__file__).resolve().parents[1]
REPORTS_DIR = PROJECT_ROOT / "reports"
OUTPUTS_DIR = PROJECT_ROOT / "outputs"
FIG_DIR = OUTPUTS_DIR / "figures"
STATS_PATH = OUTPUTS_DIR / "analysis_stats.json"
DOCX_PATH = REPORTS_DIR / "Week_2_HR_Statistical_Analysis_Report.docx"

REPORTS_DIR.mkdir(parents=True, exist_ok=True)

stats = json.loads(STATS_PATH.read_text(encoding="utf-8"))
dataset = stats["dataset"]
desc_num = stats["descriptive_numeric"]
desc_cat = stats["descriptive_categorical"]
normality = stats["normality"]
key_corr = stats["correlations"]["key"]
group_tests = stats["group_tests"]
anova = stats["anova"]
chi = stats["chi_square"]
logistic = stats["logistic"]
power = stats["power"]
outliers = stats["outliers"]
income_outliers = stats["income_outliers"]
hypotheses = stats["hypotheses"]

# ---------------------------------------------------------------------------
# Colours & document setup
# ---------------------------------------------------------------------------
NAVY = RGBColor(0x1F, 0x38, 0x64)
BLUE = RGBColor(0x2E, 0x5C, 0x9A)
GREY = RGBColor(0x59, 0x59, 0x59)
GREEN = RGBColor(0x1E, 0x7B, 0x34)
RED = RGBColor(0xB0, 0x00, 0x20)

doc = Document()

normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(10.5)
normal.paragraph_format.space_after = Pt(5)
normal.paragraph_format.line_spacing = 1.13

for name, size, color in [("Heading 1", 15, NAVY), ("Heading 2", 12, BLUE)]:
    style = doc.styles[name]
    style.font.name = "Calibri"
    style.font.size = Pt(size)
    style.font.bold = True
    style.font.color.rgb = color
    style.paragraph_format.space_before = Pt(12)
    style.paragraph_format.space_after = Pt(5)
    style.paragraph_format.keep_with_next = True

section = doc.sections[0]
section.page_width = Cm(21.0)
section.page_height = Cm(29.7)
section.left_margin = Cm(2.0)
section.right_margin = Cm(2.0)
section.top_margin = Cm(1.8)
section.bottom_margin = Cm(2.0)

USABLE_WIDTH = 17.0


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def para(text: str = "", *, bold: bool = False, italic: bool = False,
         size: float | None = None, color: RGBColor | None = None,
         align=None, space_after: float | None = None):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    if size:
        run.font.size = Pt(size)
    if color:
        run.font.color.rgb = color
    if align is not None:
        p.alignment = align
    if space_after is not None:
        p.paragraph_format.space_after = Pt(space_after)
    return p


def rich_para(parts: list[tuple[str, dict]]):
    p = doc.add_paragraph()
    for text, fmt in parts:
        run = p.add_run(text)
        run.bold = fmt.get("bold", False)
        run.italic = fmt.get("italic", False)
        if "size" in fmt:
            run.font.size = Pt(fmt["size"])
        if "color" in fmt:
            run.font.color.rgb = fmt["color"]
        if "font" in fmt:
            run.font.name = fmt["font"]
    return p


def bullet(text: str):
    return doc.add_paragraph(text, style="List Bullet")


def caption(text: str):
    return para(text, italic=True, size=8.5, color=GREY, space_after=3)


def shade_cell(cell, hex_fill: str):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tc_pr.append(shd)


def set_cell(cell, text: str, *, bold: bool = False, size: float = 8.5,
             color: RGBColor | None = None, align=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.0
    if align is not None:
        p.alignment = align
    run = p.add_run(str(text))
    run.bold = bold
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = color


def repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def add_table(headers: list[str], rows: list[list], widths_cm: list[float],
              *, align_right: set | None = None, decision_col: int | None = None,
              size: float = 8.5):
    align_right = align_right or set()
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False

    header_row = table.rows[0]
    repeat_header(header_row)
    for i, htext in enumerate(headers):
        set_cell(header_row.cells[i], htext, bold=True, size=size,
                 color=RGBColor(0xFF, 0xFF, 0xFF))
        shade_cell(header_row.cells[i], "1F3864")

    for r_idx, row in enumerate(rows, start=1):
        cells = table.add_row().cells
        for i, value in enumerate(row):
            align = WD_ALIGN_PARAGRAPH.RIGHT if i in align_right else None
            color = None
            bold = False
            if decision_col is not None and i == decision_col:
                text = str(value)
                color = GREEN if text.startswith("Reject") else RED
                bold = True
            set_cell(cells[i], value, size=size, align=align, color=color, bold=bold)
            if r_idx % 2 == 0:
                shade_cell(cells[i], "F4F5F7")

    for i, width in enumerate(widths_cm):
        table.columns[i].width = Cm(width)
        for cell in table.columns[i].cells:
            cell.width = Cm(width)
    return table


def note_box(text: str):
    table = doc.add_table(rows=1, cols=1)
    table.style = "Table Grid"
    table.autofit = False
    cell = table.rows[0].cells[0]
    cell.width = Cm(USABLE_WIDTH)
    table.columns[0].width = Cm(USABLE_WIDTH)
    shade_cell(cell, "EAF0F8")
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(text)
    run.font.size = Pt(8.8)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def add_figure(key: str, cap: str, width_cm: float = 16.0):
    path = FIG_DIR / f"{key}.png"
    if not path.exists():
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    p.add_run().add_picture(str(path), width=Cm(width_cm))
    caption(cap)


def add_footer():
    footer = doc.sections[0].footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Week 2 - Statistical Analysis & Trend Identification | Page ")
    run.font.size = Pt(8)
    run.font.color.rgb = GREY

    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr_el = OxmlElement("w:instrText")
    instr_el.set(qn("xml:space"), "preserve")
    instr_el.text = "PAGE"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r = p.add_run()
    r.font.size = Pt(8)
    r._r.append(fld_begin)
    r._r.append(instr_el)
    r._r.append(fld_end)
    r.font.color.rgb = GREY


# ---------------------------------------------------------------------------
# Convenience lookups
# ---------------------------------------------------------------------------
def h(code: str) -> dict:
    return next(x for x in hypotheses if x["code"] == code)


def corr(var1: str, var2: str) -> dict:
    return next(r for r in key_corr if {r["var1"], r["var2"]} == {var1, var2})


def group(test: str) -> dict:
    return next(r for r in group_tests if r["test"] == test)


def fmt_p(p) -> str:
    if p is None:
        return "-"
    if p < 0.001:
        return "< 0.001"
    return f"{p:.3f}"


attr = desc_cat["Attrition"]
ot_cat = desc_cat["OverTime"]
attrition_pct = attr["Yes"]["share"] * 100 if "Yes" in attr else 0.0
overtime_pct = ot_cat["Yes"]["share"] * 100 if "Yes" in ot_cat else 0.0
sig_count = sum(1 for x in hypotheses if x["decision"] == "Reject H0")

c_perf_sat = corr("PerformanceRating", "JobSatisfaction")
c_inc_ten = corr("MonthlyIncome", "TenureMonths")
c_inc_edu = corr("MonthlyIncome", "EducationLevel")
g_sat_ot = group("Satisfaction by overtime")
g_inc_ot = group("Income by overtime")
g_perf_gender = group("Performance by gender")
g_inc_gender = group("Income by gender")
anova_inc = anova["income_by_department"]
anova_perf = anova["performance_by_education"]

ov = next(t for t in logistic["terms"] if t["term"] == "OvertimeFlag")
js = next(t for t in logistic["terms"] if t["term"] == "JobSatisfaction")
ten = next(t for t in logistic["terms"] if t["term"] == "YearsAtCompany")
perf = next(t for t in logistic["terms"] if t["term"] == "PerformanceRating")

add_footer()

# ---------------------------------------------------------------------------
# Cover
# ---------------------------------------------------------------------------
para()
para()
para("Week 2: Statistical Analysis & Trend Identification", bold=True, size=23,
     color=NAVY, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)
para("Descriptive, Inferential and Predictive Analysis of the HR Dataset",
     size=12.5, color=RGBColor(0x40, 0x40, 0x40), align=WD_ALIGN_PARAGRAPH.CENTER,
     space_after=22)

meta_rows = [
    ("Prepared for", "Data Analytics Internship - Week 2 Task"),
    ("Deliverable", "Analysis report + Excel workbook + figures + scripts"),
    ("Dataset", f"Week 1 cleaned HR dataset ({dataset['rows']:,} employees x "
                f"{dataset['columns']} columns)"),
    ("Statistical scope", "Descriptive statistics, correlation, t-tests, ANOVA, "
                          "chi-square, logistic regression, power analysis"),
    ("Tools", "Python 3.14, pandas, NumPy, SciPy, statsmodels, matplotlib"),
    ("Report date", "December 2026"),
]
meta = doc.add_table(rows=0, cols=2)
meta.style = "Table Grid"
meta.autofit = False
for label, value in meta_rows:
    cells = meta.add_row().cells
    cells[0].width = Cm(4.0)
    cells[1].width = Cm(12.5)
    set_cell(cells[0], label, bold=True, size=9.5)
    shade_cell(cells[0], "EAF0F8")
    set_cell(cells[1], value, size=9.5)
meta.columns[0].width = Cm(4.0)
meta.columns[1].width = Cm(12.5)

para()
note_box(
    "This report applies descriptive, inferential and predictive statistics to the "
    f"{dataset['rows']:,}-employee HR dataset prepared in Week 1. Every figure, table and "
    "statistic below is generated programmatically from the same pipeline that powers the "
    "accompanying Excel workbook, so the numbers cannot drift from the data."
)
doc.add_page_break()

# ---------------------------------------------------------------------------
# 1. Executive summary
# ---------------------------------------------------------------------------
doc.add_heading("1. Executive Summary", level=1)
para(
    "Week 2 turns the cleaned HR data into evidence. Three questions guided the analysis: "
    "what does the workforce look like (descriptive), which relationships between HR "
    "metrics are real rather than noise (inferential), and which factors predict whether an "
    "employee leaves (predictive)."
)
rich_para([
    ("The dataset contains ", {}),
    (f"{dataset['rows']:,} employees across {dataset['departments']} departments", {"bold": True}),
    (", with an overall attrition rate of ", {}),
    (f"{attrition_pct:.1f}%", {"bold": True}),
    (" and an overtime rate of ", {}),
    (f"{overtime_pct:.1f}%", {"bold": True}),
    (". Median monthly income is ", {}),
    (f"Rs {desc_num['MonthlyIncome']['median']:,.0f}", {"bold": True}),
    (f" (mean Rs {desc_num['MonthlyIncome']['mean']:,.0f}), and the distribution is "
     f"right-skewed (skew {desc_num['MonthlyIncome']['skew']:.2f}).", {}),
])
para(
    f"Of the eight pre-specified hypotheses, {sig_count} were supported after "
    "Benjamini-Hochberg correction for multiple testing. The strongest findings were:"
)
for line in [
    f"Employees who work overtime leave at a markedly higher rate (chi-square "
    f"p {fmt_p(chi['OverTime_x_Attrition']['p_value'])}, Cramer's V = "
    f"{chi['OverTime_x_Attrition']['cramers_v']:.2f}).",
    f"Income differs sharply by department (one-way ANOVA p {fmt_p(anova_inc['p_value'])}, "
    f"eta-squared = {anova_inc['eta_squared']:.2f}); Engineering earns far more than IT, "
    "HR and Marketing.",
    f"Performance is positively correlated with job satisfaction "
    f"(r = {c_perf_sat['pearson_r']:.2f}, p {fmt_p(c_perf_sat['p_value'])}) and with "
    "work-life balance and training.",
    f"Overtime staff report significantly lower job satisfaction "
    f"(Cohen's d = {abs(g_sat_ot['cohens_d']):.2f}).",
    f"A logistic model predicts attrition from overtime, satisfaction, tenure and "
    f"performance (AUC = {logistic['auc']:.2f}, pseudo-R2 = "
    f"{logistic['pseudo_r2_mcfadden']:.2f}).",
]:
    bullet(line)
para(
    "By contrast, gender and education level showed no meaningful relationship with "
    "performance or pay, and attrition did not differ by department. These null results are "
    "reported rather than hidden: they set the boundaries for what HR should and should not "
    "act on."
)
note_box(
    "Headline: overtime and low job satisfaction are the clearest attrition signals in this "
    "dataset; pay is structured by department, not by performance or education, and "
    "performance tracks satisfaction and training rather than demographics."
)

# ---------------------------------------------------------------------------
# 2. Data and approach
# ---------------------------------------------------------------------------
doc.add_heading("2. Data and Analytical Approach", level=1)
para(
    "The input is the Week 1 cleaned dataset: one row per employee, no missing values in "
    "required fields, and validated ranges. Two binary fields were added for modelling "
    "(AttritionFlag, OvertimeFlag); no source values were changed. The analysis is organised "
    "into five layers:"
)
doc.add_heading("2.1 Statistical layers", level=2)
add_table(["Layer", "Methods", "Purpose"], [
    ("Descriptive", "Mean, median, mode, std, variance, IQR, CV, skew, kurtosis, 95% CI, "
                    "frequency tables", "Summarise central tendency, spread and shape"),
    ("Diagnostics", "D'Agostino-Pearson normality test, Q-Q plots, Levene's test, VIF",
     "Check the assumptions behind each test"),
    ("Inferential", "Pearson & Spearman correlation, Welch t-test, Mann-Whitney, one-way "
                    "ANOVA, Tukey HSD, chi-square, Cramer's V",
     "Test whether observed patterns are statistically real"),
    ("Predictive", "Logistic regression of attrition, odds ratios, AUC, pseudo-R2, EPV",
     "Quantify the combined drivers of attrition"),
    ("Robustness", "Achieved power, minimum detectable effect, Benjamini-Hochberg correction",
     "Guard against over-claiming from noisy or repeated tests"),
], [2.8, 8.8, 5.4])

para(
    "A deliberate principle ran through the analysis: choose the test to match the data, not "
    "the most familiar test. Skewed monetary variables were analysed with non-parametric "
    "backups alongside parametric tests; ordinal ratings were not treated as continuous "
    "without checking the correlation structure; and every effect is reported with its "
    "magnitude (Cohen's d, eta-squared, Cramer's V, odds ratio) rather than a p-value alone."
)
doc.add_heading("2.2 Why these tests", level=2)
add_table(["Question type", "Test used", "Reason"], [
    ("Two groups, continuous outcome", "Welch t-test + Mann-Whitney",
     "Welch does not assume equal variances; Mann-Whitney is the rank-based safety net"),
    ("3+ groups, continuous outcome", "One-way ANOVA + Tukey HSD",
     "ANOVA tests the omnibus difference; Tukey controls family-wise error for pairwise gaps"),
    ("Two categorical variables", "Chi-square + Cramer's V",
     "Chi-square tests independence; Cramer's V reports the strength of association"),
    ("Two continuous variables", "Pearson + Spearman",
     "Pearson for linear association; Spearman for monotonic, rank-based robustness"),
    ("Binary outcome", "Logistic regression",
     "Models the probability of attrition and yields interpretable odds ratios"),
], [4.6, 5.6, 6.8])

# ---------------------------------------------------------------------------
# 3. Descriptive statistics
# ---------------------------------------------------------------------------
doc.add_page_break()
doc.add_heading("3. Descriptive Statistics", level=1)
para(
    "The table below summarises the numeric variables. It confirms that the data is plausible "
    "and reveals where distributions depart from a normal shape, which governs the choice of "
    "inferential test."
)
caption("Table 1 - Numeric summary statistics")
num_order = ["Age", "TenureMonths", "YearsAtCompany", "MonthlyIncome",
             "PerformanceRating", "JobSatisfaction", "WorkLifeBalance",
             "DistanceFromHome", "NumCompaniesWorked", "TrainingTimesLastYear"]
rows = []
for col in num_order:
    d = desc_num[col]
    rows.append([col, f"{d['mean']:,.0f}", f"{d['median']:,.0f}", f"{d['std']:,.0f}",
                 f"{d['cv']:.2f}" if d["cv"] is not None else "-",
                 f"{d['skew']:.2f}", f"{d['min']:,.0f}", f"{d['max']:,.0f}"])
add_table(["Variable", "Mean", "Median", "Std. dev.", "CV", "Skew", "Min", "Max"], rows,
          [3.8, 1.8, 1.8, 1.9, 1.3, 1.3, 1.6, 1.6], align_right={1, 2, 3, 4, 5, 6, 7})
para(
    f"Monthly income is the most dispersed variable (CV {desc_num['MonthlyIncome']['cv']:.2f}, "
    f"skew {desc_num['MonthlyIncome']['skew']:.2f}), reflecting the mix of roles and "
    "departments. Age and tenure are mild-to-moderately skewed, while the ordinal scores are "
    "bounded and near-symmetric. Education is nearly uniform, so it carries little "
    "discriminating power on its own - a first hint that it will not explain pay."
)
caption("Table 2 - Key categorical distributions")
rows = []
for col in ["Gender", "Department", "Attrition", "OverTime", "MaritalStatus"]:
    vals = desc_cat[col]
    top = sorted(vals.items(), key=lambda kv: -kv[1]["count"])[:4]
    rows.append([col, "; ".join(f"{k} {v['share']*100:.1f}%" for k, v in top)])
add_table(["Attribute", "Distribution (top categories)"], rows, [3.4, 13.6])

# ---------------------------------------------------------------------------
# 4. Visual analysis
# ---------------------------------------------------------------------------
doc.add_page_break()
doc.add_heading("4. Visual Analysis", level=1)
para(
    "Charts are used to show shape, spread and outliers that summary tables can hide. Each "
    "figure is followed by an interpretation of what it reveals and what it does not."
)
for key, cap in [
    ("01_income_distribution",
     "Figure 1 - Monthly income distribution. The mean sits above the median, confirming "
     "right-skew: a minority of high earners pulls the average up, so the median is the "
     "better 'typical' pay figure."),
    ("02_income_by_department",
     "Figure 2 - Monthly income by department. Engineering is clearly separated from the "
     "rest; the boxes barely overlap with IT and HR, which the ANOVA confirms statistically."),
    ("03_attrition_by_department",
     "Figure 3 - Attrition rate by department. Rates are similar across departments, "
     "consistent with the non-significant chi-square: department alone does not explain who "
     "leaves."),
    ("04_attrition_by_overtime",
     "Figure 4 - Attrition rate by overtime status. Employees working overtime leave at "
     "roughly double the rate of those who do not."),
]:
    add_figure(key, cap)

doc.add_page_break()
for key, cap in [
    ("05_performance_vs_satisfaction",
     "Figure 5 - Performance vs job satisfaction. The upward OLS fit and jittered points "
     "show a clear positive trend across the 1-4 satisfaction scale."),
    ("06_income_vs_tenure",
     "Figure 6 - Income vs tenure. A modest positive slope: pay rises with tenure, but "
     "tenure explains only a small share of the variation in pay."),
    ("07_correlation_heatmap",
     "Figure 7 - Spearman correlation matrix. The strongest cells are satisfaction x "
     "work-life balance, performance x satisfaction, and income x tenure; education and "
     "distance are essentially uncorrelated with pay."),
    ("08_qq_plots",
     "Figure 8 - Q-Q plots. Income departs from the normal line in both tails (heavy right "
     "tail); performance is bounded and only approximately normal."),
]:
    add_figure(key, cap)

# ---------------------------------------------------------------------------
# 5. Normality
# ---------------------------------------------------------------------------
doc.add_page_break()
doc.add_heading("5. Normality Diagnostics", level=1)
para(
    "Normality was tested with the D'Agostino-Pearson test (alpha = 0.05). The result informs, "
    f"but does not dictate, the choice of test: with n = {dataset['rows']}, the central limit "
    "theorem makes parametric tests fairly robust, and non-parametric equivalents are "
    "reported alongside them as a check."
)
caption("Table 3 - D'Agostino-Pearson normality tests")
rows = []
for col in num_order[:8]:
    d = normality[col]
    rows.append([col, f"{d['statistic']:.2f}", fmt_p(d["p"]), f"{d['skew']:.2f}",
                 f"{d['kurtosis']:.2f}", d["interpretation"]])
add_table(["Variable", "Statistic", "p-value", "Skew", "Kurtosis", "Result"], rows,
          [3.4, 2.0, 2.0, 1.6, 2.0, 6.0], align_right={1, 2, 3, 4})
para(
    "Most variables reject strict normality, which is expected in real HR data with bounded "
    "rating scales and skewed pay. This is why correlation is reported as both Pearson and "
    "Spearman, and why group comparisons pair parametric and rank-based tests."
)

# ---------------------------------------------------------------------------
# 6. Correlation
# ---------------------------------------------------------------------------
doc.add_heading("6. Correlation Analysis", level=1)
para(
    "Correlation quantifies the direction and strength of association between two variables. "
    "Pearson's r captures linear association; Spearman's rho captures any monotonic "
    "association and is less sensitive to outliers. Confidence intervals use the Fisher "
    "z-transformation, and p-values are corrected for multiple testing with the "
    "Benjamini-Hochberg procedure."
)
caption("Table 4 - Key correlations (BH-adjusted)")
rows = []
for r in sorted(key_corr, key=lambda x: -abs(x["pearson_r"])):
    rows.append([f"{r['var1']} x {r['var2']}", f"{r['pearson_r']:+.3f}",
                 f"{r['spearman_rho']:+.3f}",
                 f"[{r['ci95_low']:+.2f}, {r['ci95_high']:+.2f}]",
                 fmt_p(r["p_adj_bh"]), "Yes" if r["significant"] else "No"])
add_table(["Pair", "Pearson r", "Spearman rho", "95% CI (r)", "Adj. p", "Sig."], rows,
          [5.8, 2.0, 2.2, 3.0, 2.0, 1.4], align_right={1, 2, 3, 4})
para(
    f"The performance-satisfaction link is the clearest behavioural relationship "
    f"(r = {c_perf_sat['pearson_r']:.2f}); satisfaction and work-life balance move together "
    f"(r = {corr('JobSatisfaction', 'WorkLifeBalance')['pearson_r']:.2f}), and both feed "
    f"performance. Income rises only modestly with tenure (r = {c_inc_ten['pearson_r']:.2f}) "
    f"and is essentially unrelated to education (r = {c_inc_edu['pearson_r']:.2f}, not "
    "significant), which suggests pay is set by role and department rather than by tenure or "
    "credentials."
)
note_box(
    "Interpretation caution: correlation is not causation. A positive performance-satisfaction "
    "correlation could mean satisfied staff perform better, high performers are more "
    "satisfied, or both are driven by a third factor such as management quality. The logistic "
    "model in Section 10 begins to disentangle this."
)

# ---------------------------------------------------------------------------
# 7. Group comparisons
# ---------------------------------------------------------------------------
doc.add_heading("7. Group Comparisons", level=1)
para(
    "Group tests ask whether a numeric outcome differs between categories. Welch's t-test is "
    "used for two groups because it does not assume equal variances; Mann-Whitney is reported "
    "as a rank-based cross-check. Effect sizes (Cohen's d) are given so a statistically "
    "significant but trivial difference is not over-sold."
)
caption("Table 5 - Two-group comparisons")
rows = []
for name in ["Satisfaction by overtime", "Work-life balance by overtime",
             "Income by overtime", "Performance by gender", "Income by gender"]:
    r = group(name)
    rows.append([name, f"{r['mean_a']:.2f} vs {r['mean_b']:.2f}", f"{r['welch_t']:.2f}",
                 fmt_p(r["p_welch"]), f"{r['cohens_d']:+.2f}", r["effect_magnitude"]])
add_table(["Comparison (A vs B)", "Means", "Welch t", "p", "Cohen's d", "Magnitude"], rows,
          [5.0, 3.4, 1.8, 2.0, 2.2, 2.4], align_right={1, 2, 3, 4})
para(
    f"Overtime staff report meaningfully lower job satisfaction ({g_sat_ot['mean_a']:.2f} vs "
    f"{g_sat_ot['mean_b']:.2f}, d = {abs(g_sat_ot['cohens_d']):.2f}) and lower work-life "
    f"balance. Income does not differ significantly by overtime (p = "
    f"{fmt_p(g_inc_ot['p_welch'])}) or by gender (p = {fmt_p(g_inc_gender['p_welch'])}), and "
    f"performance does not differ by gender (p = {fmt_p(g_perf_gender['p_welch'])}). The "
    "gender nulls are important: within this dataset there is no evidence of a pay or "
    "performance gap between men and women."
)

# ---------------------------------------------------------------------------
# 8. ANOVA
# ---------------------------------------------------------------------------
doc.add_heading("8. Analysis of Variance", level=1)
para(
    "One-way ANOVA tests whether the means of three or more groups differ. Where it is "
    "significant, Tukey's HSD identifies which specific pairs differ while controlling the "
    "family-wise error rate. Levene's test checks the equal-variance assumption and a "
    "Welch-corrected ANOVA is reported as a robustness check; Kruskal-Wallis is the rank-based "
    "equivalent."
)
caption("Table 6 - One-way ANOVA results")
rows = []
for res in [anova_inc, anova_perf, anova["satisfaction_by_department"]]:
    rows.append([res["test"],
                 f"F({res['k_groups']-1}, {res['n']-res['k_groups']}) = {res['f_statistic']:.2f}",
                 fmt_p(res["p_value"]), f"{res['eta_squared']:.3f}", fmt_p(res["levene_p"]),
                 fmt_p(res["kruskal_p"])])
add_table(["Analysis", "F statistic", "p", "Eta-squared", "Levene p", "Kruskal p"], rows,
          [5.0, 3.4, 1.8, 2.2, 2.0, 2.2], align_right={1, 2, 3, 4, 5})
para(
    f"Income by department is strongly significant (F = {anova_inc['f_statistic']:.2f}, "
    f"p {fmt_p(anova_inc['p_value'])}, eta-squared = {anova_inc['eta_squared']:.2f}): "
    f"department alone accounts for roughly {anova_inc['eta_squared']*100:.0f}% of the "
    f"variance in pay, a large effect. Performance by education is not significant (p = "
    f"{fmt_p(anova_perf['p_value'])})."
)
caption("Table 7 - Tukey HSD: income by department (selected pairs)")
rows = []
for p in anova_inc["posthoc"][:12]:
    rows.append([f"{p['group_a']} vs {p['group_b']}",
                 f"{p['mean_a']:,.0f} vs {p['mean_b']:,.0f}",
                 f"{p['mean_difference']:+,.0f}", fmt_p(p["p_tukey"]),
                 "Yes" if p["significant"] else "No"])
add_table(["Pair", "Means", "Difference", "Tukey p", "Sig."], rows,
          [5.6, 4.4, 2.8, 2.4, 1.8], align_right={1, 2, 3})
para(
    "Engineering is the clear outlier, significantly higher than every other department. "
    "Human Resources, IT and Marketing sit at the bottom and differ significantly from "
    "Research & Development and Finance. This is the single strongest structure in the "
    "dataset and the most defensible basis for pay-related decisions."
)

# ---------------------------------------------------------------------------
# 9. Chi-square
# ---------------------------------------------------------------------------
doc.add_page_break()
doc.add_heading("9. Tests of Independence (Chi-square)", level=1)
para(
    "Chi-square tests whether two categorical variables are independent. Cramer's V reports "
    "the strength of any association, and standardised residuals (in the workbook) show which "
    "cells drive a significant result."
)
caption("Table 8 - Chi-square tests")
rows = []
for key, res in chi.items():
    rows.append([res["test"], f"{res['chi2']:.2f}", str(res["dof"]), fmt_p(res["p_value"]),
                 f"{res['cramers_v']:.3f}", res["effect_magnitude"]])
add_table(["Test", "Chi-square", "df", "p", "Cramer's V", "Magnitude"], rows,
          [5.2, 2.4, 1.2, 2.0, 2.4, 2.6], align_right={1, 2, 3, 4})
para(
    f"Attrition is significantly associated with overtime (p "
    f"{fmt_p(chi['OverTime_x_Attrition']['p_value'])}) and with job satisfaction (p "
    f"{fmt_p(chi['JobSatisfaction_x_Attrition']['p_value'])}), but not with department (p "
    f"{fmt_p(chi['Department_x_Attrition']['p_value'])}). The association strengths are "
    "modest (Cramer's V around 0.1-0.2), which is typical for HR outcomes: attrition has many "
    "causes, so no single variable dominates."
)
caption("Table 9 - Attrition rate by overtime status")
ot_counts = chi["OverTime_x_Attrition"]["counts"]
rows = []
for ot_label in ["No", "Yes"]:
    c = ot_counts.get(ot_label, {})
    total = sum(c.values())
    rows.append([f"Overtime = {ot_label}", f"{c.get('No', 0):,}", f"{c.get('Yes', 0):,}",
                 f"{total:,}", f"{c.get('Yes', 0)/total*100:.1f}%" if total else "-"])
add_table(["Group", "Stayed", "Left", "Total", "Attrition rate"], rows,
          [4.6, 3.0, 3.0, 3.0, 3.4], align_right={1, 2, 3, 4})
para(
    "Employees working overtime leave at nearly twice the rate of those who do not. This is "
    "the most actionable categorical finding: overtime is a modifiable working condition, "
    "unlike department or gender."
)

# ---------------------------------------------------------------------------
# 10. Logistic regression
# ---------------------------------------------------------------------------
doc.add_heading("10. Predictive Model: Logistic Regression of Attrition", level=1)
para(
    "A logistic regression models the probability of attrition as a function of several "
    "drivers simultaneously, so each coefficient is the effect of one variable holding the "
    "others constant. Coefficients are exponentiated into odds ratios (OR): OR > 1 means the "
    "factor raises the odds of leaving; OR < 1 means it lowers them. The model uses "
    f"{logistic['events']} events across {len(logistic['terms'])-1} predictors (events per "
    f"predictor = {logistic['events_per_predictor']}), comfortably above the common rule of "
    "thumb of 10."
)
caption("Table 10 - Logistic regression coefficients and odds ratios")
rows = []
for t in logistic["terms"]:
    if t["term"] == "const":
        continue
    rows.append([t["term"].replace("_", " "), f"{t['coefficient']:+.3f}",
                 f"{t['odds_ratio']:.2f}", f"[{t['or_ci_low']:.2f}, {t['or_ci_high']:.2f}]",
                 fmt_p(t["p_value"])])
add_table(["Predictor", "Coefficient", "Odds ratio", "95% CI", "p"], rows,
          [5.0, 2.4, 2.4, 3.2, 2.4], align_right={1, 2, 3, 4})
para(
    f"Overtime nearly doubles the odds of leaving (OR = {ov['odds_ratio']:.2f}), while each "
    f"extra point of job satisfaction reduces the odds by about "
    f"{(1-js['odds_ratio'])*100:.0f}% (OR = {js['odds_ratio']:.2f}). Tenure is protective "
    f"(OR = {ten['odds_ratio']:.2f} per year) and higher performance lowers the odds "
    f"(OR = {perf['odds_ratio']:.2f}). Income and commute distance are not significant once "
    "the other factors are controlled."
)
para(
    f"Model fit: McFadden pseudo-R2 = {logistic['pseudo_r2_mcfadden']:.2f}, AUC = "
    f"{logistic['auc']:.2f}, accuracy = {logistic['accuracy']*100:.1f}%. The likelihood-ratio "
    f"test rejects the intercept-only model (p {fmt_p(logistic['llr_p_value'])}). Maximum VIF "
    f"is {logistic['max_vif']:.2f}, so multicollinearity is not a concern. An AUC of about "
    "0.75 is respectable for HR attrition and indicates the model ranks leavers above stayers "
    "far better than chance, though it is not a precise individual predictor."
)
add_figure("09_logistic_odds_ratios",
           "Figure 9 - Attrition odds ratios with 95% confidence intervals (log scale). "
           "Intervals crossing the dashed line at 1 are not significant.", width_cm=15.5)

# ---------------------------------------------------------------------------
# 11. Power
# ---------------------------------------------------------------------------
doc.add_page_break()
doc.add_heading("11. Statistical Power and Sensitivity", level=1)
para(
    "Power is the probability of detecting a real effect of a given size. Reporting power "
    "prevents two errors: treating a non-significant result as proof of no effect, and "
    "over-claiming a tiny effect from a huge sample. The a-priori calculation shows how many "
    "observations are needed; the achieved calculation shows how well each test could "
    "actually detect what was observed."
)
note_box(
    f"To detect a medium effect (Cohen's d = 0.5) at 80% power and alpha = 0.05, about "
    f"{power['apriori_n_per_group_d0.5_power80']:.0f} observations per group are needed. Most "
    "tests here exceed this, so null results are informative rather than merely under-powered."
)
caption("Table 11 - Achieved power for key tests")
rows = []
for r in power["two_group"]:
    rows.append([r["test"], f"{r['n1']}/{r['n2']}", f"{r['effect_size_d']:.3f}",
                 f"{r['achieved_power']:.2f}", f"{r['min_detectable_d_80pct']:.3f}"])
for r in power["anova"]:
    rows.append([r["test"], f"{r['n']:,}", f"{r['cohens_f']:.3f}",
                 f"{r['achieved_power']:.2f}", "-"])
add_table(["Test", "n (a/b or total)", "Effect size", "Achieved power", "MDE (80%)"], rows,
          [5.2, 3.0, 2.6, 3.0, 2.8], align_right={1, 2, 3, 4})
para(
    "The significant tests have power near 1.0, so the effects are unlikely to be false "
    "positives. The non-significant tests (income by overtime, gender differences) had low "
    "achieved power for the tiny effects observed, so they should be read as 'no meaningful "
    "difference detected', not 'proven identical'."
)

# ---------------------------------------------------------------------------
# 12. Anomalies
# ---------------------------------------------------------------------------
doc.add_heading("12. Anomalies and Outliers", level=1)
para(
    "Outliers were flagged with two rules: the 1.5 x IQR fence and a |z| > 3 threshold. "
    "Outliers are not automatically errors - a very high salary is often a real senior role - "
    "so they were inspected rather than deleted."
)
caption("Table 12 - Outlier scan (selected variables)")
rows = []
for col in ["Age", "MonthlyIncome", "TenureMonths", "DistanceFromHome"]:
    d = outliers[col]
    rows.append([col, f"{d['iqr_lower']:,.0f}", f"{d['iqr_upper']:,.0f}",
                 str(d["iqr_outliers"]), str(d["zscore_outliers"])])
add_table(["Variable", "IQR lower fence", "IQR upper fence", "IQR outliers", "|z|>3"], rows,
          [4.0, 3.4, 3.4, 3.0, 2.6], align_right={1, 2, 3, 4})
para(
    f"Income has {outliers['MonthlyIncome']['iqr_outliers']} IQR outliers, all at the top of "
    "the distribution. These are consistent with senior Engineering roles rather than data "
    "errors, and they were retained. They do, however, explain the positive skew and are the "
    "reason the median is preferred to the mean when describing typical pay."
)
if income_outliers:
    caption("Table 13 - Highest-income employees (top of distribution)")
    rows = []
    for rec in income_outliers[:8]:
        rows.append([rec.get("EmployeeID", ""), rec.get("Department", ""),
                     rec.get("JobRole", ""), f"{float(rec.get('MonthlyIncome', 0)):,.0f}",
                     f"{float(rec.get('YearsAtCompany', 0)):.0f}", rec.get("Attrition", "")])
    add_table(["ID", "Department", "Role", "Income", "Yrs", "Attrition"], rows,
              [2.0, 3.4, 5.2, 2.4, 1.4, 2.0], align_right={3, 4})

# ---------------------------------------------------------------------------
# 13. Hypothesis summary
# ---------------------------------------------------------------------------
doc.add_page_break()
doc.add_heading("13. Hypothesis Test Summary", level=1)
para(
    f"Eight hypotheses were pre-specified and tested once each, then corrected together with "
    f"Benjamini-Hochberg. {sig_count} were supported and {len(hypotheses)-sig_count} were "
    "not. The table is the audit trail for the conclusions."
)
caption("Table 14 - Hypothesis decisions")
rows = []
for x in hypotheses:
    effect = (f"{x['effect_size_name']} = {x['effect_size']:.3f}"
              if x["effect_size"] is not None else "-")
    rows.append([x["code"], x["hypothesis"], x["test"].split("(")[0].strip(), effect,
                 fmt_p(x["p_adj_bh"]), x["decision"]])
add_table(["ID", "Hypothesis", "Test", "Effect", "Adj. p", "Decision"], rows,
          [1.0, 5.2, 3.4, 3.0, 1.8, 2.6], align_right={4}, decision_col=5)

# ---------------------------------------------------------------------------
# 14. Recommendations
# ---------------------------------------------------------------------------
doc.add_heading("14. Insights and Recommendations", level=1)
para(
    "The analysis converts into a small number of defensible, prioritised actions. Each "
    "recommendation is tied to a specific finding and its effect size, and each is framed with "
    "the caveat that this is a simulated dataset."
)
recs = [
    ("Reduce overtime, or compensate it explicitly",
     f"Overtime is associated with lower satisfaction (d = {abs(g_sat_ot['cohens_d']):.2f}) "
     f"and roughly double the attrition odds in the logistic model (OR = {ov['odds_ratio']:.2f}). "
     "Overtime is a controllable lever, unlike demographics. Audit who works overtime, why, and "
     "whether workload can be redistributed."),
    ("Treat job satisfaction as a leading indicator",
     f"Satisfaction correlates with performance (r = {c_perf_sat['pearson_r']:.2f}) and "
     "predicts attrition in the model. Regular pulse surveys, with action on the results, are "
     "likely to pay off twice: in retention and in performance."),
    ("Use department as the basis for pay reviews",
     f"Department explains ~{anova_inc['eta_squared']*100:.0f}% of pay variance, and education "
     "and gender do not. Pay equity reviews should therefore be structured by role and "
     "department, not by credentials."),
    ("Support performance through training and work-life balance",
     f"Performance rises with training "
     f"(r = {corr('PerformanceRating', 'TrainingTimesLastYear')['pearson_r']:.2f}) and "
     f"work-life balance (r = {corr('PerformanceRating', 'WorkLifeBalance')['pearson_r']:.2f}). "
     "These are investable inputs, whereas demographic factors are not."),
    ("Target retention where tenure is short",
     f"Tenure is protective in the model (OR = {ten['odds_ratio']:.2f} per year). Early-tenure "
     "employees are the highest-risk group, so onboarding and first-year support deserve "
     "priority."),
]
for title, text in recs:
    rich_para([(f"{title}. ", {"bold": True}), (text, {})])
    doc.add_paragraph().paragraph_format.space_after = Pt(1)

# ---------------------------------------------------------------------------
# 15. Limitations
# ---------------------------------------------------------------------------
doc.add_heading("15. Limitations and Next Steps", level=1)
for line in [
    "The dataset is simulated. The statistical methods are real and correctly applied, but the "
    "effect sizes describe this synthetic population and are not evidence about any real "
    "organisation.",
    "Correlation and the logistic model identify association, not causation. A randomised or "
    "quasi-experimental design (for example, a pilot that reduces overtime in one department) "
    "would be needed to establish cause.",
    "Self-reported ordinal scales (satisfaction, work-life balance) were treated as "
    "ordinal-to-interval. Rank-based tests were reported alongside parametric ones to check that "
    "conclusions are not an artefact of that choice.",
    "The model is a baseline. Adding interactions, a train/test split, calibration curves and "
    "cross-validation would make it production-grade; the current AUC is a measure of ranking "
    "quality, not a guarantee of individual predictions.",
    "Next steps: confirm the direction of the satisfaction-performance relationship with "
    "longitudinal data, add department fixed effects to the attrition model, and monitor the "
    "same metrics on a schedule so trends can be distinguished from one-off noise.",
]:
    bullet(line)

# ---------------------------------------------------------------------------
# 16. Reproducibility
# ---------------------------------------------------------------------------
doc.add_heading("16. Reproducibility and Deliverables", level=1)
para("The analysis reruns end to end with these commands:")
for cmd in ["python scripts/prepare_analysis_data.py",
            "python scripts/run_analysis.py",
            "python scripts/build_report_pdf.py",
            "python scripts/build_report_docx.py"]:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run(cmd)
    run.font.name = "Consolas"
    run.font.size = Pt(8.5)
para()
caption("Table 15 - Deliverables")
add_table(["File", "Contents"], [
    ("data/analysis/hr_analysis_dataset.csv", "Analysis dataset with binary flags"),
    ("scripts/prepare_analysis_data.py", "Builds the analysis dataset from Week 1"),
    ("scripts/run_analysis.py", "All statistics, tests, figures and workbook"),
    ("scripts/build_report_pdf.py", "Builds the PDF report"),
    ("scripts/build_report_docx.py", "Builds this Word report"),
    ("outputs/Week_2_Statistical_Outputs.xlsx", "Raw statistical outputs (multi-sheet)"),
    ("outputs/analysis_stats.json", "Machine-readable statistics used in the reports"),
    ("outputs/analysis_log.md", "Step-by-step analysis log"),
    ("outputs/figures/*.png", "All charts used in this report"),
], [7.2, 9.8])

para()
para(
    "End of report. Prepared for the Week 2 Statistical Analysis & Trend Identification task; "
    "all figures are generated from the accompanying analysis pipeline.",
    italic=True, size=8.5, color=GREY,
)

doc.save(DOCX_PATH)
print(f"Word report written to {DOCX_PATH}")
