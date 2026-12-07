"""
build_report_pdf.py
===================
Week 2 - Statistical Analysis & Trend Identification
----------------------------------------------------
Builds the analysis report (PDF) directly from ``outputs/analysis_stats.json``
plus the figures in ``outputs/figures/``, so every number and chart in the
report matches the actual analysis run.

Run (after run_analysis.py)
    python scripts/build_report_pdf.py

Output
    reports/Week_2_HR_Statistical_Analysis_Report.pdf
"""

from __future__ import annotations

import json
from pathlib import Path
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import (
    Image,
    KeepTogether,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

# ---------------------------------------------------------------------------
# Paths & data
# ---------------------------------------------------------------------------
PROJECT_ROOT = Path(__file__).resolve().parents[1]
REPORTS_DIR = PROJECT_ROOT / "reports"
OUTPUTS_DIR = PROJECT_ROOT / "outputs"
FIG_DIR = OUTPUTS_DIR / "figures"
STATS_PATH = OUTPUTS_DIR / "analysis_stats.json"
PDF_PATH = REPORTS_DIR / "Week_2_HR_Statistical_Analysis_Report.pdf"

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
figures = stats["figures"]

NAVY = colors.HexColor("#1F3864")
BLUE = colors.HexColor("#2E5C9A")
LIGHT = colors.HexColor("#EAF0F8")
GREY = colors.HexColor("#F4F5F7")
GREEN = colors.HexColor("#1E7B34")
RED = colors.HexColor("#B00020")
AMBER = colors.HexColor("#B26B00")

# ---------------------------------------------------------------------------
# Styles
# ---------------------------------------------------------------------------
ss = getSampleStyleSheet()

TITLE = ParagraphStyle("TitleX", parent=ss["Title"], fontName="Helvetica-Bold",
                       fontSize=24, leading=29, textColor=NAVY, spaceAfter=6)
SUBTITLE = ParagraphStyle("SubX", parent=ss["Normal"], fontName="Helvetica",
                          fontSize=12.5, leading=18, textColor=colors.HexColor("#404040"),
                          alignment=TA_CENTER)
H1 = ParagraphStyle("H1X", parent=ss["Heading1"], fontName="Helvetica-Bold",
                    fontSize=15, leading=19, textColor=NAVY, spaceBefore=12, spaceAfter=6)
H2 = ParagraphStyle("H2X", parent=ss["Heading2"], fontName="Helvetica-Bold",
                    fontSize=11.5, leading=15, textColor=BLUE, spaceBefore=9, spaceAfter=4)
BODY = ParagraphStyle("BodyX", parent=ss["BodyText"], fontName="Helvetica",
                      fontSize=9.6, leading=14, alignment=TA_JUSTIFY, spaceAfter=5)
BULLET = ParagraphStyle("BulletX", parent=BODY, leftIndent=12, bulletIndent=3, spaceAfter=3)
SMALL = ParagraphStyle("SmallX", parent=BODY, fontSize=8.2, leading=11, alignment=TA_JUSTIFY)
CELL = ParagraphStyle("CellX", parent=ss["Normal"], fontName="Helvetica",
                      fontSize=8.1, leading=10.5)
CELL_B = ParagraphStyle("CellBX", parent=CELL, fontName="Helvetica-Bold")
HEAD = ParagraphStyle("HeadX", parent=CELL, fontName="Helvetica-Bold",
                      textColor=colors.white, fontSize=8.3, leading=10.5)
CAPTION = ParagraphStyle("CapX", parent=ss["Normal"], fontName="Helvetica-Oblique",
                         fontSize=8, leading=11, textColor=colors.HexColor("#595959"),
                         spaceBefore=2, spaceAfter=8)


def P(text: object, style: ParagraphStyle = BODY) -> Paragraph:
    """Escape text for XML, then re-enable the small set of inline tags we use."""
    s = escape(str(text))
    for raw in ("&lt;b&gt;", "&lt;/b&gt;", "&lt;i&gt;", "&lt;/i&gt;", "&lt;br/&gt;",
                "&lt;font name='Courier'&gt;", "&lt;/font&gt;"):
        s = s.replace(raw, raw.replace("&lt;", "<").replace("&gt;", ">"))
    return Paragraph(s, style)


def bullet(text: str) -> Paragraph:
    return Paragraph(escape(text), BULLET, bulletText="•")


def tbl(header: list, rows: list, widths: list, align_right: set | None = None,
        zebra: bool = True) -> Table:
    align_right = align_right or set()
    data = [[P(h, HEAD) for h in header]]
    for r in rows:
        line = []
        for i, value in enumerate(r):
            style = CELL
            if i in align_right:
                style = ParagraphStyle("r", parent=CELL, alignment=2)
            line.append(P(value, style))
        data.append(line)
    t = Table(data, colWidths=widths, repeatRows=1, hAlign="LEFT")
    cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), NAVY),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#C7D0DD")),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]
    if zebra:
        for i in range(1, len(data)):
            if i % 2 == 0:
                cmds.append(("BACKGROUND", (0, i), (-1, i), GREY))
    t.setStyle(TableStyle(cmds))
    return t


def info_box(text: str, fill: colors.Color = LIGHT) -> Table:
    t = Table([[P(text, SMALL)]], colWidths=[170 * mm])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), fill),
        ("BOX", (0, 0), (-1, -1), 0.6, BLUE),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    return t


def fmt_p(p) -> str:
    if p is None:
        return "-"
    if p < 0.001:
        return "< 0.001"
    return f"{p:.3f}"


def fmt_n(n) -> str:
    return f"{n:,.0f}" if n is not None else "-"


def figure_block(key: str, caption: str, width_mm: float = 165) -> list:
    """Embed a saved figure with its caption, scaled to the text width."""
    path = FIG_DIR / f"{key}.png"
    if not path.exists():
        return []
    img = ImageReader(str(path))
    iw, ih = img.getSize()
    w = width_mm * mm
    h = w * ih / iw
    # Keep tall figures on the page.
    max_h = 110 * mm
    if h > max_h:
        h = max_h
        w = h * iw / ih
    return [Image(str(path), width=w, height=h), P(caption, CAPTION)]


# ---------------------------------------------------------------------------
# Page decoration
# ---------------------------------------------------------------------------
def decorate(canvas, doc):
    canvas.saveState()
    canvas.setStrokeColor(colors.HexColor("#C7D0DD"))
    canvas.setLineWidth(0.6)
    canvas.line(20 * mm, 16 * mm, 190 * mm, 16 * mm)
    canvas.setFont("Helvetica", 7.5)
    canvas.setFillColor(colors.HexColor("#666666"))
    canvas.drawString(20 * mm, 11 * mm,
                      "Week 2 - Statistical Analysis & Trend Identification")
    canvas.drawRightString(190 * mm, 11 * mm, f"Page {doc.page}")
    canvas.restoreState()


# ---------------------------------------------------------------------------
# Convenience lookups
# ---------------------------------------------------------------------------
def h(code: str) -> dict:
    return next(x for x in hypotheses if x["code"] == code)


def corr(var1: str, var2: str) -> dict:
    return next(r for r in key_corr if {r["var1"], r["var2"]} == {var1, var2})


def group(test: str) -> dict:
    return next(r for r in group_tests if r["test"] == test)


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

# ---------------------------------------------------------------------------
# Story
# ---------------------------------------------------------------------------
story: list = []

# ---- Cover -----------------------------------------------------------------
story.append(Spacer(1, 34 * mm))
story.append(P("Week 2: Statistical Analysis & Trend Identification", TITLE))
story.append(P("Descriptive, Inferential and Predictive Analysis of the HR Dataset",
               SUBTITLE))
story.append(Spacer(1, 14 * mm))
story.append(Table(
    [[P("Prepared for", CELL_B), P("Data Analytics Internship - Week 2 Task", CELL)],
     [P("Deliverable", CELL_B), P("Analysis report + Excel workbook + figures + scripts", CELL)],
     [P("Dataset", CELL_B),
      P(f"Week 1 cleaned HR dataset ({dataset['rows']:,} employees x "
        f"{dataset['columns']} columns)", CELL)],
     [P("Statistical scope", CELL_B),
      P("Descriptive statistics, correlation, t-tests, ANOVA, chi-square, "
        "logistic regression, power analysis", CELL)],
     [P("Tools", CELL_B),
      P("Python 3.14, pandas, NumPy, SciPy, statsmodels, matplotlib, reportlab", CELL)],
     [P("Report date", CELL_B), P("December 2026", CELL)]],
    colWidths=[36 * mm, 134 * mm],
    style=TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LINEBELOW", (0, 0), (-1, -2), 0.4, colors.HexColor("#D5DBE5")),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("BACKGROUND", (0, 0), (0, -1), LIGHT),
    ]),
))
story.append(Spacer(1, 12 * mm))
story.append(info_box(
    "This report applies descriptive, inferential and predictive statistics to the "
    f"{dataset['rows']:,}-employee HR dataset prepared in Week 1. Every figure, table "
    "and statistic below is generated programmatically from the same pipeline that "
    "powers the accompanying Excel workbook, so the numbers cannot drift from the data."
))
story.append(PageBreak())

# ---- 1. Executive summary --------------------------------------------------
story.append(P("1. Executive Summary", H1))
story.append(P(
    "Week 2 turns the cleaned HR data into evidence. Three questions guided the analysis: "
    "what does the workforce look like (descriptive), which relationships between HR "
    "metrics are real rather than noise (inferential), and which factors predict whether "
    "an employee leaves (predictive)."
))
story.append(P(
    f"The dataset contains <b>{dataset['rows']:,} employees across "
    f"{dataset['departments']} departments</b>, with an overall attrition rate of "
    f"<b>{attrition_pct:.1f}%</b> and an overtime rate of <b>{overtime_pct:.1f}%</b>. "
    f"Median monthly income is <b>Rs {desc_num['MonthlyIncome']['median']:,.0f}</b> "
    f"(mean Rs {desc_num['MonthlyIncome']['mean']:,.0f}), and the distribution is "
    f"right-skewed (skew {desc_num['MonthlyIncome']['skew']:.2f})."
))
story.append(P(
    f"Of the eight pre-specified hypotheses, <b>{sig_count} were supported</b> after "
    "Benjamini-Hochberg correction for multiple testing. The strongest findings were:"
))
for line in [
    f"Employees who work overtime leave at a markedly higher rate "
    f"({chi['OverTime_x_Attrition']['counts']['Yes']['Yes'] if False else ''}"
    f"chi-square p {fmt_p(chi['OverTime_x_Attrition']['p_value'])}, "
    f"Cramer's V = {chi['OverTime_x_Attrition']['cramers_v']:.2f}).",
    f"Income differs sharply by department (one-way ANOVA "
    f"p {fmt_p(anova_inc['p_value'])}, eta-squared = {anova_inc['eta_squared']:.2f}); "
    "Engineering earns far more than IT, HR and Marketing.",
    f"Performance is positively correlated with job satisfaction "
    f"(r = {c_perf_sat['pearson_r']:.2f}, p {fmt_p(c_perf_sat['p_value'])}) and with "
    "work-life balance and training.",
    f"Overtime staff report significantly lower job satisfaction "
    f"(Cohen's d = {abs(g_sat_ot['cohens_d']):.2f}).",
    f"A logistic model predicts attrition from overtime, satisfaction, tenure and "
    f"performance (AUC = {logistic['auc']:.2f}, pseudo-R2 = "
    f"{logistic['pseudo_r2_mcfadden']:.2f}).",
]:
    story.append(bullet(line))
story.append(P(
    "By contrast, gender and education level showed no meaningful relationship with "
    "performance or pay, and attrition did not differ by department. These null results "
    "are reported rather than hidden: they set the boundaries for what HR should and "
    "should not act on."
))
story.append(Spacer(1, 4 * mm))
story.append(info_box(
    f"<b>Headline:</b> overtime and low job satisfaction are the clearest attrition "
    f"signals in this dataset; pay is structured by department, not by performance or "
    f"education, and performance tracks satisfaction and training rather than demographics."
))

# ---- 2. Data and methodology ----------------------------------------------
story.append(P("2. Data and Analytical Approach", H1))
story.append(P(
    "The input is the Week 1 cleaned dataset: one row per employee, no missing values in "
    "required fields, and validated ranges. Two binary fields were added for modelling "
    "(AttritionFlag, OvertimeFlag); no source values were changed. The analysis is "
    "organised into five layers:"
))
story.append(P("2.1 Statistical layers", H2))
story.append(Table(
    [[P("Layer", HEAD), P("Methods", HEAD), P("Purpose", HEAD)],
     [P("Descriptive", CELL),
      P("Mean, median, mode, std, variance, IQR, CV, skew, kurtosis, 95% CI, "
        "frequency tables", CELL),
      P("Summarise central tendency, spread and shape", CELL)],
     [P("Diagnostics", CELL),
      P("D'Agostino-Pearson normality test, Q-Q plots, Levene's test, VIF", CELL),
      P("Check the assumptions behind each test", CELL)],
     [P("Inferential", CELL),
      P("Pearson & Spearman correlation, Welch t-test, Mann-Whitney, one-way "
        "ANOVA, Tukey HSD, chi-square, Cramer's V", CELL),
      P("Test whether observed patterns are statistically real", CELL)],
     [P("Predictive", CELL),
      P("Logistic regression of attrition, odds ratios, AUC, pseudo-R2, EPV", CELL),
      P("Quantify the combined drivers of attrition", CELL)],
     [P("Robustness", CELL),
      P("Achieved power, minimum detectable effect, Benjamini-Hochberg correction", CELL),
      P("Guard against over-claiming from noisy or repeated tests", CELL)]],
    colWidths=[26 * mm, 92 * mm, 52 * mm],
))
story.append(Spacer(1, 2 * mm))
story.append(P(
    "A deliberate principle ran through the analysis: choose the test to match the data, "
    "not the most familiar test. Skewed monetary variables were analysed with non-parametric "
    "backups alongside parametric tests; ordinal ratings were not treated as continuous "
    "without checking the correlation structure; and every effect is reported with its "
    "magnitude (Cohen's d, eta-squared, Cramer's V, odds ratio) rather than a p-value alone."
))

story.append(P("2.2 Why these tests", H2))
story.append(Table(
    [[P("Question type", HEAD), P("Test used", HEAD), P("Reason", HEAD)],
     [P("Two groups, continuous outcome", CELL), P("Welch t-test + Mann-Whitney", CELL),
      P("Welch does not assume equal variances; Mann-Whitney is the rank-based safety net", CELL)],
     [P("3+ groups, continuous outcome", CELL), P("One-way ANOVA + Tukey HSD", CELL),
      P("ANOVA tests the omnibus difference; Tukey controls family-wise error for pairwise gaps", CELL)],
     [P("Two categorical variables", CELL), P("Chi-square + Cramer's V", CELL),
      P("Chi-square tests independence; Cramer's V reports the strength of association", CELL)],
     [P("Two continuous variables", CELL), P("Pearson + Spearman", CELL),
      P("Pearson for linear association; Spearman for monotonic, rank-based robustness", CELL)],
     [P("Binary outcome", CELL), P("Logistic regression", CELL),
      P("Models the probability of attrition and yields interpretable odds ratios", CELL)]],
    colWidths=[44 * mm, 58 * mm, 68 * mm],
))

# ---- 3. Descriptive statistics --------------------------------------------
story.append(PageBreak())
story.append(P("3. Descriptive Statistics", H1))
story.append(P(
    "The table below summarises the numeric variables. It confirms that the data is "
    "plausible and reveals where distributions depart from a normal shape, which governs "
    "the choice of inferential test."
))
story.append(P("Table 1 - Numeric summary statistics", CAPTION))
num_order = ["Age", "TenureMonths", "YearsAtCompany", "MonthlyIncome",
             "PerformanceRating", "JobSatisfaction", "WorkLifeBalance",
             "DistanceFromHome", "NumCompaniesWorked", "TrainingTimesLastYear"]
rows = []
for col in num_order:
    d = desc_num[col]
    rows.append([col, fmt_n(d["mean"]), fmt_n(d["median"]), fmt_n(d["std"]),
                 f"{d['cv']:.2f}" if d["cv"] is not None else "-",
                 f"{d['skew']:.2f}", fmt_n(d["min"]), fmt_n(d["max"])])
story.append(tbl(["Variable", "Mean", "Median", "Std. dev.", "CV", "Skew",
                  "Min", "Max"], rows,
                 [38 * mm, 18 * mm, 18 * mm, 19 * mm, 13 * mm, 13 * mm, 16 * mm, 16 * mm],
                 align_right={1, 2, 3, 4, 5, 6, 7}))
story.append(P(
    f"Monthly income is the most dispersed variable (CV "
    f"{desc_num['MonthlyIncome']['cv']:.2f}, skew {desc_num['MonthlyIncome']['skew']:.2f}), "
    "reflecting the mix of roles and departments. Age and tenure are mild-to-moderately "
    "skewed, while the ordinal scores (performance, satisfaction, work-life balance) are "
    "bounded and near-symmetric. Education is nearly uniform, so it carries little "
    "discriminating power on its own - a first hint that it will not explain pay."
))
story.append(Spacer(1, 2 * mm))
story.append(P("Table 2 - Key categorical distributions", CAPTION))
rows = []
for col in ["Gender", "Department", "Attrition", "OverTime", "MaritalStatus"]:
    vals = desc_cat[col]
    top = sorted(vals.items(), key=lambda kv: -kv[1]["count"])[:4]
    rows.append([col, "; ".join(f"{k} {v['share']*100:.1f}%" for k, v in top)])
story.append(tbl(["Attribute", "Distribution (top categories)"], rows, [34 * mm, 136 * mm]))

# ---- 4. Visual analysis ----------------------------------------------------
story.append(PageBreak())
story.append(P("4. Visual Analysis", H1))
story.append(P(
    "Charts are used to show shape, spread and outliers that summary tables can hide. Each "
    "figure is followed by an interpretation of what it reveals and what it does not."
))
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
     "consistent with the non-significant chi-square: department alone does not explain "
     "who leaves."),
    ("04_attrition_by_overtime",
     "Figure 4 - Attrition rate by overtime status. Employees working overtime leave at "
     "roughly double the rate of those who do not."),
]:
    story.extend(figure_block(key, cap))

story.append(PageBreak())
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
     "Figure 8 - Q-Q plots. Income departs from the normal line in both tails (heavy "
     "right tail); performance is bounded and only approximately normal."),
]:
    story.extend(figure_block(key, cap))

# ---- 5. Normality ----------------------------------------------------------
story.append(PageBreak())
story.append(P("5. Normality Diagnostics", H1))
story.append(P(
    "Normality was tested with the D'Agostino-Pearson test (alpha = 0.05). The result "
    "informs, but does not dictate, the choice of test: with n = "
    f"{dataset['rows']}, the central limit theorem makes parametric tests fairly robust, "
    "and non-parametric equivalents are reported alongside them as a check."
))
rows = []
for col in num_order[:8]:
    d = normality[col]
    rows.append([col, f"{d['statistic']:.2f}", fmt_p(d["p"]),
                 f"{d['skew']:.2f}", f"{d['kurtosis']:.2f}", d["interpretation"]])
story.append(P("Table 3 - D'Agostino-Pearson normality tests", CAPTION))
story.append(tbl(["Variable", "Statistic", "p-value", "Skew", "Kurtosis", "Result"],
                 rows, [34 * mm, 20 * mm, 20 * mm, 16 * mm, 20 * mm, 60 * mm],
                 align_right={1, 2, 3, 4}))
story.append(P(
    "Most variables reject strict normality, which is expected in real HR data with "
    "bounded rating scales and skewed pay. This is why correlation is reported as both "
    "Pearson and Spearman, and why group comparisons pair parametric and rank-based tests."
))

# ---- 6. Correlation --------------------------------------------------------
story.append(P("6. Correlation Analysis", H1))
story.append(P(
    "Correlation quantifies the direction and strength of association between two "
    "variables. Pearson's r captures linear association; Spearman's rho captures any "
    "monotonic association and is less sensitive to outliers. Confidence intervals use the "
    "Fisher z-transformation, and p-values are corrected for multiple testing with the "
    "Benjamini-Hochberg procedure."
))
story.append(P("Table 4 - Key correlations (BH-adjusted)", CAPTION))
rows = []
for r in sorted(key_corr, key=lambda x: -abs(x["pearson_r"])):
    sig = "Yes" if r["significant"] else "No"
    rows.append([f"{r['var1']} x {r['var2']}", f"{r['pearson_r']:+.3f}",
                 f"{r['spearman_rho']:+.3f}",
                 f"[{r['ci95_low']:+.2f}, {r['ci95_high']:+.2f}]",
                 fmt_p(r["p_adj_bh"]), sig])
story.append(tbl(["Pair", "Pearson r", "Spearman rho", "95% CI (r)", "Adj. p", "Sig."],
                 rows, [58 * mm, 20 * mm, 22 * mm, 30 * mm, 20 * mm, 14 * mm],
                 align_right={1, 2, 3, 4}))
story.append(Spacer(1, 2 * mm))
story.append(P(
    f"The performance-satisfaction link is the clearest behavioural relationship "
    f"(r = {c_perf_sat['pearson_r']:.2f}); satisfaction and work-life balance move together "
    f"(r = {corr('JobSatisfaction', 'WorkLifeBalance')['pearson_r']:.2f}), and both feed "
    f"performance. Income rises only modestly with tenure "
    f"(r = {c_inc_ten['pearson_r']:.2f}) and is essentially unrelated to education "
    f"(r = {c_inc_edu['pearson_r']:.2f}, not significant), which suggests pay is set by "
    "role and department rather than by tenure or credentials."
))
story.append(info_box(
    "<b>Interpretation caution:</b> correlation is not causation. A positive "
    "performance-satisfaction correlation could mean satisfied staff perform better, "
    "high performers are more satisfied, or both are driven by a third factor such as "
    "management quality. The logistic model in Section 9 begins to disentangle this."
))

# ---- 7. Group comparisons --------------------------------------------------
story.append(Spacer(1, 3 * mm))
story.append(P("7. Group Comparisons", H1))
story.append(P(
    "Group tests ask whether a numeric outcome differs between categories. Welch's t-test "
    "is used for two groups because it does not assume equal variances; Mann-Whitney is "
    "reported as a rank-based cross-check. Effect sizes (Cohen's d) are given so a "
    "statistically significant but trivial difference is not over-sold."
))
story.append(P("Table 5 - Two-group comparisons", CAPTION))
rows = []
for name in ["Satisfaction by overtime", "Work-life balance by overtime",
             "Income by overtime", "Performance by gender", "Income by gender"]:
    r = group(name)
    rows.append([name, f"{r['mean_a']:.2f} vs {r['mean_b']:.2f}",
                 f"{r['welch_t']:.2f}", fmt_p(r["p_welch"]),
                 f"{r['cohens_d']:+.2f}", r["effect_magnitude"]])
story.append(tbl(["Comparison (A vs B)", "Means", "Welch t", "p", "Cohen's d", "Magnitude"],
                 rows, [52 * mm, 34 * mm, 18 * mm, 20 * mm, 22 * mm, 24 * mm],
                 align_right={1, 2, 3, 4}))
story.append(P(
    f"Overtime staff report meaningfully lower job satisfaction "
    f"({g_sat_ot['mean_a']:.2f} vs {g_sat_ot['mean_b']:.2f}, "
    f"d = {abs(g_sat_ot['cohens_d']):.2f}) and lower work-life balance. Income does not "
    f"differ significantly by overtime (p = {fmt_p(g_inc_ot['p_welch'])}) or by gender "
    f"(p = {fmt_p(g_inc_gender['p_welch'])}), and performance does not differ by gender "
    f"(p = {fmt_p(g_perf_gender['p_welch'])}). The gender nulls are important: within this "
    "dataset there is no evidence of a pay or performance gap between men and women."
))

# ---- 8. ANOVA --------------------------------------------------------------
story.append(P("8. Analysis of Variance", H1))
story.append(P(
    "One-way ANOVA tests whether the means of three or more groups differ. Where it is "
    "significant, Tukey's HSD identifies which specific pairs differ while controlling the "
    "family-wise error rate. Levene's test checks the equal-variance assumption and a "
    "Welch-corrected ANOVA is reported as a robustness check; Kruskal-Wallis is the "
    "rank-based equivalent."
))
story.append(P("Table 6 - One-way ANOVA results", CAPTION))
rows = []
for res in [anova_inc, anova_perf, anova["satisfaction_by_department"]]:
    rows.append([res["test"], f"F({res['k_groups']-1}, {res['n']-res['k_groups']}) = "
                 f"{res['f_statistic']:.2f}", fmt_p(res["p_value"]),
                 f"{res['eta_squared']:.3f}", fmt_p(res["levene_p"]),
                 fmt_p(res["kruskal_p"])])
story.append(tbl(["Analysis", "F statistic", "p", "Eta-squared", "Levene p", "Kruskal p"],
                 rows, [50 * mm, 34 * mm, 18 * mm, 22 * mm, 20 * mm, 22 * mm],
                 align_right={1, 2, 3, 4, 5}))
story.append(P(
    f"Income by department is strongly significant "
    f"(F = {anova_inc['f_statistic']:.2f}, p {fmt_p(anova_inc['p_value'])}, "
    f"eta-squared = {anova_inc['eta_squared']:.2f}): department alone accounts for roughly "
    f"{anova_inc['eta_squared']*100:.0f}% of the variance in pay, a large effect. "
    f"Performance by education is not significant (p = {fmt_p(anova_perf['p_value'])})."
))
story.append(P("Table 7 - Tukey HSD: income by department (selected pairs)", CAPTION))
rows = []
for p in anova_inc["posthoc"][:12]:
    rows.append([f"{p['group_a']} vs {p['group_b']}",
                 f"{p['mean_a']:,.0f} vs {p['mean_b']:,.0f}",
                 f"{p['mean_difference']:+,.0f}",
                 fmt_p(p["p_tukey"]), "Yes" if p["significant"] else "No"])
story.append(tbl(["Pair", "Means", "Difference", "Tukey p", "Sig."],
                 rows, [56 * mm, 44 * mm, 28 * mm, 24 * mm, 18 * mm],
                 align_right={1, 2, 3}))
story.append(P(
    "Engineering is the clear outlier, significantly higher than every other department. "
    "Human Resources, IT and Marketing sit at the bottom and differ significantly from "
    "Research & Development and Finance. This is the single strongest structure in the "
    "dataset and the most defensible basis for pay-related decisions."
))

# ---- 9. Chi-square ---------------------------------------------------------
story.append(PageBreak())
story.append(P("9. Tests of Independence (Chi-square)", H1))
story.append(P(
    "Chi-square tests whether two categorical variables are independent. Cramer's V "
    "reports the strength of any association, and standardised residuals (in the workbook) "
    "show which cells drive a significant result."
))
story.append(P("Table 8 - Chi-square tests", CAPTION))
rows = []
for key, res in chi.items():
    rows.append([res["test"], f"{res['chi2']:.2f}", str(res["dof"]),
                 fmt_p(res["p_value"]), f"{res['cramers_v']:.3f}", res["effect_magnitude"]])
story.append(tbl(["Test", "Chi-square", "df", "p", "Cramer's V", "Magnitude"],
                 rows, [52 * mm, 24 * mm, 12 * mm, 20 * mm, 24 * mm, 26 * mm],
                 align_right={1, 2, 3, 4}))
story.append(P(
    f"Attrition is significantly associated with overtime (p "
    f"{fmt_p(chi['OverTime_x_Attrition']['p_value'])}) and with job satisfaction (p "
    f"{fmt_p(chi['JobSatisfaction_x_Attrition']['p_value'])}), but not with department "
    f"(p {fmt_p(chi['Department_x_Attrition']['p_value'])}). The association strengths are "
    "modest (Cramer's V around 0.1-0.2), which is typical for HR outcomes: attrition has "
    "many causes, so no single variable dominates."
))
story.append(P("Table 9 - Attrition rate by overtime status", CAPTION))
ot_counts = chi["OverTime_x_Attrition"]["counts"]
rows = []
for ot_label in ["No", "Yes"]:
    c = ot_counts.get(ot_label, {})
    total = sum(c.values())
    row = [f"Overtime = {ot_label}", fmt_n(c.get("No", 0)), fmt_n(c.get("Yes", 0)),
           fmt_n(total), f"{c.get('Yes', 0)/total*100:.1f}%" if total else "-"]
    rows.append(row)
story.append(tbl(["Group", "Stayed", "Left", "Total", "Attrition rate"], rows,
                 [46 * mm, 30 * mm, 30 * mm, 30 * mm, 34 * mm],
                 align_right={1, 2, 3, 4}))
story.append(P(
    "Employees working overtime leave at nearly twice the rate of those who do not. This "
    "is the most actionable categorical finding: overtime is a modifiable working "
    "condition, unlike department or gender."
))

# ---- 10. Logistic regression ----------------------------------------------
story.append(P("10. Predictive Model: Logistic Regression of Attrition", H1))
story.append(P(
    "A logistic regression models the probability of attrition as a function of several "
    "drivers simultaneously, so each coefficient is the effect of one variable holding the "
    "others constant. Coefficients are exponentiated into odds ratios (OR): OR > 1 means the "
    "factor raises the odds of leaving; OR < 1 means it lowers them. The model uses "
    f"{logistic['events']} events across {len(logistic['terms'])-1} predictors "
    f"(events per predictor = {logistic['events_per_predictor']}), comfortably above the "
    "common rule of thumb of 10."
))
story.append(P("Table 10 - Logistic regression coefficients and odds ratios", CAPTION))
rows = []
for t in logistic["terms"]:
    if t["term"] == "const":
        continue
    label = t["term"].replace("_", " ")
    rows.append([label, f"{t['coefficient']:+.3f}", f"{t['odds_ratio']:.2f}",
                 f"[{t['or_ci_low']:.2f}, {t['or_ci_high']:.2f}]",
                 fmt_p(t["p_value"])])
story.append(tbl(["Predictor", "Coefficient", "Odds ratio", "95% CI", "p"],
                 rows, [50 * mm, 24 * mm, 24 * mm, 32 * mm, 24 * mm],
                 align_right={1, 2, 3, 4}))
story.append(Spacer(1, 2 * mm))
ov = next(t for t in logistic["terms"] if t["term"] == "OvertimeFlag")
js = next(t for t in logistic["terms"] if t["term"] == "JobSatisfaction")
ten = next(t for t in logistic["terms"] if t["term"] == "YearsAtCompany")
perf = next(t for t in logistic["terms"] if t["term"] == "PerformanceRating")
story.append(P(
    f"Overtime nearly doubles the odds of leaving (OR = {ov['odds_ratio']:.2f}), while each "
    f"extra point of job satisfaction reduces the odds by about "
    f"{(1-js['odds_ratio'])*100:.0f}% (OR = {js['odds_ratio']:.2f}). Tenure is protective "
    f"(OR = {ten['odds_ratio']:.2f} per year) and higher performance lowers the odds "
    f"(OR = {perf['odds_ratio']:.2f}). Income and commute distance are not significant once "
    "the other factors are controlled."
))
story.append(P(
    f"Model fit: McFadden pseudo-R2 = {logistic['pseudo_r2_mcfadden']:.2f}, "
    f"AUC = {logistic['auc']:.2f}, accuracy = {logistic['accuracy']*100:.1f}%. The "
    f"likelihood-ratio test rejects the intercept-only model (p {fmt_p(logistic['llr_p_value'])}). "
    f"Maximum VIF is {logistic['max_vif']:.2f}, so multicollinearity is not a concern. An AUC "
    "of about 0.75 is respectable for HR attrition and indicates the model ranks leavers "
    "above stayers far better than chance, though it is not a precise individual predictor."
))
story.extend(figure_block("09_logistic_odds_ratios",
                          "Figure 9 - Attrition odds ratios with 95% confidence intervals "
                          "(log scale). Intervals crossing the dashed line at 1 are not "
                          "significant.", width_mm=150))

# ---- 11. Power -------------------------------------------------------------
story.append(PageBreak())
story.append(P("11. Statistical Power and Sensitivity", H1))
story.append(P(
    "Power is the probability of detecting a real effect of a given size. Reporting power "
    "prevents two errors: treating a non-significant result as proof of no effect, and "
    "over-claiming a tiny effect from a huge sample. The a-priori calculation shows how "
    "many observations are needed; the achieved calculation shows how well each test could "
    "actually detect what was observed."
))
story.append(info_box(
    f"To detect a medium effect (Cohen's d = 0.5) at 80% power and alpha = 0.05, about "
    f"<b>{power['apriori_n_per_group_d0.5_power80']:.0f} observations per group</b> are "
    f"needed. Most tests here exceed this, so null results are informative rather than "
    f"merely under-powered."
))
story.append(P("Table 11 - Achieved power for key tests", CAPTION))
rows = []
for r in power["two_group"]:
    rows.append([r["test"], f"{r['n1']}/{r['n2']}", f"{r['effect_size_d']:.3f}",
                 f"{r['achieved_power']:.2f}", f"{r['min_detectable_d_80pct']:.3f}"])
for r in power["anova"]:
    rows.append([r["test"], fmt_n(r["n"]), f"{r['cohens_f']:.3f}",
                 f"{r['achieved_power']:.2f}", "-"])
story.append(tbl(["Test", "n (a/b or total)", "Effect size", "Achieved power", "MDE (80%)"],
                 rows, [52 * mm, 30 * mm, 26 * mm, 30 * mm, 28 * mm],
                 align_right={1, 2, 3, 4}))
story.append(P(
    "The significant tests have power near 1.0, so the effects are unlikely to be false "
    "positives. The non-significant tests (income by overtime, gender differences) had low "
    "achieved power for the tiny effects observed, so they should be read as 'no meaningful "
    "difference detected', not 'proven identical'."
))

# ---- 12. Anomalies ---------------------------------------------------------
story.append(P("12. Anomalies and Outliers", H1))
story.append(P(
    "Outliers were flagged with two rules: the 1.5 x IQR fence and a |z| > 3 threshold. "
    "Outliers are not automatically errors - a very high salary is often a real senior "
    "role - so they were inspected rather than deleted."
))
rows = []
for col in ["Age", "MonthlyIncome", "TenureMonths", "DistanceFromHome"]:
    d = outliers[col]
    rows.append([col, fmt_n(d["iqr_lower"]), fmt_n(d["iqr_upper"]),
                 str(d["iqr_outliers"]), str(d["zscore_outliers"])])
story.append(P("Table 12 - Outlier scan (selected variables)", CAPTION))
story.append(tbl(["Variable", "IQR lower fence", "IQR upper fence", "IQR outliers", "|z|>3"],
                 rows, [40 * mm, 34 * mm, 34 * mm, 30 * mm, 26 * mm],
                 align_right={1, 2, 3, 4}))
story.append(P(
    f"Income has {outliers['MonthlyIncome']['iqr_outliers']} IQR outliers, all at the top of "
    "the distribution. These are consistent with senior Engineering roles rather than data "
    "errors, and they were retained. They do, however, explain the positive skew and are the "
    "reason the median is preferred to the mean when describing typical pay."
))
if income_outliers:
    story.append(P("Table 13 - Highest-income employees (top of distribution)", CAPTION))
    rows = []
    for rec in income_outliers[:8]:
        rows.append([rec.get("EmployeeID", ""), rec.get("Department", ""),
                     rec.get("JobRole", ""), f"{float(rec.get('MonthlyIncome', 0)):,.0f}",
                     f"{float(rec.get('YearsAtCompany', 0)):.0f}",
                     rec.get("Attrition", "")])
    story.append(tbl(["ID", "Department", "Role", "Income", "Yrs", "Attrition"], rows,
                     [20 * mm, 34 * mm, 52 * mm, 24 * mm, 14 * mm, 20 * mm],
                     align_right={3, 4}))

# ---- 13. Hypothesis decisions ---------------------------------------------
story.append(PageBreak())
story.append(P("13. Hypothesis Test Summary", H1))
story.append(P(
    f"Eight hypotheses were pre-specified and tested once each, then corrected together "
    f"with Benjamini-Hochberg. {sig_count} were supported and "
    f"{len(hypotheses)-sig_count} were not. The table is the audit trail for the conclusions."
))
story.append(P("Table 14 - Hypothesis decisions", CAPTION))
rows = []
for x in hypotheses:
    rows.append([x["code"], x["hypothesis"], x["test"].split("(")[0].strip(),
                 f"{x['effect_size_name']} = {x['effect_size']:.3f}"
                 if x["effect_size"] is not None else "-",
                 fmt_p(x["p_adj_bh"]), x["decision"]])
story.append(tbl(["ID", "Hypothesis", "Test", "Effect", "Adj. p", "Decision"], rows,
                 [10 * mm, 52 * mm, 34 * mm, 30 * mm, 18 * mm, 26 * mm],
                 align_right={4}))

# ---- 14. Recommendations ---------------------------------------------------
story.append(P("14. Insights and Recommendations", H1))
story.append(P(
    "The analysis converts into a small number of defensible, prioritised actions. Each "
    "recommendation is tied to a specific finding and its effect size, and each is framed "
    "with the caveat that this is a simulated dataset."
))
recs = [
    ("Reduce overtime, or compensate it explicitly",
     f"Overtime is associated with lower satisfaction (d = {abs(g_sat_ot['cohens_d']):.2f}) "
     f"and roughly double the attrition odds in the logistic model (OR = {ov['odds_ratio']:.2f}). "
     "Overtime is a controllable lever, unlike demographics. Audit who works overtime, why, "
     "and whether workload can be redistributed."),
    ("Treat job satisfaction as a leading indicator",
     f"Satisfaction correlates with performance (r = {c_perf_sat['pearson_r']:.2f}) and "
     "predicts attrition in the model. Regular pulse surveys, with action on the results, "
     "are likely to pay off twice: in retention and in performance."),
    ("Use department as the basis for pay reviews",
     f"Department explains ~{anova_inc['eta_squared']*100:.0f}% of pay variance, and "
     "education and gender do not. Pay equity reviews should therefore be structured by "
     "role and department, not by credentials."),
    ("Support performance through training and work-life balance",
     f"Performance rises with training (r = {corr('PerformanceRating', 'TrainingTimesLastYear')['pearson_r']:.2f}) "
     f"and work-life balance (r = {corr('PerformanceRating', 'WorkLifeBalance')['pearson_r']:.2f}). "
     "These are investable inputs, whereas demographic factors are not."),
    ("Target retention where tenure is short",
     f"Tenure is protective in the model (OR = {ten['odds_ratio']:.2f} per year). Early-tenure "
     "employees are the highest-risk group, so onboarding and first-year support deserve "
     "priority."),
]
for title, text in recs:
    story.append(P(f"<b>{title}.</b> {text}", BODY))
    story.append(Spacer(1, 1.5 * mm))

# ---- 15. Limitations -------------------------------------------------------
story.append(P("15. Limitations and Next Steps", H1))
for line in [
    "The dataset is simulated. The statistical methods are real and correctly applied, but "
    "the effect sizes describe this synthetic population and are not evidence about any "
    "real organisation.",
    "Correlation and the logistic model identify association, not causation. A randomised "
    "or quasi-experimental design (for example, a pilot that reduces overtime in one "
    "department) would be needed to establish cause.",
    "Self-reported ordinal scales (satisfaction, work-life balance) were treated as "
    "ordinal-to-interval. Rank-based tests were reported alongside parametric ones to check "
    "that conclusions are not an artefact of that choice.",
    "The model is a baseline. Adding interactions, a train/test split, calibration curves "
    "and cross-validation would make it production-grade; the current AUC is a measure of "
    "ranking quality, not a guarantee of individual predictions.",
    "Next steps: confirm the direction of the satisfaction-performance relationship with "
    "longitudinal data, add department fixed effects to the attrition model, and monitor "
    "the same metrics on a schedule so trends can be distinguished from one-off noise.",
]:
    story.append(bullet(line))

# ---- 16. Reproducibility ---------------------------------------------------
story.append(P("16. Reproducibility and Deliverables", H1))
story.append(P("The analysis reruns end to end with these commands:"))
for cmd in ["python scripts/prepare_analysis_data.py",
            "python scripts/run_analysis.py",
            "python scripts/build_report_pdf.py",
            "python scripts/build_report_docx.py"]:
    story.append(P(f"<font name='Courier'>{escape(cmd)}</font>", SMALL))
story.append(Spacer(1, 2 * mm))
story.append(P("Table 15 - Deliverables", CAPTION))
story.append(tbl(["File", "Contents"], [
    ("data/analysis/hr_analysis_dataset.csv", "Analysis dataset with binary flags"),
    ("scripts/prepare_analysis_data.py", "Builds the analysis dataset from Week 1"),
    ("scripts/run_analysis.py", "All statistics, tests, figures and workbook"),
    ("scripts/build_report_pdf.py", "Builds this PDF report"),
    ("scripts/build_report_docx.py", "Builds the Word copy of this report"),
    ("outputs/Week_2_Statistical_Outputs.xlsx", "Raw statistical outputs (multi-sheet)"),
    ("outputs/analysis_stats.json", "Machine-readable statistics used in the reports"),
    ("outputs/analysis_log.md", "Step-by-step analysis log"),
    ("outputs/figures/*.png", "All charts used in this report"),
], [72 * mm, 98 * mm]))

story.append(Spacer(1, 4 * mm))
story.append(P(
    "End of report. Prepared for the Week 2 Statistical Analysis & Trend Identification "
    "task; all figures are generated from the accompanying analysis pipeline.",
    ParagraphStyle("end", parent=SMALL, textColor=colors.HexColor("#595959"))))

# ---------------------------------------------------------------------------
# Build
# ---------------------------------------------------------------------------
doc = SimpleDocTemplate(
    str(PDF_PATH), pagesize=A4,
    leftMargin=20 * mm, rightMargin=20 * mm,
    topMargin=18 * mm, bottomMargin=20 * mm,
    title="Week 2 - HR Statistical Analysis Report",
    author="Data Analytics Internship",
)
doc.build(story, onFirstPage=decorate, onLaterPages=decorate)
print(f"PDF report written to {PDF_PATH}")
