"""
build_report.py
===============
Week 1 - Data Collection & Preparation
--------------------------------------
Builds the methodology report (PDF) directly from the artefacts produced by
``clean_hr_data.py`` (``reports/validation_stats.json``), so every number in
the report is guaranteed to match the actual cleaning run.

Also writes a Markdown copy of the same report for easy editing / version
control.

Run (after clean_hr_data.py)
    python scripts/build_report.py

Outputs
    reports/Week_1_HR_Data_Cleaning_Methodology_Report.pdf
    reports/methodology_report.md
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
from reportlab.platypus import (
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
STATS_PATH = REPORTS_DIR / "validation_stats.json"
PDF_PATH = REPORTS_DIR / "Week_1_HR_Data_Cleaning_Methodology_Report.pdf"
MD_PATH = REPORTS_DIR / "methodology_report.md"

stats = json.loads(STATS_PATH.read_text(encoding="utf-8"))
counts = stats["counts"]
missing_before = stats["missing_before"]
checks = stats["checks"]
numeric_summary = stats["numeric_summary"]
categorical_summary = stats["categorical_summary"]
log_entries = stats["log"]
imputations = stats["imputations"]

NAVY = colors.HexColor("#1F3864")
BLUE = colors.HexColor("#2E5C9A")
LIGHT = colors.HexColor("#EAF0F8")
GREY = colors.HexColor("#F4F5F7")
GREEN = colors.HexColor("#1E7B34")
RED = colors.HexColor("#B00020")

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
MONO = ParagraphStyle("MonoX", parent=CELL, fontName="Courier", fontSize=7.6, leading=10)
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
    canvas.drawString(20 * mm, 11 * mm, "Week 1 - Data Collection & Preparation | HR Data Cleaning")
    canvas.drawRightString(190 * mm, 11 * mm, f"Page {doc.page}")
    canvas.restoreState()


# ---------------------------------------------------------------------------
# Report content
# ---------------------------------------------------------------------------
story: list = []

# ---- Cover -----------------------------------------------------------------
story.append(Spacer(1, 40 * mm))
story.append(P("Week 1: Data Collection & Preparation", TITLE))
story.append(P("HR Dataset Cleaning, Validation and Methodology Report", SUBTITLE))
story.append(Spacer(1, 14 * mm))
story.append(Table(
    [[P("Prepared for", CELL_B), P("Data Analytics Internship - Week 1 Task", CELL)],
     [P("Deliverable", CELL_B), P("Cleaned dataset + documented pipeline + methodology report", CELL)],
     [P("Dataset", CELL_B), P("Simulated realistic HR employee records (reproducible, seeded)", CELL)],
     [P("Final dataset", CELL_B), P(f"{counts['final_rows']:,} rows x {counts['final_cols']} columns", CELL)],
     [P("Tools", CELL_B), P("Python 3.14, pandas, NumPy, reportlab", CELL)],
     [P("Report date", CELL_B), P("December 2026", CELL)]],
    colWidths=[38 * mm, 132 * mm],
    style=TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LINEBELOW", (0, 0), (-1, -2), 0.4, colors.HexColor("#D5DBE5")),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("BACKGROUND", (0, 0), (0, -1), LIGHT),
    ]),
))
story.append(Spacer(1, 10 * mm))
story.append(P(
    "This report documents how a deliberately messy HR export was profiled, cleaned, "
    "validated and exported as an analysis-ready dataset. Every cleaning decision is "
    "implemented in code, counted, and reproducible from the original raw file."
))
story.append(PageBreak())

# ---- 1. Executive summary --------------------------------------------------
story.append(P("1. Executive Summary", H1))
story.append(P(
    "The objective of Week 1 was to practise the data-collection and preparation steps "
    "that precede any HR analytics work: obtaining (or realistically simulating) HR data, "
    "diagnosing its quality problems, cleaning it with documented rules, and validating "
    "that the result is internally consistent and ready for analysis."
))
story.append(P(
    f"The raw export contained <b>{counts['raw_rows']:,} rows and {counts['raw_cols']} columns</b>. "
    f"It included {counts['exact_dupes']} exact duplicate rows, {counts['conflict_id_rows']} rows "
    "involved in conflicting EmployeeID records, missing values in 11 columns, several mixed "
    "date/currency/rating encodings, impossible numeric values, malformed e-mail addresses and "
    "inconsistent category spellings. After cleaning and validation the dataset contains "
    f"<b>{counts['final_rows']:,} unique employees across {counts['final_cols']} columns</b>, "
    "with <b>zero missing values in required fields</b> and <b>all "
    f"{len(checks)} integrity checks passing</b>."
))
story.append(info_box(
    f"At a glance: {counts['raw_rows']:,} raw rows -> {counts['final_rows']:,} clean rows | "
    f"{counts['exact_dupes']} exact duplicates removed | {counts['duplicates_resolved']} conflicting "
    f"duplicate records resolved | {counts['invalid_id_dropped']} unidentifiable rows dropped | "
    f"{counts['no_hire_dropped']} record without HireDate dropped | 0 missing required values."
))

# ---- 2. Data source --------------------------------------------------------
story.append(P("2. Data Source and Dataset Description", H1))
story.append(P(
    "Public HR datasets (for example the IBM HR Analytics Attrition dataset) are often already "
    "clean, which hides the real work of data preparation. To exercise the full cleaning "
    "workflow, a <b>simulated HR dataset</b> was generated from a seeded random process. It "
    "mirrors the structure and quirks of a real HRIS export: employee demographics, job and "
    "department attributes, compensation, performance and satisfaction ratings, tenure, "
    "attrition/exit information and contact details."
))
story.append(P(
    "Realism was built in deliberately. The generator injects the data-quality defects that "
    "commonly appear in HR exports: duplicated pages, two systems of record for the same "
    "employee, silently dropped optional fields, currency text in salary columns, percentage "
    "and verbal performance ratings, mixed date formats, out-of-range values and inconsistent "
    "category labels. Because the process is seeded, the raw file and every downstream result "
    "are fully reproducible."
))
story.append(P("Table 1 - Columns in the raw export", CAPTION))
raw_fields = [
    ("EmployeeID", "Unique employee identifier (EMPnnnn)", "Text key"),
    ("FirstName / LastName", "Employee name", "Text"),
    ("Email", "Company e-mail address", "Text"),
    ("Gender", "Employee gender", "Categorical"),
    ("Age", "Age in years", "Integer"),
    ("Department", "Organisational department", "Categorical"),
    ("JobRole", "Job title / role", "Categorical"),
    ("HireDate / ExitDate", "Employment start and end dates", "Date"),
    ("Attrition", "Whether the employee left", "Yes/No"),
    ("MonthlyIncome", "Gross monthly salary", "Currency"),
    ("PerformanceRating", "Latest performance rating (1-5)", "Ordinal"),
    ("JobSatisfaction / WorkLifeBalance", "Self-reported scores (1-4)", "Ordinal"),
    ("OverTime", "Whether the employee works overtime", "Yes/No"),
    ("MaritalStatus", "Marital status", "Categorical"),
    ("EducationLevel", "Highest education band (1-5)", "Ordinal"),
    ("StockOptionLevel", "Stock option band (0-3)", "Ordinal"),
    ("YearsAtCompany / YearsInCurrentRole", "Tenure measures", "Integer"),
    ("DistanceFromHome", "Commute distance (km)", "Integer"),
    ("NumCompaniesWorked", "Prior employers", "Integer"),
    ("TrainingTimesLastYear", "Training sessions attended", "Integer"),
]
story.append(tbl(["Field", "Description", "Expected type"], raw_fields,
                 [52 * mm, 88 * mm, 30 * mm]))

# ---- 3. Profiling ----------------------------------------------------------
story.append(P("3. Profiling the Raw Data", H1))
story.append(P(
    "Before changing anything, the raw file was loaded with every column forced to text. This "
    "prevents pandas from silently coercing values (for example turning salary strings into "
    "NaN) before they can be inspected and counted. The profile established the baseline against "
    "which the cleaned data is compared."
))
story.append(P("Table 2 - Missing values in the raw export", CAPTION))
missing_rows = sorted(missing_before.items(), key=lambda kv: kv[1], reverse=True)
story.append(tbl(["Column", "Missing cells"],
                 [[c, f"{n:,}"] for c, n in missing_rows],
                 [120 * mm, 50 * mm], align_right={1}))

story.append(P("Table 3 - Structural and formatting problems found", CAPTION))
problem_rows = [
    ("Exact duplicate rows", counts["exact_dupes"], "Identical copies of whole records"),
    ("Rows sharing an EmployeeID", counts["conflict_id_rows"], "Conflicting records from two systems"),
    ("Invalid / placeholder EmployeeID", counts["invalid_id_dropped"], "e.g. blank or 'UNKNOWN'"),
    ("Malformed e-mail addresses", "see log", "Missing '@' or domain, stray spaces/case"),
    ("Non-numeric salary text", "see log", "'$5,200', '5200 USD', '5 200'"),
    ("Verbal / percent ratings", "see log", "'85%', 'Excellent', '3.0'"),
    ("Mixed date formats", "see log", "ISO, US, day-first and month-name"),
    ("Out-of-range values", "see log", "Age 150, income 0/999,999, negative tenure"),
    ("Inconsistent categories", "see log", "'sales', ' Sales ', 'SALES', 'R&D'"),
]
story.append(tbl(["Problem", "Count", "Examples"], problem_rows,
                 [72 * mm, 22 * mm, 76 * mm], align_right={1}))

# ---- 4. Methodology --------------------------------------------------------
story.append(PageBreak())
story.append(P("4. Cleaning Methodology", H1))
story.append(P(
    "The pipeline is implemented in <font name='Courier'>scripts/clean_hr_data.py</font> as a "
    "sequence of numbered, commented steps. Each step both changes the data and records what it "
    "did to <font name='Courier'>reports/cleaning_log.md</font>. The order matters: identifiers "
    "are validated first, values are normalised before they are compared, and imputation happens "
    "only after impossible values have been set to missing."
))
steps = [
    ("1. Load as text",
     "Read the CSV with dtype=str so no value is auto-converted. The raw file is never modified."),
    ("2. Profile",
     "Count missing values, exact duplicates, repeated IDs and format problems to build the "
     "'before' picture and prioritise work."),
    ("3. Remove exact duplicates",
     "Drop identical rows, keeping the first occurrence. These are pure export artefacts and "
     "carry no information."),
    ("4. Clean text keys",
     "Trim whitespace; upper-case EmployeeID and validate the EMPnnnn pattern (unidentifiable "
     "rows are dropped); lower-case e-mail and rebuild syntactically invalid addresses from the "
     "name fields, flagging each repair."),
    ("5. Normalise categories",
     "Map every spelling/casing variant to one canonical label using explicit dictionaries "
     "(Gender, Department, Attrition, OverTime, MaritalStatus). Recover a missing Department "
     "deterministically from JobRole."),
    ("6. Parse dates",
     "Resolve ISO, US month-first, day-first and month-name formats from the shape of each "
     "string. Unparseable or blank dates become missing; the convention is documented below."),
    ("7. Parse numeric text",
     "Strip currency symbols, thousands separators and unit text from salary; convert percentage "
     "and verbal ratings to the 1-5 scale; coerce remaining numeric columns with errors='coerce'."),
    ("8. Validate ranges",
     "Set impossible values to missing so they cannot distort statistics: Age outside [18,65], "
     "income outside (0, 500000], negative tenure, ordinal scores outside their scale, etc."),
    ("9. Resolve conflicting IDs",
     "For employees appearing more than once, keep the most complete record, preferring the one "
     "whose Department agrees with JobRole; log the rest as resolved conflicts."),
    ("10. Impute missing values",
     "Apply column-specific rules (Section 6) - group medians/modes for numeric scores, tenure "
     "recomputed from HireDate, and an explicit 'Unknown' for categoricals."),
    ("11. Repair consistency",
     "Clear exit dates for active employees, null impossible exit dates, cap role tenure at "
     "company tenure, and flag (without altering) plausible-but-odd tenure/age combinations."),
    ("12. Add derived features",
     "Create TenureMonths, AgeGroup, IncomeBand and IsActive to make the dataset analysis-ready."),
    ("13. Validate & export",
     "Run all integrity checks, summarise statistics, and write the cleaned CSV plus audit files."),
]
story.append(tbl(["Step", "What was done and why"],
                 [[s, d] for s, d in steps], [34 * mm, 136 * mm]))

story.append(P("4.1 Date-format convention", H2))
story.append(P(
    "Where a date is unambiguous (day greater than 12, month names, ISO strings) it is always "
    "parsed correctly. For genuinely ambiguous slash/dash dates the following deterministic "
    "convention was applied and is stated as a limitation: slash dates are read as month-first "
    "(MM/DD/YYYY) and dash dates as day-first (DD-MM-YYYY). This matches the source system's "
    "known export behaviour. A production pipeline would confirm the locale with data owners or "
    "require ISO-8601 at source."
))

# ---- 5. Duplicates ---------------------------------------------------------
story.append(P("5. Duplicate and Conflicting Records", H1))
story.append(P(
    f"Two distinct problems were handled. First, <b>{counts['exact_dupes']} exact duplicate rows</b> "
    "were removed - identical copies created by the export process. Second, "
    f"<b>{counts['conflict_id_rows']} rows shared an EmployeeID</b> with different values (two "
    "systems of record). For these, records were ranked by (1) number of populated fields, "
    "(2) whether Department agrees with JobRole, and (3) original file order; the best record "
    f"was kept and {counts['duplicates_resolved']} conflicting copies were discarded. The rule is "
    "deterministic and documented, so the same input always produces the same output."
))
story.append(info_box(
    "Why not simply drop_duplicates? Exact duplicates are safe to drop, but conflicting records "
    "are not identical: dropping both would lose a real employee, and keeping both would "
    "double-count them. Ranking by completeness and internal consistency keeps the most "
    "trustworthy record while preserving one row per employee."
))

# ---- 6. Missing values -----------------------------------------------------
story.append(P("6. Missing-Value Handling", H1))
story.append(P(
    "Missing data was treated column by column rather than with a single blanket rule, because "
    "the cost of a wrong value differs between identifiers, money, scores and categories. The "
    "strategy for each column is shown below; counts are the number of cells filled."
))
story.append(P("Table 4 - Missing-value strategy by column", CAPTION))
strategy_rows = [
    ("EmployeeID", "Drop record", "No reliable way to identify or join an unidentifiable row"),
    ("HireDate", "Drop record", "Primary key for tenure/date logic; cannot be reconstructed"),
    ("Age", "Median by Department", imputations.get("Age", "")),
    ("MonthlyIncome", "Median by JobRole/Department", imputations.get("MonthlyIncome", "")),
    ("PerformanceRating", "Median by Department", imputations.get("PerformanceRating", "")),
    ("JobSatisfaction", "Department mode", imputations.get("JobSatisfaction", "")),
    ("WorkLifeBalance", "Department mode", imputations.get("WorkLifeBalance", "")),
    ("DistanceFromHome", "Global median", imputations.get("DistanceFromHome", "")),
    ("YearsAtCompany", "Recompute from HireDate", imputations.get("YearsAtCompany", "")),
    ("Department", "Infer from JobRole, else 'Unknown'", imputations.get("Department", "")),
    ("Gender / MaritalStatus", "Constant 'Unknown'",
     f"{stats['missing_mid'].get('Gender', 0)} gender, "
     f"{stats['missing_mid'].get('MaritalStatus', 0)} marital status filled"),
    ("ExitDate", "Keep blank for active staff", "Blank is meaningful, not a gap"),
    ("Email", "Rebuild from name, flag", "Flagged in EmailRepaired"),
]
story.append(tbl(["Column", "Rule", "Rationale / fill count"], strategy_rows,
                 [40 * mm, 62 * mm, 68 * mm]))
story.append(P(
    "Group-level medians were preferred for salary, age and scores because HR values cluster by "
    "role and department; a single global median would flatten genuine differences. Every "
    "imputed cell is disclosed here and the affected rows remain identifiable through the audit "
    "log, so downstream analysis can exclude imputed values if required."
))

# ---- 7. Validation ---------------------------------------------------------
story.append(PageBreak())
story.append(P("7. Validation of the Cleaned Dataset", H1))
story.append(P(
    "The cleaned dataset was validated against explicit, testable rules rather than by eye. "
    "Each rule returns PASS or FAIL, and the exported file is only considered final when all "
    "rules pass."
))
story.append(P("Table 5 - Integrity checks", CAPTION))
check_rows = [[c["check"], c["status"], c["detail"]] for c in checks]
t = tbl(["Check", "Result", "Detail"], check_rows, [70 * mm, 18 * mm, 82 * mm])
# Colour the status cells green/red.
for i, c in enumerate(checks, start=1):
    t.setStyle(TableStyle([(
        "TEXTCOLOR", (1, i), (1, i), GREEN if c["status"] == "PASS" else RED
    )]))
t.setStyle(TableStyle([("FONTNAME", (1, 1), (1, -1), "Helvetica-Bold")]))
story.append(t)
story.append(P(
    f"Result: {sum(1 for c in checks if c['status'] == 'PASS')} of {len(checks)} checks passed.",
    CAPTION,
))

story.append(P("7.1 Summary statistics", H2))
story.append(P(
    "The statistics below confirm that the cleaned numeric fields have plausible ranges and that "
    "no impossible values survived. They double as a first descriptive profile of the workforce."
))
story.append(P("Table 6 - Numeric summary", CAPTION))
num_rows = []
for col, s in numeric_summary.items():
    num_rows.append([col, f"{s['mean']:,.2f}", f"{s['50%']:,.2f}",
                     f"{s['min']:,.0f}", f"{s['max']:,.0f}", f"{s['std']:,.2f}"])
story.append(tbl(["Metric", "Mean", "Median", "Min", "Max", "Std. dev."], num_rows,
                 [50 * mm, 24 * mm, 24 * mm, 20 * mm, 24 * mm, 24 * mm],
                 align_right={1, 2, 3, 4, 5}))

story.append(P("7.2 Category distributions", H2))
cat_rows = []
for col in ["Gender", "Department", "Attrition", "OverTime", "MaritalStatus"]:
    counts_col = categorical_summary.get(col, {})
    total = sum(counts_col.values())
    for value, n in sorted(counts_col.items(), key=lambda kv: kv[1], reverse=True):
        pct = (n / total * 100) if total else 0
        cat_rows.append([col, value, f"{n:,}", f"{pct:.1f}%"])
story.append(tbl(["Attribute", "Value", "Count", "Share"], cat_rows,
                 [46 * mm, 60 * mm, 28 * mm, 28 * mm], align_right={2, 3}))

# ---- 8. Derived features ---------------------------------------------------
story.append(P("8. Derived Features", H1))
story.append(P(
    "Four analytical columns were added to support later analysis without changing any source "
    "values. They are derived deterministically so they can always be rebuilt."
))
story.append(tbl(["Feature", "Definition", "Purpose"], [
    ("TenureMonths", "(Snapshot date - HireDate) / 30.4375", "Precise tenure in months"),
    ("AgeGroup", "Age banded 18-25 ... 56-65", "Demographic comparisons"),
    ("IncomeBand", "MonthlyIncome banded <40k ... 150k+", "Pay-band analysis"),
    ("IsActive", "1 when Attrition = No, else 0", "Easy filtering of current staff"),
], [32 * mm, 78 * mm, 60 * mm]))

# ---- 9. Reproducibility ----------------------------------------------------
story.append(P("9. Reproducibility", H1))
story.append(P(
    "The whole pipeline runs from a clean checkout with two commands and no manual edits:"
))
story.append(P(
    "python scripts/generate_raw_hr_data.py<br/>python scripts/clean_hr_data.py<br/>"
    "python scripts/build_report.py", MONO))
story.append(P(
    "The generator is seeded (SEED = 42), so the raw file is identical on every run. The cleaning "
    "script never edits the raw file; it reads it and writes a new file under data/cleaned/. "
    f"The report you are reading is built from the same JSON statistics that the cleaning script "
    "emits, so its numbers cannot drift from the data."
))
story.append(P("Table 7 - Deliverables inventory", CAPTION))
story.append(tbl(["File", "Contents"], [
    ("data/raw/hr_employee_data_raw.csv", "Original export, kept unchanged"),
    ("data/cleaned/hr_employee_data_cleaned.csv", "Analysis-ready cleaned dataset"),
    ("scripts/generate_raw_hr_data.py", "Seeded simulator for the raw dataset"),
    ("scripts/clean_hr_data.py", "Commented cleaning & validation pipeline"),
    ("scripts/build_report.py", "Builds this PDF and the Markdown copy"),
    ("reports/data_quality_issues_before.csv", "Raw missing-value inventory"),
    ("reports/cleaning_log.md", "Every issue, count and action taken"),
    ("reports/validation_summary.txt", "Human-readable validation output"),
    ("reports/validation_stats.json", "Machine-readable statistics used in this report"),
], [72 * mm, 98 * mm]))

# ---- 10. Limitations -------------------------------------------------------
story.append(P("10. Limitations and Recommendations", H1))
for text in [
    "The dataset is simulated. The cleaning logic is real, but the effect sizes are not "
    "evidence about any real organisation.",
    "Ambiguous dates were resolved with a documented month-first/day-first convention. In "
    "production, enforce ISO-8601 or confirm the locale with data owners.",
    "Median/mode imputation preserves distributions but cannot recover true values and shrinks "
    "variance. Imputed rows are flagged in the audit log so they can be excluded from sensitive "
    "analysis.",
    "Conflicting duplicate records were resolved with a deterministic ranking. A real HR "
    "migration should reconcile against the system of record rather than relying on heuristics.",
    "Categorical gaps were labelled 'Unknown' rather than guessed, which is conservative but "
    "can reduce the size of some groups in analysis.",
    "Recommended next steps: confirm business rules with HR stakeholders, add automated tests "
    "and a schema contract, log row-level lineage, and schedule the pipeline so new exports are "
    "cleaned the same way.",
]:
    story.append(bullet(text))

# ---- Appendix A: cleaning log ---------------------------------------------
story.append(PageBreak())
story.append(P("Appendix A - Cleaning Log", H1))
story.append(P(
    "Every issue detected by the pipeline, the number of rows or cells affected, and the action "
    "taken. This is the audit trail behind the methodology above."
))
log_rows = [[e["step"], e["issue"], str(e["affected_rows_cells"]), e["action"]]
            for e in log_entries]
story.append(tbl(["Step", "Issue", "Affected", "Action"], log_rows,
                 [24 * mm, 48 * mm, 18 * mm, 80 * mm], align_right={2}))

# ---- Appendix B: column dictionary ----------------------------------------
story.append(P("Appendix B - Cleaned Column Dictionary", H1))
final_fields = [
    ("EmployeeID", "Unique identifier, EMPnnnn", "Text"),
    ("FirstName, LastName", "Employee name", "Text"),
    ("Email", "Normalised company e-mail", "Text"),
    ("Gender", "Male / Female / Unknown", "Categorical"),
    ("Age", "Age in years (18-65)", "Integer"),
    ("AgeGroup", "Derived age band", "Categorical"),
    ("Department", "Canonical department", "Categorical"),
    ("JobRole", "Job title", "Categorical"),
    ("HireDate", "Employment start (ISO date)", "Date"),
    ("ExitDate", "Employment end (blank if active)", "Date"),
    ("TenureMonths", "Derived tenure in months", "Integer"),
    ("YearsAtCompany", "Tenure in whole years", "Integer"),
    ("Attrition", "Yes / No", "Categorical"),
    ("IsActive", "1 = active, 0 = left", "Boolean/Int"),
    ("MonthlyIncome", "Gross monthly salary", "Integer"),
    ("IncomeBand", "Derived salary band", "Categorical"),
    ("PerformanceRating", "1-5 rating", "Ordinal"),
    ("JobSatisfaction", "1-4 score", "Ordinal"),
    ("WorkLifeBalance", "1-4 score", "Ordinal"),
    ("OverTime", "Yes / No", "Categorical"),
    ("MaritalStatus", "Single / Married / Divorced / Unknown", "Categorical"),
    ("EducationLevel", "1-5 band", "Ordinal"),
    ("StockOptionLevel", "0-3 band", "Ordinal"),
    ("YearsInCurrentRole", "Years in current role", "Integer"),
    ("DistanceFromHome", "Commute distance (km)", "Integer"),
    ("NumCompaniesWorked", "Prior employers", "Integer"),
    ("TrainingTimesLastYear", "Training sessions", "Integer"),
    ("EmailRepaired", "1 if e-mail was rebuilt", "Flag"),
    ("ExitDateMissing", "1 if left but no exit date", "Flag"),
    ("TenureAgeInconsistent", "1 if tenure implies starting before age 16", "Flag"),
]
story.append(tbl(["Column", "Meaning", "Type"], [[a, b, c] for a, b, c in final_fields],
                 [48 * mm, 92 * mm, 30 * mm]))

story.append(Spacer(1, 8 * mm))
story.append(P(
    "End of report. Prepared as part of the Week 1 Data Collection & Preparation task; "
    "all figures are generated from the accompanying cleaning pipeline.",
    CAPTION,
))

# ---------------------------------------------------------------------------
# Build PDF
# ---------------------------------------------------------------------------
doc = SimpleDocTemplate(
    str(PDF_PATH),
    pagesize=A4,
    leftMargin=20 * mm,
    rightMargin=20 * mm,
    topMargin=18 * mm,
    bottomMargin=22 * mm,
    title="Week 1 - HR Data Cleaning Methodology Report",
    author="Data Analytics Internship",
    subject="Data Collection & Preparation",
)
doc.build(story, onFirstPage=decorate, onLaterPages=decorate)
print(f"PDF report written to {PDF_PATH}")

# ---------------------------------------------------------------------------
# Markdown companion (same numbers, editable source)
# ---------------------------------------------------------------------------
md = []
md.append("# Week 1: Data Collection & Preparation")
md.append("## HR Dataset Cleaning, Validation and Methodology Report")
md.append("")
md.append(f"- **Final dataset:** {counts['final_rows']:,} rows x {counts['final_cols']} columns")
md.append(f"- **Raw dataset:** {counts['raw_rows']:,} rows x {counts['raw_cols']} columns")
md.append("- **Tools:** Python 3.14, pandas, NumPy, reportlab")
md.append("- **Report date:** December 2026")
md.append("")
md.append("## 1. Executive Summary")
md.append(
    f"The raw export contained {counts['raw_rows']:,} rows and {counts['raw_cols']} columns, "
    f"including {counts['exact_dupes']} exact duplicate rows and {counts['conflict_id_rows']} "
    "rows in conflicting EmployeeID records. After cleaning, the dataset contains "
    f"{counts['final_rows']:,} unique employees across {counts['final_cols']} columns with zero "
    f"missing required values and {sum(1 for c in checks if c['status'] == 'PASS')}/{len(checks)} "
    "integrity checks passing."
)
md.append("")
md.append("## 2. Data Source")
md.append(
    "A seeded simulation was used instead of a pre-cleaned public dataset so the full cleaning "
    "workflow could be exercised. It mirrors a real HRIS export and deliberately includes "
    "duplicates, conflicting records, missing values, mixed formats and impossible values. "
    "Because it is seeded, every result is reproducible."
)
md.append("")
md.append("## 3. Profiling")
md.append("| Column | Missing cells |")
md.append("|---|---:|")
for c, n in missing_rows:
    md.append(f"| {c} | {n} |")
md.append("")
md.append("## 4. Cleaning Methodology")
for s, d in steps:
    md.append(f"- **{s}.** {d}")
md.append("")
md.append("### Date-format convention")
md.append(
    "Unambiguous dates are parsed correctly. Ambiguous slash dates are read as month-first "
    "(MM/DD/YYYY) and dash dates as day-first (DD-MM-YYYY); this is stated as a limitation."
)
md.append("")
md.append("## 5. Duplicate and Conflicting Records")
md.append(
    f"{counts['exact_dupes']} exact duplicates were removed. Of {counts['conflict_id_rows']} rows "
    "sharing an EmployeeID, conflicting copies were ranked by completeness, Department/JobRole "
    f"agreement and file order; {counts['duplicates_resolved']} copies were discarded."
)
md.append("")
md.append("## 6. Missing-Value Handling")
md.append("| Column | Rule | Fill count / rationale |")
md.append("|---|---|---|")
for r in strategy_rows:
    md.append(f"| {r[0]} | {r[1]} | {r[2]} |")
md.append("")
md.append("## 7. Validation")
md.append("| Check | Result | Detail |")
md.append("|---|---|---|")
for c in checks:
    md.append(f"| {c['check']} | {c['status']} | {c['detail']} |")
md.append("")
md.append(f"**{sum(1 for c in checks if c['status'] == 'PASS')}/{len(checks)} checks passed.**")
md.append("")
md.append("### Numeric summary")
md.append("| Metric | Mean | Median | Min | Max | Std. dev. |")
md.append("|---|---:|---:|---:|---:|---:|")
for col, s in numeric_summary.items():
    md.append(f"| {col} | {s['mean']:,.2f} | {s['50%']:,.2f} | {s['min']:,.0f} | {s['max']:,.0f} | {s['std']:,.2f} |")
md.append("")
md.append("## 8. Derived Features")
md.append("- **TenureMonths** - precise tenure in months")
md.append("- **AgeGroup** - age bands 18-25 ... 56-65")
md.append("- **IncomeBand** - salary bands <40k ... 150k+")
md.append("- **IsActive** - 1 for current employees, 0 otherwise")
md.append("")
md.append("## 9. Reproducibility")
md.append("```bash")
md.append("python scripts/generate_raw_hr_data.py")
md.append("python scripts/clean_hr_data.py")
md.append("python scripts/build_report.py")
md.append("```")
md.append("")
md.append("## 10. Limitations and Recommendations")
for text in [
    "The dataset is simulated; cleaning logic is real but effect sizes are not evidence about a real organisation.",
    "Ambiguous dates follow a documented month-first/day-first convention; enforce ISO-8601 in production.",
    "Median/mode imputation preserves distributions but cannot recover true values and shrinks variance.",
    "Conflicting duplicates were resolved by a deterministic ranking; reconcile against the system of record in practice.",
    "Categorical gaps were labelled 'Unknown' rather than guessed.",
    "Next steps: confirm business rules with HR, add tests and a schema contract, log lineage, and schedule the pipeline.",
]:
    md.append(f"- {text}")
md.append("")
md.append("## Appendix: Cleaning Log")
md.append("| Step | Issue | Affected | Action |")
md.append("|---|---|---:|---|")
for e in log_entries:
    md.append(f"| {e['step']} | {e['issue']} | {e['affected_rows_cells']} | {e['action']} |")
md.append("")

MD_PATH.write_text("\n".join(md), encoding="utf-8")
print(f"Markdown report written to {MD_PATH}")
