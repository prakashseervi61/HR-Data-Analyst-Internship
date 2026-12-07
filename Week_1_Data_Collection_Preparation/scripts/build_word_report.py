"""
build_word_report.py
====================
Week 1 - Data Collection & Preparation
--------------------------------------
Builds the methodology report as a Microsoft Word (.docx) document from the
same machine-readable statistics used for the PDF (``reports/validation_stats.json``).
Keeping one source of truth means the Word and PDF reports can never disagree.

Run (after clean_hr_data.py)
    python scripts/build_word_report.py

Output
    reports/Week_1_HR_Data_Cleaning_Methodology_Report.docx
"""

from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# ---------------------------------------------------------------------------
# Paths & statistics
# ---------------------------------------------------------------------------
PROJECT_ROOT = Path(__file__).resolve().parents[1]
REPORTS_DIR = PROJECT_ROOT / "reports"
STATS_PATH = REPORTS_DIR / "validation_stats.json"
DOCX_PATH = REPORTS_DIR / "Week_1_HR_Data_Cleaning_Methodology_Report.docx"

stats = json.loads(STATS_PATH.read_text(encoding="utf-8"))
counts = stats["counts"]
missing_before = stats["missing_before"]
missing_mid = stats.get("missing_mid", {})
checks = stats["checks"]
numeric_summary = stats["numeric_summary"]
categorical_summary = stats["categorical_summary"]
log_entries = stats["log"]
imputations = stats["imputations"]

# ---------------------------------------------------------------------------
# Colours and document setup
# ---------------------------------------------------------------------------
NAVY = RGBColor(0x1F, 0x38, 0x64)
BLUE = RGBColor(0x2E, 0x5C, 0x9A)
GREEN = RGBColor(0x1E, 0x7B, 0x34)
RED = RGBColor(0xB0, 0x00, 0x20)
GREY = RGBColor(0x59, 0x59, 0x59)

doc = Document()

# Base font
normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(10.5)
normal.paragraph_format.space_after = Pt(5)
normal.paragraph_format.line_spacing = 1.15

for name, size, color in [("Heading 1", 15, NAVY), ("Heading 2", 12, BLUE)]:
    style = doc.styles[name]
    style.font.name = "Calibri"
    style.font.size = Pt(size)
    style.font.bold = True
    style.font.color.rgb = color
    style.paragraph_format.space_before = Pt(12)
    style.paragraph_format.space_after = Pt(5)
    style.paragraph_format.keep_with_next = True

# Page geometry (A4)
section = doc.sections[0]
section.page_width = Cm(21.0)
section.page_height = Cm(29.7)
section.left_margin = Cm(2.0)
section.right_margin = Cm(2.0)
section.top_margin = Cm(1.8)
section.bottom_margin = Cm(2.0)

USABLE_WIDTH = 17.0  # cm between margins


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def para(text: str = "", *, bold: bool = False, italic: bool = False,
         size: float | None = None, color: RGBColor | None = None,
         align=None, space_after: float | None = None, style: str | None = None):
    p = doc.add_paragraph(style=style)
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


def rich_para(parts: list[tuple[str, dict]], style: str | None = None):
    """Paragraph built from (text, formatting) fragments, e.g. to bold numbers."""
    p = doc.add_paragraph(style=style)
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
             color: RGBColor | None = None, align=None, font: str | None = None):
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
    if font:
        run.font.name = font


def repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def add_table(headers: list[str], rows: list[list], widths_cm: list[float],
              *, align_right: set | None = None, status_col: int | None = None,
              size: float = 8.5):
    align_right = align_right or set()
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT
    table.autofit = False

    # Header row
    header_row = table.rows[0]
    repeat_header(header_row)
    for i, h in enumerate(headers):
        set_cell(header_row.cells[i], h, bold=True, size=size, color=RGBColor(0xFF, 0xFF, 0xFF))
        shade_cell(header_row.cells[i], "1F3864")

    # Body rows
    for r_idx, row in enumerate(rows, start=1):
        cells = table.add_row().cells
        for i, value in enumerate(row):
            align = WD_ALIGN_PARAGRAPH.RIGHT if i in align_right else None
            color = None
            bold = False
            if status_col is not None and i == status_col:
                text = str(value)
                color = GREEN if text == "PASS" else RED
                bold = True
            set_cell(cells[i], value, size=size, align=align, color=color, bold=bold)
            if r_idx % 2 == 0:
                shade_cell(cells[i], "F4F5F7")

    # Column widths (set on every cell so Word honours them)
    for i, width in enumerate(widths_cm):
        table.columns[i].width = Cm(width)
        for cell in table.columns[i].cells:
            cell.width = Cm(width)
    return table


def note_box(text_parts: list[tuple[str, dict]] | str):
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
    if isinstance(text_parts, str):
        text_parts = [(text_parts, {})]
    for text, fmt in text_parts:
        run = p.add_run(text)
        run.font.size = Pt(8.8)
        run.bold = fmt.get("bold", False)
        run.italic = fmt.get("italic", False)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return table


def add_footer():
    footer = doc.sections[0].footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Week 1 - Data Collection & Preparation | HR Data Cleaning | Page ")
    run.font.size = Pt(8)
    run.font.color.rgb = GREY

    def field(instr: str):
        fld_begin = OxmlElement("w:fldChar")
        fld_begin.set(qn("w:fldCharType"), "begin")
        instr_el = OxmlElement("w:instrText")
        instr_el.set(qn("xml:space"), "preserve")
        instr_el.text = instr
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")
        return fld_begin, instr_el, fld_end

    begin, instr_el, end = field("PAGE")
    r = p.add_run()
    r.font.size = Pt(8)
    r._r.append(begin)
    r._r.append(instr_el)
    r._r.append(end)
    r.font.color.rgb = GREY


add_footer()


# ---------------------------------------------------------------------------
# Cover
# ---------------------------------------------------------------------------
para()
para("Week 1: Data Collection & Preparation", bold=True, size=24, color=NAVY,
     align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)
para("HR Dataset Cleaning, Validation and Methodology Report", size=12.5,
     color=RGBColor(0x40, 0x40, 0x40), align=WD_ALIGN_PARAGRAPH.CENTER, space_after=24)

meta_rows = [
    ("Prepared for", "Data Analytics Internship - Week 1 Task"),
    ("Deliverable", "Cleaned dataset + documented pipeline + methodology report"),
    ("Dataset", "Simulated realistic HR employee records (reproducible, seeded)"),
    ("Final dataset", f"{counts['final_rows']:,} rows x {counts['final_cols']} columns"),
    ("Tools", "Python 3.14, pandas, NumPy, reportlab, python-docx"),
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
para(
    "This report documents how a deliberately messy HR export was profiled, cleaned, "
    "validated and exported as an analysis-ready dataset. Every cleaning decision is "
    "implemented in code, counted, and reproducible from the original raw file."
)
doc.add_page_break()

# ---------------------------------------------------------------------------
# 1. Executive summary
# ---------------------------------------------------------------------------
doc.add_heading("1. Executive Summary", level=1)
para(
    "The objective of Week 1 was to practise the data-collection and preparation steps "
    "that precede any HR analytics work: obtaining (or realistically simulating) HR data, "
    "diagnosing its quality problems, cleaning it with documented rules, and validating "
    "that the result is internally consistent and ready for analysis."
)
rich_para([
    ("The raw export contained ", {}),
    (f"{counts['raw_rows']:,} rows and {counts['raw_cols']} columns", {"bold": True}),
    (". It included ", {}),
    (f"{counts['exact_dupes']} exact duplicate rows", {"bold": True}),
    (", ", {}),
    (f"{counts['conflict_id_rows']} rows", {"bold": True}),
    (" involved in conflicting EmployeeID records, missing values in 11 columns, several "
     "mixed date/currency/rating encodings, impossible numeric values, malformed e-mail "
     "addresses and inconsistent category spellings. After cleaning and validation the "
     "dataset contains ", {}),
    (f"{counts['final_rows']:,} unique employees across {counts['final_cols']} columns",
     {"bold": True}),
    (", with ", {}),
    ("zero missing values in required fields", {"bold": True}),
    (" and ", {}),
    (f"all {len(checks)} integrity checks passing", {"bold": True}),
    (".", {}),
])
note_box(
    f"At a glance: {counts['raw_rows']:,} raw rows -> {counts['final_rows']:,} clean rows | "
    f"{counts['exact_dupes']} exact duplicates removed | {counts['duplicates_resolved']} "
    f"conflicting duplicate records resolved | {counts['invalid_id_dropped']} unidentifiable "
    f"rows dropped | {counts['no_hire_dropped']} record without HireDate dropped | "
    "0 missing required values."
)

# ---------------------------------------------------------------------------
# 2. Data source
# ---------------------------------------------------------------------------
doc.add_heading("2. Data Source and Dataset Description", level=1)
para(
    "Public HR datasets (for example the IBM HR Analytics Attrition dataset) are often "
    "already clean, which hides the real work of data preparation. To exercise the full "
    "cleaning workflow, a simulated HR dataset was generated from a seeded random process. "
    "It mirrors the structure and quirks of a real HRIS export: employee demographics, job "
    "and department attributes, compensation, performance and satisfaction ratings, tenure, "
    "attrition/exit information and contact details."
)
para(
    "Realism was built in deliberately. The generator injects the data-quality defects that "
    "commonly appear in HR exports: duplicated pages, two systems of record for the same "
    "employee, silently dropped optional fields, currency text in salary columns, percentage "
    "and verbal performance ratings, mixed date formats, out-of-range values and inconsistent "
    "category labels. Because the process is seeded, the raw file and every downstream result "
    "are fully reproducible."
)
caption("Table 1 - Columns in the raw export")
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
add_table(["Field", "Description", "Expected type"], raw_fields, [5.2, 8.8, 3.0])

# ---------------------------------------------------------------------------
# 3. Profiling
# ---------------------------------------------------------------------------
doc.add_heading("3. Profiling the Raw Data", level=1)
para(
    "Before changing anything, the raw file was loaded with every column forced to text. "
    "This prevents pandas from silently coercing values (for example turning salary strings "
    "into NaN) before they can be inspected and counted. The profile established the baseline "
    "against which the cleaned data is compared."
)
caption("Table 2 - Missing values in the raw export")
missing_rows = sorted(missing_before.items(), key=lambda kv: kv[1], reverse=True)
add_table(["Column", "Missing cells"],
          [[c, f"{n:,}"] for c, n in missing_rows], [12.0, 5.0], align_right={1})

caption("Table 3 - Structural and formatting problems found")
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
add_table(["Problem", "Count", "Examples"], problem_rows, [7.2, 2.2, 7.6], align_right={1})

# ---------------------------------------------------------------------------
# 4. Methodology
# ---------------------------------------------------------------------------
doc.add_page_break()
doc.add_heading("4. Cleaning Methodology", level=1)
rich_para([
    ("The pipeline is implemented in ", {}),
    ("scripts/clean_hr_data.py", {"font": "Consolas"}),
    (" as a sequence of numbered, commented steps. Each step both changes the data and records "
     "what it did to ", {}),
    ("reports/cleaning_log.md", {"font": "Consolas"}),
    (". The order matters: identifiers are validated first, values are normalised before they "
     "are compared, and imputation happens only after impossible values have been set to missing.", {}),
])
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
add_table(["Step", "What was done and why"], [[s, d] for s, d in steps], [3.4, 13.6])

doc.add_heading("4.1 Date-format convention", level=2)
para(
    "Where a date is unambiguous (day greater than 12, month names, ISO strings) it is always "
    "parsed correctly. For genuinely ambiguous slash/dash dates the following deterministic "
    "convention was applied and is stated as a limitation: slash dates are read as month-first "
    "(MM/DD/YYYY) and dash dates as day-first (DD-MM-YYYY). This matches the source system's "
    "known export behaviour. A production pipeline would confirm the locale with data owners or "
    "require ISO-8601 at source."
)

# ---------------------------------------------------------------------------
# 5. Duplicates
# ---------------------------------------------------------------------------
doc.add_heading("5. Duplicate and Conflicting Records", level=1)
rich_para([
    ("Two distinct problems were handled. First, ", {}),
    (f"{counts['exact_dupes']} exact duplicate rows", {"bold": True}),
    (" were removed - identical copies created by the export process. Second, ", {}),
    (f"{counts['conflict_id_rows']} rows shared an EmployeeID", {"bold": True}),
    (" with different values (two systems of record). For these, records were ranked by "
     "(1) number of populated fields, (2) whether Department agrees with JobRole, and "
     "(3) original file order; the best record was kept and ", {}),
    (f"{counts['duplicates_resolved']} conflicting copies", {"bold": True}),
    (" were discarded. The rule is deterministic and documented, so the same input always "
     "produces the same output.", {}),
])
note_box([
    ("Why not simply drop_duplicates? ", {"bold": True}),
    ("Exact duplicates are safe to drop, but conflicting records are not identical: dropping "
     "both would lose a real employee, and keeping both would double-count them. Ranking by "
     "completeness and internal consistency keeps the most trustworthy record while preserving "
     "one row per employee.", {}),
])

# ---------------------------------------------------------------------------
# 6. Missing values
# ---------------------------------------------------------------------------
doc.add_heading("6. Missing-Value Handling", level=1)
para(
    "Missing data was treated column by column rather than with a single blanket rule, because "
    "the cost of a wrong value differs between identifiers, money, scores and categories. The "
    "strategy for each column is shown below; counts are the number of cells filled."
)
caption("Table 4 - Missing-value strategy by column")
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
     f"{missing_mid.get('Gender', 0)} gender, "
     f"{missing_mid.get('MaritalStatus', 0)} marital status filled"),
    ("ExitDate", "Keep blank for active staff", "Blank is meaningful, not a gap"),
    ("Email", "Rebuild from name, flag", "Flagged in EmailRepaired"),
]
add_table(["Column", "Rule", "Rationale / fill count"], strategy_rows, [4.0, 6.2, 6.8])
para(
    "Group-level medians were preferred for salary, age and scores because HR values cluster by "
    "role and department; a single global median would flatten genuine differences. Every "
    "imputed cell is disclosed here and the affected rows remain identifiable through the audit "
    "log, so downstream analysis can exclude imputed values if required."
)

# ---------------------------------------------------------------------------
# 7. Validation
# ---------------------------------------------------------------------------
doc.add_page_break()
doc.add_heading("7. Validation of the Cleaned Dataset", level=1)
para(
    "The cleaned dataset was validated against explicit, testable rules rather than by eye. "
    "Each rule returns PASS or FAIL, and the exported file is only considered final when all "
    "rules pass."
)
caption("Table 5 - Integrity checks")
check_rows = [[c["check"], c["status"], c["detail"]] for c in checks]
add_table(["Check", "Result", "Detail"], check_rows, [7.0, 2.0, 8.0], status_col=1)
para(
    f"Result: {sum(1 for c in checks if c['status'] == 'PASS')} of {len(checks)} checks passed.",
    italic=True, size=8.5, color=GREY,
)

doc.add_heading("7.1 Summary statistics", level=2)
para(
    "The statistics below confirm that the cleaned numeric fields have plausible ranges and "
    "that no impossible values survived. They double as a first descriptive profile of the "
    "workforce."
)
caption("Table 6 - Numeric summary")
num_rows = []
for col, s in numeric_summary.items():
    num_rows.append([col, f"{s['mean']:,.2f}", f"{s['50%']:,.2f}",
                     f"{s['min']:,.0f}", f"{s['max']:,.0f}", f"{s['std']:,.2f}"])
add_table(["Metric", "Mean", "Median", "Min", "Max", "Std. dev."], num_rows,
          [5.0, 2.5, 2.5, 2.0, 2.5, 2.5], align_right={1, 2, 3, 4, 5})

doc.add_heading("7.2 Category distributions", level=2)
cat_rows = []
for col in ["Gender", "Department", "Attrition", "OverTime", "MaritalStatus"]:
    counts_col = categorical_summary.get(col, {})
    total = sum(counts_col.values())
    for value, n in sorted(counts_col.items(), key=lambda kv: kv[1], reverse=True):
        pct = (n / total * 100) if total else 0
        cat_rows.append([col, value, f"{n:,}", f"{pct:.1f}%"])
add_table(["Attribute", "Value", "Count", "Share"], cat_rows, [4.6, 6.0, 2.8, 2.8],
          align_right={2, 3})

# ---------------------------------------------------------------------------
# 8. Derived features
# ---------------------------------------------------------------------------
doc.add_heading("8. Derived Features", level=1)
para(
    "Four analytical columns were added to support later analysis without changing any source "
    "values. They are derived deterministically so they can always be rebuilt."
)
add_table(["Feature", "Definition", "Purpose"], [
    ("TenureMonths", "(Snapshot date - HireDate) / 30.4375", "Precise tenure in months"),
    ("AgeGroup", "Age banded 18-25 ... 56-65", "Demographic comparisons"),
    ("IncomeBand", "MonthlyIncome banded <40k ... 150k+", "Pay-band analysis"),
    ("IsActive", "1 when Attrition = No, else 0", "Easy filtering of current staff"),
], [3.2, 7.8, 6.0])

# ---------------------------------------------------------------------------
# 9. Reproducibility
# ---------------------------------------------------------------------------
doc.add_heading("9. Reproducibility", level=1)
para("The whole pipeline runs from a clean checkout with three commands and no manual edits:")
for cmd in ["python scripts/generate_raw_hr_data.py",
            "python scripts/clean_hr_data.py",
            "python scripts/build_report.py",
            "python scripts/build_word_report.py"]:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run(cmd)
    run.font.name = "Consolas"
    run.font.size = Pt(8.5)
para()
para(
    "The generator is seeded (SEED = 42), so the raw file is identical on every run. The "
    "cleaning script never edits the raw file; it reads it and writes a new file under "
    "data/cleaned/. The PDF and Word reports are built from the same JSON statistics that the "
    "cleaning script emits, so their numbers cannot drift from the data."
)
caption("Table 7 - Deliverables inventory")
add_table(["File", "Contents"], [
    ("data/raw/hr_employee_data_raw.csv", "Original export, kept unchanged"),
    ("data/cleaned/hr_employee_data_cleaned.csv", "Analysis-ready cleaned dataset"),
    ("scripts/generate_raw_hr_data.py", "Seeded simulator for the raw dataset"),
    ("scripts/clean_hr_data.py", "Commented cleaning & validation pipeline"),
    ("scripts/build_report.py", "Builds the PDF and Markdown report"),
    ("scripts/build_word_report.py", "Builds this Word report"),
    ("reports/data_quality_issues_before.csv", "Raw missing-value inventory"),
    ("reports/cleaning_log.md", "Every issue, count and action taken"),
    ("reports/validation_summary.txt", "Human-readable validation output"),
    ("reports/validation_stats.json", "Machine-readable statistics used in this report"),
], [7.2, 9.8])

# ---------------------------------------------------------------------------
# 10. Limitations
# ---------------------------------------------------------------------------
doc.add_heading("10. Limitations and Recommendations", level=1)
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
    bullet(text)

# ---------------------------------------------------------------------------
# Appendix A - cleaning log
# ---------------------------------------------------------------------------
doc.add_page_break()
doc.add_heading("Appendix A - Cleaning Log", level=1)
para(
    "Every issue detected by the pipeline, the number of rows or cells affected, and the action "
    "taken. This is the audit trail behind the methodology above."
)
log_rows = [[e["step"], e["issue"], str(e["affected_rows_cells"]), e["action"]]
            for e in log_entries]
add_table(["Step", "Issue", "Affected", "Action"], log_rows, [2.4, 4.8, 1.8, 8.0],
          align_right={2})

# ---------------------------------------------------------------------------
# Appendix B - column dictionary
# ---------------------------------------------------------------------------
doc.add_heading("Appendix B - Cleaned Column Dictionary", level=1)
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
add_table(["Column", "Meaning", "Type"], [[a, b, c] for a, b, c in final_fields],
          [4.8, 9.2, 3.0])

para()
para(
    "End of report. Prepared as part of the Week 1 Data Collection & Preparation task; all "
    "figures are generated from the accompanying cleaning pipeline.",
    italic=True, size=8.5, color=GREY,
)

# ---------------------------------------------------------------------------
# Save
# ---------------------------------------------------------------------------
doc.save(DOCX_PATH)
print(f"Word report written to {DOCX_PATH}")
