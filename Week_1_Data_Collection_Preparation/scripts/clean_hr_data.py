"""
clean_hr_data.py
================
Week 1 - Data Collection & Preparation
--------------------------------------
End-to-end, fully documented cleaning pipeline for the simulated HR export in
``data/raw/hr_employee_data_raw.csv``.

The script is intentionally written as a sequence of small, auditable steps.
Every change is (a) explained in a comment, (b) counted, and (c) written to
``reports/`` so the methodology report can cite the exact numbers.

Pipeline at a glance
--------------------
 1. Load the raw file WITHOUT letting pandas guess types (everything as text)
    so no value is silently coerced before we inspect it.
 2. Profile the raw data: shape, missing values, duplicates, format problems.
 3. Remove exact duplicate rows.
 4. Clean text keys: trim whitespace, normalise/validate EmployeeID, repair
    malformed e-mail addresses.
 5. Normalise categorical values (Gender, Department, Attrition, OverTime,
    MaritalStatus) and infer a missing Department from JobRole.
 6. Parse the many date formats used in the export.
 7. Parse numeric fields that arrived as text (income with $/commas/spaces,
    performance ratings as "85%", "Excellent", "3.0", ...).
 8. Validate ranges and turn impossible values into missing values.
 9. Resolve duplicate EmployeeIDs ("two systems of record" conflicts).
10. Impute remaining missing values with documented, column-specific rules.
11. Repair cross-field consistency (exit vs. attrition, tenure vs. age, ...).
12. Add derived analytical features.
13. Validate the cleaned dataset and summarise statistics.
14. Export the cleaned CSV plus audit artefacts.

Run
---
    python scripts/clean_hr_data.py

Outputs
-------
    data/cleaned/hr_employee_data_cleaned.csv
    reports/data_quality_issues_before.csv
    reports/cleaning_log.md
    reports/validation_summary.txt
    reports/validation_stats.json      (consumed by the PDF report builder)
"""

from __future__ import annotations

import json
import re
from pathlib import Path

import numpy as np
import pandas as pd

# ---------------------------------------------------------------------------
# 0. Paths, constants and bookkeeping
# ---------------------------------------------------------------------------
PROJECT_ROOT = Path(__file__).resolve().parents[1]
RAW_PATH = PROJECT_ROOT / "data" / "raw" / "hr_employee_data_raw.csv"
CLEANED_DIR = PROJECT_ROOT / "data" / "cleaned"
REPORTS_DIR = PROJECT_ROOT / "reports"
CLEANED_PATH = CLEANED_DIR / "hr_employee_data_cleaned.csv"

CLEANED_DIR.mkdir(parents=True, exist_ok=True)
REPORTS_DIR.mkdir(parents=True, exist_ok=True)

# Snapshot date: the "as of" date for tenure and active/left calculations.
SNAPSHOT_DATE = pd.Timestamp("2025-12-31")

# One canonical department per job role. Used to (a) recover a missing
# Department and (b) detect/correct contradictory department values.
ROLE_TO_DEPARTMENT = {
    "Sales Executive": "Sales",
    "Sales Manager": "Sales",
    "Account Manager": "Sales",
    "HR Generalist": "Human Resources",
    "HR Manager": "Human Resources",
    "Recruiter": "Human Resources",
    "Research Scientist": "Research & Development",
    "R&D Engineer": "Research & Development",
    "Product Researcher": "Research & Development",
    "Software Engineer": "Engineering",
    "DevOps Engineer": "Engineering",
    "Engineering Manager": "Engineering",
    "Financial Analyst": "Finance",
    "Accountant": "Finance",
    "Finance Manager": "Finance",
    "IT Support Specialist": "IT",
    "Systems Administrator": "IT",
    "Marketing Specialist": "Marketing",
    "Content Strategist": "Marketing",
    "Brand Manager": "Marketing",
}
VALID_DEPARTMENTS = sorted(set(ROLE_TO_DEPARTMENT.values()))

# Every cleaning action is appended here and later written to cleaning_log.md.
LOG: list[dict] = []


def log(step: str, issue: str, affected: int | str, action: str) -> None:
    """Record one auditable cleaning decision."""
    LOG.append(
        {
            "step": step,
            "issue": issue,
            "affected_rows_cells": affected,
            "action": action,
        }
    )


def section(title: str) -> None:
    print(f"\n{'=' * 78}\n{title}\n{'=' * 78}")


# ---------------------------------------------------------------------------
# 1. Load the raw export as text
# ---------------------------------------------------------------------------
section("1. LOAD RAW DATA")

raw = pd.read_csv(RAW_PATH, dtype=str, keep_default_na=True)
n_raw_rows, n_raw_cols = raw.shape
print(f"Loaded {n_raw_rows:,} rows x {n_raw_cols} columns from {RAW_PATH.name}")

# Never mutate the raw file: we work on a copy and keep `raw` for before/after
# comparisons in the profiling section.
df = raw.copy()

# ---------------------------------------------------------------------------
# 2. Profile the raw data (the "before" picture)
# ---------------------------------------------------------------------------
section("2. PROFILE RAW DATA")

missing_before = raw.isna().sum()
missing_before = {k: int(v) for k, v in missing_before.items() if v > 0}

exact_dupe_rows = int(raw.duplicated().sum())
log(
    "2. Profile",
    "Exact duplicate rows",
    exact_dupe_rows,
    "Removed later in step 3 (kept the first occurrence).",
)

# Conflicting records = same EmployeeID, different values (checked after
# dropping exact duplicates so we do not double-count).
id_after_exact = raw.drop_duplicates()
conflict_id_rows = int(id_after_exact.duplicated(subset=["EmployeeID"], keep=False).sum())
log(
    "2. Profile",
    "Rows sharing an EmployeeID (conflicting records)",
    conflict_id_rows,
    "Resolved in step 9 by keeping the most complete/consistent record.",
)

print("Missing values detected (raw):")
for col, n in missing_before.items():
    print(f"  - {col:<22} {n:>4}")
print(f"Exact duplicate rows   : {exact_dupe_rows}")
print(f"Rows with repeated IDs : {conflict_id_rows}")

# Save the raw problem inventory as a CSV for the appendix of the report.
pd.DataFrame(
    [{"column": c, "missing_values": n} for c, n in missing_before.items()]
).to_csv(REPORTS_DIR / "data_quality_issues_before.csv", index=False)

# ---------------------------------------------------------------------------
# 3. Remove exact duplicate rows
# ---------------------------------------------------------------------------
section("3. REMOVE EXACT DUPLICATES")

before = len(df)
df = df.drop_duplicates(keep="first").reset_index(drop=True)
removed = before - len(df)
log(
    "3. De-duplicate",
    "Exact duplicate rows",
    removed,
    "Dropped identical copies, keeping the first occurrence.",
)
print(f"Dropped {removed} exact duplicate row(s). Remaining rows: {len(df):,}")

# ---------------------------------------------------------------------------
# 4. Clean text keys: whitespace, EmployeeID, e-mail
# ---------------------------------------------------------------------------
section("4. CLEAN TEXT FIELDS")

# 4a. Trim leading/trailing whitespace on every text column. Export tools often
#     pad values (" EMP0123 ") which breaks joins and grouping.
text_cols = list(df.columns)
for col in text_cols:
    df[col] = df[col].astype("string").str.strip()

# 4b. EmployeeID: standardise case, then validate the EMPnnnn pattern.
df["EmployeeID"] = df["EmployeeID"].str.upper()
valid_id = df["EmployeeID"].str.match(r"^EMP\d{4}$", na=False)
invalid_id = int((~valid_id).sum())
log(
    "4. Text clean",
    "Invalid/placeholder EmployeeID",
    invalid_id,
    "Dropped unidentifiable records (cannot be de-duplicated or joined).",
)
df = df.loc[valid_id].reset_index(drop=True)
print(f"Dropped {invalid_id} row(s) with an unusable EmployeeID.")

# 4c. E-mail: lower-case, and repair addresses that fail a basic syntax check by
#     rebuilding them from the name fields (documented repair, not a guess).
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
email_valid = df["Email"].str.lower().str.match(EMAIL_RE, na=False)
df["EmailRepaired"] = (~email_valid).astype(int)
df["Email"] = df["Email"].str.lower()
rebuilt = (
    df.loc[~email_valid, "FirstName"].str.lower()
    + "."
    + df.loc[~email_valid, "LastName"].str.lower()
    + "@nexuscorp.com"
)
df.loc[~email_valid, "Email"] = rebuilt
n_repaired = int((~email_valid).sum())
log(
    "4. Text clean",
    "Malformed e-mail addresses",
    n_repaired,
    "Rebuilt as first.last@nexuscorp.com and flagged with EmailRepaired=1.",
)
print(f"Repaired {n_repaired} malformed e-mail address(es).")

# ---------------------------------------------------------------------------
# 5. Normalise categorical values
# ---------------------------------------------------------------------------
section("5. NORMALISE CATEGORIES")


def normalise_gender(value) -> str | None:
    if pd.isna(value):
        return None
    key = str(value).strip().lower()
    return {"m": "Male", "male": "Male", "f": "Female", "female": "Female"}.get(key)


def normalise_department(value) -> str | None:
    if pd.isna(value):
        return None
    key = re.sub(r"\s+", " ", str(value).strip().lower())
    mapping = {
        "sales": "Sales",
        "human resources": "Human Resources",
        "hr": "Human Resources",
        "research & development": "Research & Development",
        "research and development": "Research & Development",
        "r&d": "Research & Development",
        "engineering": "Engineering",
        "engg": "Engineering",
        "finance": "Finance",
        "it": "IT",
        "i.t.": "IT",
        "information technology": "IT",
        "marketing": "Marketing",
        "mktg": "Marketing",
    }
    return mapping.get(key)


def normalise_attrition(value) -> str | None:
    if pd.isna(value):
        return None
    key = str(value).strip().lower()
    if key in {"yes", "y", "true", "1"}:
        return "Yes"
    if key in {"no", "n", "false", "0"}:
        return "No"
    return None


def normalise_overtime(value) -> str | None:
    return normalise_attrition(value)  # same Yes/No vocabulary


def normalise_marital(value) -> str | None:
    if pd.isna(value):
        return None
    key = str(value).strip().lower()
    return {"single": "Single", "married": "Married", "divorced": "Divorced"}.get(key)


df["Gender"] = df["Gender"].map(normalise_gender)
df["Department"] = df["Department"].map(normalise_department)
df["Attrition"] = df["Attrition"].map(normalise_attrition)
df["OverTime"] = df["OverTime"].map(normalise_overtime)
df["MaritalStatus"] = df["MaritalStatus"].map(normalise_marital)
df["JobRole"] = df["JobRole"].str.strip()

# Recover a missing Department deterministically from JobRole (roles map 1:1
# to departments in this dataset).
role_dept = df["JobRole"].map(ROLE_TO_DEPARTMENT)
inferred_mask = df["Department"].isna() & role_dept.notna()
df.loc[inferred_mask, "Department"] = role_dept[inferred_mask]
log(
    "5. Categories",
    "Variant spellings/casing in Gender, Department, Attrition, OverTime, MaritalStatus",
    "all text values",
    "Mapped to canonical labels via explicit dictionaries.",
)
log(
    "5. Categories",
    "Missing Department",
    int(inferred_mask.sum()),
    "Recovered from JobRole; any remainder becomes 'Unknown' after imputation.",
)
print(f"Inferred {int(inferred_mask.sum())} missing Department value(s) from JobRole.")
print("Canonical department counts:")
print(df["Department"].value_counts(dropna=False).to_string())

# ---------------------------------------------------------------------------
# 6. Parse dates
# ---------------------------------------------------------------------------
section("6. PARSE DATES")

# The export mixes ISO, US month-first, day-first and month-name formats. We
# resolve them deterministically from the shape of each string. Assumption
# (documented in the report): slash dates are month-first, dash dates day-first;
# unambiguous values (day > 12) are always parsed correctly regardless.
def parse_date(value):
    if pd.isna(value):
        return pd.NaT
    s = str(value).strip()
    if not s:
        return pd.NaT
    try:
        if re.fullmatch(r"\d{4}-\d{2}-\d{2}", s):
            return pd.to_datetime(s, format="%Y-%m-%d")
        if re.match(r"^\d{4}/\d{2}/\d{2}", s):
            return pd.to_datetime(s, format="mixed")
        if re.match(r"^[A-Za-z]{3}", s):
            return pd.to_datetime(s, format="%b %d, %Y")
        if "/" in s:
            return pd.to_datetime(s, format="%m/%d/%Y")
        if "-" in s:
            return pd.to_datetime(s, format="%d-%m-%Y")
        return pd.to_datetime(s, format="mixed")
    except (ValueError, TypeError):
        return pd.NaT


for col in ["HireDate", "ExitDate"]:
    parsed = df[col].map(parse_date)
    n_bad = int(df[col].notna().sum() - parsed.notna().sum())
    log(
        "6. Dates",
        f"Unparseable {col} values",
        n_bad,
        "Converted to missing and handled by the missing-value rules.",
    )
    df[col] = pd.to_datetime(parsed)

print(f"Unparseable HireDate values: {int(df['HireDate'].isna().sum())}")
print(f"ExitDate populated          : {int(df['ExitDate'].notna().sum())}")

# ---------------------------------------------------------------------------
# 7. Parse numeric fields stored as text
# ---------------------------------------------------------------------------
section("7. PARSE NUMERIC FIELDS")


def parse_income(value) -> float:
    """Turn '$5,200', '5200 USD', '5 200', ' $81,110.00 ' into 5200.0 etc."""
    if pd.isna(value):
        return np.nan
    s = str(value).upper().replace("USD", "").replace("$", "")
    s = s.replace(",", "").replace(" ", "").strip()
    if not s:
        return np.nan
    if re.fullmatch(r"-?\d+(?:\.\d+)?", s):
        return float(s)
    match = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(match.group()) if match else np.nan


RATING_TEXT = {
    "excellent": 5,
    "good": 4,
    "average": 3,
    "below average": 2,
    "poor": 1,
}


def parse_rating(value) -> float:
    """Turn '4', '4.0', '80%', 'Good' into a 1-5 numeric rating."""
    if pd.isna(value):
        return np.nan
    s = str(value).strip().lower()
    if s in RATING_TEXT:
        return float(RATING_TEXT[s])
    if s.endswith("%"):
        try:
            return float(round(float(s[:-1]) / 20.0))
        except ValueError:
            return np.nan
    try:
        return float(s)
    except ValueError:
        return np.nan


df["MonthlyIncome"] = df["MonthlyIncome"].map(parse_income)
df["PerformanceRating"] = df["PerformanceRating"].map(parse_rating)

# Everything else that should be numeric is coerced with errors -> NaN so a
# stray character cannot crash the pipeline (and is counted by the null audit).
integer_cols = [
    "Age",
    "EducationLevel",
    "StockOptionLevel",
    "YearsAtCompany",
    "YearsInCurrentRole",
    "DistanceFromHome",
    "NumCompaniesWorked",
    "TrainingTimesLastYear",
    "JobSatisfaction",
    "WorkLifeBalance",
]
for col in integer_cols:
    df[col] = pd.to_numeric(df[col], errors="coerce")

log(
    "7. Numerics",
    "Currency/percent/verbal text in numeric columns",
    int(raw["MonthlyIncome"].notna().sum()),
    "Stripped symbols and unit text; mapped verbal ratings to 1-5 scale.",
)
print(f"MonthlyIncome numeric: {int(df['MonthlyIncome'].notna().sum())} non-null")
print(f"PerformanceRating numeric: {int(df['PerformanceRating'].notna().sum())} non-null")

# ---------------------------------------------------------------------------
# 8. Validate ranges (impossible values -> missing)
# ---------------------------------------------------------------------------
section("8. RANGE VALIDATION")

RANGES = {
    "Age": (18, 65),
    "MonthlyIncome": (1, 500_000),
    "PerformanceRating": (1, 5),
    "JobSatisfaction": (1, 4),
    "WorkLifeBalance": (1, 4),
    "EducationLevel": (1, 5),
    "StockOptionLevel": (0, 3),
    "YearsAtCompany": (0, 50),
    "YearsInCurrentRole": (0, 50),
    "DistanceFromHome": (1, 100),
    "NumCompaniesWorked": (0, 20),
    "TrainingTimesLastYear": (0, 10),
}

for col, (low, high) in RANGES.items():
    out_of_range = df[col].notna() & ((df[col] < low) | (df[col] > high))
    n = int(out_of_range.sum())
    if n:
        log(
            "8. Ranges",
            f"{col} outside [{low}, {high}]",
            n,
            "Set to missing so it can be imputed (prevents impossible stats).",
        )
        print(f"  {col:<22} {n} out-of-range value(s) -> missing")
        df.loc[out_of_range, col] = np.nan

# ---------------------------------------------------------------------------
# 9. Resolve conflicting EmployeeIDs
# ---------------------------------------------------------------------------
section("9. RESOLVE DUPLICATE EMPLOYEE IDs")

# Quality score: more populated fields is better; a Department that agrees with
# the JobRole is better; otherwise keep the earliest row in the file.
df["_completeness"] = df.notna().sum(axis=1)
df["_dept_match"] = (
    df["Department"] == df["JobRole"].map(ROLE_TO_DEPARTMENT)
).astype(int)
df["_orig_order"] = np.arange(len(df))

dupe_ids = df.loc[df.duplicated("EmployeeID", keep=False), "EmployeeID"].unique()
dupe_mask = df["EmployeeID"].isin(dupe_ids)
n_dupe_rows = int(dupe_mask.sum())

# Sort the duplicated block best-first, then keep the first record per ID.
dupes_sorted = (
    df.loc[dupe_mask]
    .sort_values(
        ["EmployeeID", "_completeness", "_dept_match", "_orig_order"],
        ascending=[True, False, False, True],
    )
    .drop_duplicates("EmployeeID", keep="first")
)
df = pd.concat([df.loc[~dupe_mask], dupes_sorted], ignore_index=True)

log(
    "9. Duplicate IDs",
    "Same EmployeeID with conflicting values",
    n_dupe_rows,
    f"Kept 1 record per ID (most complete / role-consistent); removed {n_dupe_rows - len(dupes_sorted)}.",
)
print(f"Conflicting duplicate rows: {n_dupe_rows}; kept {len(dupes_sorted)} IDs.")
df = df.drop(columns=["_completeness", "_dept_match", "_orig_order"])

# Any surviving Department that contradicts the JobRole is corrected, because
# JobRole is the structured, reliable field in this dataset.
role_dept = df["JobRole"].map(ROLE_TO_DEPARTMENT)
mismatch = df["Department"].notna() & role_dept.notna() & (df["Department"] != role_dept)
if int(mismatch.sum()):
    log(
        "9. Duplicate IDs",
        "Department contradicts JobRole",
        int(mismatch.sum()),
        "Corrected to the JobRole's department.",
    )
    print(f"Corrected {int(mismatch.sum())} department/role mismatch(es).")
    df.loc[mismatch, "Department"] = role_dept[mismatch]

# ---------------------------------------------------------------------------
# 10. Impute remaining missing values
# ---------------------------------------------------------------------------
section("10. IMPUTE MISSING VALUES")

# Drop records with no usable HireDate: it is a primary key for tenure/date
# logic and cannot be reconstructed reliably.
before = len(df)
df = df.loc[df["HireDate"].notna()].reset_index(drop=True)
dropped_no_hire = before - len(df)
log(
    "10. Impute",
    "Missing/invalid HireDate",
    dropped_no_hire,
    "Dropped (cannot be reconstructed reliably).",
)
print(f"Dropped {dropped_no_hire} record(s) without a usable HireDate.")


def safe_mode(series: pd.Series):
    m = series.dropna().mode()
    return m.iloc[0] if len(m) else np.nan


imputation_report: dict[str, str] = {}
missing_mid = {k: int(v) for k, v in df.isna().sum().items() if v > 0}

# Statistical imputation (documented per column).
for col in ["Age", "MonthlyIncome", "PerformanceRating"]:
    before_missing = int(df[col].isna().sum())
    # Median within Department (robust to outliers and keeps groups realistic).
    group_median = df.groupby("Department")[col].transform("median")
    df[col] = df[col].fillna(group_median)
    # Fall back to the global median for any group with no observed values.
    fallback = df[col].median()
    df[col] = df[col].fillna(fallback)
    imputation_report[col] = f"Median by Department (global median fallback); {before_missing} filled"

for col in ["JobSatisfaction", "WorkLifeBalance"]:
    before_missing = int(df[col].isna().sum())
    group_mode = df.groupby("Department")[col].transform(safe_mode)
    df[col] = df[col].fillna(group_mode)
    df[col] = df[col].fillna(safe_mode(df[col]))
    imputation_report[col] = f"Department mode (global mode fallback); {before_missing} filled"

before_missing = int(df["DistanceFromHome"].isna().sum())
df["DistanceFromHome"] = df["DistanceFromHome"].fillna(df["DistanceFromHome"].median())
imputation_report["DistanceFromHome"] = (
    f"Global median; {before_missing} filled"
)

# YearsAtCompany can be rebuilt from HireDate, which is more accurate than a
# median. Only invalid/negative values are missing at this point.
tenure_from_hire = ((SNAPSHOT_DATE - df["HireDate"]).dt.days / 365.25).clip(lower=0)
before_missing = int(df["YearsAtCompany"].isna().sum())
df["YearsAtCompany"] = df["YearsAtCompany"].fillna(tenure_from_hire.round())
imputation_report["YearsAtCompany"] = (
    f"Recomputed from HireDate; {before_missing} filled"
)

# Remaining numeric columns: median is sufficient (few/no gaps by design).
for col in ["EducationLevel", "StockOptionLevel", "YearsInCurrentRole",
            "NumCompaniesWorked", "TrainingTimesLastYear"]:
    before_missing = int(df[col].isna().sum())
    df[col] = df[col].fillna(df[col].median())

# Categorical gaps get an explicit "Unknown" so we never invent a group.
for col in ["Gender", "Department", "MaritalStatus"]:
    before_missing = int(df[col].isna().sum())
    df[col] = df[col].fillna("Unknown")
    imputation_report[col] = f"Constant 'Unknown'; {before_missing} filled"

log(
    "10. Impute",
    "Remaining missing values (excluding by-design blank ExitDate)",
    sum(v for k, v in missing_mid.items() if k != "ExitDate"),
    "Column-specific rules (group medians/modes, HireDate-derived tenure, 'Unknown').",
)
for col, rule in imputation_report.items():
    print(f"  {col:<22} {rule}")

# Coerce integer-like columns now that they contain no missing values.
int_cols = [
    "Age", "EducationLevel", "StockOptionLevel", "YearsAtCompany",
    "YearsInCurrentRole", "DistanceFromHome", "NumCompaniesWorked",
    "TrainingTimesLastYear", "JobSatisfaction", "WorkLifeBalance",
    "PerformanceRating",
]
for col in int_cols:
    df[col] = df[col].round().astype(int)
df["MonthlyIncome"] = df["MonthlyIncome"].round().astype(int)

# ---------------------------------------------------------------------------
# 11. Cross-field consistency repairs
# ---------------------------------------------------------------------------
section("11. CONSISTENCY REPAIRS")

# 11a. If Attrition is missing, infer it from ExitDate presence.
attrition_missing = df["Attrition"].isna()
df.loc[attrition_missing, "Attrition"] = np.where(
    df.loc[attrition_missing, "ExitDate"].notna(), "Yes", "No"
)
log(
    "11. Consistency",
    "Missing Attrition",
    int(attrition_missing.sum()),
    "Inferred from presence of ExitDate.",
)

# 11b. Active employees must not have an ExitDate (stale field in the export).
stale_exit = (df["Attrition"] == "No") & df["ExitDate"].notna()
log(
    "11. Consistency",
    "ExitDate present for active employee",
    int(stale_exit.sum()),
    "Cleared ExitDate (active employees cannot have left).",
)
df.loc[stale_exit, "ExitDate"] = pd.NaT

# 11c. ExitDate cannot precede HireDate.
bad_exit = df["ExitDate"].notna() & (df["ExitDate"] < df["HireDate"])
log(
    "11. Consistency",
    "ExitDate earlier than HireDate",
    int(bad_exit.sum()),
    "Cleared the impossible ExitDate and flagged the record.",
)
df.loc[bad_exit, "ExitDate"] = pd.NaT

# 11d. Flag left employees with a missing exit date (kept, but visible).
df["ExitDateMissing"] = ((df["Attrition"] == "Yes") & df["ExitDate"].isna()).astype(int)
log(
    "11. Consistency",
    "Attrition=Yes but ExitDate missing",
    int(df["ExitDateMissing"].sum()),
    "Retained and flagged with ExitDateMissing=1 (no reliable repair).",
)

# 11e. Time in current role cannot exceed total tenure.
excess_role = df["YearsInCurrentRole"] > df["YearsAtCompany"]
log(
    "11. Consistency",
    "YearsInCurrentRole greater than YearsAtCompany",
    int(excess_role.sum()),
    "Capped at YearsAtCompany.",
)
df.loc[excess_role, "YearsInCurrentRole"] = df.loc[excess_role, "YearsAtCompany"]

# 11f. Working-age plausibility: cannot have tenure that starts before age ~16.
df["TenureAgeInconsistent"] = (
    (df["Age"] - df["YearsAtCompany"]) < 16
).astype(int)
log(
    "11. Consistency",
    "Tenure starts before working age (Age - YearsAtCompany < 16)",
    int(df["TenureAgeInconsistent"].sum()),
    "Retained and flagged for review (values are individually plausible).",
)

print(f"Attrition inferred from ExitDate : {int(attrition_missing.sum())}")
print(f"Stale exit dates cleared         : {int(stale_exit.sum())}")
print(f"Impossible exit dates cleared    : {int(bad_exit.sum())}")
print(f"Exited employees missing a date  : {int(df['ExitDateMissing'].sum())}")
print(f"Role tenure capped               : {int(excess_role.sum())}")

# ---------------------------------------------------------------------------
# 12. Derived features
# ---------------------------------------------------------------------------
section("12. DERIVED FEATURES")

df["TenureMonths"] = ((SNAPSHOT_DATE - df["HireDate"]).dt.days / 30.4375).round().astype(int)
df["AgeGroup"] = pd.cut(
    df["Age"],
    bins=[17, 25, 35, 45, 55, 65],
    labels=["18-25", "26-35", "36-45", "46-55", "56-65"],
).astype(str)
df["IncomeBand"] = pd.cut(
    df["MonthlyIncome"],
    bins=[0, 40_000, 70_000, 100_000, 150_000, np.inf],
    labels=["<40k", "40-70k", "70-100k", "100-150k", "150k+"],
).astype(str)
df["IsActive"] = (df["Attrition"] == "No").astype(int)

log(
    "12. Derived",
    "New analytical columns",
    "4 columns",
    "TenureMonths, AgeGroup, IncomeBand, IsActive added for later analysis.",
)
print("Added: TenureMonths, AgeGroup, IncomeBand, IsActive")

# ---------------------------------------------------------------------------
# 13. Finalise schema, dtypes and export
# ---------------------------------------------------------------------------
section("13. FINALISE SCHEMA")

final_columns = [
    "EmployeeID", "FirstName", "LastName", "Email", "Gender", "Age", "AgeGroup",
    "Department", "JobRole", "HireDate", "ExitDate", "TenureMonths",
    "YearsAtCompany", "Attrition", "IsActive", "MonthlyIncome", "IncomeBand",
    "PerformanceRating", "JobSatisfaction", "WorkLifeBalance", "OverTime",
    "MaritalStatus", "EducationLevel", "StockOptionLevel", "YearsInCurrentRole",
    "DistanceFromHome", "NumCompaniesWorked", "TrainingTimesLastYear",
    "EmailRepaired", "ExitDateMissing", "TenureAgeInconsistent",
]
df = df[final_columns].copy()

# Export-friendly date representation (ISO strings) while keeping datetimes in
# memory for the validation summary.
export = df.copy()
export["HireDate"] = export["HireDate"].dt.strftime("%Y-%m-%d")
export["ExitDate"] = export["ExitDate"].dt.strftime("%Y-%m-%d")
export.to_csv(CLEANED_PATH, index=False, encoding="utf-8")
print(f"Cleaned dataset written to {CLEANED_PATH}")
print(f"Final shape: {export.shape[0]:,} rows x {export.shape[1]} columns")

# ---------------------------------------------------------------------------
# 14. Validation
# ---------------------------------------------------------------------------
section("14. VALIDATION")

checks: list[dict] = []


def add_check(name: str, passed: bool, detail: str) -> None:
    checks.append(
        {"check": name, "status": "PASS" if passed else "FAIL", "detail": detail}
    )


required_cols = [c for c in final_columns if c != "ExitDate"]
nulls_required = int(df[required_cols].isna().sum().sum())

add_check("Row count is positive", len(df) > 0, f"{len(df):,} records")
add_check(
    "EmployeeID is unique",
    df["EmployeeID"].is_unique,
    f"{df['EmployeeID'].nunique():,} unique IDs",
)
add_check(
    "No missing values in required columns",
    nulls_required == 0,
    f"{nulls_required} missing cells (ExitDate excluded by design)",
)
add_check(
    "Age within [18, 65]",
    df["Age"].between(18, 65).all(),
    f"min={df['Age'].min()}, max={df['Age'].max()}",
)
add_check(
    "MonthlyIncome within (0, 500000]",
    bool(((df["MonthlyIncome"] > 0) & (df["MonthlyIncome"] <= 500_000)).all()),
    f"min={df['MonthlyIncome'].min():,}, max={df['MonthlyIncome'].max():,}",
)
add_check(
    "PerformanceRating in 1-5",
    df["PerformanceRating"].between(1, 5).all(),
    f"range={df['PerformanceRating'].min()}-{df['PerformanceRating'].max()}",
)
add_check(
    "Attrition in {Yes, No}",
    set(df["Attrition"].unique()) <= {"Yes", "No"},
    str(sorted(df["Attrition"].unique())),
)
add_check(
    "OverTime in {Yes, No}",
    set(df["OverTime"].unique()) <= {"Yes", "No"},
    str(sorted(df["OverTime"].unique())),
)
add_check(
    "Gender in known set",
    set(df["Gender"].unique()) <= {"Male", "Female", "Unknown"},
    str(sorted(df["Gender"].unique())),
)
add_check(
    "Department in known set",
    set(df["Department"].unique()) <= set(VALID_DEPARTMENTS) | {"Unknown"},
    str(sorted(df["Department"].unique())),
)
add_check(
    "HireDate not in the future",
    bool((df["HireDate"] <= SNAPSHOT_DATE).all()),
    f"max={df['HireDate'].max():%Y-%m-%d}",
)
add_check(
    "ExitDate only when Attrition=Yes",
    bool((df.loc[df["Attrition"] == "No", "ExitDate"].isna()).all()),
    "0 active employees carry an exit date",
)
add_check(
    "ExitDate after HireDate where present",
    bool((df.loc[df["ExitDate"].notna(), "ExitDate"]
          >= df.loc[df["ExitDate"].notna(), "HireDate"]).all()),
    f"{int(df['ExitDate'].notna().sum())} exit dates checked",
)
add_check(
    "YearsInCurrentRole <= YearsAtCompany",
    bool((df["YearsInCurrentRole"] <= df["YearsAtCompany"]).all()),
    "role tenure capped at company tenure",
)
add_check(
    "YearsAtCompany within [0, 50]",
    df["YearsAtCompany"].between(0, 50).all(),
    f"min={df['YearsAtCompany'].min()}, max={df['YearsAtCompany'].max()}",
)
add_check(
    "No exact duplicate rows",
    int(export.duplicated().sum()) == 0,
    f"{int(export.duplicated().sum())} duplicates",
)

for c in checks:
    print(f"  [{c['status']}] {c['check']:<44} {c['detail']}")

n_failed = sum(1 for c in checks if c["status"] == "FAIL")

# ---- Summary statistics -------------------------------------------------
numeric_cols = [
    "Age", "TenureMonths", "YearsAtCompany", "MonthlyIncome",
    "PerformanceRating", "JobSatisfaction", "WorkLifeBalance",
    "DistanceFromHome", "NumCompaniesWorked", "TrainingTimesLastYear",
]
numeric_summary = (
    df[numeric_cols].describe().transpose().round(2).to_dict(orient="index")
)
categorical_summary = {
    col: {str(k): int(v) for k, v in df[col].value_counts().items()}
    for col in ["Gender", "Department", "Attrition", "OverTime", "MaritalStatus", "IncomeBand"]
}

# ---- Write validation_summary.txt ---------------------------------------
lines = []
lines.append("WEEK 1 - HR DATA CLEANING: VALIDATION SUMMARY")
lines.append("=" * 55)
lines.append("")
lines.append("PIPELINE COUNTS")
lines.append(f"  Raw rows                       : {n_raw_rows:,}")
lines.append(f"  Raw columns                    : {n_raw_cols}")
lines.append(f"  Exact duplicate rows removed   : {exact_dupe_rows}")
lines.append(f"  Unidentifiable rows dropped    : {invalid_id}")
lines.append(f"  Rows without HireDate dropped  : {dropped_no_hire}")
lines.append(f"  Cleaned rows                   : {len(df):,}")
lines.append(f"  Cleaned columns                : {len(final_columns)}")
lines.append("")
lines.append("INTEGRITY CHECKS")
for c in checks:
    lines.append(f"  [{c['status']}] {c['check']}: {c['detail']}")
lines.append("")
lines.append(f"Result: {len(checks) - n_failed}/{len(checks)} checks passed.")
lines.append("")
lines.append("NUMERIC SUMMARY")
for col in numeric_cols:
    s = numeric_summary[col]
    lines.append(
        f"  {col:<24} mean={s['mean']:>12} min={s['min']:>10} max={s['max']:>12}"
    )
lines.append("")
lines.append("CATEGORY COUNTS")
for col, counts in categorical_summary.items():
    lines.append(f"  {col}: {counts}")
lines.append("")
lines.append("MISSING VALUES AFTER CLEANING")
for col in final_columns:
    lines.append(f"  {col:<24} {int(df[col].isna().sum())}")

summary_text = "\n".join(lines)
(REPORTS_DIR / "validation_summary.txt").write_text(summary_text, encoding="utf-8")
print(f"\nValidation summary written to {REPORTS_DIR / 'validation_summary.txt'}")
print(f"Integrity checks passed: {len(checks) - n_failed}/{len(checks)}")

# ---- Write cleaning_log.md ----------------------------------------------
log_lines = ["# Cleaning Log", "",
             "Every data-quality issue found, the number of rows/cells affected,",
             "and the action taken. Generated automatically by `clean_hr_data.py`.",
             "", "| Step | Issue | Affected | Action |", "|---|---|---|---|"]
for entry in LOG:
    log_lines.append(
        f"| {entry['step']} | {entry['issue']} | {entry['affected_rows_cells']} | {entry['action']} |"
    )
(REPORTS_DIR / "cleaning_log.md").write_text("\n".join(log_lines), encoding="utf-8")
print(f"Cleaning log written to {REPORTS_DIR / 'cleaning_log.md'}")

# ---- Write validation_stats.json (input for the PDF report) --------------
stats = {
    "counts": {
        "raw_rows": n_raw_rows,
        "raw_cols": n_raw_cols,
        "exact_dupes": exact_dupe_rows,
        "conflict_id_rows": conflict_id_rows,
        "invalid_id_dropped": invalid_id,
        "no_hire_dropped": dropped_no_hire,
        "final_rows": int(len(df)),
        "final_cols": len(final_columns),
        "duplicates_resolved": int(n_dupe_rows - len(dupes_sorted)),
    },
    "missing_before": missing_before,
    "missing_mid": missing_mid,
    "missing_after": {c: int(df[c].isna().sum()) for c in final_columns},
    "imputations": imputation_report,
    "log": LOG,
    "checks": checks,
    "numeric_summary": numeric_summary,
    "categorical_summary": categorical_summary,
    "derived_columns": ["TenureMonths", "AgeGroup", "IncomeBand", "IsActive"],
}
(REPORTS_DIR / "validation_stats.json").write_text(
    json.dumps(stats, indent=2, default=str), encoding="utf-8"
)
print(f"Stats for report written to {REPORTS_DIR / 'validation_stats.json'}")
print("\nCleaning pipeline complete.")
