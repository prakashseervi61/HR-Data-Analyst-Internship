"""
generate_raw_hr_data.py
=======================
Week 1 - Data Collection & Preparation
--------------------------------------
Purpose
    Build a SIMULATED but realistic HR dataset and intentionally inject the
    kinds of data-quality problems found in real HRIS exports:

        * exact duplicate rows and conflicting duplicate EmployeeIDs
        * missing values (departments, income, ratings, dates, ...)
        * inconsistent categorical spellings/casing ("Sales", " sales ", "SALES")
        * mixed date formats ("2020-05-14", "05/14/2020", "14-05-2020", ...)
        * currency text in numeric columns ("$5,200", "5200 USD", "5 200")
        * percentage/verbal performance ratings ("85%", "Excellent", "3.0")
        * out-of-range values (Age 150, income 0 / 999999, negative tenure)
        * malformed e-mail addresses

    The raw file is written once and MUST NOT be edited by hand. Every fix is
    done (and documented) inside clean_hr_data.py so the pipeline is fully
    reproducible: raw file -> cleaning script -> cleaned file + reports.

Output
    data/raw/hr_employee_data_raw.csv

Reproducibility
    The RNG is seeded, so this file regenerates identically on any machine.

Run
    python scripts/generate_raw_hr_data.py
"""

from __future__ import annotations

import numpy as np
import pandas as pd
from datetime import datetime, timedelta
from pathlib import Path

# ---------------------------------------------------------------------------
# 0. Configuration
# ---------------------------------------------------------------------------
SEED = 42  # change to regenerate a different (but still realistic) dataset
N_EMPLOYEES = 620  # "true" population before duplicates are injected

# Resolve project paths relative to this script so it runs from anywhere.
PROJECT_ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = PROJECT_ROOT / "data" / "raw"
RAW_DIR.mkdir(parents=True, exist_ok=True)
RAW_PATH = RAW_DIR / "hr_employee_data_raw.csv"

rng = np.random.default_rng(SEED)


# ---------------------------------------------------------------------------
# 1. Reference data (kept small but realistic)
# ---------------------------------------------------------------------------
FIRST_NAMES = [
    "Aarav", "Aditi", "Akash", "Ananya", "Arjun", "Bhavna", "Chetan", "Deepa",
    "Divya", "Farhan", "Gaurav", "Harini", "Ishaan", "Isha", "Kabir", "Kavya",
    "Kiran", "Lakshmi", "Manish", "Meera", "Naveen", "Neha", "Nikhil", "Pooja",
    "Pranav", "Priya", "Rahul", "Rakesh", "Ritu", "Rohan", "Rohit", "Sahil",
    "Sanya", "Shreya", "Siddharth", "Sneha", "Sourav", "Tanvi", "Uday", "Varun",
    "Vidya", "Vikram", "Vivek", "Yash", "Zara", "Aisha", "Daniel", "Emily",
    "James", "Maria", "Michael", "Olivia", "Sofia", "Wei", "Chen", "Hiro",
]
LAST_NAMES = [
    "Agarwal", "Bansal", "Chandra", "Desai", "Dubey", "Gandhi", "Gupta", "Iyer",
    "Jain", "Joshi", "Kapoor", "Khan", "Kulkarni", "Kumar", "Malhotra", "Mehta",
    "Menon", "Mishra", "Nair", "Nanda", "Patel", "Pillai", "Rao", "Reddy",
    "Saxena", "Shah", "Sharma", "Shetty", "Singh", "Sinha", "Srinivasan",
    "Tiwari", "Varma", "Verma", "Yadav", "Brown", "Clark", "Garcia", "Johnson",
    "Lee", "Martin", "Nguyen", "Patel", "Smith", "Taylor", "Wang", "Wilson",
]

# JobRole -> canonical Department, used later by the cleaning script to infer
# a missing Department from the (usually reliable) JobRole column.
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
ROLES = list(ROLE_TO_DEPARTMENT)
DEPARTMENTS = sorted(set(ROLE_TO_DEPARTMENT.values()))

# Base monthly income by role band (INR-equivalent, but kept generic).
ROLE_BASE_INCOME = {
    "Sales Executive": 55000,
    "Sales Manager": 95000,
    "Account Manager": 70000,
    "HR Generalist": 45000,
    "HR Manager": 90000,
    "Recruiter": 40000,
    "Research Scientist": 85000,
    "R&D Engineer": 75000,
    "Product Researcher": 70000,
    "Software Engineer": 80000,
    "DevOps Engineer": 88000,
    "Engineering Manager": 120000,
    "Financial Analyst": 65000,
    "Accountant": 50000,
    "Finance Manager": 105000,
    "IT Support Specialist": 42000,
    "Systems Administrator": 60000,
    "Marketing Specialist": 48000,
    "Content Strategist": 52000,
    "Brand Manager": 90000,
}

# Formatting variants deliberately used to simulate messy HR exports.
GENDER_VARIANTS = ["Male", "male", "M", "MALE", "Female", "female", "F", "FEMALE"]
DEPT_VARIANTS = {
    "Sales": ["Sales", "sales", " Sales ", "SALES"],
    "Human Resources": ["Human Resources", "HR", "human resources", " Human Resources "],
    "Research & Development": ["Research & Development", "R&D", "r&d", "Research and Development"],
    "Engineering": ["Engineering", "engineering", "ENGINEERING", "Engg"],
    "Finance": ["Finance", "finance", "FINANCE", "Finance "],
    "IT": ["IT", "it", "I.T.", "Information Technology"],
    "Marketing": ["Marketing", "marketing", "MARKETING", "Mktg"],
}
ATTRITION_VARIANTS = {"Yes": ["Yes", "yes", "Y", "YES"], "No": ["No", "no", "N", "NO"]}
OVERTIME_VARIANTS = {
    True: ["Yes", "YES", "TRUE", "1", " yes "],
    False: ["No", "NO", "FALSE", "0", " no "],
}
MARITAL_VARIANTS = ["Single", "Married", "Divorced", "single", "married", "divorced", "SINGLE"]


# ---------------------------------------------------------------------------
# 2. Helper functions
# ---------------------------------------------------------------------------
def pick(values: list) -> object:
    """Return one random element from a list using the shared RNG."""
    return values[rng.integers(0, len(values))]


def random_date(start: datetime, end: datetime) -> datetime:
    """Uniformly random datetime between start (inclusive) and end (exclusive)."""
    span = int((end - start).total_seconds())
    return start + timedelta(seconds=int(rng.integers(0, max(span, 1))))


def messy_date(dt: datetime) -> str:
    """Render a date in one of several plausible-but-inconsistent formats."""
    style = rng.integers(0, 5)
    if style == 0:
        return dt.strftime("%Y-%m-%d")
    if style == 1:
        return dt.strftime("%m/%d/%Y")          # US month-first
    if style == 2:
        return dt.strftime("%d-%m-%Y")          # day-first with dashes
    if style == 3:
        return dt.strftime("%b %d, %Y")         # "May 14, 2020"
    return dt.strftime("%Y/%m/%d %H:%M:%S")     # full timestamp


def messy_income(amount: int) -> str:
    """Render a numeric income in one of several messy textual formats."""
    style = rng.integers(0, 6)
    if style == 0:
        return str(amount)
    if style == 1:
        return f"${amount:,.0f}"
    if style == 2:
        return f"{amount} USD"
    if style == 3:
        return f"{amount:,}"                     # thousands separator only
    if style == 4:
        # space used as a thousands separator, e.g. "5 200"
        return f"{amount:,.0f}".replace(",", " ")
    return f" ${amount:,.2f} "                    # padded currency


def messy_rating(rating: int) -> str:
    """Render a 1-5 performance rating as number, percent, or verbal label."""
    style = rng.integers(0, 4)
    if style == 0:
        return str(rating)
    if style == 1:
        return f"{rating}.0"
    if style == 2:
        return f"{rating * 20}%"                 # e.g. 4 -> "80%"
    labels = {5: "Excellent", 4: "Good", 3: "Average", 2: "Below Average", 1: "Poor"}
    return labels[rating]


def make_email(first: str, last: str) -> str:
    """Build a company e-mail; occasionally return a malformed address."""
    base = f"{first.lower()}.{last.lower()}@nexuscorp.com"
    style = rng.integers(0, 30)
    if style == 0:
        return base.replace("@", "")             # missing @
    if style == 1:
        return base.replace("@nexuscorp.com", "@")  # missing domain
    if style == 2:
        return f" {base.upper()} "               # stray spaces + caps
    return base


# ---------------------------------------------------------------------------
# 3. Generate the "true" population
# ---------------------------------------------------------------------------
records: list[dict] = []
hire_dates: list[datetime] = []
attrition_latent: list[float] = []

hire_start = datetime(2010, 1, 1)
hire_end = datetime(2025, 6, 30)
today = datetime(2025, 12, 31)
TARGET_ATTRITION = 0.16

for i in range(1, N_EMPLOYEES + 1):
    employee_id = f"EMP{i:04d}"
    first = pick(FIRST_NAMES)
    last = pick(LAST_NAMES)

    role = pick(ROLES)
    department = ROLE_TO_DEPARTMENT[role]
    base_income = ROLE_BASE_INCOME[role]

    hire_date = random_date(hire_start, hire_end)
    tenure_years = (today - hire_date).days / 365.25
    years_at_company = int(np.clip(tenure_years, 0, 25))

    # Age is plausible for the employee's tenure (starts around age 22+).
    age = int(np.clip(round(22 + tenure_years + rng.normal(1, 8)), 21, 60))

    # Overtime influences work-life balance, which influences satisfaction.
    overtime_bool = rng.random() < 0.28
    work_life_latent = rng.normal(2.7, 0.85) - (0.6 if overtime_bool else 0.0)
    work_life = int(np.clip(round(work_life_latent), 1, 4))

    satisfaction_latent = (
        1.1 + 0.55 * work_life - (0.35 if overtime_bool else 0.0) + rng.normal(0, 0.75)
    )
    job_satisfaction = int(np.clip(round(satisfaction_latent), 1, 4))

    training = int(rng.integers(0, 7))

    # Performance is driven by satisfaction, work-life balance and training.
    performance_latent = (
        1.9
        + 0.42 * job_satisfaction
        + 0.10 * work_life
        + 0.07 * training
        + rng.normal(0, 0.75)
    )
    performance = int(np.clip(round(performance_latent), 1, 5))

    # Pay grows with tenure and performance on top of the role band.
    income_factor = (
        (1 + 0.025 * tenure_years)
        * (1 + 0.055 * (performance - 3))
        * float(np.exp(rng.normal(0, 0.16)))
    )
    monthly_income = int(np.clip(round(base_income * income_factor), 18000, 220000))

    education = int(rng.integers(1, 6))
    stock_option = int(np.clip(round(rng.normal(1 + 0.3 * (performance - 3), 0.8)), 0, 3))
    distance = int(np.clip(rng.normal(12, 7), 1, 40))
    num_companies = int(np.clip(rng.poisson(2.2), 0, 9))
    years_in_role = int(np.clip(rng.integers(0, max(years_at_company + 1, 1)), 0, years_at_company))

    # Marital status varies plausibly with age.
    if age < 27:
        marital_pool = ["Single", "Single", "Single", "Married"]
    elif age < 40:
        marital_pool = ["Single", "Married", "Married", "Divorced"]
    else:
        marital_pool = ["Married", "Married", "Divorced", "Single"]
    marital = pick(marital_pool)

    # Latent attrition propensity (intercept calibrated after the loop).
    latent = (
        0.95 * (1 if overtime_bool else 0)
        - 0.45 * (job_satisfaction - 2.5)
        - 0.10 * tenure_years
        - 0.000005 * (monthly_income - 65000)
        + 0.012 * (distance - 12)
        - 0.20 * (performance - 3)
    )
    attrition_latent.append(latent)

    records.append(
        {
            "EmployeeID": employee_id,
            "FirstName": first,
            "LastName": last,
            "Email": make_email(first, last),
            "Gender": pick(GENDER_VARIANTS),
            "Age": age,
            "Department": pick(DEPT_VARIANTS[department]),
            "JobRole": role,
            "HireDate": messy_date(hire_date),
            "ExitDate": "",
            "Attrition": "",
            "MonthlyIncome": messy_income(monthly_income),
            "PerformanceRating": messy_rating(performance)
                                 if rng.random() < 0.35 else str(performance),
            "JobSatisfaction": job_satisfaction,
            "WorkLifeBalance": work_life,
            "OverTime": pick(OVERTIME_VARIANTS[overtime_bool]),
            "MaritalStatus": pick(MARITAL_VARIANTS),
            "EducationLevel": education,
            "StockOptionLevel": stock_option,
            "YearsAtCompany": years_at_company,
            "YearsInCurrentRole": years_in_role,
            "DistanceFromHome": distance,
            "NumCompaniesWorked": num_companies,
            "TrainingTimesLastYear": training,
        }
    )
    hire_dates.append(hire_date)

# Calibrate the logistic intercept so overall attrition lands near the target.
latent_array = np.asarray(attrition_latent, dtype=float)


def _mean_attrition(intercept: float) -> float:
    return float(np.mean(1.0 / (1.0 + np.exp(-(intercept + latent_array)))))


low, high = -12.0, 6.0
for _ in range(80):
    mid = (low + high) / 2
    if _mean_attrition(mid) > TARGET_ATTRITION:
        high = mid
    else:
        low = mid
attrition_intercept = (low + high) / 2
attrition_probs = 1.0 / (1.0 + np.exp(-(attrition_intercept + latent_array)))
attrition_flags = rng.random(len(records)) < attrition_probs

# Attach attrition and exit dates now that the outcome is known.
for idx, row in enumerate(records):
    if attrition_flags[idx]:
        hire = hire_dates[idx]
        earliest_exit = hire + timedelta(days=60)
        latest_exit = min(today, hire + timedelta(days=365 * 12))
        exit_date = (
            random_date(earliest_exit, latest_exit) if earliest_exit < latest_exit else None
        )
        row["ExitDate"] = messy_date(exit_date) if exit_date else ""
        row["Attrition"] = pick(ATTRITION_VARIANTS["Yes"])
    else:
        row["ExitDate"] = ""
        row["Attrition"] = pick(ATTRITION_VARIANTS["No"])

df = pd.DataFrame(records)

# ---------------------------------------------------------------------------
# 4. Inject realistic data-quality problems
# ---------------------------------------------------------------------------

# 4a. Missing values in a subset of rows (MCAR-ish, as HR exports often drop
#     optional fields). These are *blank* cells in the CSV.
def blank_some(column: str, fraction: float) -> None:
    n_blank = int(len(df) * fraction)
    idx = rng.choice(df.index, size=n_blank, replace=False)
    df.loc[idx, column] = np.nan

blank_some("Department", 0.04)
blank_some("MonthlyIncome", 0.05)
blank_some("PerformanceRating", 0.05)
blank_some("JobSatisfaction", 0.06)
blank_some("WorkLifeBalance", 0.06)
blank_some("MaritalStatus", 0.03)
blank_some("Age", 0.02)
blank_some("Gender", 0.01)
blank_some("HireDate", 0.003)  # a couple of records with no hire date

# 4b. Out-of-range / impossible values.
outlier_rows = rng.choice(df.index, size=6, replace=False)
df.loc[outlier_rows[:2], "Age"] = 150
df.loc[outlier_rows[2], "Age"] = 16
df.loc[outlier_rows[3], "MonthlyIncome"] = "0"
df.loc[outlier_rows[4], "MonthlyIncome"] = "999999"
df.loc[outlier_rows[5], "YearsAtCompany"] = -3

# 4c. Whitespace / junk in text keys.
junk_rows = rng.choice(df.index, size=6, replace=False)
df.loc[junk_rows, "EmployeeID"] = " " + df.loc[junk_rows, "EmployeeID"].astype(str) + " "
# Two records have no usable identifier at all (system placeholder values).
df.loc[junk_rows[:2], "EmployeeID"] = ["UNKNOWN", ""]

# 4d. ExitDate filled for employees who did NOT leave (stale field).
active_mask = df["Attrition"].astype(str).str.lower().isin(["no", "n"])
active_idx = df.index[active_mask][:4]
for idx in active_idx:
    hire = df.loc[idx, "HireDate"]
    if isinstance(hire, str) and hire:
        try:
            reused = messy_date(pd.to_datetime(hire, format="mixed").to_pydatetime()
                                + timedelta(days=400))
            df.loc[idx, "ExitDate"] = reused
        except Exception:
            pass

# 4e. Exact duplicate rows (system exports duplicated a page twice).
exact_dupes = df.sample(n=14, random_state=SEED)
df = pd.concat([df, exact_dupes], ignore_index=True)

# 4f. Conflicting duplicates: same EmployeeID, different values (a classic
#     "two systems of record" problem).
conflict_src = df.sample(n=8, random_state=SEED + 1).copy()
# Multiply income by 100 and force the department: both values are clearly
# wrong, which lets the cleaning step detect and prefer the reliable record.
conflict_src["MonthlyIncome"] = (
    pd.to_numeric(
        conflict_src["MonthlyIncome"].astype(str)
        .str.replace(r"[^0-9.]", "", regex=True),
        errors="coerce",
    ) * 100
).astype("Int64").astype(str)
conflict_src["Department"] = "Sales"
df = pd.concat([df, conflict_src], ignore_index=True)

# Shuffle row order so duplicates are not conveniently adjacent.
df = df.sample(frac=1.0, random_state=SEED + 2).reset_index(drop=True)

# ---------------------------------------------------------------------------
# 5. Save the raw export
# ---------------------------------------------------------------------------
df.to_csv(RAW_PATH, index=False, encoding="utf-8")
print(f"Raw dataset written to: {RAW_PATH}")
print(f"Rows: {len(df):,}  |  Columns: {df.shape[1]}")
print("Intentional issues injected: duplicates, conflicting IDs, missing values,")
print("mixed date/currency/rating formats, out-of-range values, malformed emails.")
