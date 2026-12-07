"""
prepare_analysis_data.py
========================
Week 2 - Statistical Analysis & Trend Identification
----------------------------------------------------
Creates the analysis dataset used throughout Week 2 from the cleaned Week 1
file. This keeps the analysis reproducible and makes the exact input explicit.

Additions are limited to transparent, documented flags/derived fields so no
source value is altered:

    AttritionFlag  1 if Attrition == "Yes", else 0
    OvertimeFlag   1 if OverTime == "Yes", else 0

Run
    python scripts/prepare_analysis_data.py

Output
    data/analysis/hr_analysis_dataset.csv
"""

from __future__ import annotations

from pathlib import Path

import pandas as pd

PROJECT_ROOT = Path(__file__).resolve().parents[1]
WEEK1_CLEANED = (
    PROJECT_ROOT.parent
    / "Week_1_Data_Collection_Preparation"
    / "data"
    / "cleaned"
    / "hr_employee_data_cleaned.csv"
)
OUT_DIR = PROJECT_ROOT / "data" / "analysis"
OUT_PATH = OUT_DIR / "hr_analysis_dataset.csv"

OUT_DIR.mkdir(parents=True, exist_ok=True)

df = pd.read_csv(WEEK1_CLEANED)

# Binary flags make the inferential tests and the logistic model explicit.
df["AttritionFlag"] = (df["Attrition"] == "Yes").astype(int)
df["OvertimeFlag"] = (df["OverTime"] == "Yes").astype(int)

df.to_csv(OUT_PATH, index=False, encoding="utf-8")

print(f"Analysis dataset written to {OUT_PATH}")
print(f"Shape: {df.shape[0]:,} rows x {df.shape[1]} columns")
print(f"Attrition rate: {df['AttritionFlag'].mean():.1%}")
print(f"Overtime rate : {df['OvertimeFlag'].mean():.1%}")
print("Added flags  : AttritionFlag, OvertimeFlag")
