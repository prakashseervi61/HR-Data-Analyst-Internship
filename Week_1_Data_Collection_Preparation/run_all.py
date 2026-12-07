"""
run_all.py
==========
Week 1 - Data Collection & Preparation
--------------------------------------
Convenience runner that executes the full pipeline in the correct order:

    1. generate_raw_hr_data.py  -> data/raw/hr_employee_data_raw.csv
    2. clean_hr_data.py         -> data/cleaned/*.csv + reports/*.json/txt/md
    3. build_report.py          -> reports/*.pdf + methodology_report.md

Run
    python run_all.py
"""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent
SCRIPTS = PROJECT_ROOT / "scripts"

STEPS = [
    "generate_raw_hr_data.py",
    "clean_hr_data.py",
    "build_report.py",
    "build_word_report.py",
]

for step in STEPS:
    script = SCRIPTS / step
    print(f"\n>>> Running {step}")
    result = subprocess.run([sys.executable, str(script)], cwd=PROJECT_ROOT)
    if result.returncode != 0:
        print(f"Step failed: {step} (exit code {result.returncode})")
        sys.exit(result.returncode)

print("\nAll steps completed successfully.")
print(f"Cleaned dataset: {PROJECT_ROOT / 'data' / 'cleaned' / 'hr_employee_data_cleaned.csv'}")
print(f"PDF report:      {PROJECT_ROOT / 'reports' / 'Week_1_HR_Data_Cleaning_Methodology_Report.pdf'}")
print(f"Word report:     {PROJECT_ROOT / 'reports' / 'Week_1_HR_Data_Cleaning_Methodology_Report.docx'}")
