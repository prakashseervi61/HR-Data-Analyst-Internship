"""
run_all.py
==========
Week 2 - Statistical Analysis & Trend Identification
----------------------------------------------------
Convenience runner that executes the full analysis pipeline in order:

    1. prepare_analysis_data.py -> data/analysis/hr_analysis_dataset.csv
    2. run_analysis.py          -> outputs/*.xlsx, *.json, *.md, figures/*.png
    3. build_report_pdf.py      -> reports/*.pdf
    4. build_report_docx.py     -> reports/*.docx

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
    "prepare_analysis_data.py",
    "run_analysis.py",
    "build_report_pdf.py",
    "build_report_docx.py",
]

for step in STEPS:
    script = SCRIPTS / step
    print(f"\n>>> Running {step}")
    result = subprocess.run([sys.executable, str(script)], cwd=PROJECT_ROOT)
    if result.returncode != 0:
        print(f"Step failed: {step} (exit code {result.returncode})")
        sys.exit(result.returncode)

print("\nAll steps completed successfully.")
print(f"Analysis dataset: {PROJECT_ROOT / 'data' / 'analysis' / 'hr_analysis_dataset.csv'}")
print(f"Excel outputs:    {PROJECT_ROOT / 'outputs' / 'Week_2_Statistical_Outputs.xlsx'}")
print(f"PDF report:       {PROJECT_ROOT / 'reports' / 'Week_2_HR_Statistical_Analysis_Report.pdf'}")
print(f"Word report:      {PROJECT_ROOT / 'reports' / 'Week_2_HR_Statistical_Analysis_Report.docx'}")
