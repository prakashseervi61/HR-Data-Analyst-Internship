import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
STEPS = [
    "scripts/train_attrition_model.py",
    "scripts/build_report_docx.py",
    "tests/check_model_outputs.py",
    "tests/check_report.py",
]
for step in STEPS:
    print(f"\n>>> Running {step}")
    result = subprocess.run([sys.executable, str(ROOT / step)], cwd=ROOT)
    if result.returncode != 0:
        sys.exit(result.returncode)
print("\nWeek 4 pipeline completed successfully.")
