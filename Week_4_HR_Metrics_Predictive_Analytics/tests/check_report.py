from pathlib import Path
from docx import Document

ROOT = Path(__file__).resolve().parents[1]
DOCX = ROOT / "reports" / "Week_4_HR_Metrics_Predictive_Analytics_Report.docx"
DESC = ROOT / "reports" / "Week_4_Model_Description.txt"

assert DOCX.exists() and DOCX.stat().st_size > 20000
assert DESC.exists()
text = "\n".join(p.text for p in Document(DOCX).paragraphs)
for phrase in [
    "Preprocessing",
    "Train/Test Split",
    "Evaluation Metrics",
    "ROC Curve",
    "Confusion Matrix",
    "Recommendations",
    "Limitations",
]:
    assert phrase in text, f"Missing report section: {phrase}"
words = DESC.read_text(encoding="utf-8").split()
assert len(words) >= 200, f"Description only has {len(words)} words"
print("Week 4 report outputs check passed")
