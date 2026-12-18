from pathlib import Path
from docx import Document

ROOT = Path(__file__).resolve().parents[1]
DOCX = ROOT / "reports" / "Week_3_HR_Dashboard_Report.docx"
DESC = ROOT / "reports" / "Week_3_Dashboard_Description.txt"

assert DOCX.exists() and DOCX.stat().st_size > 20000
assert DESC.exists()

text = "\n".join(p.text for p in Document(DOCX).paragraphs)
for phrase in [
    "Visual Design Rationale",
    "Metric Definitions",
    "Interpretation",
    "Recommendations",
    "Limitations",
]:
    assert phrase in text, f"Missing report section: {phrase}"

words = DESC.read_text(encoding="utf-8").split()
assert len(words) >= 200, f"Description only has {len(words)} words"
print("Week 3 report outputs check passed")
