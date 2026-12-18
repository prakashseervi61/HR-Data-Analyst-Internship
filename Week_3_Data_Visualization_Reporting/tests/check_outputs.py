from pathlib import Path
import json

ROOT = Path(__file__).resolve().parents[1]
DASH = ROOT / "outputs" / "dashboard"

required = [
    DASH / "hr_workforce_dashboard.html",
    DASH / "hr_workforce_dashboard_static.png",
    DASH / "dashboard_metrics.csv",
    DASH / "dashboard_spec.json",
]
for path in required:
    assert path.exists() and path.stat().st_size > 0, f"Missing: {path}"

html = required[0].read_text(encoding="utf-8")
assert "HR Workforce Dashboard" in html
assert "Legend" in html
assert "Annotation" in html

spec = json.loads(required[3].read_text(encoding="utf-8"))
for key in ["kpis", "charts", "legend", "annotations", "source"]:
    assert key in spec, f"Missing dashboard_spec key: {key}"
assert len(spec["charts"]) >= 6
assert len(spec["annotations"]) >= 3

print("Week 3 dashboard outputs check passed")
