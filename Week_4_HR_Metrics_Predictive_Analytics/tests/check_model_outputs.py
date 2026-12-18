from pathlib import Path
import json
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
required = [
    ROOT / "models" / "attrition_model.joblib",
    ROOT / "models" / "model_metadata.json",
    ROOT / "outputs" / "model_metrics.json",
    ROOT / "outputs" / "predictions" / "attrition_test_predictions.csv",
    ROOT / "outputs" / "figures" / "10_model_comparison.png",
    ROOT / "outputs" / "figures" / "11_roc_curves.png",
    ROOT / "outputs" / "figures" / "12_confusion_matrix.png",
    ROOT / "outputs" / "figures" / "13_feature_importance.png",
]
for path in required:
    assert path.exists() and path.stat().st_size > 0, f"Missing: {path}"

metrics = json.loads(required[2].read_text(encoding="utf-8"))
for key in ["dataset", "split", "models", "selected_model", "best", "figures", "interpretation"]:
    assert key in metrics, f"Missing metrics key: {key}"
assert set(metrics["models"]) == {"Logistic Regression", "Random Forest"}
assert 0 <= metrics["best"]["roc_auc"] <= 1
assert metrics["split"]["test_size"] == 0.25
assert metrics["split"]["random_state"] == 42

preds = pd.read_csv(required[3])
assert {"EmployeeID", "actual", "predicted", "probability", "split"}.issubset(preds.columns)
assert len(preds) == metrics["split"]["test_rows"]

print("Week 4 model outputs check passed")
