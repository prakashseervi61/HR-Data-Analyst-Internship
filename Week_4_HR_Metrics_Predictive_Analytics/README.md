# Week 4 — HR Metrics & Predictive Analytics

A held-out attrition prediction model with leakage-safe preprocessing, model comparison, evaluation metrics, ROC/confusion/importance figures and a Word report.

## Deliverables

| File | Purpose |
|---|---|
| `scripts/train_attrition_model.py` | Preprocessing, training, evaluation and figures |
| `models/attrition_model.joblib` | Fitted best pipeline |
| `models/model_metadata.json` | Features, split and preprocessing details |
| `outputs/model_metrics.json` | All held-out evaluation metrics |
| `outputs/predictions/attrition_test_predictions.csv` | Test-set predictions and probabilities |
| `outputs/figures/*.png` | Comparison, ROC, confusion matrix and importance |
| `reports/Week_4_HR_Metrics_Predictive_Analytics_Report.docx` | Word-only comprehensive report |
| `reports/Week_4_Model_Description.txt` | 200+ word portal description |

## Quick start

```bash
cd Week_4_HR_Metrics_Predictive_Analytics
pip install -r requirements.txt
python run_all.py
```

The split is stratified 75/25 with `random_state=42`. The data is simulated; the workflow is reproducible and the model is a prioritisation aid, not an automated decision system.
