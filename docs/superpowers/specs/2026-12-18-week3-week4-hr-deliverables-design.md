# Week 3 & Week 4 HR Deliverables — Design Spec

Date: 2026-12-18
Status: Approved by user; implementation planning in progress

## Context

Week 1 produced a validated 617-row HR dataset. Week 2 produced statistical
outputs, nine figures, an Excel workbook and a machine-readable `analysis_stats.json`.
Weeks 3 and 4 must reuse those outputs, add a visual/reporting deliverable and a
predictive-model deliverable, and provide Word-only reports plus GitHub URLs for
the YuvaIntern portal.

## Goals

- Week 3: deliver a dashboard/showcase of key HR metrics and trends with
  explicit visual-design rationale, metric definitions, interpretations,
  legends/labels/annotations, recommendations, and a 200+ word portal description.
- Week 4: deliver a predictive HR attrition model with preprocessing, train/test
  split, evaluation metrics, ROC/confusion-matrix visuals, a comprehensive Word
  report, model/script files, and a 200+ word portal description.
- Keep every reported number machine-generated from existing Week 1/Week 2 outputs.
- Provide one-command reproducibility per week.

## Non-goals

- No changes to Week 1 or Week 2 source data or scripts.
- No claim of causal inference from simulated data.
- No portal submission or file upload without separate explicit approval.

## Architecture

### Week 3 — `Week_3_Data_Visualization_Reporting/`

- `scripts/build_dashboard.py`
  - Reads `Week_2_Statistical_Analysis/outputs/analysis_stats.json` and
    `Week_2_Statistical_Analysis/data/analysis/hr_analysis_dataset.csv`.
  - Writes `outputs/dashboard/hr_workforce_dashboard.html` (self-contained
    interactive Plotly dashboard) and
    `outputs/dashboard/hr_workforce_dashboard_static.png` (Matplotlib static
    dashboard for Word/GitHub preview).
  - Writes `outputs/dashboard/dashboard_metrics.csv` and
    `outputs/dashboard/dashboard_spec.json` as the machine-readable source of
    truth for labels, legends, annotations and KPI values.
- `scripts/build_report_docx.py`
  - Reads `dashboard_spec.json`, `dashboard_metrics.csv` and Week 2 `analysis_stats.json`.
  - Writes `reports/Week_3_HR_Dashboard_Report.docx`.
- `reports/Week_3_Dashboard_Description.txt`
  - 200+ words for the internship portal.
- `README.md`, `requirements.txt`, `run_all.py`.

### Week 4 — `Week_4_HR_Metrics_Predictive_Analytics/`

- `scripts/train_attrition_model.py`
  - Reads the Week 2 analysis CSV.
  - Uses a scikit-learn `Pipeline` with median imputation + standard scaling for
    numeric features and one-hot encoding for categorical features.
  - Stratified 75/25 train/test split with `random_state=42`.
  - Trains Logistic Regression and Random Forest classifiers.
  - Computes accuracy, precision, recall, F1, ROC-AUC, confusion matrices, ROC
    curves and feature importance.
  - Writes `models/attrition_model.joblib`, `models/model_metadata.json`,
    `outputs/model_metrics.json`, `outputs/predictions/attrition_test_predictions.csv`,
    and figures under `outputs/figures/`.
- `scripts/build_report_docx.py`
  - Generates `reports/Week_4_HR_Metrics_Predictive_Analytics_Report.docx`
    from saved metrics and figures.
- `reports/Week_4_Model_Description.txt`
  - 200+ words for the internship portal.
- `README.md`, `requirements.txt`, `run_all.py`.

## Data flow

`Week 1 cleaned CSV` → `Week 2 analysis CSV + analysis_stats.json + figures` →
Week 3 dashboard/spec/metrics/Word report and Week 4 model/metrics/figures/Word report.
No source file is modified. Both weeks are deterministic.

## Validation

- Run `python run_all.py` in each week folder and confirm exit code 0.
- Confirm dashboard HTML opens in the in-app browser and contains KPI cards,
  legends, labels and annotations.
- Confirm Word reports open and contain all required sections.
- Confirm both portal descriptions are at least 200 words.
- Confirm model metrics include train/test sizes, evaluation scores, ROC curve,
  confusion matrix and feature importance.

## Commit scope

Commit `.py`, `.docx`, `.csv`, `.json`, `.txt`, `.html`, `.png`, `.joblib`,
`requirements.txt` and `README.md` deliverables. Exclude temporary logs and caches.

## Risks and mitigations

- Simulated data: state clearly that methods are real but findings describe a
  synthetic population.
- Model overfitting: use a pipeline, stratified holdout and two model families;
  select by ROC-AUC and report held-out metrics only.
- Report/dashboard drift: generate reports from the same JSON/CSV artifacts.
- Portal field uncertainty: log in and inspect the page before submission;
  do not submit automatically.
