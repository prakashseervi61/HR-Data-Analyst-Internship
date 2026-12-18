# Week 3 — Data Visualization & Reporting

Interactive and static HR dashboards with a Word report explaining visual design, metric definitions, interpretations, legends, labels, annotations and recommendations.

## Deliverables

| File | Purpose |
|---|---|
| `outputs/dashboard/hr_workforce_dashboard.html` | Self-contained interactive Plotly dashboard |
| `outputs/dashboard/hr_workforce_dashboard_static.png` | Static dashboard for Word/GitHub |
| `outputs/dashboard/dashboard_metrics.csv` | Machine-readable KPI table |
| `outputs/dashboard/dashboard_spec.json` | Chart titles, legends and annotations |
| `reports/Week_3_HR_Dashboard_Report.docx` | Word-only analytical report |
| `reports/Week_3_Dashboard_Description.txt` | 200+ word portal description |

## Quick start

```bash
cd Week_3_Data_Visualization_Reporting
pip install -r requirements.txt
python run_all.py
```

All figures are generated from `../Week_2_Statistical_Analysis/outputs/analysis_stats.json` and `../Week_2_Statistical_Analysis/data/analysis/hr_analysis_dataset.csv`. The dataset is simulated; the methods are real and reproducible.
