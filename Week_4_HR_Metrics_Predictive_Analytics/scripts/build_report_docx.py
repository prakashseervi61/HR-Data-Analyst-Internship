from __future__ import annotations

import json
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
REPO = ROOT.parent
REPORTS = ROOT / "reports"
REPORTS.mkdir(parents=True, exist_ok=True)

metrics = json.loads((ROOT / "outputs" / "model_metrics.json").read_text(encoding="utf-8"))
meta = json.loads((ROOT / "models" / "model_metadata.json").read_text(encoding="utf-8"))
week2 = json.loads(
    (
        REPO / "Week_2_Statistical_Analysis" / "outputs" / "analysis_stats.json"
    ).read_text(encoding="utf-8")
)
DOCX = REPORTS / "Week_4_HR_Metrics_Predictive_Analytics_Report.docx"

NAVY = RGBColor(0x1F, 0x38, 0x64)
BLUE = RGBColor(0x2E, 0x5C, 0x9A)
GREY = RGBColor(0x59, 0x59, 0x59)

doc = Document()
normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(10.5)
for name, size in [("Heading 1", 15), ("Heading 2", 12)]:
    st = doc.styles[name]
    st.font.name = "Calibri"
    st.font.size = Pt(size)
    st.font.bold = True
    st.font.color.rgb = NAVY if name == "Heading 1" else BLUE
sec = doc.sections[0]
sec.left_margin = sec.right_margin = Cm(2.0)
sec.top_margin = Cm(1.8)


def para(text="", *, bold=False, italic=False, size=None, color=None, align=None):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    if size:
        r.font.size = Pt(size)
    if color:
        r.font.color.rgb = color
    if align is not None:
        p.alignment = align
    return p


def table(headers, rows, widths=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    for i, h in enumerate(headers):
        cell = t.rows[0].cells[i]
        cell.text = ""
        run = cell.paragraphs[0].add_run(str(h))
        run.bold = True
        run.font.size = Pt(8.5)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    for row in rows:
        cells = t.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            run = cells[i].paragraphs[0].add_run(str(val))
            run.font.size = Pt(8.5)
    if widths:
        for i, width in enumerate(widths):
            t.columns[i].width = Cm(width)
            for cell in t.columns[i].cells:
                cell.width = Cm(width)
    return t


def add_fig(name, caption, width=16.0):
    path = ROOT / "outputs" / "figures" / name
    if path.exists():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run().add_picture(str(path), width=Cm(width))
        para(caption, italic=True, size=8, color=GREY)


para()
para(
    "Week 4: HR Metrics & Predictive Analytics",
    bold=True,
    size=22,
    color=NAVY,
    align=WD_ALIGN_PARAGRAPH.CENTER,
)
para(
    "Attrition Prediction Model — Preprocessing, Evaluation and HR Interpretation",
    size=12,
    color=GREY,
    align=WD_ALIGN_PARAGRAPH.CENTER,
)
para()
table(
    ["Item", "Detail"],
    [
        ("Prepared for", "Data Analytics Internship — Week 4 Task"),
        (
            "Deliverables",
            "Model script, trained model artifact, metrics JSON, figures, Word report",
        ),
        ("Data source", metrics["dataset"]["source"]),
        ("Target", "AttritionFlag (1 = left, 0 = stayed)"),
        ("Selected model", metrics["selected_model"]),
        ("Report date", "2026-12-18"),
    ],
    [4.0, 12.5],
)
para()
para(
    "This report documents a predictive model built on simulated HR data. The pipeline, "
    "evaluation and interpretation are real; the effect sizes and scores describe this "
    "synthetic dataset and must not be applied to a real workforce.",
    italic=True,
    size=9,
    color=GREY,
)
doc.add_page_break()

doc.add_heading("1. Executive Summary", level=1)
best = metrics["best"]
para(
    f"Week 4 builds a held-out attrition prediction model from the "
    f"{metrics['dataset']['rows']:,}-employee HR analysis dataset. Two model families were "
    f"compared: Logistic Regression and Random Forest. The selected model is "
    f"{metrics['selected_model']}, chosen by the highest held-out ROC-AUC of "
    f"{best['roc_auc']:.3f}. On the {metrics['split']['test_rows']}-row test set it achieved "
    f"accuracy {best['accuracy']:.3f}, precision {best['precision']:.3f}, recall "
    f"{best['recall']:.3f} and F1 {best['f1']:.3f}."
)
para(
    "The model is intended as a prioritisation aid: it ranks employees for a retention "
    "conversation. It is not an automated employment decision tool. Recall is reported "
    "alongside ROC-AUC because, with 15.6% attrition, a high accuracy can hide missed leavers."
)

doc.add_heading("2. HR Metrics Context", level=1)
para(
    "The modelling target sits within a broader HR metric set established in Weeks 1–3. "
    f"The dataset contains {week2['dataset']['rows']:,} employees across "
    f"{week2['dataset']['departments']} departments, with an attrition rate of "
    f"{week2['dataset']['attrition_rate']*100:.1f}% and an overtime rate of "
    f"{week2['dataset']['overtime_rate']*100:.1f}%. Week 2 found that overtime is associated "
    "with attrition (chi-square p < 0.001, Cramer's V = 0.15), job satisfaction is associated "
    "with attrition, and department is not. These findings motivate the feature set: workload, "
    "satisfaction, tenure, pay and role structure."
)

doc.add_heading("3. Data and Features", level=1)
para(
    f"The target is `AttritionFlag`. The model uses {metrics['dataset']['features']} features: "
    f"{len(meta['numeric_features'])} numeric and {len(meta['categorical_features'])} "
    "categorical. Identifiers, names, emails, dates and derived consistency flags are excluded "
    "to avoid leakage and non-portable inputs."
)
table(
    ["Feature group", "Features"],
    [
        ("Numeric", ", ".join(meta["numeric_features"])),
        ("Categorical", ", ".join(meta["categorical_features"])),
        (
            "Excluded",
            "EmployeeID, names, email, HireDate, ExitDate, IsActive, Attrition, derived flags",
        ),
    ],
    [3.2, 13.8],
)

doc.add_heading("4. Preprocessing", level=1)
para(
    "Preprocessing is fitted inside a scikit-learn Pipeline on the training data only, which "
    "prevents test-set information leaking into imputation, scaling or encoding. Numeric "
    "columns use median imputation followed by standardisation. Categorical columns use "
    "most-frequent imputation followed by one-hot encoding with "
    "`handle_unknown='ignore'`, so unseen categories at prediction time do not break the model."
)
para(
    "No target encoding or outcome-derived feature is used. The Week 2 `OvertimeFlag` was "
    "excluded in favour of the original `OverTime` category to avoid duplicating the same "
    "information under two names."
)

doc.add_heading("5. Train/Test Split and Model Design", level=1)
para(
    f"A stratified {int(meta['split']['test_size'] * 100)}% holdout was used with random_state "
    f"{meta['split']['random_state']}. Training rows: {meta['split']['train_rows']} "
    f"({meta['split']['train_events']} leavers). Test rows: {meta['split']['test_rows']} "
    f"({meta['split']['test_events']} leavers). Stratification preserves the attrition "
    "proportion in both sets."
)
table(
    ["Model", "Rationale", "Key settings"],
    [
        (
            "Logistic Regression",
            "Interpretable baseline; yields direction and magnitude of effects",
            "max_iter=2000, class_weight='balanced'",
        ),
        (
            "Random Forest",
            "Captures interactions and non-linear thresholds",
            "n_estimators=300, min_samples_leaf=3, balanced_subsample",
        ),
    ],
    [4.0, 7.0, 6.0],
)

doc.add_heading("6. Evaluation Metrics", level=1)
para(
    "ROC-AUC is the primary selection metric because it measures ranking quality under class "
    "imbalance. Accuracy, precision, recall and F1 are also reported. Precision answers 'of "
    "those flagged, how many actually left'; recall answers 'of those who left, how many were "
    "flagged'."
)
table(
    ["Model", "Accuracy", "Precision", "Recall", "F1", "ROC-AUC"],
    [
        [
            name,
            f"{r['accuracy']:.3f}",
            f"{r['precision']:.3f}",
            f"{r['recall']:.3f}",
            f"{r['f1']:.3f}",
            f"{r['roc_auc']:.3f}",
        ]
        for name, r in metrics["models"].items()
    ],
    [4.6, 2.2, 2.2, 2.0, 2.0, 2.2],
)
para(
    f"The selected model is {metrics['selected_model']} because it achieved the highest "
    f"ROC-AUC ({best['roc_auc']:.3f}). Its confusion matrix is "
    f"[[{best['confusion_matrix'][0][0]}, {best['confusion_matrix'][0][1]}], "
    f"[{best['confusion_matrix'][1][0]}, {best['confusion_matrix'][1][1]}]]: true negatives, "
    "false positives, false negatives and true positives respectively."
)
add_fig("10_model_comparison.png", "Figure 1 — Held-out model comparison.")
add_fig(
    "11_roc_curves.png",
    "Figure 2 — ROC Curve plots. A curve closer to the top-left corner indicates better ranking.",
)
add_fig(
    "12_confusion_matrix.png",
    "Figure 3 — Confusion Matrix for the selected model.",
)

doc.add_page_break()
doc.add_heading("7. Feature Importance", level=1)
para(
    "Importance is extracted from the fitted pipeline, so encoded category names are visible "
    "rather than hidden behind the encoder. For Logistic Regression the measure is the absolute "
    "standardised coefficient; for Random Forest it is impurity-based importance. These are "
    "model diagnostics, not causal effects."
)
add_fig("13_feature_importance.png", "Figure 4 — Top 15 encoded features by model importance.")

doc.add_heading("8. HR Recommendations", level=1)
for rec in [
    "Use model scores to prioritise retention conversations, not to make automated decisions.",
    "Pair the score with the Week 3 dashboard signals: overtime, low satisfaction and short tenure.",
    "Review false negatives regularly; missed leavers are the costly error in this use case.",
    "Retest the pipeline on real, consented HR data before operational use, and recalibrate thresholds to HR capacity.",
    "Monitor performance over time; attrition drivers can shift when policy or workforce composition changes.",
]:
    doc.add_paragraph(rec, style="List Bullet")

doc.add_heading("9. Limitations and Next Steps", level=1)
for line in [
    "The dataset is simulated. Scores demonstrate the method rather than real-world accuracy.",
    "A single stratified holdout gives one estimate; cross-validation would provide a more stable comparison.",
    "Threshold choice is not optimised here; 0.5 is the default and may not match HR intervention capacity.",
    "Feature importance is model-specific and does not establish causation.",
    "Next steps: k-fold cross-validation, threshold tuning against recall targets, calibration curves, and a pilot using real consented data with appropriate governance.",
]:
    doc.add_paragraph(line, style="List Bullet")

doc.add_heading("10. Reproducibility and Deliverables", level=1)
para("Run from the Week 4 folder to rebuild every output:")
for cmd in [
    "python scripts/train_attrition_model.py",
    "python scripts/build_report_docx.py",
    "python tests/check_model_outputs.py",
    "python tests/check_report.py",
]:
    p = doc.add_paragraph()
    r = p.add_run(cmd)
    r.font.name = "Consolas"
    r.font.size = Pt(8.5)
table(
    ["File", "Purpose"],
    [
        (
            "scripts/train_attrition_model.py",
            "Preprocessing, training, evaluation and figure generation",
        ),
        ("models/attrition_model.joblib", "Fitted best pipeline"),
        ("models/model_metadata.json", "Features, split and preprocessing metadata"),
        ("outputs/model_metrics.json", "All evaluation metrics and figure paths"),
        (
            "outputs/predictions/attrition_test_predictions.csv",
            "Held-out predictions and probabilities",
        ),
        (
            "outputs/figures/*.png",
            "Model comparison, ROC, confusion matrix, feature importance",
        ),
        ("reports/Week_4_Model_Description.txt", "200+ word portal description"),
    ],
    [7.2, 9.8],
)
para()
para(
    "End of report. All numbers are generated from the committed model metrics JSON.",
    italic=True,
    size=8,
    color=GREY,
)

doc.save(DOCX)
print(f"Week 4 Word report written to {DOCX}")
