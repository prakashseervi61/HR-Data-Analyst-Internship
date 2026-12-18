from __future__ import annotations

import json
from pathlib import Path

import joblib
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from sklearn.compose import ColumnTransformer
from sklearn.ensemble import RandomForestClassifier
from sklearn.impute import SimpleImputer
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import (
    ConfusionMatrixDisplay,
    RocCurveDisplay,
    accuracy_score,
    confusion_matrix,
    f1_score,
    precision_score,
    recall_score,
    roc_auc_score,
)
from sklearn.model_selection import train_test_split
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, StandardScaler

ROOT = Path(__file__).resolve().parents[1]
REPO = ROOT.parent
CSV_PATH = (
    REPO / "Week_2_Statistical_Analysis" / "data" / "analysis" / "hr_analysis_dataset.csv"
)
MODELS = ROOT / "models"
OUT = ROOT / "outputs"
FIGS = OUT / "figures"
PREDS = OUT / "predictions"
for directory in [MODELS, FIGS, PREDS]:
    directory.mkdir(parents=True, exist_ok=True)

df = pd.read_csv(CSV_PATH)
TARGET = "AttritionFlag"
NUMERIC = [
    "Age",
    "TenureMonths",
    "YearsAtCompany",
    "MonthlyIncome",
    "PerformanceRating",
    "JobSatisfaction",
    "WorkLifeBalance",
    "DistanceFromHome",
    "NumCompaniesWorked",
    "TrainingTimesLastYear",
    "EducationLevel",
    "StockOptionLevel",
    "YearsInCurrentRole",
]
CATEGORICAL = [
    "Gender",
    "Department",
    "JobRole",
    "MaritalStatus",
    "OverTime",
    "IncomeBand",
    "AgeGroup",
]
X = df[NUMERIC + CATEGORICAL].copy()
y = df[TARGET].astype(int).copy()

numeric_pipe = Pipeline(
    [
        ("imputer", SimpleImputer(strategy="median")),
        ("scaler", StandardScaler()),
    ]
)
categorical_pipe = Pipeline(
    [
        ("imputer", SimpleImputer(strategy="most_frequent")),
        ("onehot", OneHotEncoder(handle_unknown="ignore")),
    ]
)
preprocessor = ColumnTransformer(
    [
        ("num", numeric_pipe, NUMERIC),
        ("cat", categorical_pipe, CATEGORICAL),
    ]
)

X_train, X_test, y_train, y_test, idx_train, idx_test = train_test_split(
    X, y, df.index, test_size=0.25, stratify=y, random_state=42
)

candidates = {
    "Logistic Regression": LogisticRegression(
        max_iter=2000, class_weight="balanced", random_state=42
    ),
    "Random Forest": RandomForestClassifier(
        n_estimators=300,
        min_samples_leaf=3,
        class_weight="balanced_subsample",
        random_state=42,
        n_jobs=1,
    ),
}

results = {}
fitted = {}
probas = {}
for name, estimator in candidates.items():
    pipe = Pipeline([("preprocessor", preprocessor), ("model", estimator)])
    pipe.fit(X_train, y_train)
    y_pred = pipe.predict(X_test)
    y_prob = pipe.predict_proba(X_test)[:, 1]
    fitted[name] = pipe
    probas[name] = y_prob
    results[name] = {
        "accuracy": float(accuracy_score(y_test, y_pred)),
        "precision": float(precision_score(y_test, y_pred, zero_division=0)),
        "recall": float(recall_score(y_test, y_pred, zero_division=0)),
        "f1": float(f1_score(y_test, y_pred, zero_division=0)),
        "roc_auc": float(roc_auc_score(y_test, y_prob)),
        "confusion_matrix": confusion_matrix(y_test, y_pred).tolist(),
        "train_rows": int(len(X_train)),
        "test_rows": int(len(X_test)),
    }

best_name = max(results, key=lambda key: results[key]["roc_auc"])
best_pipe = fitted[best_name]
best_prob = probas[best_name]
best_pred = best_pipe.predict(X_test)

joblib.dump(best_pipe, MODELS / "attrition_model.joblib")

metadata = {
    "target": TARGET,
    "numeric_features": NUMERIC,
    "categorical_features": CATEGORICAL,
    "preprocessing": {
        "numeric": "median imputation + standardisation",
        "categorical": "most-frequent imputation + one-hot encoding (handle_unknown=ignore)",
    },
    "split": {
        "test_size": 0.25,
        "random_state": 42,
        "stratified": True,
        "train_rows": int(len(X_train)),
        "test_rows": int(len(X_test)),
        "train_events": int(y_train.sum()),
        "test_events": int(y_test.sum()),
    },
    "selected_model": best_name,
    "classes": best_pipe.named_steps["model"].classes_.tolist(),
}
(MODELS / "model_metadata.json").write_text(
    json.dumps(metadata, indent=2), encoding="utf-8"
)

pred_df = pd.DataFrame(
    {
        "EmployeeID": df.loc[idx_test, "EmployeeID"].values,
        "actual": y_test.values,
        "predicted": best_pred,
        "probability": np.round(best_prob, 6),
        "split": "test",
    }
)
pred_df.to_csv(PREDS / "attrition_test_predictions.csv", index=False)

names = list(results)
aucs = [results[name]["roc_auc"] for name in names]
f1s = [results[name]["f1"] for name in names]
xpos = np.arange(len(names))
fig, ax = plt.subplots(figsize=(8, 4.8))
ax.bar(xpos - 0.18, aucs, 0.36, label="ROC-AUC", color="#1F3864")
ax.bar(xpos + 0.18, f1s, 0.36, label="F1", color="#2A9D8F")
ax.set_xticks(xpos, names)
ax.set_ylim(0, 1.05)
ax.set_ylabel("Score")
ax.set_title("Held-out model comparison")
ax.legend()
ax.grid(axis="y", alpha=0.2)
fig.tight_layout()
fig.savefig(FIGS / "10_model_comparison.png", dpi=160)
plt.close(fig)

fig, ax = plt.subplots(figsize=(7, 6))
for name in names:
    RocCurveDisplay.from_predictions(y_test, probas[name], name=name, ax=ax)
ax.plot([0, 1], [0, 1], "k--", linewidth=1, label="Chance")
ax.set_title("ROC Curve — held-out test set")
ax.legend(loc="lower right")
fig.tight_layout()
fig.savefig(FIGS / "11_roc_curves.png", dpi=160)
plt.close(fig)

cm = confusion_matrix(y_test, best_pred)
fig, ax = plt.subplots(figsize=(6, 5))
ConfusionMatrixDisplay(cm, display_labels=["Stayed", "Left"]).plot(
    ax=ax, cmap="Blues", colorbar=False
)
ax.set_title(f"Confusion Matrix — {best_name}")
fig.tight_layout()
fig.savefig(FIGS / "12_confusion_matrix.png", dpi=160)
plt.close(fig)

feature_names = best_pipe.named_steps["preprocessor"].get_feature_names_out()
model_obj = best_pipe.named_steps["model"]
if best_name == "Logistic Regression":
    raw_importance = np.abs(model_obj.coef_[0])
else:
    raw_importance = model_obj.feature_importances_
importance = (
    pd.DataFrame({"feature": feature_names, "importance": raw_importance})
    .sort_values("importance", ascending=False)
    .head(15)
)
fig, ax = plt.subplots(figsize=(9, 7))
ax.barh(
    importance["feature"][::-1], importance["importance"][::-1], color="#2E5C9A"
)
ax.set_xlabel(
    "Absolute coefficient"
    if best_name == "Logistic Regression"
    else "Impurity importance"
)
ax.set_title(f"Top 15 features — {best_name}")
ax.grid(axis="x", alpha=0.2)
fig.tight_layout()
fig.savefig(FIGS / "13_feature_importance.png", dpi=160)
plt.close(fig)

metrics = {
    "dataset": {
        "rows": int(len(df)),
        "events": int(y.sum()),
        "non_events": int(len(y) - y.sum()),
        "features": len(NUMERIC) + len(CATEGORICAL),
        "source": str(CSV_PATH.relative_to(REPO)),
    },
    "split": metadata["split"],
    "models": results,
    "selected_model": best_name,
    "selection_criterion": "highest held-out ROC-AUC",
    "best": results[best_name],
    "figures": {
        "model_comparison": "outputs/figures/10_model_comparison.png",
        "roc_curves": "outputs/figures/11_roc_curves.png",
        "confusion_matrix": "outputs/figures/12_confusion_matrix.png",
        "feature_importance": "outputs/figures/13_feature_importance.png",
    },
    "interpretation": {
        "caveat": "Simulated HR data; held-out performance demonstrates workflow, not a production deployment.",
        "metric_choice": "ROC-AUC is primary because attrition is imbalanced; recall and F1 are reported to expose the cost of missed leavers.",
        "recommended_use": "Rank employees for retention review, not for automated employment decisions.",
    },
}
(OUT / "model_metrics.json").write_text(
    json.dumps(metrics, indent=2), encoding="utf-8"
)

print(
    f"Week 4 model selected: {best_name} "
    f"(ROC-AUC={results[best_name]['roc_auc']:.3f})"
)
print(f"Week 4 model artifacts written to {ROOT}")
