"""
run_analysis.py
===============
Week 2 - Statistical Analysis & Trend Identification
----------------------------------------------------
Performs the full statistical analysis on the Week 1 cleaned HR dataset:

    * descriptive statistics (central tendency, dispersion, distribution shape)
    * normality diagnostics
    * correlation analysis (Pearson + Spearman, CIs, BH correction)
    * group comparisons (Welch t / Mann-Whitney, one-way ANOVA + Tukey HSD)
    * categorical association (chi-square, Cramer's V, standardised residuals)
    * logistic regression of attrition (odds ratios, VIF, discrimination)
    * power analysis (achieved power + sensitivity)
    * outlier / anomaly detection
    * figures (PNG), an Excel workbook of raw outputs, and JSON for the reports

Run
    python scripts/run_analysis.py

Outputs
    outputs/Week_2_Statistical_Outputs.xlsx
    outputs/analysis_stats.json
    outputs/analysis_log.md
    outputs/figures/*.png
"""

from __future__ import annotations

import json
import math
from itertools import combinations
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import statsmodels.api as sm
from scipy import stats
from statsmodels.stats.multitest import multipletests
from statsmodels.stats.oneway import anova_oneway
from statsmodels.stats.outliers_influence import variance_inflation_factor
from statsmodels.stats.power import FTestAnovaPower, TTestIndPower

# ---------------------------------------------------------------------------
# Paths & constants
# ---------------------------------------------------------------------------
PROJECT_ROOT = Path(__file__).resolve().parents[1]
DATA_PATH = PROJECT_ROOT / "data" / "analysis" / "hr_analysis_dataset.csv"
OUT_DIR = PROJECT_ROOT / "outputs"
FIG_DIR = OUT_DIR / "figures"
OUT_DIR.mkdir(parents=True, exist_ok=True)
FIG_DIR.mkdir(parents=True, exist_ok=True)

XLSX_PATH = OUT_DIR / "Week_2_Statistical_Outputs.xlsx"
JSON_PATH = OUT_DIR / "analysis_stats.json"
LOG_PATH = OUT_DIR / "analysis_log.md"

ALPHA = 0.05

NAVY = "#1F3864"
BLUE = "#2E5C9A"
ORANGE = "#E07B39"
GREEN = "#2E8B57"
RED = "#B00020"
GREY = "#8A94A6"

plt.rcParams.update({
    "figure.dpi": 110,
    "savefig.dpi": 200,
    "font.size": 9,
    "axes.titlesize": 11,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.5,
    "axes.edgecolor": "#C7D0DD",
    "axes.grid": True,
    "grid.color": "#E6EAF0",
    "grid.linewidth": 0.7,
    "figure.facecolor": "white",
    "savefig.facecolor": "white",
})

rng = np.random.default_rng(7)
LOG: list[str] = []


def note(msg: str) -> None:
    LOG.append(msg)
    print(msg)


def rnd(x, digits: int = 4):
    """Round, but keep None for missing values."""
    if x is None:
        return None
    try:
        if pd.isna(x):
            return None
    except Exception:
        pass
    return round(float(x), digits)


def p_text(p: float) -> str:
    if p < 0.001:
        return "p < 0.001"
    return f"p = {p:.3f}"


# ---------------------------------------------------------------------------
# 1. Load data
# ---------------------------------------------------------------------------
df = pd.read_csv(DATA_PATH)
note(f"Loaded analysis dataset: {df.shape[0]:,} rows x {df.shape[1]} columns from {DATA_PATH.name}")
note(f"Attrition rate {df['AttritionFlag'].mean():.1%} | Overtime rate {df['OvertimeFlag'].mean():.1%}")

numeric_cols = [
    "Age", "TenureMonths", "YearsAtCompany", "MonthlyIncome", "PerformanceRating",
    "JobSatisfaction", "WorkLifeBalance", "DistanceFromHome", "NumCompaniesWorked",
    "TrainingTimesLastYear", "EducationLevel", "StockOptionLevel",
]
categorical_cols = ["Gender", "Department", "Attrition", "OverTime", "MaritalStatus",
                    "IncomeBand", "AgeGroup"]

# ---------------------------------------------------------------------------
# 2. Descriptive statistics
# ---------------------------------------------------------------------------
desc_numeric: dict[str, dict] = {}
for col in numeric_cols:
    s = df[col].astype(float)
    n = int(s.count())
    mean = s.mean()
    median = s.median()
    std = s.std(ddof=1)
    q1, q3 = s.quantile([0.25, 0.75])
    ci_low, ci_high = stats.t.interval(0.95, n - 1, loc=mean, scale=stats.sem(s))
    desc_numeric[col] = {
        "n": n,
        "mean": rnd(mean, 2),
        "median": rnd(median, 2),
        "mode": rnd(s.mode().iloc[0], 2),
        "std": rnd(std, 2),
        "variance": rnd(s.var(ddof=1), 2),
        "min": rnd(s.min(), 2),
        "q1": rnd(q1, 2),
        "q3": rnd(q3, 2),
        "iqr": rnd(q3 - q1, 2),
        "max": rnd(s.max(), 2),
        "cv": rnd(std / mean, 3) if mean else None,
        "skew": rnd(stats.skew(s), 3),
        "kurtosis": rnd(stats.kurtosis(s), 3),
        "sem": rnd(stats.sem(s), 2),
        "ci95_low": rnd(ci_low, 2),
        "ci95_high": rnd(ci_high, 2),
    }
note(f"Computed descriptive statistics for {len(numeric_cols)} numeric variables.")

desc_categorical: dict[str, dict] = {}
cat_table_rows = []
for col in categorical_cols:
    vc = df[col].value_counts(dropna=False)
    total = int(vc.sum())
    desc_categorical[col] = {
        str(k): {"count": int(v), "share": rnd(v / total, 4)} for k, v in vc.items()
    }
    for k, v in vc.items():
        cat_table_rows.append({"attribute": col, "value": str(k),
                               "count": int(v), "share": rnd(v / total, 4)})
note(f"Computed frequency distributions for {len(categorical_cols)} categorical variables.")

# ---------------------------------------------------------------------------
# 3. Normality diagnostics
# ---------------------------------------------------------------------------
normality: dict[str, dict] = {}
normality_rows = []
for col in numeric_cols:
    s = df[col].astype(float)
    stat, p = stats.normaltest(s)
    interpretation = "consistent with normal" if p >= ALPHA else "not normal"
    normality[col] = {
        "statistic": rnd(stat, 3), "p": rnd(p, 6),
        "skew": rnd(stats.skew(s), 3), "kurtosis": rnd(stats.kurtosis(s), 3),
        "interpretation": interpretation,
    }
    normality_rows.append({"variable": col, "dagostino_stat": rnd(stat, 3),
                           "p_value": rnd(p, 6), "skew": rnd(stats.skew(s), 3),
                           "kurtosis": rnd(stats.kurtosis(s), 3),
                           "interpretation": interpretation})
note("Ran D'Agostino-Pearson normality tests (alpha = 0.05).")

# ---------------------------------------------------------------------------
# 4. Correlation analysis
# ---------------------------------------------------------------------------
pearson_r = df[numeric_cols].corr(method="pearson")
spearman_r = df[numeric_cols].corr(method="spearman")
pearson_p = pd.DataFrame(np.ones((len(numeric_cols), len(numeric_cols))),
                         index=numeric_cols, columns=numeric_cols)
spearman_p = pearson_p.copy()
for a, b in combinations(numeric_cols, 2):
    rp, pp = stats.pearsonr(df[a], df[b])
    rs, ps = stats.spearmanr(df[a], df[b])
    pearson_p.loc[a, b] = pearson_p.loc[b, a] = pp
    spearman_p.loc[a, b] = spearman_p.loc[b, a] = ps


def fisher_ci(r: float, n: int) -> tuple[float, float]:
    z = np.arctanh(r)
    se = 1 / math.sqrt(max(n - 3, 1))
    return float(np.tanh(z - 1.96 * se)), float(np.tanh(z + 1.96 * se))


key_pairs = [
    ("PerformanceRating", "JobSatisfaction"),
    ("PerformanceRating", "WorkLifeBalance"),
    ("PerformanceRating", "TrainingTimesLastYear"),
    ("PerformanceRating", "MonthlyIncome"),
    ("JobSatisfaction", "WorkLifeBalance"),
    ("JobSatisfaction", "MonthlyIncome"),
    ("MonthlyIncome", "TenureMonths"),
    ("MonthlyIncome", "YearsAtCompany"),
    ("MonthlyIncome", "EducationLevel"),
    ("MonthlyIncome", "DistanceFromHome"),
    ("TenureMonths", "Age"),
]
key_rows = []
for a, b in key_pairs:
    r, p = stats.pearsonr(df[a], df[b])
    rho, p_rho = stats.spearmanr(df[a], df[b])
    lo, hi = fisher_ci(r, len(df))
    key_rows.append({
        "var1": a, "var2": b, "pearson_r": rnd(r, 3), "p_value": rnd(p, 6),
        "ci95_low": rnd(lo, 3), "ci95_high": rnd(hi, 3),
        "spearman_rho": rnd(rho, 3), "spearman_p": rnd(p_rho, 6),
    })
bh_corr = multipletests([row["p_value"] for row in key_rows], method="fdr_bh")[1]
for row, p_adj in zip(key_rows, bh_corr):
    row["p_adj_bh"] = rnd(p_adj, 6)
    row["significant"] = bool(p_adj < ALPHA)
note(f"Correlated {len(numeric_cols)} numeric variables; {len(key_pairs)} key pairs tested with BH correction.")

# ---------------------------------------------------------------------------
# 5. Group comparisons
# ---------------------------------------------------------------------------
group_rows: list[dict] = []


def cohens_d(a: np.ndarray, b: np.ndarray) -> float:
    n1, n2 = len(a), len(b)
    pooled = math.sqrt(((n1 - 1) * np.var(a, ddof=1) + (n2 - 1) * np.var(b, ddof=1))
                       / (n1 + n2 - 2))
    return float((np.mean(a) - np.mean(b)) / pooled) if pooled else float("nan")


def two_group_test(name: str, col: str, mask_a, mask_b, label_a: str, label_b: str,
                   alternative: str = "two-sided") -> None:
    a = df.loc[mask_a, col].astype(float).to_numpy()
    b = df.loc[mask_b, col].astype(float).to_numpy()
    t, p_t = stats.ttest_ind(a, b, equal_var=False)  # Welch
    u, p_u = stats.mannwhitneyu(a, b, alternative=alternative)
    d = cohens_d(a, b)
    row = {
        "test": name,
        "groups": f"{label_a} vs {label_b}",
        "n_a": len(a), "n_b": len(b),
        "mean_a": rnd(np.mean(a), 2), "mean_b": rnd(np.mean(b), 2),
        "difference": rnd(np.mean(a) - np.mean(b), 2),
        "welch_t": rnd(t, 3), "p_welch": rnd(p_t, 6),
        "mannwhitney_u": rnd(u, 1), "p_mannwhitney": rnd(p_u, 6),
        "cohens_d": rnd(d, 3),
        "effect_magnitude": ("negligible" if abs(d) < 0.2 else
                             "small" if abs(d) < 0.5 else
                             "medium" if abs(d) < 0.8 else "large"),
    }
    group_rows.append(row)
    note(f"{name}: Welch t={t:.2f}, {p_text(p_t)}, d={d:.2f}")


mask_ot = df["OvertimeFlag"] == 1
mask_not_ot = df["OvertimeFlag"] == 0
mask_male = df["Gender"] == "Male"
mask_female = df["Gender"] == "Female"

two_group_test("Satisfaction by overtime", "JobSatisfaction", mask_ot, mask_not_ot,
               "Overtime", "No overtime")
two_group_test("Income by overtime", "MonthlyIncome", mask_ot, mask_not_ot,
               "Overtime", "No overtime")
two_group_test("Performance by gender", "PerformanceRating", mask_male, mask_female,
               "Male", "Female")
two_group_test("Income by gender", "MonthlyIncome", mask_male, mask_female,
               "Male", "Female")
two_group_test("Work-life balance by overtime", "WorkLifeBalance", mask_ot, mask_not_ot,
               "Overtime", "No overtime")


def one_way(name: str, col: str, group_col: str, posthoc: bool = True) -> dict:
    grouped = [(str(g), sub[col].astype(float).to_numpy())
               for g, sub in df.groupby(group_col) if len(sub) > 1]
    labels = [g[0] for g in grouped]
    groups = [g[1] for g in grouped]
    f, p = stats.f_oneway(*groups)
    grand = np.concatenate(groups)
    ss_total = float(((grand - grand.mean()) ** 2).sum())
    ss_between = float(sum(len(g) * (g.mean() - grand.mean()) ** 2 for g in groups))
    eta2 = ss_between / ss_total if ss_total else float("nan")
    lev_w, lev_p = stats.levene(*groups, center="median")
    kw_h, kw_p = stats.kruskal(*groups)
    try:
        welch = anova_oneway(groups, use_var="unequal", welch_correction=True)
        welch_p = float(welch.pvalue)
    except Exception:
        welch_p = None

    result = {
        "test": name, "variable": col, "grouping": group_col,
        "k_groups": len(groups), "n": int(len(grand)),
        "f_statistic": rnd(f, 3), "p_value": rnd(p, 6),
        "eta_squared": rnd(eta2, 4),
        "levene_stat": rnd(lev_w, 3), "levene_p": rnd(lev_p, 6),
        "welch_anova_p": rnd(welch_p, 6),
        "kruskal_wallis_h": rnd(kw_h, 3), "kruskal_p": rnd(kw_p, 6),
        "group_means": {g: rnd(v.mean(), 2) for g, v in grouped},
    }

    if posthoc and len(groups) > 2:
        tukey = stats.tukey_hsd(*groups)
        pmat = tukey.pvalue
        pairs = []
        for i, j in combinations(range(len(groups)), 2):
            diff = groups[i].mean() - groups[j].mean()
            pairs.append({
                "group_a": labels[i], "group_b": labels[j],
                "mean_a": rnd(groups[i].mean(), 2),
                "mean_b": rnd(groups[j].mean(), 2),
                "mean_difference": rnd(diff, 2),
                "p_tukey": rnd(pmat[i, j], 6),
                "significant": bool(pmat[i, j] < ALPHA),
            })
        result["posthoc"] = sorted(pairs, key=lambda x: x["p_tukey"])
    group_rows.append({**result, "cohens_d": None, "effect_magnitude": (
        "negligible" if eta2 < 0.01 else "small" if eta2 < 0.06 else
        "medium" if eta2 < 0.14 else "large")})
    note(f"{name}: F({len(groups)-1},{len(grand)-len(groups)})={f:.2f}, {p_text(p)}, eta2={eta2:.3f}")
    return result


anova_dept = one_way("Income by department", "MonthlyIncome", "Department")
anova_edu = one_way("Performance by education level", "PerformanceRating", "EducationLevel")
anova_sat_dept = one_way("Satisfaction by department", "JobSatisfaction", "Department",
                         posthoc=False)

# ---------------------------------------------------------------------------
# 6. Chi-square tests of independence
# ---------------------------------------------------------------------------
chi_results: dict[str, dict] = {}
residual_tables: dict[str, pd.DataFrame] = {}


def chi_square(name: str, row_col: str, target_col: str) -> dict:
    table = pd.crosstab(df[row_col], df[target_col])
    chi2, p, dof, expected = stats.chi2_contingency(table)
    n = int(table.to_numpy().sum())
    cramers_v = math.sqrt(chi2 / (n * (min(table.shape) - 1))) if min(table.shape) > 1 else 0
    std_resid = pd.DataFrame(
        (table - expected) / np.sqrt(expected), index=table.index, columns=table.columns
    )
    residual_tables[f"{row_col}_x_{target_col}"] = std_resid
    result = {
        "test": name, "rows": row_col, "columns": target_col,
        "chi2": rnd(chi2, 3), "dof": int(dof), "p_value": rnd(p, 6),
        "cramers_v": rnd(cramers_v, 3),
        "effect_magnitude": ("negligible" if cramers_v < 0.1 else
                             "small" if cramers_v < 0.3 else
                             "medium" if cramers_v < 0.5 else "large"),
        "min_expected": rnd(float(expected.min()), 2),
        "n": n,
        "counts": {str(k): v for k, v in table.to_dict("index").items()},
    }
    chi_results[f"{row_col}_x_{target_col}"] = result
    note(f"{name}: chi2={chi2:.2f}, df={dof}, {p_text(p)}, Cramer's V={cramers_v:.3f}")
    return result


chi_ot = chi_square("Attrition by overtime", "OverTime", "Attrition")
chi_dept = chi_square("Attrition by department", "Department", "Attrition")
chi_sat = chi_square("Attrition by job satisfaction", "JobSatisfaction", "Attrition")

# ---------------------------------------------------------------------------
# 7. Logistic regression of attrition
# ---------------------------------------------------------------------------
df["Income10k"] = df["MonthlyIncome"] / 10_000
predictors = ["OvertimeFlag", "JobSatisfaction", "WorkLifeBalance", "YearsAtCompany",
              "Income10k", "DistanceFromHome", "PerformanceRating"]
X = sm.add_constant(df[predictors].astype(float))
y = df["AttritionFlag"].astype(int)
model = sm.Logit(y, X).fit(disp=0, maxiter=300)
probs = model.predict(X)

coef = model.params
ci = model.conf_int()
or_vals = np.exp(coef)
or_ci = np.exp(ci)

logistic_rows = []
for name in coef.index:
    logistic_rows.append({
        "term": name,
        "coefficient": rnd(coef[name], 4),
        "std_error": rnd(model.bse[name], 4),
        "z": rnd(model.tvalues[name], 3),
        "p_value": rnd(model.pvalues[name], 6),
        "odds_ratio": rnd(or_vals[name], 3),
        "or_ci_low": rnd(or_ci.loc[name, 0], 3),
        "or_ci_high": rnd(or_ci.loc[name, 1], 3),
    })

# Model performance metrics
from scipy.stats import norm, rankdata
n_pos = int(y.sum())
n_neg = int(len(y) - n_pos)
ranks = rankdata(probs)
auc = (ranks[y == 1].sum() - n_pos * (n_pos + 1) / 2) / (n_pos * n_neg)
pred_class = (probs >= 0.5).astype(int)
tp = int(((pred_class == 1) & (y == 1)).sum())
tn = int(((pred_class == 0) & (y == 0)).sum())
fp = int(((pred_class == 1) & (y == 0)).sum())
fn = int(((pred_class == 0) & (y == 1)).sum())
accuracy = (tp + tn) / len(y)
precision = tp / (tp + fp) if (tp + fp) else 0
recall = tp / (tp + fn) if (tp + fn) else 0

# Multicollinearity
vif_rows = []
for i, name in enumerate(X.columns):
    if name == "const":
        continue
    vif_rows.append({"term": name, "vif": rnd(variance_inflation_factor(X.to_numpy(), i), 2)})

logistic = {
    "n": int(len(y)), "events": n_pos, "non_events": n_neg,
    "events_per_predictor": rnd(n_pos / len(predictors), 1),
    "pseudo_r2_mcfadden": rnd(model.prsquared, 4),
    "llr_p_value": rnd(model.llr_pvalue, 8),
    "aic": rnd(model.aic, 2),
    "bic": rnd(model.bic, 2),
    "auc": rnd(auc, 4),
    "accuracy": rnd(accuracy, 4),
    "precision": rnd(precision, 4),
    "recall": rnd(recall, 4),
    "confusion": {"tp": tp, "tn": tn, "fp": fp, "fn": fn},
    "terms": logistic_rows,
    "vif": vif_rows,
    "max_vif": rnd(max(v["vif"] for v in vif_rows), 2),
}
note(f"Logistic attrition model: pseudo-R2={model.prsquared:.3f}, LLR {p_text(model.llr_pvalue)}, AUC={auc:.3f}")

# ---------------------------------------------------------------------------
# 8. Multiple-testing correction across headline hypothesis tests
# ---------------------------------------------------------------------------
headline: list[dict] = []


def add_hypothesis(code: str, statement: str, test: str, stat, p: float,
                   effect_name: str, effect_value, direction: str) -> None:
    headline.append({
        "code": code, "hypothesis": statement, "test": test,
        "statistic": rnd(stat, 3), "p_value": rnd(p, 8),
        "effect_size_name": effect_name, "effect_size": rnd(effect_value, 3),
        "direction": direction,
    })


sat_ot = next(r for r in group_rows if r["test"] == "Satisfaction by overtime")
inc_ot = next(r for r in group_rows if r["test"] == "Income by overtime")
perf_gender = next(r for r in group_rows if r["test"] == "Performance by gender")
inc_gender = next(r for r in group_rows if r["test"] == "Income by gender")
corr_perf_sat = next(r for r in key_rows
                     if {r["var1"], r["var2"]} == {"PerformanceRating", "JobSatisfaction"})
corr_inc_ten = next(r for r in key_rows
                    if {r["var1"], r["var2"]} == {"MonthlyIncome", "TenureMonths"})
corr_inc_edu = next(r for r in key_rows
                    if {r["var1"], r["var2"]} == {"MonthlyIncome", "EducationLevel"})

add_hypothesis(
    "H1", "Attrition is associated with overtime", "Chi-square test of independence",
    chi_ot["chi2"], chi_ot["p_value"], "Cramer's V", chi_ot["cramers_v"],
    "Overtime group has a higher attrition rate",
)
add_hypothesis(
    "H2", "Mean income differs across departments", "One-way ANOVA",
    anova_dept["f_statistic"], anova_dept["p_value"], "Eta squared",
    anova_dept["eta_squared"], "Department means are not all equal",
)
add_hypothesis(
    "H3", "Performance is correlated with job satisfaction", "Pearson correlation",
    corr_perf_sat["pearson_r"], corr_perf_sat["p_value"], "Pearson r",
    corr_perf_sat["pearson_r"], "Positive association",
)
add_hypothesis(
    "H4", "Income is correlated with tenure", "Pearson correlation",
    corr_inc_ten["pearson_r"], corr_inc_ten["p_value"], "Pearson r",
    corr_inc_ten["pearson_r"], "Positive association",
)
add_hypothesis(
    "H5", "Job satisfaction differs by overtime status", "Welch t-test",
    sat_ot["welch_t"], sat_ot["p_welch"], "Cohen's d", sat_ot["cohens_d"],
    "Overtime group has lower satisfaction",
)
add_hypothesis(
    "H6", "Performance differs by gender", "Welch t-test",
    perf_gender["welch_t"], perf_gender["p_welch"], "Cohen's d",
    perf_gender["cohens_d"], "Male vs Female difference",
)
add_hypothesis(
    "H7", "Attrition is explained by overtime, satisfaction, tenure and pay",
    "Logistic regression (likelihood-ratio)", model.llr, model.llr_pvalue,
    "McFadden pseudo-R2", model.prsquared, "Model better than intercept-only",
)
add_hypothesis(
    "H8", "Income is correlated with education level", "Pearson correlation",
    corr_inc_edu["pearson_r"], corr_inc_edu["p_value"], "Pearson r",
    corr_inc_edu["pearson_r"], "No meaningful association expected",
)

bh_head = multipletests([h["p_value"] for h in headline], method="fdr_bh")[1]
for h, p_adj in zip(headline, bh_head):
    h["p_adj_bh"] = rnd(p_adj, 8)
    h["decision"] = "Reject H0" if p_adj < ALPHA else "Fail to reject H0"
note(f"Applied Benjamini-Hochberg correction across {len(headline)} headline tests.")

# ---------------------------------------------------------------------------
# 9. Power analysis
# ---------------------------------------------------------------------------
t_power = TTestIndPower()
f_power = FTestAnovaPower()


def t_power_for(row: dict) -> dict:
    d = abs(row["cohens_d"])
    n1, n2 = row["n_a"], row["n_b"]
    achieved = t_power.power(effect_size=d, nobs1=n1, ratio=n2 / n1, alpha=ALPHA)
    mde = t_power.solve_power(power=0.8, nobs1=n1, ratio=n2 / n1, alpha=ALPHA)
    return {
        "test": row["test"], "n1": n1, "n2": n2, "effect_size_d": rnd(d, 3),
        "achieved_power": rnd(achieved, 3), "min_detectable_d_80pct": rnd(mde, 3),
    }


def corr_power(r: float, n: int) -> float:
    z = np.arctanh(abs(r)) * math.sqrt(n - 3)
    zcrit = norm.ppf(1 - ALPHA / 2)
    return float(norm.cdf(-zcrit - z) + 1 - norm.cdf(zcrit - z))


power_t = [t_power_for(r) for r in [sat_ot, inc_ot, perf_gender, inc_gender]]

anova_power_rows = []
for res in [anova_dept, anova_edu]:
    eta2 = res["eta_squared"]
    f_eff = math.sqrt(eta2 / (1 - eta2)) if eta2 < 1 else float("inf")
    achieved = f_power.power(effect_size=f_eff, nobs=res["n"], alpha=ALPHA,
                             k_groups=res["k_groups"])
    anova_power_rows.append({
        "test": res["test"], "n": res["n"], "k_groups": res["k_groups"],
        "eta_squared": rnd(eta2, 4), "cohens_f": rnd(f_eff, 3),
        "achieved_power": rnd(achieved, 3),
    })

corr_power_rows = []
for row in [corr_perf_sat, corr_inc_ten, corr_inc_edu]:
    corr_power_rows.append({
        "test": f"{row['var1']} vs {row['var2']}", "n": len(df),
        "pearson_r": row["pearson_r"], "achieved_power": rnd(corr_power(row["pearson_r"], len(df)), 3),
    })

apriori_n = t_power.solve_power(effect_size=0.5, power=0.8, alpha=ALPHA, ratio=1)
power = {
    "alpha": ALPHA,
    "apriori_n_per_group_d0.5_power80": rnd(apriori_n, 1),
    "two_group": power_t,
    "anova": anova_power_rows,
    "correlation": corr_power_rows,
    "logistic_epv": logistic["events_per_predictor"],
    "logistic_note": ("Events per predictor >= 10 is the common rule of thumb; "
                      f"observed EPV = {logistic['events_per_predictor']}."),
}
note(f"Power analysis: a-priori n per group for d=0.5 at 80% power = {apriori_n:.0f}.")

# ---------------------------------------------------------------------------
# 10. Outlier / anomaly detection
# ---------------------------------------------------------------------------
outlier_rows = []
outlier_records: dict[str, dict] = {}
for col in numeric_cols:
    s = df[col].astype(float)
    q1, q3 = s.quantile([0.25, 0.75])
    iqr = q3 - q1
    low, high = q1 - 1.5 * iqr, q3 + 1.5 * iqr
    iqr_out = int(((s < low) | (s > high)).sum())
    z = (s - s.mean()) / s.std(ddof=1)
    z_out = int((z.abs() > 3).sum())
    outlier_rows.append({"variable": col, "iqr_lower": rnd(low, 2), "iqr_upper": rnd(high, 2),
                         "iqr_outliers": iqr_out, "zscore_outliers": z_out})
    outlier_records[col] = {"iqr_lower": rnd(low, 2), "iqr_upper": rnd(high, 2),
                            "iqr_outliers": iqr_out, "zscore_outliers": z_out}

income_outliers = df.loc[
    (df["MonthlyIncome"] < outlier_records["MonthlyIncome"]["iqr_lower"])
    | (df["MonthlyIncome"] > outlier_records["MonthlyIncome"]["iqr_upper"]),
    ["EmployeeID", "Department", "JobRole", "MonthlyIncome", "YearsAtCompany",
     "PerformanceRating", "Attrition"],
].sort_values("MonthlyIncome", ascending=False)
note(f"Outlier scan: {int(income_outliers.shape[0])} income outliers (1.5xIQR rule).")

# ---------------------------------------------------------------------------
# 11. Figures
# ---------------------------------------------------------------------------
figures: dict[str, str] = {}


def save_fig(fig, name: str) -> None:
    path = FIG_DIR / name
    fig.tight_layout()
    fig.savefig(path)
    plt.close(fig)
    figures[name.replace(".png", "")] = str(path)


# 11.1 Income distribution
fig, ax = plt.subplots(figsize=(8, 4.6))
ax.hist(df["MonthlyIncome"], bins=34, color=BLUE, edgecolor="white", alpha=0.85)
mean_i, med_i = df["MonthlyIncome"].mean(), df["MonthlyIncome"].median()
ax.axvline(mean_i, color=ORANGE, lw=2, label=f"Mean {mean_i:,.0f}")
ax.axvline(med_i, color=NAVY, lw=2, ls="--", label=f"Median {med_i:,.0f}")
ax.set_title("Distribution of monthly income")
ax.set_xlabel("Monthly income")
ax.set_ylabel("Employees")
ax.legend(frameon=False)
ax.text(0.98, 0.95, f"Skew = {df['MonthlyIncome'].skew():.2f}", transform=ax.transAxes,
        ha="right", va="top", fontsize=9, color=GREY)
save_fig(fig, "01_income_distribution.png")

# 11.2 Income by department
dept_order = df.groupby("Department")["MonthlyIncome"].median().sort_values().index
fig, ax = plt.subplots(figsize=(9, 4.8))
data = [df.loc[df["Department"] == d, "MonthlyIncome"].to_numpy() for d in dept_order]
bp = ax.boxplot(data, vert=False, patch_artist=True, tick_labels=dept_order, widths=0.6)
for patch in bp["boxes"]:
    patch.set_facecolor("#AFC3E3")
    patch.set_edgecolor(NAVY)
for element in ["whiskers", "caps", "medians"]:
    for line in bp[element]:
        line.set_color(NAVY)
ax.set_title("Monthly income by department")
ax.set_xlabel("Monthly income")
ax.set_ylabel("")
save_fig(fig, "02_income_by_department.png")

# 11.3 Attrition rate by department
dept_attr = df.groupby("Department")["AttritionFlag"].agg(["mean", "count"]).sort_values("mean")
fig, ax = plt.subplots(figsize=(9, 4.5))
bars = ax.barh(dept_attr.index, dept_attr["mean"] * 100, color=BLUE, alpha=0.9)
for bar, (idx, row) in zip(bars, dept_attr.iterrows()):
    ax.text(bar.get_width() + 0.4, bar.get_y() + bar.get_height() / 2,
            f"{row['mean']*100:.1f}%  (n={int(row['count'])})", va="center", fontsize=8.5)
ax.set_title("Attrition rate by department")
ax.set_xlabel("Attrition rate (%)")
ax.set_xlim(0, dept_attr["mean"].max() * 100 + 6)
save_fig(fig, "03_attrition_by_department.png")

# 11.4 Attrition by overtime
ot_summary = df.groupby("OverTime")["AttritionFlag"].agg(["mean", "count"]).reindex(["No", "Yes"])
fig, ax = plt.subplots(figsize=(6.5, 4.4))
colors = [GREY, ORANGE]
bars = ax.bar(ot_summary.index, ot_summary["mean"] * 100, color=colors, width=0.55)
for bar, (idx, row) in zip(bars, ot_summary.iterrows()):
    ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 0.8,
            f"{row['mean']*100:.1f}%\n(n={int(row['count'])})", ha="center", fontsize=9)
ax.set_title("Attrition rate by overtime status")
ax.set_xlabel("Works overtime")
ax.set_ylabel("Attrition rate (%)")
ax.set_ylim(0, ot_summary["mean"].max() * 100 + 8)
ax.text(0.98, 0.95, f"Chi-square {p_text(chi_ot['p_value'])}", transform=ax.transAxes,
        ha="right", va="top", fontsize=9, color=GREY)
save_fig(fig, "04_attrition_by_overtime.png")

# 11.5 Performance vs satisfaction (jittered)
fig, ax = plt.subplots(figsize=(7.6, 4.8))
jitter = rng.normal(0, 0.08, len(df))
ax.scatter(df["JobSatisfaction"] + jitter, df["PerformanceRating"],
           s=18, color=BLUE, alpha=0.35, edgecolors="none")
slope, intercept = np.polyfit(df["JobSatisfaction"], df["PerformanceRating"], 1)
xs = np.linspace(1, 4, 50)
ax.plot(xs, intercept + slope * xs, color=ORANGE, lw=2.2, label="OLS fit")
ax.set_xticks([1, 2, 3, 4])
ax.set_yticks([1, 2, 3, 4, 5])
ax.set_title("Performance rating vs job satisfaction")
ax.set_xlabel("Job satisfaction (1-4)")
ax.set_ylabel("Performance rating (1-5)")
ax.legend(frameon=False, loc="upper left")
ax.text(0.98, 0.05,
        f"r = {corr_perf_sat['pearson_r']:.2f}, {p_text(corr_perf_sat['p_value'])}",
        transform=ax.transAxes, ha="right", fontsize=9, color=GREY)
save_fig(fig, "05_performance_vs_satisfaction.png")

# 11.6 Income vs tenure, split by attrition
fig, ax = plt.subplots(figsize=(8, 4.8))
for flag, color, label in [(0, BLUE, "Stayed"), (1, ORANGE, "Left")]:
    sub = df[df["AttritionFlag"] == flag]
    ax.scatter(sub["TenureMonths"], sub["MonthlyIncome"], s=18, alpha=0.45,
               color=color, label=label, edgecolors="none")
slope, intercept = np.polyfit(df["TenureMonths"], df["MonthlyIncome"], 1)
xs = np.linspace(df["TenureMonths"].min(), df["TenureMonths"].max(), 50)
ax.plot(xs, intercept + slope * xs, color=NAVY, lw=2, label="OLS fit")
ax.set_title("Income vs tenure")
ax.set_xlabel("Tenure (months)")
ax.set_ylabel("Monthly income")
ax.legend(frameon=False)
ax.text(0.98, 0.05,
        f"r = {corr_inc_ten['pearson_r']:.2f}, {p_text(corr_inc_ten['p_value'])}",
        transform=ax.transAxes, ha="right", fontsize=9, color=GREY)
save_fig(fig, "06_income_vs_tenure.png")

# 11.7 Spearman correlation heatmap
heat_vars = ["Age", "TenureMonths", "YearsAtCompany", "MonthlyIncome", "PerformanceRating",
             "JobSatisfaction", "WorkLifeBalance", "DistanceFromHome",
             "TrainingTimesLastYear", "EducationLevel"]
corr_mat = df[heat_vars].corr(method="spearman")
fig, ax = plt.subplots(figsize=(9, 7.2))
im = ax.imshow(corr_mat, cmap="coolwarm", vmin=-1, vmax=1)
ax.set_xticks(range(len(heat_vars)))
ax.set_yticks(range(len(heat_vars)))
ax.set_xticklabels(heat_vars, rotation=45, ha="right", fontsize=8)
ax.set_yticklabels(heat_vars, fontsize=8)
for i in range(len(heat_vars)):
    for j in range(len(heat_vars)):
        val = corr_mat.iloc[i, j]
        ax.text(j, i, f"{val:.2f}", ha="center", va="center", fontsize=7,
                color="white" if abs(val) > 0.45 else "#222222")
ax.set_title("Spearman correlation matrix")
fig.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
ax.grid(False)
save_fig(fig, "07_correlation_heatmap.png")

# 11.8 Q-Q plots
fig, axes = plt.subplots(1, 2, figsize=(10, 4.2))
for ax, col in zip(axes, ["MonthlyIncome", "PerformanceRating"]):
    stats.probplot(df[col].astype(float), dist="norm", plot=ax)
    ax.set_title(f"Q-Q plot: {col}")
    ax.get_lines()[0].set_markerfacecolor(BLUE)
    ax.get_lines()[0].set_markeredgecolor(BLUE)
    ax.get_lines()[0].set_markersize(3)
    ax.get_lines()[0].set_alpha(0.5)
    ax.get_lines()[1].set_color(ORANGE)
    ax.get_lines()[1].set_linewidth(2)
save_fig(fig, "08_qq_plots.png")

# 11.9 Logistic odds ratios forest plot
terms = [t for t in logistic_rows if t["term"] != "const"]
labels = [t["term"].replace("_", " ") for t in terms]
ors = [t["odds_ratio"] for t in terms]
lows = [t["or_ci_low"] for t in terms]
highs = [t["or_ci_high"] for t in terms]
fig, ax = plt.subplots(figsize=(8, 4.6))
ypos = np.arange(len(terms))
ax.errorbar(ors, ypos,
            xerr=[np.array(ors) - np.array(lows), np.array(highs) - np.array(ors)],
            fmt="o", color=NAVY, ecolor=GREY, capsize=4, ms=6)
ax.axvline(1, color=RED, lw=1.4, ls="--")
ax.set_yticks(ypos)
ax.set_yticklabels(labels)
ax.set_xscale("log")
ax.set_xlabel("Odds ratio (log scale)")
ax.set_title("Attrition model: odds ratios with 95% CI")
ax.invert_yaxis()
save_fig(fig, "09_logistic_odds_ratios.png")

note(f"Saved {len(figures)} figures to {FIG_DIR}.")

# ---------------------------------------------------------------------------
# 12. Excel workbook
# ---------------------------------------------------------------------------
desc_num_df = pd.DataFrame(desc_numeric).T.reset_index().rename(columns={"index": "variable"})
cat_df = pd.DataFrame(cat_table_rows)
norm_df = pd.DataFrame(normality_rows)
key_corr_df = pd.DataFrame(key_rows)
group_df = pd.DataFrame([{k: v for k, v in r.items() if k not in {"posthoc", "counts"}}
                         for r in group_rows])
posthoc_rows = []
for res in [anova_dept, anova_edu]:
    for p in res.get("posthoc", []):
        posthoc_rows.append({"analysis": res["test"], **p})
posthoc_df = pd.DataFrame(posthoc_rows)
logistic_df = pd.DataFrame(logistic_rows)
vif_df = pd.DataFrame(vif_rows)
power_df = pd.DataFrame([
    {"analysis_type": "two-group t", **r} for r in power_t
] + [
    {"analysis_type": "ANOVA", **r} for r in anova_power_rows
] + [
    {"analysis_type": "correlation", **r} for r in corr_power_rows
])
outlier_df = pd.DataFrame(outlier_rows)
hyp_df = pd.DataFrame(headline)

resid_frames = {}
for name, table in residual_tables.items():
    resid_frames[name] = table.reset_index()

with pd.ExcelWriter(XLSX_PATH, engine="xlsxwriter") as writer:
    wb = writer.book
    header_fmt = wb.add_format({
        "bold": True, "bg_color": NAVY, "font_color": "white",
        "border": 1, "text_wrap": True, "valign": "vcenter",
    })

    def write_sheet(name: str, frame: pd.DataFrame, index: bool = False,
                    width_cap: int = 42) -> None:
        frame.to_excel(writer, sheet_name=name, index=index, header=False, startrow=1)
        ws = writer.sheets[name]
        ncols = len(frame.columns) + (1 if index else 0)
        for j in range(ncols):
            if index and j == 0:
                label = str(frame.index.name or "index")
            else:
                pos = j - (1 if index else 0)
                label = str(frame.columns[pos])
            ws.write(0, j, label, header_fmt)
        ws.freeze_panes(1, 0)
        ws.set_row(0, 30)
        for j in range(ncols):
            if index and j == 0:
                values = [str(v) for v in frame.index]
            else:
                pos = j - (1 if index else 0)
                values = [str(v) for v in frame.iloc[:, pos].head(200)]
            width = min(max([len(str(label))] + [len(v) for v in values]) + 2, width_cap)
            ws.set_column(j, j, width)

    readme_lines = [
        "Week 2 - Statistical Analysis & Trend Identification",
        "",
        "This workbook contains the raw statistical outputs behind the Week 2 report.",
        "Every sheet is generated by scripts/run_analysis.py from data/analysis/hr_analysis_dataset.csv.",
        "",
        "Sheet guide:",
        "  Data - analysis dataset",
        "  Descriptive_Numeric - central tendency, spread and shape",
        "  Descriptive_Categorical - frequency tables",
        "  Normality - D'Agostino-Pearson tests",
        "  Corr_Pearson / Corr_Spearman - full matrices",
        "  Key_Correlations - headline pairs with CIs and BH-adjusted p",
        "  Group_Tests - Welch t-tests, Mann-Whitney, ANOVA summaries",
        "  ANOVA_PostHoc - Tukey HSD pairwise comparisons",
        "  ChiSquare_Counts / ChiSquare_Residuals - contingency tables",
        "  Logistic_Regression - attrition model coefficients and odds ratios",
        "  VIF - multicollinearity diagnostics",
        "  Power_Analysis - achieved power and sensitivity",
        "  Outliers - IQR and z-score flags",
        "  Hypotheses - decision summary",
    ]
    ws = wb.add_worksheet("README")
    ws.set_column(0, 0, 110)
    for i, line in enumerate(readme_lines):
        ws.write(i, 0, line)
    write_sheet("Data", df)
    write_sheet("Descriptive_Numeric", desc_num_df)
    write_sheet("Descriptive_Categorical", cat_df)
    write_sheet("Normality", norm_df)
    write_sheet("Corr_Pearson", pearson_r, index=True, width_cap=13)
    write_sheet("Corr_Pearson_p", pearson_p, index=True, width_cap=13)
    write_sheet("Corr_Spearman", spearman_r, index=True, width_cap=13)
    write_sheet("Corr_Spearman_p", spearman_p, index=True, width_cap=13)
    write_sheet("Key_Correlations", key_corr_df)
    write_sheet("Group_Tests", group_df)
    write_sheet("ANOVA_PostHoc", posthoc_df)
    write_sheet("ChiSquare_Counts", pd.DataFrame([
        {"test": k, "chi2": v["chi2"], "dof": v["dof"], "p_value": v["p_value"],
         "cramers_v": v["cramers_v"], "min_expected": v["min_expected"]}
        for k, v in chi_results.items()
    ]))
    for name, frame in resid_frames.items():
        safe = ("Resid_" + name.replace("_x_", "_by_"))[:31]
        write_sheet(safe, frame)
    write_sheet("Logistic_Regression", logistic_df)
    write_sheet("VIF", vif_df)
    write_sheet("Power_Analysis", power_df)
    write_sheet("Outliers", outlier_df)
    write_sheet("Hypotheses", hyp_df)

note(f"Excel workbook written to {XLSX_PATH}")

# ---------------------------------------------------------------------------
# 13. JSON + log
# ---------------------------------------------------------------------------
analysis_stats = {
    "dataset": {
        "rows": int(df.shape[0]), "columns": int(df.shape[1]),
        "attrition_rate": rnd(df["AttritionFlag"].mean(), 4),
        "overtime_rate": rnd(df["OvertimeFlag"].mean(), 4),
        "departments": int(df["Department"].nunique()),
    },
    "descriptive_numeric": desc_numeric,
    "descriptive_categorical": desc_categorical,
    "normality": normality,
    "correlations": {
        "key": key_rows,
        "strongest_pairs": sorted(
            [r for r in key_rows], key=lambda r: -abs(r["pearson_r"])
        )[:5],
    },
    "group_tests": [{k: v for k, v in r.items() if k not in {"posthoc", "counts"}}
                    for r in group_rows],
    "anova": {"income_by_department": anova_dept,
              "performance_by_education": anova_edu,
              "satisfaction_by_department": anova_sat_dept},
    "chi_square": chi_results,
    "logistic": logistic,
    "power": power,
    "outliers": outlier_records,
    "income_outliers": income_outliers.head(15).to_dict("records"),
    "hypotheses": headline,
    "figures": figures,
}
JSON_PATH.write_text(json.dumps(analysis_stats, indent=2, default=str), encoding="utf-8")
note(f"Analysis statistics written to {JSON_PATH}")

LOG_PATH.write_text("# Week 2 Analysis Log\n\n" + "\n".join(f"- {line}" for line in LOG),
                    encoding="utf-8")
print(f"Analysis log written to {LOG_PATH}")
print("Analysis complete.")
