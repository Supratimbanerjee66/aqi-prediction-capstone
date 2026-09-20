# %% [markdown]
# # Predicting the Air Quality Index (AQI) of Five Indian Cities with Machine Learning
# **IDRA Capstone Project – Data Science and AI**
#
# Complete, reproducible workflow used in the project report: data loading → cleaning → preprocessing → EDA →
# statistical analysis → feature engineering → model development → evaluation → significance tests → positive control.
#
# *Dataset:* `data/P_8_city_day.csv` (18,265 daily records, 5 cities, 2015-01-01 to 2024-12-31, 12 pollutants, AQI, AQI bucket).
# *Targets:* `AQI` (regression) and `AQI_Bucket` (classification). Every figure is written to `figures/`,
# every table / metric to `outputs/`.

# %% id=setup
import json, warnings
from pathlib import Path

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
from scipy import stats

from sklearn.model_selection import (train_test_split, KFold, StratifiedKFold, GroupKFold, cross_val_score,
                                     cross_validate, RandomizedSearchCV, permutation_test_score)
from sklearn.preprocessing import StandardScaler, OneHotEncoder
from sklearn.compose import ColumnTransformer
from sklearn.pipeline import Pipeline
from sklearn.base import clone
from sklearn.dummy import DummyRegressor, DummyClassifier
from sklearn.linear_model import LinearRegression, Ridge, LogisticRegression
from sklearn.tree import DecisionTreeRegressor
from sklearn.ensemble import (RandomForestRegressor, HistGradientBoostingRegressor,
                              RandomForestClassifier, HistGradientBoostingClassifier)
from sklearn.metrics import (mean_absolute_error, mean_squared_error, r2_score, confusion_matrix, accuracy_score,
                             f1_score, roc_auc_score, classification_report)
from sklearn.feature_selection import mutual_info_regression
from sklearn.inspection import permutation_importance
import joblib

warnings.filterwarnings("ignore")
RANDOM_STATE = 42
ROOT = Path.cwd() if (Path.cwd() / "data").exists() else Path.cwd().parent
DATA_PATH = ROOT / "data" / "P_8_city_day.csv"
FIG_DIR, OUT_DIR, MODEL_DIR = ROOT / "figures", ROOT / "outputs", ROOT / "models"
for p in (FIG_DIR, OUT_DIR, MODEL_DIR):
    p.mkdir(exist_ok=True)

R = {}  # every number quoted in the report is stored here and exported to outputs/results.json

C_MAIN, C_RED, C_GOLD, C_TEAL, C_GREY = "#30638E", "#D1495B", "#EDAE49", "#00798C", "#8D99AE"
plt.rcParams.update({"figure.dpi": 110, "font.size": 11, "axes.titlesize": 11.5, "axes.labelsize": 11,
                     "legend.fontsize": 9.5, "axes.spines.top": False, "axes.spines.right": False})
sns.set_style("whitegrid")

def save_fig(name):
    plt.tight_layout()
    plt.savefig(FIG_DIR / f"{name}.png", dpi=200, bbox_inches="tight", facecolor="white")
    plt.show()

# %% [markdown]
# ## A.1 Data loading and inspection

# %% id=load
df_raw = pd.read_csv(DATA_PATH)
POLL = ["PM2.5", "PM10", "NO", "NO2", "NOx", "NH3", "CO", "SO2", "O3", "Benzene", "Toluene", "Xylene"]
TARGET, BUCKET = "AQI", "AQI_Bucket"
BUCKET_ORDER = ["Good", "Satisfactory", "Moderate", "Poor", "Very Poor", "Severe"]
NUM_ALL = POLL + [TARGET]

print("Shape:", df_raw.shape)
print(df_raw.head().to_string())
print(df_raw.dtypes.to_string())
print(df_raw.describe().T.round(3).to_string())

R["raw_rows"], R["raw_cols"] = df_raw.shape
R["n_cities"] = int(df_raw["City"].nunique())
R["cities"] = sorted(df_raw["City"].unique().tolist())
R["records_per_city"] = int(df_raw.groupby("City").size().iloc[0])
R["t_start"], R["t_end"] = str(df_raw["Datetime"].min())[:10], str(df_raw["Datetime"].max())[:10]

# %% [markdown]
# ## A.2 Data cleaning

# %% id=cleaning
# 1. Missing values and duplicates -------------------------------------------------------------
missing = df_raw.isna().sum()
n_dup_rows = int(df_raw.duplicated().sum())
n_dup_key = int(df_raw.duplicated(["City", "Datetime"]).sum())

# 2. Type correction, text normalisation, chronological order ------------------------------------
df = df_raw.copy()
df["Datetime"] = pd.to_datetime(df["Datetime"])
df["City"] = df["City"].str.strip()
df[BUCKET] = pd.Categorical(df[BUCKET].str.strip(), categories=BUCKET_ORDER, ordered=True)
df = df.sort_values(["City", "Datetime"]).reset_index(drop=True)
steps = df.groupby("City")["Datetime"].diff().dropna().dt.days.unique()      # calendar completeness

# 3. Validity rules ---------------------------------------------------------------------------------
rules = {"Negative pollutant concentration": (df[POLL] < 0).any(axis=1),
         "AQI outside 0-500": ~df[TARGET].between(0, 500),
         "Unknown AQI bucket label": df[BUCKET].isna()}
invalid = {k: int(v.sum()) for k, v in rules.items()}
n_exact_zero = {c: int((df[c] == 0).sum()) for c in NUM_ALL}

# 4. Physical / logical consistency (checked, reported, NOT used to delete rows) ---------------------
CPCB_BINS = [-1, 50, 100, 200, 300, 400, 500]          # CPCB National AQI bands
band_from_aqi = pd.cut(df[TARGET], CPCB_BINS, labels=BUCKET_ORDER)
consistency = {
    "PM2.5 greater than PM10": float((df["PM2.5"] > df["PM10"]).mean()),
    "NOx smaller than NO2": float((df["NOx"] < df["NO2"]).mean()),
    "AQI_Bucket differs from CPCB band of AQI": float((band_from_aqi.astype(str) != df[BUCKET].astype(str)).mean()),
}

# 5. Outliers: Tukey IQR fences (1.5 x IQR) ---------------------------------------------------------------
def iqr_outliers(s):
    q1, q3 = s.quantile([0.25, 0.75]); iqr = q3 - q1
    lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
    return pd.Series({"lower_fence": lo, "upper_fence": hi, "n_outliers": int(((s < lo) | (s > hi)).sum())})

out_tbl = df[NUM_ALL].apply(iqr_outliers).T
out_tbl["pct_outliers"] = 100 * out_tbl["n_outliers"] / len(df)
out_tbl.round(3).to_csv(OUT_DIR / "table_outliers.csv")

# 6. Temporal dependence: mean autocorrelation function (lags 1-30) inside each city ----------------------
def acf(x, nlags=30):
    x = x - x.mean(); d = (x * x).sum()
    return np.array([(x[:-k] * x[k:]).sum() / d for k in range(1, nlags + 1)])
acf_aqi = np.mean([acf(g[TARGET].values) for _, g in df.groupby("City")], axis=0)
acf_pm = np.mean([acf(g["PM2.5"].values) for _, g in df.groupby("City")], axis=0)
acf_bound = 1.96 / np.sqrt(R["records_per_city"])

df.to_csv(ROOT / "data" / "cleaned_city_day.csv", index=False)

print("Missing cells:", int(missing.sum()), "| duplicate rows:", n_dup_rows, "| duplicate (City, Datetime):", n_dup_key)
print("Invalid:", invalid, "| day steps:", steps, "| consistency:", {k: round(v, 3) for k, v in consistency.items()})
print(out_tbl.round(2).to_string()); print("exact zeros:", n_exact_zero)
print("Max |ACF| AQI:", np.abs(acf_aqi).max().round(4), "bound:", round(acf_bound, 4))

R.update(missing_cells=int(missing.sum()), dup_rows=n_dup_rows, dup_keys=n_dup_key, invalid=invalid, day_steps=[int(s) for s in steps],
         exact_zero=n_exact_zero, consistency=consistency,
         outlier_total=int(out_tbl["n_outliers"].sum()),
         outliers={c: {"n": int(out_tbl.loc[c, "n_outliers"]), "lo": float(out_tbl.loc[c, "lower_fence"]), "hi": float(out_tbl.loc[c, "upper_fence"])} for c in out_tbl.index},
         acf={"aqi": acf_aqi.tolist(), "pm25": acf_pm.tolist(), "bound": float(acf_bound),
              "max_abs_aqi": float(np.abs(acf_aqi).max()), "max_abs_pm25": float(np.abs(acf_pm).max()), "lag1_aqi": float(acf_aqi[0])})

# %% [markdown]
# ## A.3 Preprocessing: derived variables, train-test split, encoding and scaling

# %% id=preprocessing
# Row-wise calendar variables ---------------------------------------------------------------------------------
df["year"], df["month"] = df["Datetime"].dt.year, df["Datetime"].dt.month
df["day_of_week"], df["day_of_year"] = df["Datetime"].dt.dayofweek, df["Datetime"].dt.dayofyear
SEASON = {12: "Winter", 1: "Winter", 2: "Winter", 3: "Summer", 4: "Summer", 5: "Summer",
          6: "Monsoon", 7: "Monsoon", 8: "Monsoon", 9: "Monsoon", 10: "Post-monsoon", 11: "Post-monsoon"}
df["season"] = df["month"].map(SEASON)

# Engineered chemistry / composition features ------------------------------------------------------------------
df["pm_ratio"] = df["PM2.5"] / (df["PM10"] + 1)
df["particulate_sum"] = df["PM2.5"] + df["PM10"]
df["btx_sum"] = df["Benzene"] + df["Toluene"] + df["Xylene"]
df["nox_gap"] = df["NOx"] - df["NO"] - df["NO2"]

# Past-only (lagged) variables, computed inside each city -------------------------------------------------------
g = df.groupby("City")
df["aqi_lag1"] = g[TARGET].shift(1)
df["aqi_roll7"] = g[TARGET].transform(lambda s: s.shift(1).rolling(7).mean())
df["pm25_lag1"] = g["PM2.5"].shift(1)

# Reference AQI computed with the CPCB National AQI method (used for EDA and as a positive control) ------------
CPCB_BP = {"PM2.5": [0, 30, 60, 90, 120, 250, 380], "PM10": [0, 50, 100, 250, 350, 430, 510],
           "NO2": [0, 40, 80, 180, 280, 400, 520], "O3": [0, 50, 100, 168, 208, 748, 1288],
           "CO": [0, 1, 2, 10, 17, 34, 51], "SO2": [0, 40, 80, 380, 800, 1600, 2400], "NH3": [0, 200, 400, 800, 1200, 1800, 2400]}
CPCB_IDX = [0, 50, 100, 200, 300, 400, 500]
sub = pd.DataFrame({c: np.interp(df[c], bp, CPCB_IDX) for c, bp in CPCB_BP.items()})   # piece-wise linear sub-indices
df["AQI_ref"] = sub.max(axis=1)                       # CPCB rule: AQI = highest sub-index
df["dominant_ref"] = sub.idxmax(axis=1)
df["Bucket_ref"] = pd.cut(df["AQI_ref"], CPCB_BINS, labels=BUCKET_ORDER)

# Feature sets ---------------------------------------------------------------------------------------------------
NUM_FEATS = POLL + ["pm_ratio", "particulate_sum", "btx_sum", "nox_gap", "year", "month", "day_of_week", "day_of_year"]
CAT_FEATS = ["City", "season"]
FEATURES = NUM_FEATS + CAT_FEATS
LAG_FEATS = ["aqi_lag1", "aqi_roll7", "pm25_lag1"]
ALL_COLS = FEATURES + LAG_FEATS

def make_prep(num=NUM_FEATS, cat=CAT_FEATS):
    parts = []
    if num: parts.append(("num", StandardScaler(), list(num)))
    if cat: parts.append(("cat", OneHotEncoder(handle_unknown="ignore", sparse_output=False), list(cat)))
    return ColumnTransformer(parts)

# Train-test split: 80/20, stratified on the AQI bucket, fixed seed -----------------------------------------------
train_idx, test_idx = train_test_split(df.index, test_size=0.20, random_state=RANDOM_STATE, stratify=df[BUCKET])
train_df, test_df = df.loc[train_idx], df.loc[test_idx]
X_train, X_test = train_df[ALL_COLS], test_df[ALL_COLS]
y_train, y_test = train_df[TARGET], test_df[TARGET]
b_train, b_test = train_df[BUCKET].astype(str), test_df[BUCKET].astype(str)
n_encoded = make_prep().fit(X_train).transform(X_train[:5]).shape[1]

print("Train:", X_train.shape, "Test:", X_test.shape, "| encoded features:", n_encoded)
print("corr(AQI, AQI_ref) =", round(df[[TARGET, "AQI_ref"]].corr().iloc[0, 1], 4))
print(df[BUCKET].value_counts().reindex(BUCKET_ORDER).to_string())
R.update(n_train=len(train_df), n_test=len(test_df), n_features_raw=len(FEATURES), n_num_feats=len(NUM_FEATS), n_features_encoded=int(n_encoded),
         bucket_counts={k: int(v) for k, v in df[BUCKET].value_counts().reindex(BUCKET_ORDER).items()},
         aqi_train_mean=float(y_train.mean()), aqi_test_mean=float(y_test.mean()),
         aqi_ref_corr=float(df[[TARGET, "AQI_ref"]].corr().iloc[0, 1]),
         aqi_ref_mean=float(df["AQI_ref"].mean()), aqi_ref_diff_gt50=float((df[TARGET] - df["AQI_ref"]).abs().gt(50).mean()),
         ref_dominant={k: float(v) for k, v in df["dominant_ref"].value_counts(normalize=True).items()},
         ref_bucket_counts={str(k): int(v) for k, v in df["Bucket_ref"].value_counts().items()})

# %% [markdown]
# ## A.4 Exploratory data analysis and visualisation

# %% id=eda_univariate
# Figure 1 - distribution of the target ------------------------------------------------------------
fig, ax = plt.subplots(1, 2, figsize=(9, 3.6), gridspec_kw={"width_ratios": [2.3, 1]})
sns.histplot(df[TARGET], bins=50, color=C_MAIN, edgecolor="white", ax=ax[0])
ax[0].axhline(len(df) / 50, color=C_RED, ls="--", lw=1.6, label="Expected count if uniform")
ax[0].set(xlabel="Air Quality Index (AQI)", ylabel="Number of records"); ax[0].legend(loc="lower center")
sns.boxplot(y=df[TARGET], color=C_MAIN, width=0.4, ax=ax[1]); ax[1].set(ylabel="AQI", xlabel="")
save_fig("fig01_aqi_distribution")

# Figure 2 - distributions of the twelve pollutants --------------------------------------------------------
UNITS = {"PM2.5": "µg/m³", "PM10": "µg/m³", "NO": "µg/m³", "NO2": "µg/m³", "NOx": "ppb", "NH3": "µg/m³", "CO": "mg/m³",
         "SO2": "µg/m³", "O3": "µg/m³", "Benzene": "µg/m³", "Toluene": "µg/m³", "Xylene": "µg/m³"}
NICE = {c: f"{c.replace('NO2', 'NO₂').replace('SO2', 'SO₂').replace('O3', 'O₃')} ({UNITS[c]})" for c in POLL}
fig, axes = plt.subplots(4, 3, figsize=(9, 8.6))
for a, c in zip(axes.ravel(), POLL):
    sns.histplot(df[c], bins=40, color=C_TEAL, edgecolor="white", ax=a)
    a.set(xlabel=NICE[c], ylabel="Count"); a.set_title(f"skew = {df[c].skew():.2f}", fontsize=10)
save_fig("fig02_pollutant_distributions")

# %% id=eda_categorical
# Figure 3 - AQI by city and AQI-bucket frequencies ------------------------------------------------------------
cty = df.groupby("City")[TARGET].agg(["mean", "std", "count"])
cty["ci95"] = 1.96 * cty["std"] / np.sqrt(cty["count"]); cty = cty.sort_values("mean")
bc = df[BUCKET].value_counts().reindex(BUCKET_ORDER)
fig, ax = plt.subplots(1, 2, figsize=(9.5, 3.6), gridspec_kw={"width_ratios": [1, 1.15]})
ax[0].errorbar(cty["mean"], range(len(cty)), xerr=cty["ci95"], fmt="o", color=C_MAIN, capsize=4)
ax[0].axvline(df[TARGET].mean(), color=C_RED, ls="--", label="Overall mean")
ax[0].set_yticks(range(len(cty))); ax[0].set_yticklabels(cty.index)
ax[0].set(xlabel="Mean AQI (95% CI)", title="(a) Mean AQI by city"); ax[0].legend(loc="lower right")
ax[1].bar(range(6), bc.values, color=C_GOLD, edgecolor="white"); ax[1].set_xticks(range(6)); ax[1].set_xticklabels(BUCKET_ORDER, rotation=25, ha="right")
ax[1].set(ylabel="Records", title="(b) AQI_Bucket frequencies")
save_fig("fig03_city_and_bucket")
R["city_stats"] = {k: {"mean": float(v["mean"]), "ci95": float(v["ci95"])} for k, v in cty.iterrows()}

# %% id=eda_bivariate
# Figure 4 - AQI versus the main pollutants --------------------------------------------------------------------
samp = df.sample(5000, random_state=RANDOM_STATE)
fig, ax = plt.subplots(1, 3, figsize=(10.5, 3.5), sharey=True)
for a, c in zip(ax, ["PM2.5", "PM10", "NO2"]):
    a.scatter(samp[c], samp[TARGET], s=5, alpha=0.25, color=C_GREY)
    b = df.groupby(pd.cut(df[c], 12), observed=True).agg(x=(c, "mean"), y=(TARGET, "mean"))
    a.plot(b["x"], b["y"], color=C_RED, lw=2.4, marker="o", ms=4, label="Binned mean")
    a.set_xlabel(NICE[c]); a.set_title(f"Pearson r = {df[[c, TARGET]].corr().iloc[0, 1]:.3f}")
ax[0].set_ylabel("AQI"); ax[0].legend(loc="lower left")
save_fig("fig04_aqi_vs_pollutants")

# %% id=eda_correlation
# Figure 5 - correlation heat-map -----------------------------------------------------------------------------
corr = df[NUM_ALL].corr()
mask = np.triu(np.ones_like(corr, dtype=bool), k=1)
plt.figure(figsize=(7.6, 6.2))
sns.heatmap(corr, mask=mask, annot=True, fmt=".2f", cmap="RdBu_r", vmin=-1, vmax=1, center=0, linewidths=0.5,
            annot_kws={"size": 7.5}, cbar_kws={"shrink": 0.8, "label": "Pearson r"})
plt.gca().grid(False); plt.xticks(rotation=45, ha="right"); save_fig("fig05_correlation_heatmap")
corr.round(3).to_csv(OUT_DIR / "table_correlation.csv")
off = corr.where(~np.eye(len(corr), dtype=bool)).abs()
R["max_abs_corr_all"] = float(off.max().max())
R["max_abs_corr_features"] = float(off.drop(index=TARGET, columns=TARGET).max().max())
R["corr_with_aqi"] = {k: float(v) for k, v in corr[TARGET].drop(TARGET).items()}

# %% id=eda_other
# Figure 6 - time series and autocorrelation ----------------------------------------------------------------------
monthly = df.set_index("Datetime").groupby("City")[TARGET].resample("MS").mean().unstack(0)
fig, ax = plt.subplots(1, 2, figsize=(10, 3.5), gridspec_kw={"width_ratios": [1.8, 1]})
for c, col in zip(monthly.columns, [C_MAIN, C_RED, C_GOLD, C_TEAL, C_GREY]):
    ax[0].plot(monthly.index, monthly[c], lw=1, color=col, label=c, alpha=0.85)
ax[0].set(ylabel="Monthly mean AQI", title="(a) Monthly mean AQI by city"); ax[0].legend(ncol=5, fontsize=8, loc="upper center", bbox_to_anchor=(0.5, -0.12), frameon=False)
ax[1].bar(range(1, 31), acf_aqi, color=C_MAIN, width=0.7); ax[1].axhline(acf_bound, color=C_RED, ls="--"); ax[1].axhline(-acf_bound, color=C_RED, ls="--")
ax[1].set(xlabel="Lag (days)", ylabel="Autocorrelation", title="(b) AQI autocorrelation (±95% bound)")
save_fig("fig06_time_structure")

# Figure 7 - is AQI_Bucket consistent with AQI? ---------------------------------------------------------------------
ct_b = pd.crosstab(df[BUCKET], band_from_aqi, normalize="index").reindex(index=BUCKET_ORDER, columns=BUCKET_ORDER) * 100
fig, ax = plt.subplots(1, 2, figsize=(10, 3.9), gridspec_kw={"width_ratios": [1, 1.25]})
sns.boxplot(data=df, x=BUCKET, y=TARGET, order=BUCKET_ORDER, color=C_GOLD, fliersize=1, ax=ax[0])
ax[0].set_xticklabels(BUCKET_ORDER, rotation=30, ha="right"); ax[0].set(xlabel="", title="(a) AQI within each supplied bucket")
sns.heatmap(ct_b, annot=True, fmt=".0f", cmap="Blues", vmin=0, vmax=100, cbar_kws={"label": "% of bucket"}, annot_kws={"size": 8}, ax=ax[1])
ax[1].set(xlabel="Band implied by the AQI value (CPCB)", ylabel="Supplied AQI_Bucket", title="(b) Bucket vs band implied by AQI")
ax[1].grid(False); plt.setp(ax[1].get_xticklabels(), rotation=30, ha="right")
save_fig("fig07_bucket_consistency")

# Figure 8 - data-consistency audit ------------------------------------------------------------------------------
audit = {"PM2.5 > PM10\n(physically impossible)": consistency["PM2.5 greater than PM10"],
         "NOx < NO₂\n(total below part)": consistency["NOx smaller than NO2"],
         "Bucket ≠ CPCB band\nof the AQI value": consistency["AQI_Bucket differs from CPCB band of AQI"],
         "|AQI − reference AQI|\n> 50 points": R["aqi_ref_diff_gt50"]}
plt.figure(figsize=(7.4, 3.5))
bars = plt.bar(list(audit), [100 * v for v in audit.values()], color=[C_RED, C_RED, C_GOLD, C_GOLD])
for b_, v in zip(bars, audit.values()):
    plt.text(b_.get_x() + b_.get_width() / 2, 100 * v + 1.5, f"{100 * v:.1f}%", ha="center", fontsize=10)
plt.ylabel("Share of records (%)"); plt.ylim(0, 105); plt.xticks(fontsize=9)
save_fig("fig08_consistency_audit")

# Figure 14 (appendix) - city x year mean AQI -------------------------------------------------------------------
pv = df.pivot_table(index="City", columns="year", values=TARGET, aggfunc="mean")
plt.figure(figsize=(7.4, 3.0))
sns.heatmap(pv, annot=True, fmt=".0f", cmap="Blues", vmin=200, vmax=300, cbar_kws={"label": "Mean AQI"}, annot_kws={"size": 8})
plt.gca().grid(False); plt.xlabel("Year"); plt.ylabel("")
save_fig("fig14_city_year_heatmap")
R["city_year_range"] = [float(pv.min().min()), float(pv.max().max())]

# %% [markdown]
# ## Statistical analysis

# %% id=stats
# Descriptive statistics ----------------------------------------------------------------------------------------
desc = pd.DataFrame({"Mean": df[NUM_ALL].mean(), "Median": df[NUM_ALL].median(), "Std": df[NUM_ALL].std(),
                     "Min": df[NUM_ALL].min(), "Max": df[NUM_ALL].max(),
                     "IQR": df[NUM_ALL].quantile(.75) - df[NUM_ALL].quantile(.25),
                     "Skewness": df[NUM_ALL].skew(), "Kurtosis": df[NUM_ALL].kurt()})
desc.round(3).to_csv(OUT_DIR / "table_descriptive.csv")
ci = stats.t.interval(0.95, len(df) - 1, loc=df[TARGET].mean(), scale=stats.sem(df[TARGET]))

# Distribution shape: Kolmogorov-Smirnov test against Uniform(min, max) --------------------------------------------
ks = {}
for c in NUM_ALL:
    d_, p_ = stats.kstest(df[c], "uniform", args=(df[c].min(), df[c].max() - df[c].min())); ks[c] = (float(d_), float(p_))
norm_p = {c: float(stats.normaltest(df[c])[1]) for c in NUM_ALL}

# Correlation with AQI, mutual information ------------------------------------------------------------------------
mi = mutual_info_regression(df[POLL], df[TARGET], random_state=RANDOM_STATE)
cor_rows = []
for c, m_ in zip(POLL, mi):
    pr, pp = stats.pearsonr(df[c], df[TARGET]); sr, sp = stats.spearmanr(df[c], df[TARGET])
    cor_rows.append({"Variable": c, "Pearson r": pr, "p (Pearson)": pp, "Spearman rho": sr, "p (Spearman)": sp, "Mutual info": m_})
cor_tbl = pd.DataFrame(cor_rows); cor_tbl.round(4).to_csv(OUT_DIR / "table_corr_with_aqi.csv", index=False)
alpha_bonf = 0.05 / len(POLL)
n_sig_bonf = int((cor_tbl["p (Pearson)"] < alpha_bonf).sum()); n_sig_nominal = int((cor_tbl["p (Pearson)"] < 0.05).sum())
r_detect = float(np.tanh((stats.norm.ppf(0.975) + stats.norm.ppf(0.80)) / np.sqrt(len(df) - 3)))     # 80 % power

# Hypothesis tests ------------------------------------------------------------------------------------------------
df["date_year"] = df["year"]
def anova_row(label, col, data=df):
    groups = [g[TARGET].values for _, g in data.groupby(col, observed=True)]
    F, p = stats.f_oneway(*groups); H, pk = stats.kruskal(*groups)
    grand = data[TARGET].mean(); ssb = sum(len(g) * (g.mean() - grand) ** 2 for g in groups)
    return {"Test": f"ANOVA: AQI across {label}", "Statistic": f"F = {F:.2f}", "p-value": float(p),
            "Effect": f"eta^2 = {ssb / ((data[TARGET] - grand) ** 2).sum():.5f}", "Kruskal-Wallis p": float(pk)}

tests = [anova_row("cities", "City"), anova_row("years", "year"), anova_row("months", "month"), anova_row("seasons", "season"),
         anova_row("supplied AQI buckets", BUCKET)]
def chi_row(label, a, b):
    ct = pd.crosstab(a, b); chi2, p, dof, _ = stats.chi2_contingency(ct)
    return {"Test": f"Chi-square: {label}", "Statistic": f"chi2 = {chi2:.1f} (df={dof})", "p-value": float(p),
            "Effect": f"Cramer's V = {np.sqrt(chi2 / (ct.values.sum() * (min(ct.shape) - 1))):.3f}", "Kruskal-Wallis p": None}
tests.append(chi_row("AQI bucket vs city", df[BUCKET], df["City"]))
tests.append(chi_row("AQI bucket vs band implied by AQI", df[BUCKET], band_from_aqi))
wk, we = df.loc[df.day_of_week < 5, TARGET], df.loc[df.day_of_week >= 5, TARGET]
t_, p_ = stats.ttest_ind(wk, we, equal_var=False)
tests.append({"Test": "Welch t-test: AQI weekday vs weekend", "Statistic": f"t = {t_:.2f}", "p-value": float(p_), "Effect": f"diff = {wk.mean() - we.mean():.2f}",
              "Kruskal-Wallis p": float(stats.mannwhitneyu(wk, we)[1])})
viol = df["PM2.5"] > df["PM10"]
t_, p_ = stats.ttest_ind(df.loc[viol, TARGET], df.loc[~viol, TARGET], equal_var=False)
tests.append({"Test": "Welch t-test: AQI, rows with PM2.5 > PM10 vs others", "Statistic": f"t = {t_:.2f}", "p-value": float(p_),
              "Effect": f"diff = {df.loc[viol, TARGET].mean() - df.loc[~viol, TARGET].mean():.2f}", "Kruskal-Wallis p": None})
r_l, p_l = stats.pearsonr(df["aqi_lag1"].dropna(), df.loc[df["aqi_lag1"].notna(), TARGET])
tests.append({"Test": "Pearson: AQI vs previous-day AQI", "Statistic": f"r = {r_l:.3f}", "p-value": float(p_l), "Effect": "-", "Kruskal-Wallis p": None})
pd.DataFrame(tests).to_csv(OUT_DIR / "table_hypothesis_tests.csv", index=False)

R.update(desc={c: {k: float(v) for k, v in desc.loc[c].items()} for c in desc.index}, aqi_ci95=[float(ci[0]), float(ci[1])],
         ks={k: {"D": v[0], "p": v[1]} for k, v in ks.items()}, normality_p=norm_p,
         cor_tbl=cor_tbl.set_index("Variable").to_dict("index"), alpha_bonf=alpha_bonf, n_sig_bonf=n_sig_bonf,
         n_sig_nominal=n_sig_nominal, r_detect=r_detect, tests=tests)
print(desc.round(2).to_string()); print(cor_tbl.round(4).to_string()); print(pd.DataFrame(tests).to_string())

# %% [markdown]
# ## A.5 Feature engineering and model development

# %% id=feature_table
feat_desc = pd.DataFrame([
    ["year, month, day_of_week, day_of_year", "Calendar parts of Datetime", "Trend, seasonality and weekly effects"],
    ["season", "Winter / Summer / Monsoon / Post-monsoon from month", "Indian climatic seasons"],
    ["City (one-hot)", "5 cities", "Location effect"],
    ["pm_ratio", "PM2.5 / (PM10 + 1)", "Fine-particle fraction"],
    ["particulate_sum", "PM2.5 + PM10", "Total particulate load"],
    ["btx_sum", "Benzene + Toluene + Xylene", "Aromatic VOC load"],
    ["nox_gap", "NOx - NO - NO2", "Nitrogen-oxide consistency"],
    ["aqi_lag1, aqi_roll7, pm25_lag1", "Previous-day AQI, mean AQI of the previous 7 days, previous-day PM2.5 (per city)", "Temporal memory (used in ablation only)"],
], columns=["Feature", "Definition", "Rationale"])
feat_desc.to_csv(OUT_DIR / "table_engineered_features.csv", index=False)

# %% id=models
def reg_metrics(y_true, y_pred):
    mse = mean_squared_error(y_true, y_pred)
    return {"MAE": mean_absolute_error(y_true, y_pred), "MSE": mse, "RMSE": float(np.sqrt(mse)), "R2": r2_score(y_true, y_pred)}

def pipe(model, prep=None):
    return Pipeline([("prep", prep if prep is not None else make_prep()), ("model", model)])

cv5 = KFold(5, shuffle=True, random_state=RANDOM_STATE)
scoring = {"rmse": "neg_root_mean_squared_error", "r2": "r2"}
models, best_params = {}, {}
models["Baseline (mean)"] = pipe(DummyRegressor())
models["Linear Regression"] = pipe(LinearRegression())

searches = {   # name: (estimator, search space, n_iter, cv folds)
    "Ridge": (Ridge(), {"model__alpha": [1, 10, 100, 1000, 10000, 100000]}, 6, 5),
    "Decision Tree": (DecisionTreeRegressor(random_state=RANDOM_STATE),
                      {"model__max_depth": [3, 5, 8, 12, None], "model__min_samples_leaf": [10, 50, 200, 500]}, 8, 5),
    "Random Forest": (RandomForestRegressor(n_estimators=60, n_jobs=-1, random_state=RANDOM_STATE),
                      {"model__max_depth": [6, 10, None], "model__min_samples_leaf": [20, 50, 200], "model__max_features": [0.33, 0.6]}, 4, 3),
    "Gradient Boosting": (HistGradientBoostingRegressor(early_stopping=False, random_state=RANDOM_STATE),
                          {"model__learning_rate": [0.01, 0.03, 0.1], "model__max_iter": [50, 150, 300], "model__max_leaf_nodes": [4, 8, 15],
                           "model__min_samples_leaf": [50, 100, 300], "model__l2_regularization": [0.0, 10.0]}, 12, 5),
}
for name, (est, grid, n_iter, folds) in searches.items():
    rs = RandomizedSearchCV(pipe(est), grid, n_iter=n_iter, cv=KFold(folds, shuffle=True, random_state=RANDOM_STATE),
                            scoring="neg_root_mean_squared_error", random_state=RANDOM_STATE, n_jobs=1)
    rs.fit(X_train, y_train)
    best = rs.best_estimator_
    if name == "Random Forest":
        best.set_params(model__n_estimators=150)
    models[name] = best
    best_params[name] = {k.replace("model__", ""): v for k, v in rs.best_params_.items()}
    print(name, "best params:", best_params[name], "| search CV RMSE:", round(-rs.best_score_, 3))

# Unregularised, deep forest: shows what happens when a flexible model is left free to chase noise -------------------
models["Random Forest (unpruned)"] = pipe(RandomForestRegressor(n_estimators=100, min_samples_leaf=1, n_jobs=-1, random_state=RANDOM_STATE))

rows = []
for name, m in models.items():
    cvr = cross_validate(m, X_train, y_train, cv=cv5, scoring=scoring)
    m.fit(X_train, y_train)
    te, tr = reg_metrics(y_test, m.predict(X_test)), reg_metrics(y_train, m.predict(X_train))
    rows.append({"Model": name, "CV RMSE": -cvr["test_rmse"].mean(), "CV RMSE std": cvr["test_rmse"].std(), "CV R2": cvr["test_r2"].mean(),
                 "Train R2": tr["R2"], "Train RMSE": tr["RMSE"], "Test MAE": te["MAE"], "Test MSE": te["MSE"], "Test RMSE": te["RMSE"], "Test R2": te["R2"]})
res = pd.DataFrame(rows).set_index("Model")
res.to_csv(OUT_DIR / "table_model_performance.csv")
print(res.round(4).to_string())

ml_models = ["Ridge", "Decision Tree", "Random Forest", "Gradient Boosting"]
FINAL_NAME = res.loc[ml_models, "CV RMSE"].idxmin()          # selection by cross-validation only
final_model = models[FINAL_NAME]
pred = final_model.predict(X_test)
R.update(model_results=res.round(6).to_dict("index"), best_params=best_params, final_name=FINAL_NAME)
print("Selected model:", FINAL_NAME)

# %% id=ablation
# Does ANY group of variables carry information about the AQI?  (Gradient boosting, 5-fold CV on the training set) -----
gb_fast = HistGradientBoostingRegressor(learning_rate=0.05, max_iter=100, max_leaf_nodes=8, min_samples_leaf=100,
                                        early_stopping=False, random_state=RANDOM_STATE)
groups = {
    "Pollutants only (12)": (POLL, []),
    "PM2.5 + PM10 + NO2": (["PM2.5", "PM10", "NO2"], []),
    "City only": ([], ["City"]),
    "Calendar only (year, month, day, season)": (["year", "month", "day_of_week", "day_of_year"], ["season"]),
    "Yesterday's AQI + 7-day mean + yesterday's PM2.5": (LAG_FEATS, []),
    "All features (final set)": (NUM_FEATS, CAT_FEATS),
    "All features + lagged AQI": (NUM_FEATS + LAG_FEATS, CAT_FEATS),
}
abl = []
for gname, (num, cat) in groups.items():
    s = cross_validate(pipe(clone(gb_fast), make_prep(num, cat)), X_train, y_train, cv=cv5, scoring=scoring)
    abl.append({"Feature group": gname, "n_features": len(num) + len(cat), "CV R2": s["test_r2"].mean(), "CV RMSE": -s["test_rmse"].mean()})
abl = pd.DataFrame(abl); abl.round(4).to_csv(OUT_DIR / "table_ablation.csv", index=False)
R["ablation"] = abl.round(5).to_dict("records"); print(abl.round(4).to_string())

# %% [markdown]
# ## Model evaluation

# %% id=evaluation
metrics = reg_metrics(y_test, pred)
base_pred = models["Baseline (mean)"].predict(X_test)
resid = y_test.values - pred
R["final_test"] = {k: float(v) for k, v in metrics.items()}
R["resid"] = {"mean": float(resid.mean()), "std": float(resid.std())}

# Bootstrap: R2 of the final model, and its MSE improvement over the mean baseline -------------------------------------
rng = np.random.default_rng(RANDOM_STATE); n_t = len(y_test); r2s, dmse = [], []
e_m, e_b = (y_test.values - pred) ** 2, (y_test.values - base_pred) ** 2
for _ in range(2000):
    i = rng.integers(0, n_t, n_t)
    r2s.append(1 - e_m[i].sum() / ((y_test.values[i] - y_test.values[i].mean()) ** 2).sum()); dmse.append(e_b[i].mean() - e_m[i].mean())
R["boot"] = {"r2_ci": [float(np.percentile(r2s, 2.5)), float(np.percentile(r2s, 97.5))],
             "dmse_ci": [float(np.percentile(dmse, 2.5)), float(np.percentile(dmse, 97.5))], "dmse_mean": float(np.mean(dmse))}

# Figure 9 - training vs test R2 of all regression models -----------------------------------------------------------------
order = ["Baseline (mean)", "Linear Regression", "Ridge", "Decision Tree", "Gradient Boosting", "Random Forest", "Random Forest (unpruned)"]
cmp = res.loc[order]; x = np.arange(len(order)); w = 0.38
fig, ax = plt.subplots(figsize=(9, 3.9))
ax.bar(x - w / 2, cmp["Train R2"], w, color=C_GOLD, label="Training R²"); ax.bar(x + w / 2, cmp["Test R2"], w, color=C_MAIN, label="Test R²")
ax.axhline(0, color="black", lw=0.8); ax.set_xticks(x); ax.set_xticklabels([o.replace(" (", "\n(") for o in order], fontsize=9)
for i, (a_, b_) in enumerate(zip(cmp["Train R2"], cmp["Test R2"])):
    ax.text(i - w / 2, max(a_, 0) + 0.015, f"{a_:.2f}", ha="center", fontsize=8.5); ax.text(i + w / 2, max(b_, 0) + 0.015, f"{b_:.3f}", ha="center", fontsize=8.5)
ax.set(ylabel="R²", ylim=(-0.05, 1.08)); ax.legend(loc="upper left")
save_fig("fig09_model_comparison")

# Figure 10 - predicted vs actual, residuals --------------------------------------------------------------------------------
fig, ax = plt.subplots(1, 3, figsize=(10.5, 3.6))
ax[0].hexbin(y_test, pred, gridsize=35, cmap="viridis", mincnt=1)
ax[0].plot([0, 500], [0, 500], color=C_RED, ls="--", lw=1.4)
ax[0].set(xlabel="Actual AQI", ylabel="Predicted AQI", title=f"(a) test R² = {metrics['R2']:.4f}")
sns.histplot(resid, bins=40, color=C_MAIN, edgecolor="white", ax=ax[1]); ax[1].axvline(0, color=C_RED, ls="--")
ax[1].set(xlabel="Residual (actual − predicted)", ylabel="Count", title="(b) Residual distribution")
ax[2].scatter(pred, resid, s=4, alpha=0.25, color=C_MAIN); ax[2].axhline(0, color=C_RED, ls="--")
ax[2].set(xlabel="Predicted AQI", ylabel="Residual", title="(c) Residuals vs prediction")
save_fig("fig10_predicted_vs_actual")

# %% id=classification
# Classification of the supplied AQI bucket (6 classes) and of "high AQI" (> 300) ------------------------------------------------
cv5s = StratifiedKFold(5, shuffle=True, random_state=RANDOM_STATE)
clf_models = {
    "Random guess (class frequencies)": DummyClassifier(strategy="stratified", random_state=RANDOM_STATE),
    "Majority class": DummyClassifier(strategy="most_frequent"),
    "Logistic Regression": pipe(LogisticRegression(max_iter=400, C=0.1)),
    "Random Forest": pipe(RandomForestClassifier(n_estimators=150, min_samples_leaf=10, n_jobs=-1, random_state=RANDOM_STATE)),
    "Gradient Boosting": pipe(HistGradientBoostingClassifier(max_iter=60, learning_rate=0.05, max_leaf_nodes=8, min_samples_leaf=100, early_stopping=False, random_state=RANDOM_STATE)),
}
Xc_train, Xc_test = X_train[FEATURES], X_test[FEATURES]
crow = []
for name, m in clf_models.items():
    cv_acc = cross_val_score(m, Xc_train, b_train, cv=cv5s, scoring="accuracy").mean()
    m.fit(Xc_train, b_train); p_ = m.predict(Xc_test)
    crow.append({"Model": name, "CV accuracy": cv_acc, "Test accuracy": accuracy_score(b_test, p_), "Test macro-F1": f1_score(b_test, p_, average="macro"),
                 "Train accuracy": accuracy_score(b_train, m.predict(Xc_train))})
cres = pd.DataFrame(crow).set_index("Model"); cres.to_csv(OUT_DIR / "table_classification_models.csv"); print(cres.round(4).to_string())
best_clf = cres.drop(index=["Random guess (class frequencies)", "Majority class"])["CV accuracy"].idxmax()
p_best = clf_models[best_clf].predict(Xc_test)
cm = confusion_matrix(b_test, p_best, labels=BUCKET_ORDER)
n_correct = int((p_best == b_test.values).sum()); n_test_c = len(b_test)
binom = stats.binomtest(n_correct, n_test_c, 1 / 6, alternative="greater")
rep = classification_report(b_test, p_best, labels=BUCKET_ORDER, output_dict=True, zero_division=0)
pd.DataFrame(rep).T.round(4).to_csv(OUT_DIR / "table_classification_report.csv")

plt.figure(figsize=(6.4, 5.0))
sns.heatmap(cm, annot=True, fmt="d", cmap="Blues", xticklabels=BUCKET_ORDER, yticklabels=BUCKET_ORDER, cbar_kws={"shrink": 0.8, "label": "Records"})
plt.gca().grid(False); plt.xlabel("Predicted bucket"); plt.ylabel("Actual bucket"); plt.xticks(rotation=30, ha="right")
save_fig("fig11_confusion_matrix")

# Binary problem: AQI above 300 (Very Poor / Severe range) -----------------------------------------------------------------------
yh_train, yh_test = (y_train > 300).astype(int), (y_test > 300).astype(int)
hgb_bin = pipe(HistGradientBoostingClassifier(max_iter=60, learning_rate=0.05, max_leaf_nodes=8, min_samples_leaf=100, early_stopping=False, random_state=RANDOM_STATE)).fit(Xc_train, yh_train)
proba = hgb_bin.predict_proba(Xc_test)[:, 1]; auc = roc_auc_score(yh_test, proba)
aucs = [roc_auc_score(yh_test.values[i], proba[i]) for i in (rng.integers(0, n_t, n_t) for _ in range(500))]
R["cls"] = {"best": best_clf, "models": cres.round(6).to_dict("index"), "n_correct": n_correct, "n_test": n_test_c, "accuracy": n_correct / n_test_c,
            "macro_f1": float(f1_score(b_test, p_best, average="macro")), "binom_p": float(binom.pvalue), "chance": 1 / 6,
            "cm": cm.tolist(), "labels": BUCKET_ORDER, "report": {k: {m: float(v) for m, v in d.items()} for k, d in rep.items() if isinstance(d, dict)},
            "auc": float(auc), "auc_ci": [float(np.percentile(aucs, 2.5)), float(np.percentile(aucs, 97.5))], "high_share": float(yh_test.mean())}
print(R["cls"]["accuracy"], R["cls"]["binom_p"], auc)

# %% id=significance
# Permutation test: is the cross-validated R2 any better than what shuffled targets give?  ---------------------------------------
pt_model = pipe(HistGradientBoostingRegressor(learning_rate=0.05, max_iter=100, max_leaf_nodes=8, min_samples_leaf=100, early_stopping=False, random_state=RANDOM_STATE))
score, perm_scores, pval = permutation_test_score(pt_model, X_train[FEATURES], y_train, scoring="r2", cv=KFold(3, shuffle=True, random_state=RANDOM_STATE),
                                                  n_permutations=40, random_state=RANDOM_STATE, n_jobs=1)
plt.figure(figsize=(6.6, 3.4))
plt.hist(perm_scores, bins=14, color=C_GREY, edgecolor="white", label="Shuffled targets (40 permutations)")
plt.axvline(score, color=C_RED, lw=2.2, label=f"Real targets: R² = {score:.4f}")
plt.xlabel("Cross-validated R²"); plt.ylabel("Count"); plt.legend()
save_fig("fig12_permutation_test")
R["perm"] = {"score": float(score), "null_mean": float(perm_scores.mean()), "null_std": float(perm_scores.std()), "p": float(pval), "n": 40}

# Robustness of the final model: chronological hold-out and unseen cities ------------------------------------------------------------
tr_m, te_m = df["year"] <= 2022, df["year"] >= 2023
m_time = clone(final_model).fit(df.loc[tr_m, ALL_COLS], df.loc[tr_m, TARGET])
time_res = reg_metrics(df.loc[te_m, TARGET], m_time.predict(df.loc[te_m, ALL_COLS]))
base_time = reg_metrics(df.loc[te_m, TARGET], np.full(int(te_m.sum()), df.loc[tr_m, TARGET].mean()))
gcv = cross_validate(clone(final_model), df[ALL_COLS], df[TARGET], groups=df["City"], cv=GroupKFold(5), scoring=scoring)
rob = pd.DataFrame([
    {"Validation design": "Random 80/20 hold-out (main result)", "R2": metrics["R2"], "RMSE": metrics["RMSE"]},
    {"Validation design": "5-fold CV on training set", "R2": res.loc[FINAL_NAME, "CV R2"], "RMSE": res.loc[FINAL_NAME, "CV RMSE"]},
    {"Validation design": "Chronological: train 2015-2022, test 2023-2024", "R2": time_res["R2"], "RMSE": time_res["RMSE"]},
    {"Validation design": "Unseen cities (leave-one-city-out)", "R2": gcv["test_r2"].mean(), "RMSE": -gcv["test_rmse"].mean()},
])
rob.round(5).to_csv(OUT_DIR / "table_robustness.csv", index=False)
R["robustness"] = rob.round(6).to_dict("records"); R["time_baseline"] = {k: float(v) for k, v in base_time.items()}
print(rob.round(4).to_string()); print(R["perm"], R["boot"])

# %% id=importance
# Permutation importance of the final model on the test set (supplied AQI) --------------------------------------------------------
pi = permutation_importance(final_model, X_test[FEATURES], y_test, n_repeats=5, random_state=RANDOM_STATE, scoring="neg_root_mean_squared_error", n_jobs=1)
imp = pd.DataFrame({"feature": FEATURES, "importance": pi.importances_mean, "std": pi.importances_std}).sort_values("importance", ascending=False)
imp.round(5).to_csv(OUT_DIR / "table_permutation_importance.csv", index=False)
R["importance"] = imp.round(5).to_dict("records")

# %% id=positive_control
# Positive control: the SAME pipeline applied to a target that really is a function of the pollutants ---------------------------------
yr_train, yr_test = train_df["AQI_ref"], test_df["AQI_ref"]
pc_models = {"Linear Regression": pipe(LinearRegression()),
             "Decision Tree": pipe(DecisionTreeRegressor(min_samples_leaf=3, random_state=RANDOM_STATE)),
             "Random Forest": pipe(RandomForestRegressor(n_estimators=100, min_samples_leaf=2, n_jobs=-1, random_state=RANDOM_STATE)),
             "Gradient Boosting": pipe(HistGradientBoostingRegressor(max_iter=400, learning_rate=0.1, early_stopping=False, random_state=RANDOM_STATE))}
pc_rows = []
for name, m in pc_models.items():
    m.fit(X_train[FEATURES], yr_train); te = reg_metrics(yr_test, m.predict(X_test[FEATURES]))
    pc_rows.append({"Model": name, **{f"Test {k}": v for k, v in te.items()}})
pc = pd.DataFrame(pc_rows).set_index("Model"); pc.to_csv(OUT_DIR / "table_positive_control.csv"); print(pc.round(4).to_string())
pc_best = pc["Test R2"].idxmax()
pc_imp = permutation_importance(pc_models[pc_best], X_test[FEATURES], yr_test, n_repeats=3, random_state=RANDOM_STATE, scoring="neg_root_mean_squared_error", n_jobs=1)
pci = pd.DataFrame({"feature": FEATURES, "importance": pc_imp.importances_mean}).sort_values("importance", ascending=False)

fig, ax = plt.subplots(1, 2, figsize=(10, 3.8))
top_a = imp.head(6)[::-1]; ax[0].barh(top_a["feature"], top_a["importance"], color=C_GREY); ax[0].axvline(0, color="black", lw=0.8)
ax[0].set(xlabel="Increase in test RMSE (AQI points)", title="(a) Supplied AQI - final model")
top_b = pci.head(6)[::-1]; ax[1].barh(top_b["feature"], top_b["importance"], color=C_MAIN)
ax[1].set(xlabel="Increase in test RMSE (AQI points)", title=f"(b) Reference AQI - {pc_best}")
from matplotlib.ticker import MaxNLocator, FormatStrFormatter
ax[0].xaxis.set_major_locator(MaxNLocator(3)); ax[0].xaxis.set_major_formatter(FormatStrFormatter("%.4f"))
save_fig("fig13_positive_control")
R["pc"] = {"models": pc.round(6).to_dict("index"), "best": pc_best, "imp": pci.head(6).round(3).to_dict("records"),
           "imp_supplied": imp.head(6).round(4).to_dict("records")}

# Save the final model ----------------------------------------------------------------------------------------------------------------
joblib.dump({"model": final_model, "features": FEATURES, "cpcb_breakpoints": CPCB_BP}, MODEL_DIR / "final_model.joblib", compress=3)
R["model_file_mb"] = round((MODEL_DIR / "final_model.joblib").stat().st_size / 1e6, 2)

# %% id=export
with open(OUT_DIR / "results.json", "w") as f:
    json.dump(R, f, indent=2, default=lambda o: o.item() if hasattr(o, "item") else str(o))
print("Saved results.json with", len(R), "top-level entries")
