"""
Comprehensive IVF EDA script (Basic EDA + Full IVF Analysis + Visualizations)

Usage:
- Replace INPUT_FILE with your Excel path.
- Run in a Python environment with pandas, numpy, matplotlib, seaborn, openpyxl installed.

Outputs:
- ivf_eda_summary.xlsx  -> tables: basic summary, missing, uniques, insights
- PNG plots saved in ./ivf_plots/
- Printed summaries in console
"""

import os
import sys
import math
import datetime
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns

# ---------- User config ----------
INPUT_FILE = r"D:/JOB/Project_IVF/Reports and Dashboard/Data/Reports and Dashboards Data3.xlsx"   # <- update path
OUTPUT_DIR = r"D:/JOB/Project_IVF/ivf_eda_output"       # <- update if you like
os.makedirs(OUTPUT_DIR, exist_ok=True)
PLOTS_DIR = os.path.join(OUTPUT_DIR, "ivf_plots")
os.makedirs(PLOTS_DIR, exist_ok=True)

# ---------- Helpers ----------
def safe_to_numeric(series):
    """Convert to numeric, coerce errors to NaN."""
    return pd.to_numeric(series.astype(str).str.replace(',', '').str.strip(), errors='coerce')

def detect_and_convert_amh(series):
    """
    Detect if AMH values are in pmol/L or ng/ml.
    Conversion: 1 ng/ml ≈ 7.14 pmol/L
    If median or mean >> 10, assume pmol/L and convert to ng/ml.
    Returns series in ng/ml (float).
    """
    s = safe_to_numeric(series)
    if s.dropna().empty:
        return s  # empty or all NaN
    median = s.dropna().median()
    if median > 10:  # likely pmol/L
        return s / 7.14
    else:
        return s

def flexible_success_flag(series):
    """
    Create a binary success flag from an outcome/result column.
    Detects common keywords: 'pos', 'preg', 'ongo', 'deliver', 'live', 'clinical', '1', 'yes', 'success'
    Also handles numeric 1/0.
    """
    s = series.astype(str).str.lower().fillna('')
    def is_success(x):
        # numeric
        try:
            if str(x).strip() in ['1', '1.0']:
                return 1
        except:
            pass
        keywords = ['pos', 'preg', 'ongo', 'deliver', 'live', 'clinical', 'success', 'yes']
        return 1 if any(k in x for k in keywords) else 0
    return s.apply(is_success)

def save_fig(fig, name):
    fname = os.path.join(PLOTS_DIR, f"{name}.png")
    fig.savefig(fname, bbox_inches='tight', dpi=150)
    plt.close(fig)
    return fname

# ---------- Load data ----------
print("Loading file:", INPUT_FILE)
try:
    df = pd.read_excel(INPUT_FILE, engine="openpyxl")
except Exception as e:
    print("Error loading file:", e)
    sys.exit(1)

# Normalize column names
df.columns = df.columns.str.strip()

# ---------- Basic EDA ----------
basic_info = {
    "shape": df.shape,
    "columns": df.columns.tolist(),
    "dtypes": df.dtypes.apply(lambda x: x.name).to_dict()
}
print("\nBasic info:", basic_info)

# Head & sample
print("\nFirst 5 rows:")
print(df.head().T.iloc[:20])  # print first 20 columns transposed for visibility

# Missing values
missing_count = df.isnull().sum().sort_values(ascending=False)
missing_pct = (df.isnull().mean() * 100).round(2).sort_values(ascending=False)
missing_df = pd.concat([missing_count, missing_pct], axis=1)
missing_df.columns = ['missing_count', 'missing_percent']
print("\nMissing values (top 20):")
print(missing_df.head(20))

# Unique values & sample uniques for categorical columns (limit output)
cat_cols = df.select_dtypes(include=['object', 'category']).columns.tolist()
unique_summary = []
for col in cat_cols:
    unique_vals = df[col].dropna().unique()
    unique_summary.append({
        "column": col,
        "n_unique": len(unique_vals),
        "sample_values": list(unique_vals[:10])
    })
unique_df = pd.DataFrame(unique_summary).sort_values("n_unique", ascending=False)
print("\nCategorical unique counts (sample):")
print(unique_df.head(40))

# Numerical summary
num_df = df.select_dtypes(include=[np.number])
if num_df.shape[1] > 0:
    print("\nNumeric summary (describe):")
    print(num_df.describe().T)
else:
    print("\nNo numeric columns auto-detected.")

# ---------- Data cleaning & typed columns ----------
# Common column name mapping to standard names we will use
col_map = {}
# Try detect AMH, Age, Outcome/Result, AFC/Antral count, Serum FSH, Estradiol, Number of oocytes, Number of embryos, Date of first presentation
candidates = {c.lower(): c for c in df.columns}

def find_column(keyword_list):
    for kw in keyword_list:
        for low, orig in candidates.items():
            if kw in low:
                return orig
    return None

COL_AGE = find_column(['age (in years)', 'age', 'age of'])
COL_AMH = find_column(['amh', 'serum amh'])
COL_AFC = find_column(['antral', 'afc', 'antral follicle'])
COL_FSH = find_column(['fsh', 'serum fsh'])
COL_AFC_VALUE = COL_AFC  # may be same
COL_OOCYTES = find_column(['oocytes retrieved', 'number of oocytes', 'number of oocytes retrieved'])
COL_RESULT = find_column(['outcome', 'result', 'pregnancy outcome', 'pregnancy outcome: number', 'pregnancy outcome'])
COL_DATE = find_column(['date of first presentation', 'date', 'date pregnancy was confirmed'])

print("\nColumn mapping detected (best-effort):")
print("AGE:", COL_AGE)
print("AMH:", COL_AMH)
print("AFC:", COL_AFC)
print("FSH:", COL_FSH)
print("OOCYTES:", COL_OOCYTES)
print("RESULT/OUTCOME:", COL_RESULT)
print("DATE:", COL_DATE)

# Cast numeric columns that might be strings
if COL_AGE:
    df[COL_AGE] = safe_to_numeric(df[COL_AGE]).astype('Int64')
if COL_OOCYTES:
    df[COL_OOCYTES] = safe_to_numeric(df[COL_OOCYTES]).astype('Int64')
if COL_FSH:
    df[COL_FSH] = safe_to_numeric(df[COL_FSH])
if COL_AFC_VALUE:
    df[COL_AFC_VALUE] = safe_to_numeric(df[COL_AFC_VALUE])
if COL_AMH:
    df["AMH_ng_per_ml"] = detect_and_convert_amh(df[COL_AMH])  # create standardized AMH in ng/ml
else:
    df["AMH_ng_per_ml"] = np.nan

# Parse date column if exists
if COL_DATE:
    try:
        df[COL_DATE + "_parsed"] = pd.to_datetime(df[COL_DATE], errors='coerce')
    except:
        df[COL_DATE + "_parsed"] = pd.NaT

# ---------- Create success flag ----------
if COL_RESULT:
    df['Outcome_raw'] = df[COL_RESULT].astype(str)
else:
    # fallback common columns
    df['Outcome_raw'] = df.filter(regex='preg|outcome|result', axis=1).astype(str).apply(lambda row: ' '.join(row.values), axis=1)

df['Success'] = flexible_success_flag(df['Outcome_raw'])
print("\nSuccess flag counts:\n", df['Success'].value_counts(dropna=False))

# ---------- Bucket Age Groups ----------
if COL_AGE:
    bins = [15, 25, 30, 35, 40, 45, 60]
    labels = ['<25', '25-29', '30-34', '35-39', '40-44', '45+']
    df['Age_Group'] = pd.cut(df[COL_AGE].astype(float), bins=bins, labels=labels, right=False)
else:
    df['Age_Group'] = np.nan

# ---------- AMH category using standardized ng/ml values ----------
def amh_cat_from_ng(amh_ng):
    try:
        if np.isnan(amh_ng):
            return np.nan
        if amh_ng < 1.0:
            return 'Low'
        elif 1.0 <= amh_ng < 3.5:
            return 'Normal'
        else:
            return 'High'
    except:
        return np.nan

df['AMH_Category'] = df['AMH_ng_per_ml'].apply(amh_cat_from_ng)

# ---------- Key aggregated insights ----------
# Success rate overall
overall_success_rate = df['Success'].mean() * 100 if 'Success' in df.columns else np.nan
print(f"\nOverall success rate (detected): {overall_success_rate:.2f}%")

# Success by Age Group
success_by_age = df.groupby('Age_Group')['Success'].agg(['count', 'sum', 'mean']).reset_index().rename(columns={'sum':'success_count','mean':'success_rate'})
if 'success_rate' in success_by_age.columns:
    success_by_age['success_rate_pct'] = (success_by_age['success_rate'] * 100).round(2)
print("\nSuccess by age group:")
print(success_by_age)

# Success by AMH Category
success_by_amh = df.groupby('AMH_Category')['Success'].agg(['count','sum','mean']).reset_index().rename(columns={'sum':'success_count','mean':'success_rate'})
if 'success_rate' in success_by_amh.columns:
    success_by_amh['success_rate_pct'] = (success_by_amh['success_rate'] * 100).round(2)
print("\nSuccess by AMH category:")
print(success_by_amh)

# Success by stimulation protocol or embryo type if present
protocol_col = find_column(['protocol','stimulation protocol','type of stimulation'])
if protocol_col:
    success_by_protocol = df.groupby(protocol_col)['Success'].agg(['count','sum','mean']).reset_index().rename(columns={'sum':'success_count','mean':'success_rate'})
    if 'success_rate' in success_by_protocol.columns:
        success_by_protocol['success_rate_pct'] = (success_by_protocol['success_rate'] * 100).round(2)
    print("\nSuccess by protocol (sample):")
    print(success_by_protocol.head(20))
else:
    success_by_protocol = pd.DataFrame()

# Complications distribution
complication_cols = [c for c in df.columns if 'Complications developed' in c or 'Complications' in c]
complications_summary = pd.Series(dtype=int)
if complication_cols:
    for c in complication_cols:
        complications_summary.loc[c] = df[c].notna().sum()
    complications_summary = complications_summary.sort_values(ascending=False)
    print("\nComplications columns detected and counts:")
    print(complications_summary.head(50))
else:
    print("\nNo explicit complications columns detected by keyword search.")

# Correlation: numeric features with Success
num_columns = df.select_dtypes(include=[np.number]).columns.tolist()
if 'Success' in num_columns:
    num_columns = [c for c in num_columns if c != 'Success']
if len(num_columns) > 0:
    corr_with_success = df[num_columns + ['Success']].corr(numeric_only=True)['Success'].drop('Success').sort_values(ascending=False)
    print("\nCorrelation of numeric features with Success:")
    print(corr_with_success)
else:
    corr_with_success = pd.Series(dtype=float)
    print("\nNo numeric columns to correlate with Success.")

# ---------- Visualizations ----------
sns.set(style="whitegrid", context='talk')

# 1. Age group vs success rate bar chart
try:
    fig = plt.figure(figsize=(8,5))
    ax = sns.barplot(data=success_by_age.dropna(subset=['Age_Group']), x='Age_Group', y='success_rate_pct')
    ax.set_title("Success Rate by Age Group (%)")
    ax.set_ylabel("Success rate (%)")
    ax.set_xlabel("Age group")
    save_fig(fig, "success_by_age_group")
    print("Saved: success_by_age_group.png")
except Exception as e:
    print("Could not plot success_by_age_group:", e)

# 2. AMH Category vs success rate
try:
    fig = plt.figure(figsize=(6,5))
    if not success_by_amh.empty:
        ax = sns.barplot(data=success_by_amh.dropna(subset=['AMH_Category']), x='AMH_Category', y='success_rate_pct', order=['Low','Normal','High'])
        ax.set_title("Success Rate by AMH Category (%)")
        ax.set_ylabel("Success rate (%)")
        ax.set_xlabel("AMH category")
        save_fig(fig, "success_by_amh_category")
        print("Saved: success_by_amh_category.png")
except Exception as e:
    print("Could not plot success_by_amh_category:", e)

# 3. Protocol vs success (top protocols)
try:
    if not success_by_protocol.empty:
        top = success_by_protocol.sort_values('count', ascending=False).head(15)
        fig = plt.figure(figsize=(10,5))
        ax = sns.barplot(data=top, x=protocol_col, y='success_rate_pct')
        ax.set_title("Top protocols - Success rate (%)")
        ax.set_ylabel("Success rate (%)")
        ax.set_xlabel(protocol_col)
        plt.xticks(rotation=45, ha='right')
        save_fig(fig, "success_by_protocol")
        print("Saved: success_by_protocol.png")
except Exception as e:
    print("Could not plot success_by_protocol:", e)

# 4. Correlation heatmap for numeric variables
try:
    numeric_for_corr = df[num_columns + ['Success']].dropna(axis=1, how='all')
    if not numeric_for_corr.empty:
        fig = plt.figure(figsize=(10,8))
        mat = numeric_for_corr.corr(numeric_only=True)
        sns.heatmap(mat, annot=True, fmt=".2f", cmap='coolwarm', square=False)
        plt.title("Correlation heatmap (numeric features)")
        save_fig(fig, "correlation_heatmap")
        print("Saved: correlation_heatmap.png")
except Exception as e:
    print("Could not plot correlation heatmap:", e)

# 5. Distribution plots for AMH (ng/ml) & AFC
try:
    if 'AMH_ng_per_ml' in df.columns:
        fig = plt.figure(figsize=(7,4))
        sns.histplot(df['AMH_ng_per_ml'].dropna(), kde=True)
        plt.title("Distribution of AMH (ng/ml) - standardized")
        save_fig(fig, "amh_distribution")
        print("Saved: amh_distribution.png")
except Exception as e:
    print("Could not plot AMH distribution:", e)

try:
    if COL_AFC_VALUE:
        fig = plt.figure(figsize=(7,4))
        sns.histplot(df[COL_AFC_VALUE].dropna(), kde=True)
        plt.title(f"Distribution of AFC ({COL_AFC_VALUE})")
        save_fig(fig, "afc_distribution")
        print("Saved: afc_distribution.png")
except Exception as e:
    print("Could not plot AFC distribution:", e)

# ---------- Save summaries to Excel ----------
timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
out_xlsx = os.path.join(OUTPUT_DIR, f"ivf_eda_summary_{timestamp}.xlsx")
with pd.ExcelWriter(out_xlsx, engine='openpyxl') as writer:
    # raw head
    df.head(200).to_excel(writer, sheet_name="sample_rows", index=False)
    # missing
    missing_df.to_excel(writer, sheet_name="missing_values")
    # unique summary
    unique_df.to_excel(writer, sheet_name="unique_summary", index=False)
    # numeric describe
    if num_df.shape[1] > 0:
        num_df.describe().T.to_excel(writer, sheet_name="numeric_summary")
    # success tables
    success_by_age.to_excel(writer, sheet_name="success_by_age", index=False)
    success_by_amh.to_excel(writer, sheet_name="success_by_amh", index=False)
    if not success_by_protocol.empty:
        success_by_protocol.to_excel(writer, sheet_name="success_by_protocol", index=False)
    # correlations
    if not corr_with_success.empty:
        corr_with_success.to_frame("corr_with_success").to_excel(writer, sheet_name="corr_with_success")
    # complications sample
    if not complications_summary.empty:
        complications_summary.to_frame("complication_counts").to_excel(writer, sheet_name="complications")
    # save full cleaned-ish df (a subset)
    df_sample_for_save = df.copy()
    # keep columns of interest first
    cols_to_keep = []
    if COL_DATE: cols_to_keep.append(COL_DATE)
    if COL_AGE: cols_to_keep.append(COL_AGE)
    if COL_AMH: cols_to_keep.append(COL_AMH)
    if COL_AFC: cols_to_keep.append(COL_AFC)
    if COL_OOCYTES: cols_to_keep.append(COL_OOCYTES)
    if COL_FSH: cols_to_keep.append(COL_FSH)
    if COL_RESULT: cols_to_keep.append(COL_RESULT)
    cols_to_keep += ['Age_Group','AMH_ng_per_ml','AMH_Category','Success','Outcome_raw']
    cols_to_keep = [c for c in cols_to_keep if c in df_sample_for_save.columns]
    df_sample_for_save[cols_to_keep].to_excel(writer, sheet_name="cleaned_sample", index=False)

print(f"\nAll outputs saved to:\n- Excel summary: {out_xlsx}\n- Plots folder: {PLOTS_DIR}")
print("Done.")
