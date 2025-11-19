# ============================================================
# IVF Dataset EDA + Automated Insights
# ============================================================

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
import warnings
warnings.filterwarnings("ignore")

# ===============================
# 1️⃣ Import the Dataset
# ===============================
file_path = "D:/JOB/Project_IVF/Reports and Dashboard/Data/Reports and Dashboards Data1.xlsx"
df = pd.read_excel(file_path)

# Clean column names
df.columns = df.columns.str.strip()

print("✅ Data Loaded Successfully")
print("Shape:", df.shape)
print("Columns:", df.columns.tolist())

# ===============================
# 2️⃣ Basic Info
# ===============================
print("\n=== Data Info ===")
print(df.info())

print("\n=== Missing Values ===")
missing = df.isnull().sum()
print(missing[missing > 0])

# ===============================
# 3️⃣ Descriptive Statistics
# ===============================
print("\n=== Summary Statistics (Numeric) ===")
print(df.describe())

print("\n=== Summary Statistics (Categorical) ===")
print(df.describe(include='object'))

# ===============================
# 4️⃣ Duplicate Check
# ===============================
print("\nDuplicate Rows:", df.duplicated().sum())

# ===============================
# 5️⃣ Univariate Analysis
# ===============================
numeric_features = ['Age', 'AMH ng/ml', 'Total oocytes']
for col in numeric_features:
    if col in df.columns:
        plt.figure(figsize=(6, 4))
        sns.histplot(df[col], kde=True, bins=20)
        plt.title(f'{col} Distribution')
        plt.show()

# Categorical: Result
if 'Result' in df.columns:
    plt.figure(figsize=(6, 4))
    sns.countplot(x='Result', data=df)
    plt.title('IVF Result Distribution')
    plt.xticks(rotation=45)
    plt.show()

# ===============================
# 6️⃣ Bivariate Analysis
# ===============================
# Age vs Result
if {'Age', 'Result'}.issubset(df.columns):
    plt.figure(figsize=(6, 4))
    sns.boxplot(x='Result', y='Age', data=df)
    plt.title('Age vs IVF Result')
    plt.show()

# AMH vs Total Oocytes
if {'AMH ng/ml', 'Total oocytes'}.issubset(df.columns):
    plt.figure(figsize=(6, 4))
    sns.scatterplot(x='AMH ng/ml', y='Total oocytes', data=df)
    plt.title('AMH vs Total Oocytes')
    plt.show()

# Cause vs Clinical Pregnancy
if {'Cause', 'Clinical preg'}.issubset(df.columns):
    plt.figure(figsize=(8, 4))
    sns.countplot(x='Cause', hue='Clinical preg', data=df)
    plt.title('Cause vs Clinical Pregnancy')
    plt.xticks(rotation=45)
    plt.show()

# ===============================
# 7️⃣ Correlation Heatmap
# ===============================
plt.figure(figsize=(10, 6))
sns.heatmap(df.corr(numeric_only=True), annot=True, cmap='coolwarm', fmt=".2f")
plt.title('Correlation Heatmap')
plt.show()

# ===============================
# 8️⃣ IVF Automated Insights
# ===============================

# Convert 'Result' to success flag
df['Result'] = df['Result'].astype(str).str.lower()
df['Result_num'] = df['Result'].apply(
    lambda x: 1 if any(keyword in x for keyword in ['pos', 'preg', 'ongo', 'success', '1', 'clinical']) else 0
)

print("\n✅ Unique Result Values:", df['Result'].unique())
print("✅ Result Counts:\n", df['Result_num'].value_counts())

# --- Success Rate by Age Group ---
if 'Age' in df.columns:
    bins = [18, 25, 30, 35, 40, 45, 50]
    labels = ['18-25', '26-30', '31-35', '36-40', '41-45', '46-50']
    df['Age_Group'] = pd.cut(df['Age'], bins=bins, labels=labels, right=False)

    success_rate_age = (
        df.groupby('Age_Group')['Result_num']
        .mean()
        .reset_index(name='Success Rate (%)')
    )
    success_rate_age['Success Rate (%)'] *= 100
    print("\n=== IVF Success Rate by Age Group ===")
    print(success_rate_age)

# --- Success Rate by AMH Category ---
if 'AMH ng/ml' in df.columns:
    def amh_category(amh):
        if amh < 1.0:
            return 'Low'
        elif 1.0 <= amh < 3.5:
            return 'Normal'
        else:
            return 'High'

    df['AMH_Category'] = df['AMH ng/ml'].apply(amh_category)

    success_rate_amh = (
        df.groupby('AMH_Category')['Result_num']
        .mean()
        .reset_index(name='Success Rate (%)')
    )
    success_rate_amh['Success Rate (%)'] *= 100
    print("\n=== IVF Success Rate by AMH Category ===")
    print(success_rate_amh)

# --- Success Rate by Cause ---
if 'Cause' in df.columns:
    success_rate_cause = (
        df.groupby('Cause')['Result_num']
        .mean()
        .reset_index(name='Success Rate (%)')
        .sort_values(by='Success Rate (%)', ascending=False)
    )
    success_rate_cause['Success Rate (%)'] *= 100
    print("\n=== IVF Success Rate by Cause ===")
    print(success_rate_cause)

# --- Correlation with Success ---
num_cols = df.select_dtypes(include=['int64', 'float64']).columns
correlation = df[num_cols].corrwith(df['Result_num']).sort_values(ascending=False)
print("\n=== Correlation of Numeric Features with IVF Success ===")
print(correlation)

# ===============================
# 9️⃣ Save Outputs
# ===============================
clean_path = "D:/JOB/Project_IVF/Reports and Dashboard/Data/Reports_and_Dashboards_Data2_cleaned.xlsx"
df.to_excel(clean_path, index=False)
print(f"\n✅ Cleaned dataset saved to:\n{clean_path}")

# Save insights
insights_path = "D:/JOB/Project_IVF/ivf_insights_final.xlsx"
with pd.ExcelWriter(insights_path) as writer:
    if 'success_rate_age' in locals():
        success_rate_age.to_excel(writer, sheet_name="Age Group Success", index=False)
    if 'success_rate_amh' in locals():
        success_rate_amh.to_excel(writer, sheet_name="AMH Success", index=False)
    if 'success_rate_cause' in locals():
        success_rate_cause.to_excel(writer, sheet_name="Cause Success", index=False)
    correlation.to_frame("Correlation with Success").to_excel(writer, sheet_name="Correlations")

print(f"✅ Insights saved to:\n{insights_path}")
print("\n🎯 EDA and Automated Insights Completed Successfully!")
