# IVF Dataset EDA
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns

# ===============================
# 1. Import the Dataset
# ===============================
#  file path
df = pd.read_excel("D:/JOB/Project_IVF/Reports and Dashboard/Data/Reports and Dashboards Data2.xlsx")

# Show first few rows
print("First 5 rows:")
print(df.head())

# ===============================
# 2. Basic Info
# ===============================
print("\nDataset Shape:", df.shape)
print("\nColumn Names:\n", df.columns)
print("\nData Types:")
print(df.dtypes)

# ===============================
# 3. Missing Values
# ===============================
print("\nMissing Values:")
print(df.isnull().sum())

# Percentage of missing values
missing_percent = df.isnull().mean() * 100
print("\nMissing Values (%):")
print(missing_percent.sort_values(ascending=False))

# ===============================
# 4. Summary Statistics
# ===============================
print("\nStatistical Summary (Numerical Columns):")
print(df.describe())

print("\nCategorical Summary:")
print(df.describe(include=['object']))

# ===============================
# 5. Duplicate Check
# ===============================
print("\nDuplicate Rows:", df.duplicated().sum())

# ===============================
# 6. Univariate Analysis
# ===============================
plt.figure(figsize=(6,4))
sns.histplot(df['Age'], kde=True, bins=10)
plt.title('Age Distribution')
plt.show()

plt.figure(figsize=(6,4))
sns.histplot(df['AMH ng/ml'], kde=True)
plt.title('AMH Distribution')
plt.show()

plt.figure(figsize=(6,4))
sns.countplot(x='Result', data=df)
plt.title('Treatment Outcome Distribution')
plt.xticks(rotation=45)
plt.show()

# ===============================
# 7. Bivariate Analysis
# ===============================
# Age vs Result
plt.figure(figsize=(6,4))
sns.boxplot(x='Result', y='Age', data=df)
plt.title('Age vs IVF Result')
plt.show()

# AMH vs Total Oocytes
plt.figure(figsize=(6,4))
sns.scatterplot(x='AMH ng/ml', y='Total oocytes', data=df)
plt.title('AMH vs Total Oocytes')
plt.show()

# Cause vs Clinical Pregnancy
plt.figure(figsize=(8,4))
sns.countplot(x='Cause', hue='Clinical preg', data=df)
plt.title('Cause vs Clinical Pregnancy')
plt.xticks(rotation=45)
plt.show()

# ===============================
# 8. Correlation Heatmap
# ===============================
plt.figure(figsize=(10,6))
sns.heatmap(df.corr(numeric_only=True), annot=True, cmap='coolwarm')
plt.title('Correlation Heatmap')
plt.show()

# ===============================
# 9. Outcome Insights
# ===============================
result_counts = df['Result'].value_counts()
print("\nIVF Results Distribution:\n", result_counts)

success_rate = (df['Result'].value_counts(normalize=True) * 100).round(2)
print("\nSuccess Rate (%):\n", success_rate)

# ===============================
# 10. Save Cleaned Data
# ===============================
df.to_excel("D:/JOB/Project_IVF/Reports and Dashboard/Data/Reports and Dashboards Data2.xlsx", index=False)
print("\nCleaned dataset saved successfully!")


# ===============================================
# IVF Dataset Automated Insights
# ===============================================


# ===============================================
# IVF Dataset Automated Insights (Fixed Version)
# ===============================================

import pandas as pd
import numpy as np

# Load dataset
df = pd.read_excel("D:/JOB/Project_IVF/Reports and Dashboard/Data/Reports and Dashboards Data2.xlsx")

# Clean column names
df.columns = df.columns.str.strip()

# ------------------------------------------
# 🩺 Convert Result to numeric success flag
# ------------------------------------------
# Make text lowercase, convert to string, and detect positive keywords
df['Result'] = df['Result'].astype(str).str.lower()

df['Result_num'] = df['Result'].apply(
    lambda x: 1 if any(keyword in x for keyword in ['pos', 'preg', 'ongo', 'success', '1', 'clinical']) else 0
)

print("✅ Unique Result values:", df['Result'].unique())
print("✅ Result counts:\n", df['Result_num'].value_counts())

# ------------------------------------------
# 1️⃣ Success rate by Age Group
# ------------------------------------------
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

# ------------------------------------------
# 2️⃣ Success rate by AMH Category
# ------------------------------------------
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

# ------------------------------------------
# 3️⃣ Success rate by Cause of Infertility
# ------------------------------------------
success_rate_cause = (
    df.groupby('Cause')['Result_num']
    .mean()
    .reset_index(name='Success Rate (%)')
    .sort_values(by='Success Rate (%)', ascending=False)
)
success_rate_cause['Success Rate (%)'] *= 100

print("\n=== IVF Success Rate by Cause of Infertility ===")
print(success_rate_cause)

# ------------------------------------------
# 4️⃣ Correlation between numeric features and Result
# ------------------------------------------
num_cols = df.select_dtypes(include=['int64', 'float64']).columns
correlation = df[num_cols].corrwith(df['Result_num']).sort_values(ascending=False)

print("\n=== Correlation of Numeric Features with IVF Success ===")
print(correlation)

# ------------------------------------------
# 5️⃣ Save insights to Excel
# ------------------------------------------
with pd.ExcelWriter("D:/JOB/Project_IVF/ivf_insights_fixed.xlsx") as writer:
    success_rate_age.to_excel(writer, sheet_name="Age Group Success", index=False)
    success_rate_amh.to_excel(writer, sheet_name="AMH Success", index=False)
    success_rate_cause.to_excel(writer, sheet_name="Cause Success", index=False)
    correlation.to_frame("Correlation with Success").to_excel(writer, sheet_name="Correlations")

print("\n✅ Automated insights saved to 'ivf_insights_fixed.xlsx'")
