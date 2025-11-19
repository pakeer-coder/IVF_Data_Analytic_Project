# ---------------------------------------------
# IVF Neonatal Outcomes EDA (Excel Input & Output)
# ---------------------------------------------

import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
import os

# --------------------------
# 1️⃣ Load Data from Excel
# --------------------------
# file_path
file_path = "D:/JOB/Project_IVF/Reports and Dashboard/Data/offspring_data.xlsx"

df = pd.read_excel(file_path)
print(" Excel file loaded successfully!")
print("\n--- Data Preview ---")
print(df.head())

# --------------------------
# 2️⃣ Data Cleaning
# --------------------------
df.rename(columns={
    "group(1=CHM 2=non-CHM)": "Group",
    "weight(kg)": "Weight_kg",
    "gender（0=male 1=female）": "Gender"
}, inplace=True)

print("\n--- Data Info ---")
print(df.info())

print("\n--- Missing Values Before Cleaning ---")
print(df.isnull().sum())

# Handle missing textual data
if "note" in df.columns:
    df["note"].fillna("No remarks", inplace=True)

# Convert numeric columns
numeric_cols = ["Weight_kg", "APGAR"]
for col in numeric_cols:
    df[col] = pd.to_numeric(df[col], errors='coerce')

#  Fill missing numeric data using median (more robust than mean)
for col in numeric_cols:
    median_val = df[col].median()
    df[col].fillna(median_val, inplace=True)

#  Fill missing Group or Gender with mode (most frequent value)
for col in ["Group", "Gender"]:
    if col in df.columns:
        mode_val = df[col].mode()[0]
        df[col].fillna(mode_val, inplace=True)

print("\n--- Missing Values After Cleaning ---")
print(df.isnull().sum())

# --------------------------
# 3️⃣ Descriptive Statistics
# --------------------------
print("\n--- Descriptive Statistics ---")
print(df.describe())

# --------------------------
# 4️⃣ Data Visualization
# --------------------------
plt.figure(figsize=(12, 6))

# Weight distribution
plt.subplot(1, 2, 1)
sns.histplot(df["Weight_kg"], kde=True, color='skyblue')
plt.title("Distribution of Birth Weight (kg)")
plt.xlabel("Weight (kg)")
plt.show()

# APGAR by group
plt.subplot(1, 2, 2)
sns.barplot(x="Group", y="APGAR", data=df, palette="viridis")
plt.title("APGAR Score by Group")
plt.xlabel("Group (1=CHM, 2=non-CHM)")
plt.ylabel("APGAR Score")

plt.tight_layout()
plt.show()

# Gender distribution
plt.figure(figsize=(4, 4))
sns.countplot(x="Gender", data=df, palette="pastel")
plt.title("Gender Distribution (0=Male, 1=Female)")
plt.show()

# --------------------------
# 5️⃣ Insights
# --------------------------
print("\n--- Insights ---")

mean_weight = df["Weight_kg"].mean()
mean_apgar = df["APGAR"].mean()

if mean_weight < 2.5:
    print("⚠️ Average birth weight indicates possible low birth weight.")
else:
    print(f"✅ Average birth weight ({mean_weight:.2f} kg) is within the normal range (2.5–4.0 kg).")

if mean_apgar >= 7:
    print(f"✅ Average APGAR score ({mean_apgar:.1f}) suggests healthy newborns.")
else:
    print(f"⚠️ Average APGAR score ({mean_apgar:.1f}) is below normal — may indicate distress at birth.")

print("\nGender Distribution:")
gender_counts = df["Gender"].value_counts(normalize=True) * 100
print(gender_counts.round(2).astype(str) + "%")

# --------------------------
# 6️⃣ Save Cleaned Data (Excel Only)
# --------------------------
save_path = "D:/JOB/Project_IVF/Reports and Dashboard/Data/offspring_cleaned_data.xlsx"

# Create folder if missing
os.makedirs(os.path.dirname(save_path), exist_ok=True)

df.to_excel(save_path, index=False)
print("\n✅ Cleaned Excel file saved successfully at:")
print(save_path)
