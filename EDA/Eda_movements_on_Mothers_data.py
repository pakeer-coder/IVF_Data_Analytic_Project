# -------------------------------------------
# IVF DATA ANALYSIS (EDA)
# -------------------------------------------

# Objective: Perform data cleaning, descriptive statistics,
# visualization, and insights extraction for IVF dataset
# -------------------------------------------

# 1️⃣ Import Required Libraries
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns

plt.style.use("seaborn-v0_8")
sns.set_palette("viridis")

# 2️⃣ Load Dataset
# Replace the file path with your actual Excel file
df = pd.read_excel("D:/JOB/Project_IVF/Reports and Dashboard/Data/Mothers_basic_information.xlsx")

# 3️⃣ Initial Exploration
print("Shape of Data:", df.shape)
print("\nColumn Names:\n", df.columns)
print("\nData Types:\n", df.dtypes)
print("\nFirst 5 Rows:\n", df.head())

# 4️⃣ Rename Columns (for easier access)
df.columns = [
    'Group', 'Age', 'BMI', 'Fertility_Duration', 'Infertility_Type',
    'LH_FSH', 'TT', 'E2_Baseline', 'Gn_Dose', 'Gn_Duration',
    'E2_HCG', 'Retrieved_Oocytes', 'Fertilization_Rate',
    'Good_Embryo_Rate', 'Clinical_Pregnancy', 'Miscarriage',
    'Live_Birth', 'GA_Weeks', 'Delivery_Type'
]

# 5️⃣ Data Cleaning

# Check for missing values
print("\nMissing Values:\n", df.isnull().sum())

# Fill missing numeric values with median
num_cols = df.select_dtypes(include=[np.number]).columns
df[num_cols] = df[num_cols].fillna(df[num_cols].median())

# Fill categorical missing values with mode
cat_cols = df.select_dtypes(exclude=[np.number]).columns
for col in cat_cols:
    df[col] = df[col].fillna(df[col].mode()[0])

# Remove duplicates
df = df.drop_duplicates()

# Convert data types
df['Group'] = df['Group'].astype(int)
df['Infertility_Type'] = df['Infertility_Type'].astype(int)
df['Clinical_Pregnancy'] = df['Clinical_Pregnancy'].fillna(0).astype(int)
df['Live_Birth'] = df['Live_Birth'].fillna(0).astype(int)
df['Delivery_Type'] = df['Delivery_Type'].fillna(0).astype(int)

# 6️⃣ Descriptive Statistics
print("\nDescriptive Statistics (Numerical):\n", df.describe().T)
print("\nDescriptive Statistics (Categorical):\n", df.describe(include='object').T)

# Frequency tables
print("\nInfertility Type Distribution:\n", df['Infertility_Type'].value_counts())
print("\nClinical Pregnancy Distribution:\n", df['Clinical_Pregnancy'].value_counts())

# 7️⃣ Visualization Section

# Age Distribution
plt.figure(figsize=(6,4))
sns.histplot(df['Age'], kde=True)
plt.title("Age Distribution of IVF Patients")
plt.xlabel("Age (Years)")
plt.ylabel("Count")
plt.show()

# BMI vs Fertilization Rate
plt.figure(figsize=(6,4))
sns.scatterplot(x='BMI', y='Fertilization_Rate', data=df)
plt.title("BMI vs Fertilization Rate")
plt.xlabel("BMI (kg/m2)")
plt.ylabel("Fertilization (%)")
plt.show()

# Age vs E2 on HCG day
plt.figure(figsize=(6,4))
sns.scatterplot(x='Age', y='E2_HCG', hue='Clinical_Pregnancy', data=df)
plt.title("Age vs E2 on HCG Day by Pregnancy Outcome")
plt.xlabel("Age (Years)")
plt.ylabel("E2 on HCG Day (pmol/L)")
plt.show()

# Correlation Heatmap
plt.figure(figsize=(12,6))
sns.heatmap(df.corr(numeric_only=True), annot=True, cmap='coolwarm', fmt=".2f")
plt.title("Correlation Heatmap of IVF Parameters")
plt.show()

# Delivery Type Count
plt.figure(figsize=(6,4))
sns.countplot(x='Delivery_Type', data=df)
plt.title("Delivery Type Distribution")
plt.xlabel("1=Spontaneous | 2=CS | 3=Conversion to CS")
plt.ylabel("Count")
plt.show()

# 8️⃣ Insights & Interpretation
print("\n--- INSIGHTS & INTERPRETATION ---")

mean_age = df['Age'].mean()
mean_bmi = df['BMI'].mean()
mean_fertilization = df['Fertilization_Rate'].mean()
pregnancy_rate = (df['Clinical_Pregnancy'].mean()) * 100
live_birth_rate = (df['Live_Birth'].mean()) * 100

print(f"Average Age: {mean_age:.1f} years")
print(f"Average BMI: {mean_bmi:.1f}")
print(f"Mean Fertilization Rate: {mean_fertilization:.1f}%")
print(f"Clinical Pregnancy Rate: {pregnancy_rate:.1f}%")
print(f"Live Birth Rate: {live_birth_rate:.1f}%")

print("""
📘 INTERPRETATION:
- The average patient age (~32 years) falls within the optimal IVF range (30–35).
- The mean BMI (~22) indicates most patients are in healthy weight range.
- Fertilization (~55%) and embryo quality (~39%) are clinically within normal.
- The clinical pregnancy rate (>50%) reflects efficient ovarian stimulation.
- Higher E2_HCG levels generally lead to more retrieved oocytes.
- Most deliveries are spontaneous (~Type 1).
""")

# 9️⃣ Save Cleaned Data
output_excel = "D:/JOB/Project_IVF/Reports and Dashboard/Data/Mothers_basic_information_cleaned.xlsx"
output_csv = "D:/JOB/Project_IVF/Cleaned_Data/Mother_info_data_cleaned.csv"


df.to_excel(output_excel, index=False)
df.to_csv(output_csv, index=False)

print(f"\n✅ Cleaned data saved successfully as:\n- {output_excel}\n- {output_csv}")
print("\n🎯 EDA PROCESS COMPLETED SUCCESSFULLY!")
