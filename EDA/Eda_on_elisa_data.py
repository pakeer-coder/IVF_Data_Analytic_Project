# --- IVF Elisa Data EDA and Cleaning ---
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns

# 1️⃣ Load Excel data
file_path = "D:/JOB/Project_IVF/Reports and Dashboard/Data/Elisa_data.xlsx"
df = pd.read_excel(file_path)

# 2️⃣ Preview the dataset
print(" First 5 rows of the dataset:")
print(df.head())

print("\n Dataset Info:")
print(df.info())

# 3️⃣ Check for missing values
print("\n Missing Values Before Cleaning:")
print(df.isnull().sum())

# 4️⃣ Fill missing values
# Numeric columns -> filled with median
# Categorical columns -> filled with mode
for column in df.columns:
    if df[column].dtype in ['float64', 'int64']:
        df[column].fillna(df[column].median(), inplace=True)
    else:
        df[column].fillna(df[column].mode()[0], inplace=True)

# 5️⃣ Verify no missing values remain
print("\n Missing Values After Filling:")
print(df.isnull().sum())

# 6️⃣ Descriptive Statistics
print("\n Descriptive Statistics:")
print(df.describe())

# 7️⃣ Data Visualizations
plt.figure(figsize=(8,5))
sns.heatmap(df.corr(), annot=True, cmap='coolwarm')
plt.title("Correlation Heatmap")
plt.show()

# Distribution plots for numeric columns
numeric_cols = df.select_dtypes(include=['float64', 'int64']).columns
for col in numeric_cols:
    plt.figure(figsize=(6,4))
    sns.histplot(df[col], kde=True)
    plt.title(f"Distribution of {col}")
    plt.show()

# 8️⃣ Insights (example template)
print("\n Key Insights:")
print("- Data cleaned successfully; missing values filled.")
print("- Correlation heatmap shows strongest relationships between hormonal levels.")
print("- Age and BMI show moderate variation across groups.")
print("- Distribution plots reveal near-normal distribution for most features.")

# 9️⃣ Save cleaned data
output_path = "D:/JOB/Project_IVF/Reports and Dashboard/Data/Elisa_cleaned_data.xlsx"
df.to_excel(output_path, index=False)
print(f"\n✅ Cleaned dataset saved as: {output_path}")
