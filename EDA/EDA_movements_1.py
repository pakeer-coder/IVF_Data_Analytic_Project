# ---------------------------------------------
# IVF Data Visualization & EDA
# ---------------------------------------------

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns

# ---------------------------------------------
# Load the IVF dataset (Excel file)
# ---------------------------------------------
data = pd.read_excel(r"D:/JOB/Project_IVF/Reports and Dashboard/Data/Reports and Dashboards Data.xlsx")

# Check data shape and overview
print("Shape of IVF data:", data.shape)
print("\nColumns available:\n", data.columns.tolist())

# ---------------------------------------------
# Univariate Analysis
# ---------------------------------------------

# Histogram of patient Age
plt.hist(data['age'], bins=10, color='skyblue', edgecolor='black')
plt.title("Distribution of Patient Age")
plt.xlabel("Age")
plt.ylabel("Count")
plt.show()

# Histogram of AMH levels
plt.hist(data['AMH'], bins=10, color='green', edgecolor='black')
plt.title("Distribution of AMH (Anti-Müllerian Hormone)")
plt.xlabel("AMH Level")
plt.ylabel("Count")
plt.show()

# Histogram of Live Birth outcomes
plt.hist(data['Live Birth'], bins=[-0.5, 0.5, 1.5], color='purple', edgecolor='black')
plt.title("Live Birth Outcome Distribution")
plt.xlabel("Live Birth (0 = No, 1 = Yes)")
plt.ylabel("Number of Cases")
plt.show()

# Density plot for hormone levels
sns.kdeplot(data['FSH'], fill=True, color='orange')
plt.title("Density Plot - FSH Levels")
plt.xlabel("FSH (Follicle Stimulating Hormone)")
plt.show()

sns.kdeplot(data['E2'], fill=True, color='red')
plt.title("Density Plot - E2 (Estradiol) Levels")
plt.xlabel("E2 Level")
plt.show()

# ---------------------------------------------
# Descriptive Statistics
# ---------------------------------------------
print("\nDescriptive Statistics for IVF Data:\n")
print(data[['age', 'Spouse AGE', 'FSH', 'E2', 'PROGESTERONE', 'AMH', 'Live Birth']].describe())

# ---------------------------------------------
# Bivariate Analysis
# ---------------------------------------------

# Scatter plot: Age vs. AMH
plt.scatter(x=data['age'], y=data['AMH'], color='blue', alpha=0.6)
plt.title("Age vs. AMH Level")
plt.xlabel("Age")
plt.ylabel("AMH Level")
plt.show()

# Scatter plot: AMH vs. Live Birth
sns.stripplot(x='Live Birth', y='AMH', data=data, palette='coolwarm')
plt.title("AMH vs. Live Birth Outcome")
plt.xlabel("Live Birth (0=No, 1=Yes)")
plt.ylabel("AMH Level")
plt.show()

# Scatter plot: Endometrial Thickness vs. Live Birth
sns.boxplot(x='Live Birth', y='ENDOMETRIAL THICKNESS ON THE DAY OF TRANSFER', data=data, palette='Set2')
plt.title("Endometrial Thickness vs. Live Birth")
plt.xlabel("Live Birth (0=No, 1=Yes)")
plt.ylabel("Endometrial Thickness")
plt.show()

# Correlation heatmap for numeric columns
corr = data[['age', 'Spouse AGE', 'FSH', 'E2', 'PROGESTERONE', 'AMH',
             'NUMBER OF OOCYTES', 'ENDOMETRIAL THICKNESS ON THE DAY OF TRANSFER', 'Live Birth']].corr()

sns.heatmap(corr, annot=True, cmap="coolwarm")
plt.title("Correlation Heatmap - IVF Dataset")
plt.show()

# ---------------------------------------------
# Multivariate Analysis
# ---------------------------------------------

sns.pairplot(data[['age', 'Spouse AGE', 'FSH', 'E2', 'PROGESTERONE', 'AMH', 'Live Birth']],
             hue='Live Birth', palette='husl')
plt.suptitle("Pair Plot - IVF Dataset", y=1.02)
plt.show()

# ---------------------------------------------
# Skewness & Kurtosis - Statistical Shape
# ---------------------------------------------

print("\nSkewness and Kurtosis of key variables:\n")
for col in ['age', 'FSH', 'E2', 'PROGESTERONE', 'AMH']:
    print(f"{col}: Skewness = {data[col].skew():.2f}, Kurtosis = {data[col].kurt():.2f}")

# ---------------------------------------------
# Business Insights Summary (EDA Interpretation)
# ---------------------------------------------
print("\nKey Insights:")
print("- Check if AMH and Age are inversely correlated (lower AMH with higher age).")
print("- Observe whether higher AMH or optimal endometrial thickness corresponds to Live Birth = 1.")
print("- Evaluate hormone patterns (FSH, E2, Progesterone) and their relationship to pregnancy success.")
print("- Use correlation and boxplots to identify the strongest predictors of Live Birth.")
