import pandas as pd

# List all the attributes and methods of the pandas module
dir(pd)

# Read data into Python from a CSV file
# Read the CSV file into the 'education' DataFrame using the specified file path
data = pd.read_excel(r"D:/JOB/Project_IVF/Reports and Dashboard/Data/Reports and Dashboards Data.xlsx")

# Display information about the DataFrame "education"
data.info()

# Exploratory Data Analysis
# Measures of Central Tendency / First moment business decision
# Calculate the mean of the 'workex' column in the 'education' DataFrame
data.age.mean()

# Calculate the median of the 'workex' column in the 'education' DataFrame
data.age.median()

# Calculate the mode of the 'workex' column in the 'education' DataFrame
data.age.mode()

# Measures of Dispersion / Second moment business decision
data.age.var() # variance
data.age.std() # standard deviation
range = max(data.age) - min(data.age) # range
range

