"""
HR Data Collection & Preparation - Week 1
Reproducible cleaning script for the simulated HR dataset.

Requirements:
    pip install pandas openpyxl

Usage:
    python clean_hr_data.py
The script creates HR_Data_Collection_and_Cleaning.xlsx in the current directory.
"""
import pandas as pd
import numpy as np
import random

random.seed(42)
np.random.seed(42)

# 1. Create a realistic simulated HR dataset. No real employee data is used.
n = 36
departments = ["HR", "Finance", "IT", "Sales", "Operations", "Marketing"]
locations = ["Delhi", "Mumbai", "Pune", "Bengaluru", "Hyderabad"]
roles = {
    "HR": ["HR Executive", "Recruiter", "HR Analyst"],
    "Finance": ["Accountant", "Finance Analyst", "Payroll Executive"],
    "IT": ["Software Engineer", "IT Support Analyst", "Data Analyst"],
    "Sales": ["Sales Executive", "Account Manager", "Sales Analyst"],
    "Operations": ["Operations Executive", "Process Analyst", "Team Coordinator"],
    "Marketing": ["Marketing Executive", "Content Analyst", "Digital Marketing Analyst"]
}
rows = []
for i in range(1, n + 1):
    dept = random.choice(departments)
    rows.append({
        "Employee_ID": f"E{i:03d}",
        "Employee_Name": f"Employee {i:02d}",
        "Department": dept,
        "Job_Title": random.choice(roles[dept]),
        "Location": random.choice(locations),
        "Hire_Date": f"{random.randint(2017, 2025)}-{random.randint(1,12):02d}-{random.randint(1,28):02d}",
        "Age": random.randint(21, 59),
        "Salary_INR": random.randrange(24000, 125001, 1000),
        "Performance_Rating": random.choice([1, 2, 3, 4, 5]),
        "Absence_Days": random.randint(0, 18),
        "Employment_Status": random.choice(["Active", "Active", "Active", "On Leave", "Exited"])
    })

raw = pd.DataFrame(rows)

# 2. Add deliberate data-quality issues to demonstrate cleaning.
raw.loc[2, "Department"] = " it "
raw.loc[5, "Location"] = "mumbai "
raw.loc[7, "Hire_Date"] = "15/03/2021"
raw.loc[9, "Age"] = np.nan
raw.loc[12, "Salary_INR"] = np.nan
raw.loc[14, "Performance_Rating"] = 7
raw.loc[16, "Absence_Days"] = -2
raw.loc[18, "Employee_Name"] = "  Employee 19  "
raw.loc[21, "Employment_Status"] = "active"
raw.loc[24, "Hire_Date"] = "not recorded"
raw.loc[27, "Salary_INR"] = "₹68000"
raw.loc[30, "Department"] = None
raw.loc[33, "Age"] = 17
raw = pd.concat([raw, raw.iloc[[4]]], ignore_index=True)

# 3. Standardize text fields.
for col in ["Department", "Job_Title", "Location", "Employment_Status", "Employee_Name"]:
    raw[col] = raw[col].astype("string").str.strip()
raw["Department"] = raw["Department"].str.title().replace({"It": "IT"})
raw["Job_Title"] = raw["Job_Title"].str.title()
raw["Location"] = raw["Location"].str.title()
raw["Employment_Status"] = raw["Employment_Status"].str.title()
raw["Employee_Name"] = raw["Employee_Name"].str.replace(r"\s+", " ", regex=True)

# 4. Parse dates; invalid date strings become missing.
raw["Hire_Date"] = pd.to_datetime(raw["Hire_Date"], errors="coerce", dayfirst=True)

# 5. Convert numeric fields; strip currency symbols and separators.
for col in ["Age", "Salary_INR", "Performance_Rating", "Absence_Days"]:
    raw[col] = (raw[col].astype("string")
                .str.replace("₹", "", regex=False)
                .str.replace(",", "", regex=False)
                .str.strip())
    raw[col] = pd.to_numeric(raw[col], errors="coerce")

# 6. Remove exact duplicate rows.
raw_rows_before = len(raw)
raw = raw.drop_duplicates().copy()
duplicates_removed = raw_rows_before - len(raw)

# 7. Apply business-rule validation.
raw.loc[~raw["Age"].between(18, 65), "Age"] = np.nan
raw.loc[raw["Salary_INR"] <= 0, "Salary_INR"] = np.nan
raw.loc[~raw["Performance_Rating"].between(1, 5), "Performance_Rating"] = np.nan
raw.loc[raw["Absence_Days"] < 0, "Absence_Days"] = np.nan

# 8. Impute missing values using transparent, documented rules.
raw["Age"] = raw["Age"].fillna(raw["Age"].median()).round().astype(int)
department_medians = raw.groupby("Department", dropna=True)["Salary_INR"].median()
raw["Salary_INR"] = raw.apply(
    lambda row: department_medians.get(row["Department"], np.nan)
    if pd.isna(row["Salary_INR"]) else row["Salary_INR"], axis=1
)
raw["Salary_INR"] = raw["Salary_INR"].fillna(raw["Salary_INR"].median()).round().astype(int)
valid_dates = raw["Hire_Date"].dropna().sort_values()
median_date = valid_dates.iloc[len(valid_dates) // 2]
raw["Hire_Date"] = raw["Hire_Date"].fillna(median_date)
raw["Department"] = raw["Department"].fillna("Unknown")
raw["Performance_Rating"] = raw["Performance_Rating"].fillna(raw["Performance_Rating"].median()).round().astype(int)
raw["Absence_Days"] = raw["Absence_Days"].fillna(raw["Absence_Days"].median()).round().astype(int)

# 9. Standard output format and sort order.
raw["Hire_Date"] = pd.to_datetime(raw["Hire_Date"]).dt.strftime("%Y-%m-%d")
cleaned = raw.sort_values("Employee_ID").reset_index(drop=True)

# 10. Validate the final dataset.
assert cleaned.isna().sum().sum() == 0, "Unexpected missing values remain."
assert cleaned.duplicated().sum() == 0, "Duplicate rows remain."
assert cleaned["Employee_ID"].nunique() == len(cleaned), "Employee IDs must be unique."
assert cleaned["Age"].between(18, 65).all(), "Age outside expected range."
assert (cleaned["Salary_INR"] > 0).all(), "Salary must be positive."
assert cleaned["Performance_Rating"].between(1, 5).all(), "Rating outside 1-5."
assert (cleaned["Absence_Days"] >= 0).all(), "Absence days cannot be negative."

# 11. Export raw data and cleaned data with summary statistics.
summary = cleaned[["Age", "Salary_INR", "Performance_Rating", "Absence_Days"]].describe().round(2)
with pd.ExcelWriter("HR_Data_Collection_and_Cleaning.xlsx", engine="openpyxl") as writer:
    cleaned.to_excel(writer, sheet_name="Cleaned_Data", index=False)
    summary.to_excel(writer, sheet_name="Summary_Stats")
print(f"Cleaning complete. Removed {duplicates_removed} duplicate row(s).")
print(f"Cleaned rows: {len(cleaned)}")
print("Validation passed: no missing values, duplicate rows, or invalid ranges.")
