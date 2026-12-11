import re
import numpy as np
import pandas as pd

input_file = "messy_employee_salaries.xlsx"
output_file = "cleaned_employee_salaries.xlsx"

# 1. Load raw Excel data
df = pd.read_excel(input_file, sheet_name="Sheet1")

# 2. Remove exact duplicate rows
df = df.drop_duplicates().reset_index(drop=True)

# 3. Clean text fields and standardize Department & Role names
for col in ["Name", "Department", "Role"]:
    df[col] = df[col].astype(str).str.strip()
    df.loc[df[col].isin(["", "nan", "None", "NaN"]), col] = np.nan

dept_map = {
    "hr": "HR",
    "human resources": "HR",
    "ops": "Operations",
    "operations": "Operations",
    "finance": "Finance",
    "it": "IT",
    "i.t.": "IT",
    "sales": "Sales",
    "marketing": "Marketing",
}

df["Department"] = df["Department"].apply(
    lambda x: dept_map.get(x.lower(), x.title()) if pd.notna(x) else "Unassigned"
)
df["Role"] = df["Role"].apply(lambda x: x.title() if pd.notna(x) else "Unassigned")


# 4. Parse Salary strings (e.g., "Rs. 72,000") into numeric values
def parse_salary(val):
    if pd.isna(val):
        return np.nan
    s = str(val).replace(",", "").strip()
    s = re.sub(r"(?i)^rs\.?\s*", "", s)
    s = re.sub(r"[^\d.-]", "", s)
    return pd.to_numeric(s, errors="coerce")


df["Salary_Raw_Num"] = df["Salary"].apply(parse_salary)

# Flag missing, non-positive, or extreme outlier salaries (> 1,000,000)
invalid_salary_mask = (
    df["Salary_Raw_Num"].isna()
    | (df["Salary_Raw_Num"] <= 0)
    | (df["Salary_Raw_Num"] > 1_000_000)
)

# Median resists extreme outliers better than mean
median_salary = df.loc[~invalid_salary_mask, "Salary_Raw_Num"].median()
df["Salary"] = np.where(invalid_salary_mask, median_salary, df["Salary_Raw_Num"]).round(2)
df["Salary_Status"] = np.where(invalid_salary_mask, "Imputed (Median)", "Original")

# 5. Clean Bonus_Pct (missing -> 0%), calculate Bonus_Amount and Salary_After_Bonus
df["Bonus_Pct"] = pd.to_numeric(df["Bonus_Pct"], errors="coerce").fillna(0.0)
df["Bonus_Amount"] = (df["Salary"] * (df["Bonus_Pct"] / 100.0)).round(2)
df["Salary_After_Bonus"] = (df["Salary"] + df["Bonus_Amount"]).round(2)

# 6. Normalize Join_Date to YYYY-MM-DD
df["Join_Date"] = pd.to_datetime(
    df["Join_Date"], format="mixed", dayfirst=True, errors="coerce"
).dt.strftime("%Y-%m-%d")

clean_df = df[
    [
        "Employee_ID",
        "Name",
        "Department",
        "Role",
        "Join_Date",
        "Salary",
        "Salary_Status",
        "Bonus_Pct",
        "Bonus_Amount",
        "Salary_After_Bonus",
    ]
]

# 7. Build department summary and grand total row
dept_summary = clean_df.groupby("Department", as_index=False).agg(
    Employees=("Employee_ID", "count"),
    Total_Salary=("Salary", "sum"),
    Total_Bonus=("Bonus_Amount", "sum"),
    Total_After_Bonus=("Salary_After_Bonus", "sum"),
    Avg_Salary=("Salary", "mean"),
)

total_row = pd.DataFrame(
    [
        {
            "Employee_ID": "TOTAL",
            "Name": f"{len(clean_df)} Employees",
            "Department": "",
            "Role": "",
            "Join_Date": "",
            "Salary": round(clean_df["Salary"].sum(), 2),
            "Salary_Status": "",
            "Bonus_Pct": round(clean_df["Bonus_Pct"].mean(), 2),
            "Bonus_Amount": round(clean_df["Bonus_Amount"].sum(), 2),
            "Salary_After_Bonus": round(clean_df["Salary_After_Bonus"].sum(), 2),
        }
    ]
)

export_df = pd.concat([clean_df, total_row], ignore_index=True)

with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    export_df.to_excel(writer, sheet_name="Cleaned_Salaries", index=False)
    dept_summary.to_excel(writer, sheet_name="Department_Summary", index=False)

print("Saved:", output_file)
print(export_df.tail(3).to_string(index=False))