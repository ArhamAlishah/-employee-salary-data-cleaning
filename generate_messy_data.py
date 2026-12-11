import pandas as pd
import numpy as np
import random

random.seed(7)
np.random.seed(7)

first = ["Ali","Sara","Ahmed","Fatima","Usman","Ayesha","Bilal","Hina","Zain","Maria",
         "Hamza","Noor","Omar","Sana","Faisal","Iqra","Talha","Laiba","Danish","Mehwish"]
last = ["Khan","Malik","Sheikh","Raza","Butt","Iqbal","Chaudhry","Hussain"]
depts = ["HR","Finance","IT","Sales","Marketing","Operations"]
dept_variants = {
    "HR": ["HR","hr","Human Resources"],
    "Finance": ["Finance","finance","FINANCE"],
    "IT": ["IT","it","I.T."],
    "Sales": ["Sales","sales"," Sales"],
    "Marketing": ["Marketing","marketing"],
    "Operations": ["Operations","operations","Ops"],
}
roles = ["Analyst","Manager","Executive","Assistant","Lead"]

rows = []
for i in range(1, 61):
    d = random.choice(depts)
    sal = random.randint(40, 180) * 1000
    rows.append({
        "Employee_ID": 1000 + i,
        "Name": random.choice(first) + " " + random.choice(last),
        "Department": random.choice(dept_variants[d]),
        "Role": random.choice(roles),
        "Salary": sal,
        "Join_Date": pd.Timestamp("2018-01-01") + pd.Timedelta(days=random.randint(0, 2500)),
        "Bonus_Pct": random.choice([0, 5, 10, 15, 20]),
    })
df = pd.DataFrame(rows)

# Messy date formats
df["Join_Date"] = [d.strftime(random.choice(["%d/%m/%Y", "%Y-%m-%d", "%b %d, %Y"]))
                   for d in df["Join_Date"]]

# Salaries stored as text, missing values, outliers
df["Salary"] = df["Salary"].astype(object)
for i in random.sample(range(60), 8):
    df.at[i, "Salary"] = f"Rs. {df.at[i, 'Salary']:,}"
for i in random.sample(range(60), 6):
    df.at[i, "Salary"] = np.nan
for i in random.sample(range(60), 5):
    df.at[i, "Department"] = np.nan
for i in random.sample(range(60), 4):
    df.at[i, "Bonus_Pct"] = np.nan
df.at[10, "Salary"] = -45000
df.at[25, "Salary"] = 9999999

# Add 7 duplicate rows and shuffle
df = pd.concat([df, df.sample(7, random_state=3)], ignore_index=True)
df = df.sample(frac=1, random_state=1).reset_index(drop=True)

df.to_excel("messy_employee_salaries.xlsx", index=False)
print(df.shape)