"""Create the sample (synthetic) raw sales dataset, including deliberate data-quality issues."""
from pathlib import Path
import numpy as np, pandas as pd

ROOT = Path(__file__).resolve().parents[1]
rng = np.random.default_rng(42)
N = 4000
regions = {
 "North": [("Delhi","New Delhi"),("Punjab","Ludhiana"),("Haryana","Gurugram")],
 "South": [("Karnataka","Bengaluru"),("Tamil Nadu","Chennai"),("Telangana","Hyderabad")],
 "East":  [("West Bengal","Kolkata"),("Odisha","Bhubaneswar"),("Bihar","Patna")],
 "West":  [("Maharashtra","Mumbai"),("Gujarat","Ahmedabad"),("Rajasthan","Jaipur")],
}
catalog = {
 "Technology": {"Laptops":(48000,.16),"Phones":(22000,.19),"Accessories":(2500,.28)},
 "Furniture": {"Chairs":(6500,.14),"Tables":(12500,-.03),"Bookcases":(8500,.07)},
 "Office Supplies": {"Paper":(600,.32),"Binders":(450,.24),"Storage":(1800,.11)},
}
first = "Aarav Vivaan Aditya Arjun Rohan Rahul Karan Ananya Diya Priya Sneha Kavya Isha Neha Riya Meera Vikram Sanjay Amit Pooja".split()
last = "Sharma Verma Patel Reddy Nair Iyer Gupta Singh Das Mehta Rao Joshi Khan Bose Kapoor".split()
names = [f"{f} {l}" for f in first for l in last]
cust = []
for i, n in enumerate(names):
    r = rng.choice(list(regions), p=[.27,.31,.16,.26])
    s, c = regions[r][rng.integers(3)]
    cust.append((f"C{i+1:04d}", n, rng.choice(["Consumer","Corporate","Home Office"], p=[.52,.31,.17]), r, s, c))
days = pd.date_range("2023-01-01","2025-12-31")
w = np.asarray(np.where(days.month.isin([10,11]), 2.0, np.where(days.month.isin([3,12]), 1.35, 1.0)) * (1 + (days.year-2023)*.18), dtype=float)
rows = []
for i, d in enumerate(sorted(rng.choice(days, N, p=w/w.sum()))):
    cid, name, seg, reg, st, city = cust[rng.integers(len(cust))]
    cat = rng.choice(list(catalog), p=[.34,.28,.38])
    sub = rng.choice(list(catalog[cat]))
    price, margin = catalog[cat][sub]
    q = int(rng.integers(1,8))
    disc = float(rng.choice([0,.05,.10,.15,.20], p=[.35,.25,.2,.12,.08]))
    sales = round(price*rng.uniform(.75,1.25)*q*(1-disc), 2)
    profit = round(sales*(margin - disc*.6 + rng.normal(0,.04)), 2)
    rows.append([f"ORD-{i+1:05d}", pd.Timestamp(d).strftime("%Y-%m-%d"), cid, name, seg, reg, st, city, cat, sub, q, disc, sales, profit])
cols = ["Order ID","Order Date","Customer ID","Customer Name","Segment","Region","State","City","Category","Sub-Category","Quantity","Discount","Sales","Profit"]
df = pd.DataFrame(rows, columns=cols)
# deliberate problems, to be fixed by 2_clean_data.py
idx = rng.choice(N, 300, replace=False)
df.loc[idx[:100], "Region"] = df.loc[idx[:100], "Region"].str.upper()
df.loc[idx[100:200], "Category"] = "  " + df.loc[idx[100:200], "Category"] + " "
df.loc[idx[200:], "Discount"] = np.where(df.loc[idx[200:], "Discount"] == 0, np.nan, df.loc[idx[200:], "Discount"])
df = pd.concat([df, df.sample(120, random_state=1)]).sample(frac=1, random_state=2)
df.to_csv(ROOT/"data/raw/sales_raw.csv", index=False)
print("raw rows:", len(df))
