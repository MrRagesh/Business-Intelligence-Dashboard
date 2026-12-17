"""Clean data/raw/sales_raw.csv -> data/cleaned/sales_clean.csv"""
from pathlib import Path
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
df = pd.read_csv(ROOT/"data/raw/sales_raw.csv")
n0 = len(df)
df = df.drop_duplicates(subset="Order ID")
for c in df.select_dtypes(include=["object","string"]).columns:
    df[c] = df[c].str.strip()
df["Region"] = df["Region"].str.title()
df["Discount"] = df["Discount"].fillna(0)
df["Order Date"] = pd.to_datetime(df["Order Date"])
df = df.sort_values("Order ID").reset_index(drop=True)
df.insert(2, "Year", df["Order Date"].dt.year)
df.insert(3, "Month", df["Order Date"].dt.strftime("%b"))
df.to_csv(ROOT/"data/cleaned/sales_clean.csv", index=False, date_format="%Y-%m-%d")
print(f"raw rows: {n0} | duplicates removed: {n0-len(df)} | clean rows: {len(df)}")
