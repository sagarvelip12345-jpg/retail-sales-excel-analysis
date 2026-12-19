"""Recompute the headline figures quoted in the reports from the cleaned, anonymised CSV.

Run from the repository root:   python scripts/verify_headline_figures.py
"""
from pathlib import Path
import pandas as pd

df = pd.read_csv(Path(__file__).resolve().parents[1] / "data" / "sales_clean_anonymised.csv")

net = df[df["Is_net"] == 1]                      # excludes Cancelled and Returned
net_with_total = net[net["Total_Sales"].notna()]  # the 1,310-order analysis sample

print(f"Orders (cleaned table):            {len(df):,}")
print(f"Net orders (not cancelled/returned): {len(net):,}  (1,310 have a Total_Sales value)")
print(f"Net revenue:                       INR {net['Total_Sales'].sum():,.0f}")
print(f"Gross profit:                      INR {net['Profit'].sum():,.0f}")
print(f"Overall margin:                    {net['Profit'].sum() / net['Total_Sales'].sum():.1%}")
print(f"Cancelled/returned share of orders: {df['Lost_Flag'].mean():.1%}")

print("\nNet revenue by year (INR):")
print(net.groupby("Year")["Total_Sales"].sum().round(0).to_string())

print("\nNet revenue share by category:")
print((net.groupby("Category")["Total_Sales"].sum() / net["Total_Sales"].sum()).sort_values(ascending=False).map("{:.1%}".format).to_string())

print("\nMargin by discount level (revenue-weighted):")
g = net_with_total.groupby("Discount_Level_Pct")[["Profit", "Total_Sales"]].sum()
print((g["Profit"] / g["Total_Sales"]).map("{:.1%}".format).to_string())

print("\nAverage quantity by discount level:")
print(net_with_total.groupby("Discount_Level_Pct")["Quantity"].mean().round(2).to_string())
