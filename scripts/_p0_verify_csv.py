import pandas as pd
import os, sys

base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
csv_path = os.path.join(base, "versions", "candidate_20260624_152752", "candidate_sku_summary.csv")
df = pd.read_csv(csv_path)

print("total_sales_qty_incl:", df["total_sales_qty_including_yipan"].sum())
print("total_sales_qty_excl:", df["total_sales_qty_excluding_yipan"].sum())
print("total_gmv:", df["gmv"].sum())
print("total_gross_profit:", df["gross_profit_amount"].sum())

if "no_sales_flag" in df.columns:
    print("no_sales_flag True count:", df["no_sales_flag"].astype(str).str.lower().eq("true").sum())
else:
    print("no_sales_flag: N/A")

if "in_stock_but_may_sales_zero_flag" in df.columns:
    print("in_stock_but_may_sales_zero_flag True count:", df["in_stock_but_may_sales_zero_flag"].astype(str).str.lower().eq("true").sum())
else:
    print("in_stock_but_may_sales_zero_flag: N/A")

if "sell_through_rate_valid_flag" in df.columns:
    print("sell_through_rate_valid_flag True count:", df["sell_through_rate_valid_flag"].astype(str).str.lower().eq("true").sum())
else:
    print("sell_through_rate_valid_flag: N/A")

print("sku_count:", df["sku_code"].nunique())
print("total_rows:", len(df))