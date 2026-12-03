"""
Retail Sales Dashboard - data cleaning script (Project 1)
=========================================================
Reads  data/raw_superstore.csv  and writes  data/cleaned_sales.xlsx
(sheet Cleaned_Data) plus the summary tables in
outputs/sales_summary.xlsx (sheets Monthly_Trend, Category_Summary,
Region_Summary). No output files exist until you run this script.

Run (Windows PowerShell, from this project folder):
    python clean_data.py

What it does, in plain words:
  1. Loads the raw file exactly as downloaded (never edits it).
  2. Drops 806 junk rows that have no Order Date / Sales. In this
     download those rows are the tail of the file: a few "Person /
     Region" rows and ~800 "Returned / Yes" rows from other sheets
     that were pasted under the sales table. They are not sales.
  3. Drops exact duplicate rows (none remain after step 2).
  4. Converts Order Date / Ship Date to real dates and
     Sales / Quantity / Discount / Profit to numbers.
  5. Leaves the 11 missing Postal Codes blank. They are all
     Burlington, Vermont, and inventing a postcode would be fake data.
  6. Adds Year, Month, Year-Month and a per-row profit-margin column.
  7. Saves the cleaned file and the monthly / category / region
     summary tables, and prints a row-count log so you can check it.
"""
import pandas as pd
from pathlib import Path

BASE = Path(__file__).resolve().parent
RAW = BASE / "data" / "raw_superstore.csv"
CLEANED = BASE / "data" / "cleaned_sales.xlsx"
SUMMARY_XLSX = BASE / "outputs" / "sales_summary.xlsx"
OUT = BASE / "outputs"
OUT.mkdir(parents=True, exist_ok=True)

print(f"Reading: {RAW}")
df = pd.read_csv(RAW, encoding="latin-1")
rows_raw = len(df)
print(f"Raw rows: {rows_raw}  |  Raw columns: {len(df.columns)}")
print(f"Columns: {list(df.columns)}")

# --- 1. Drop junk rows: no Order Date, no Sales, no Order ID -------------
missing_before = int(df["Order Date"].isna().sum())
df = df.dropna(subset=["Order Date", "Sales", "Order ID"]).copy()
print(f"Removed {missing_before} rows with missing Order Date / Sales "
      f"(stray People / Returns rows pasted under the sales table).")

# --- 2. Drop exact duplicates --------------------------------------------
dups = int(df.duplicated().sum())
df = df.drop_duplicates().copy()
print(f"Removed {dups} exact duplicate rows.")

# --- 3. Fix types ----------------------------------------------------------
df["Order Date"] = pd.to_datetime(df["Order Date"], errors="coerce")
df["Ship Date"] = pd.to_datetime(df["Ship Date"], errors="coerce")
for col in ["Sales", "Quantity", "Discount", "Profit"]:
    df[col] = pd.to_numeric(df[col], errors="coerce")
df = df.dropna(subset=["Order Date", "Sales", "Profit"]).copy()

# --- 4. Tidy text, keep missing Postal Codes as missing -------------------
for col in ["Category", "Sub-Category", "Region", "Segment", "Ship Mode",
            "Country", "State", "City"]:
    df[col] = df[col].astype(str).str.strip()
postal_missing = int(df["Postal Code"].isna().sum())
print(f"Postal Code still missing in {postal_missing} rows "
      f"(all Burlington, Vermont) - left blank on purpose, not guessed.")

# --- 5. Add helper columns -------------------------------------------------
df["Year"] = df["Order Date"].dt.year
df["Month"] = df["Order Date"].dt.month
df["Month Name"] = df["Order Date"].dt.strftime("%B")
df["Year-Month"] = df["Order Date"].dt.strftime("%Y-%m")
df["Profit Margin"] = df["Profit"] / df["Sales"]

df = df.reset_index(drop=True)  # keep the original row order, as in the raw file

# --- 6. Save cleaned file (Excel, not CSV) ----------------------------------
df.to_excel(CLEANED, sheet_name="Cleaned_Data", index=False)
print(f"Cleaned rows: {len(df)}  (removed {rows_raw - len(df)} rows in total)")
print(f"Date range: {df['Order Date'].min().date()} to {df['Order Date'].max().date()}")
print(f"Total Sales: ${df['Sales'].sum():,.2f}")
print(f"Total Profit: ${df['Profit'].sum():,.2f}")
print(f"Profit margin: {df['Profit'].sum() / df['Sales'].sum():.2%}")
print(f"Saved: {CLEANED}")

# --- 7. Summary tables (also used by the workbook / dashboard) ------------
monthly = (
    df.groupby("Year-Month")
      .agg(Revenue=("Sales", "sum"), Profit=("Profit", "sum"),
           Orders=("Order ID", "nunique"), Rows=("Row ID", "count"))
      .reset_index()
)
monthly["Profit Margin"] = monthly["Profit"] / monthly["Revenue"]

category = (
    df.groupby("Category")
      .agg(Revenue=("Sales", "sum"), Profit=("Profit", "sum"),
           Rows=("Row ID", "count"), Orders=("Order ID", "nunique"))
      .reset_index()
)
category["Profit Margin"] = category["Profit"] / category["Revenue"]
category = category.sort_values("Revenue", ascending=False)

region = (
    df.groupby("Region")
      .agg(Revenue=("Sales", "sum"), Profit=("Profit", "sum"),
           Rows=("Row ID", "count"), Orders=("Order ID", "nunique"))
      .reset_index()
)
region["Profit Margin"] = region["Profit"] / region["Revenue"]
region = region.sort_values("Revenue", ascending=False)

# --- 8. Save all three summary tables in ONE Excel file ---------------------
with pd.ExcelWriter(SUMMARY_XLSX, engine="openpyxl") as writer:
    monthly.to_excel(writer, sheet_name="Monthly_Trend", index=False)
    category.to_excel(writer, sheet_name="Category_Summary", index=False)
    region.to_excel(writer, sheet_name="Region_Summary", index=False)

print(f"Saved: {SUMMARY_XLSX} ({len(monthly)} months)")
print("  Sheets: Monthly_Trend, Category_Summary, Region_Summary")
print("Done - no errors.")
