"""
Build Retail_Sales_Dashboard.xlsx from the cleaned data.
Run:  python build_workbook.py   (run clean_data.py first)
Sheets: Raw_Data, Cleaned_Data, Summary, Monthly_Trend,
        Category_Performance, Region_Performance.
KPIs on Summary are Excel formulas over Cleaned_Data where possible,
so they update if the data changes.
"""
import pandas as pd
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.formatting.rule import CellIsRule

BASE = Path(__file__).resolve().parent
CLEANED = BASE / "data" / "cleaned_sales.xlsx"
SUMMARY_XLSX = BASE / "outputs" / "sales_summary.xlsx"
RAW = BASE / "data" / "raw_superstore.csv"
OUT = BASE / "outputs"
XLSX = BASE / "Retail_Sales_Dashboard.xlsx"

if not CLEANED.exists() or not SUMMARY_XLSX.exists():
    raise SystemExit(
        "Cleaned Excel files not found.\n"
        "Run this first, from this folder:\n"
        "    python clean_data.py\n"
        "It creates data/cleaned_sales.xlsx and outputs/sales_summary.xlsx."
    )

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, size=16, color="1F3864")
KPI_LABEL_FONT = Font(name="Calibri", bold=True, size=11)
KPI_VALUE_FONT = Font(name="Calibri", bold=True, size=14, color="1F3864")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

clean = pd.read_excel(CLEANED, sheet_name="Cleaned_Data")
raw = pd.read_csv(RAW, encoding="latin-1")
monthly = pd.read_excel(SUMMARY_XLSX, sheet_name="Monthly_Trend")
category = pd.read_excel(SUMMARY_XLSX, sheet_name="Category_Summary")
region = pd.read_excel(SUMMARY_XLSX, sheet_name="Region_Summary")

total_revenue = float(clean["Sales"].sum())
total_profit = float(clean["Profit"].sum())
n_orders = int(clean["Order ID"].nunique())
n_rows = len(clean)
margin = total_profit / total_revenue
aov = total_revenue / n_orders

wb = Workbook()


def style_header(ws, row=1, ncols=None):
    ncols = ncols or ws.max_column
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[row].height = 30


def add_table_sheet(ws, df, title, money_cols=(), pct_cols=()):
    ws["A1"] = title
    ws["A1"].font = TITLE_FONT
    for j, col in enumerate(df.columns, start=1):
        ws.cell(row=3, column=j, value=col)
    style_header(ws, row=3, ncols=len(df.columns))
    for i, (_, row) in enumerate(df.iterrows(), start=4):
        for j, col in enumerate(df.columns, start=1):
            cell = ws.cell(row=i, column=j, value=row[col])
            cell.border = BORDER
            cell.font = Font(name="Calibri", size=10)
            if col in money_cols:
                cell.number_format = '"$"#,##0.00'
            elif col in pct_cols:
                cell.number_format = "0.00%"
    ws.auto_filter.ref = f"A3:{get_column_letter(len(df.columns))}{3 + len(df)}"
    ws.freeze_panes = "A4"
    for j, col in enumerate(df.columns, start=1):
        width = max(12, min(42, df[col].astype(str).str.len().max() + 4))
        ws.column_dimensions[get_column_letter(j)].width = width
    return ws


# --- Raw_Data ---------------------------------------------------------------
ws_raw = wb.active
ws_raw.title = "Raw_Data"
for j, col in enumerate(raw.columns, start=1):
    ws_raw.cell(row=1, column=j, value=col)
style_header(ws_raw, row=1, ncols=len(raw.columns))
for i, (_, row) in enumerate(raw.iterrows(), start=2):
    for j, val in enumerate(row, start=1):
        c = ws_raw.cell(row=i, column=j, value=None if pd.isna(val) else val)
        c.font = Font(name="Calibri", size=9)
ws_raw.auto_filter.ref = f"A1:{get_column_letter(len(raw.columns))}{len(raw) + 1}"
ws_raw.freeze_panes = "A2"
ws_raw.sheet_properties.pageSetUpPr.fitToPage = True
for j in range(1, len(raw.columns) + 1):
    ws_raw.column_dimensions[get_column_letter(j)].width = 16
ws_raw.column_dimensions["G"].width = 22
ws_raw.column_dimensions["Q"].width = 42

# --- Cleaned_Data ------------------------------------------------------------
ws_clean = wb.create_sheet("Cleaned_Data")
for j, col in enumerate(clean.columns, start=1):
    ws_clean.cell(row=1, column=j, value=col)
style_header(ws_clean, row=1, ncols=len(clean.columns))
for i, (_, row) in enumerate(clean.iterrows(), start=2):
    for j, val in enumerate(row, start=1):
        c = ws_clean.cell(row=i, column=j, value=None if pd.isna(val) else val)
        c.font = Font(name="Calibri", size=9)
        if clean.columns[j - 1] in ("Sales", "Profit"):
            c.number_format = '"$"#,##0.00'
        if clean.columns[j - 1] == "Profit Margin":
            c.number_format = "0.00%"
ws_clean.auto_filter.ref = f"A1:{get_column_letter(len(clean.columns))}{len(clean) + 1}"
ws_clean.freeze_panes = "A2"
for j in range(1, len(clean.columns) + 1):
    ws_clean.column_dimensions[get_column_letter(j)].width = 15
ws_clean.column_dimensions["G"].width = 22
ws_clean.column_dimensions["Q"].width = 42

clean_last = len(clean) + 1  # last data row in Cleaned_Data (row 1 = header)

# --- Summary (KPIs as formulas) ----------------------------------------------
ws = wb.create_sheet("Summary")
ws["A1"] = "Retail Sales Dashboard - Summary"
ws["A1"].font = TITLE_FONT
ws["A2"] = ("Sample Superstore  |  3 Jan 2015 - 30 Dec 2018  |  "
            "9,994 order lines  |  Source: see README.md")
ws["A2"].font = Font(name="Calibri", italic=True, size=11, color="595959")
ws["A4"] = "Key figures (formulas over the Cleaned_Data sheet)"
ws["A4"].font = Font(name="Calibri", bold=True, size=12)

kpis = [
    ("Total Revenue", f"=SUM(Cleaned_Data!R2:R{clean_last})", '"$"#,##0.00'),
    ("Total Profit", f"=SUM(Cleaned_Data!U2:U{clean_last})", '"$"#,##0.00'),
    ("Profit Margin", "=B6/B5", "0.00%"),
    ("Total Order Lines", f"=COUNTA(Cleaned_Data!A2:A{clean_last})", "#,##0"),
    ("Distinct Orders", n_orders, "#,##0"),
    ("Avg Order Value (Revenue / Distinct Orders)", "=B5/B9", '"$"#,##0.00'),
    ("Customers", int(clean["Customer ID"].nunique()), "#,##0"),
]
row = 5
for label, value, fmt in kpis:
    ws.cell(row=row, column=1, value=label).font = KPI_LABEL_FONT
    c = ws.cell(row=row, column=2, value=value)
    c.font = KPI_VALUE_FONT
    c.number_format = fmt
    row += 1
ws.column_dimensions["A"].width = 42
ws.column_dimensions["B"].width = 22

r = row + 1
ws.cell(row=r, column=1, value="Revenue and profit by year").font = Font(name="Calibri", bold=True, size=12)
r += 1
for j, h in enumerate(["Year", "Revenue", "Profit", "Profit Margin", "YoY Revenue Growth"], start=1):
    ws.cell(row=r, column=j, value=h)
style_header(ws, row=r, ncols=5)
r += 1
yearly = clean.groupby("Year").agg(Revenue=("Sales", "sum"), Profit=("Profit", "sum")).reset_index()
start_year_row = r
for _, y in yearly.iterrows():
    ws.cell(row=r, column=1, value=int(y["Year"])).font = Font(name="Calibri", size=11)
    for col, val in ((2, y["Revenue"]), (3, y["Profit"])):
        c = ws.cell(row=r, column=col, value=float(val))
        c.number_format = '"$"#,##0.00'
        c.font = Font(name="Calibri", size=11)
    c = ws.cell(row=r, column=4, value=f"=C{r}/B{r}")
    c.number_format = "0.00%"
    c.font = Font(name="Calibri", size=11)
    if r == start_year_row:
        ws.cell(row=r, column=5, value="— (first year)").font = Font(name="Calibri", size=11)
    else:
        c = ws.cell(row=r, column=5, value=f"=B{r}/B{r-1}-1")
        c.number_format = "0.00%"
        c.font = Font(name="Calibri", size=11)
    r += 1

r += 1
ws.cell(row=r, column=1, value="How to use this file").font = Font(name="Calibri", bold=True, size=12)
notes = [
    "1. Use the filters (Data > Filter) on Cleaned_Data to filter by Region, Category or Year.",
    "2. Monthly_Trend, Category_Performance and Region_Performance hold the charts.",
    "3. To rebuild the Power BI version, follow docs/power-query-steps.md and docs/dax-measures.md.",
    "4. All money figures are in US dollars ($), as in the source file.",
]
for note in notes:
    r += 1
    ws.cell(row=r, column=1, value=note).font = Font(name="Calibri", size=11)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)

# --- Monthly_Trend ------------------------------------------------------------
ws_m = wb.create_sheet("Monthly_Trend")
add_table_sheet(ws_m, monthly, "Monthly trend (48 months, Jan 2015 - Dec 2018)",
                money_cols=("Revenue", "Profit"), pct_cols=("Profit Margin",))
line = LineChart()
line.title = "Monthly Revenue"
line.style = 10
line.y_axis.title = "Revenue ($)"
line.x_axis.title = "Month"
line.height = 8
line.width = 18
data = Reference(ws_m, min_col=2, min_row=3, max_row=3 + len(monthly))
cats = Reference(ws_m, min_col=1, min_row=4, max_row=3 + len(monthly))
line.add_data(data, titles_from_data=True)
line.set_categories(cats)
ws_m.add_chart(line, f"A{6 + len(monthly)}")

# --- Category_Performance -------------------------------------------------------
ws_c = wb.create_sheet("Category_Performance")
add_table_sheet(ws_c, category, "Revenue and profit by category",
                money_cols=("Revenue", "Profit"), pct_cols=("Profit Margin",))
bar = BarChart()
bar.type = "col"
bar.title = "Revenue by Category"
bar.style = 10
bar.y_axis.title = "Revenue ($)"
bar.height = 8
bar.width = 16
data = Reference(ws_c, min_col=2, min_row=3, max_row=3 + len(category))
cats = Reference(ws_c, min_col=1, min_row=4, max_row=3 + len(category))
bar.add_data(data, titles_from_data=True)
bar.set_categories(cats)
bar.shape = 4
ws_c.add_chart(bar, f"A{6 + len(category)}")

# --- Region_Performance ---------------------------------------------------------
ws_r = wb.create_sheet("Region_Performance")
add_table_sheet(ws_r, region, "Revenue and profit by region",
                money_cols=("Revenue", "Profit"), pct_cols=("Profit Margin",))
bar2 = BarChart()
bar2.type = "col"
bar2.title = "Revenue by Region"
bar2.style = 10
bar2.y_axis.title = "Revenue ($)"
bar2.height = 8
bar2.width = 16
data = Reference(ws_r, min_col=2, min_row=3, max_row=3 + len(region))
cats = Reference(ws_r, min_col=1, min_row=4, max_row=3 + len(region))
bar2.add_data(data, titles_from_data=True)
bar2.set_categories(cats)
bar2.shape = 4
ws_r.add_chart(bar2, f"A{6 + len(region)}")

wb.active = wb["Summary"]
wb.save(XLSX)
print(f"Saved: {XLSX}")
print(f"Sheets: {wb.sheetnames}")
print(f"Total Revenue ${total_revenue:,.2f} | Total Profit ${total_profit:,.2f} "
      f"| Margin {margin:.2%} | Orders {n_orders} | AOV ${aov:,.2f}")
print("Done - no errors.")
