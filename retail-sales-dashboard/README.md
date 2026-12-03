# Retail Sales Dashboard — Excel + Power BI

**Project 1 of 3 portfolio projects · Beginner level**

## No outputs yet — run it first

**This folder ships with NO outputs.** There is no Excel workbook,
no cleaned file, no dashboard and no summary tables in it yet.
That is on purpose. The outputs appear only after you run the
commands below, so you can see them being made.

Run these 3 commands, in this order, from this folder
(in PowerShell on Windows):

```powershell
pip install -r requirements.txt
python clean_data.py
python build_workbook.py
python build_dashboard.py
```

What appears after each step:

| Step | What it does | What appears |
|---|---|---|
| `python clean_data.py` | Cleans the raw data | `data/cleaned_sales.xlsx` (sheet Cleaned_Data, 9,994 rows) and `outputs/sales_summary.xlsx` (3 sheets: Monthly_Trend, Category_Summary, Region_Summary) |
| `python build_workbook.py` | Builds the Excel dashboard file | `Retail_Sales_Dashboard.xlsx` (6 sheets, with charts) |
| `python build_dashboard.py` | Builds the web dashboard | `dashboard/index.html` and `dashboard/dashboard.png` |

The 5 business insights below are still written in this README,
with the checked numbers. But the tables, workbook and dashboard
themselves do not exist until you run the commands above.

## The business problem

A US retail store (office supplies, furniture and technology) wants to know,
in plain numbers:

1. How much money are we making, and is it growing?
2. Which product categories actually make profit — and which only look big?
3. Which regions are strongest, and which need attention?
4. When in the year do sales peak, so stock and staff can be planned?

This project answers those questions from real order data — no invented
numbers. Every figure in this README was computed from the cleaned dataset
with Python/pandas and can be checked in the Excel file or the dashboard.

## The dataset — read this first

- **Dataset:** Sample Superstore (the classic Tableau / Kaggle teaching
  dataset — a fictitious US retail company, used for practice).
- **Downloaded from (exact source used):**
  `https://raw.githubusercontent.com/amulyasree26/superstore-sales-analysis/main/data/raw/superstore.csv`
  — a public GitHub mirror of the Kaggle copy
  (`kaggle.com/datasets/vivek468/superstore-dataset-final`, public).
  No login or token was needed.
- **What is in it:** 21 columns — Order Date, Ship Date, Region, Category,
  Sub-Category, Product Name, Sales, Quantity, Discount, Profit, and
  customer / shipping details.
- **Date range in the data: 3 January 2015 – 30 December 2018.**
  The brief said 2019–2022, but that is not what this dataset contains,
  so the real range is stated here instead of inventing one.
- **Licence / honesty note:** this is a well-known *practice* dataset for a
  fictitious company, not a real company's live sales. The findings show
  the method, not a real market. Do not present this as professional work
  for a real client.

### Cleaning — what changed

| | Rows |
|---|---|
| Raw file downloaded | 10,800 |
| Junk rows removed (no Order Date / Sales) | −806 |
| Exact duplicates removed | 0 |
| **Cleaned file** | **9,994** |

The 806 removed rows are not sales: a few "Person / Region" rows and
about 800 "Returned / Yes" rows from other sheets that were pasted under
the sales table in this download. No sales values were changed.
11 Postal Codes are still blank (all Burlington, Vermont) — they were
left blank on purpose, not guessed. See `clean_data.py` and
`docs/power-query-steps.md` for the full steps.

## Key figures (checked)

| Measure | Value |
|---|---|
| Total Revenue | **$2,297,200.86** |
| Total Profit | **$286,397.02** |
| Profit Margin | **12.47%** |
| Order lines | 9,994 |
| Distinct orders | 5,009 |
| Customers | 793 |
| Avg Order Value | **$458.61** |
| Date range | 3 Jan 2015 – 30 Dec 2018 (48 months) |

Revenue by year: 2015 **$484,247** · 2016 **$470,533** (−2.83%) ·
2017 **$609,206** (+29.47%) · 2018 **$733,215** (+20.36%).
Profit by year: 2015 $49,544 · 2016 $61,619 · 2017 $81,795 · 2018 $93,439.

## Business insights (5)

### 1. Sales grew by half in four years — but 2016 was a warning
Revenue rose from $484,247 in 2015 to $733,215 in 2018, **+51.4%** overall,
and profit almost doubled ($49,544 → $93,439). But 2016 revenue actually
*fell* 2.83% while profit still rose 24.37% — so the business became more
profitable per dollar in a down year, then growth returned strongly in
2017 (+29.47%) and 2018 (+20.36%). **Action:** find out what changed in
2016 (pricing? cheaper products?) and keep it.

### 2. Furniture looks big but barely makes money — Technology pays the bills
Technology is the top category on both measures: $836,154 revenue and
$145,455 profit (17.4% margin, **50.8% of all profit**). Furniture is
second by revenue ($741,999) but made only **$18,451 profit — a 2.49%
margin and just 6.4% of all profit**. Office Supplies sits in the middle
($719,047 revenue, $122,491 profit, 17.0% margin). Inside Furniture,
**Tables lost $17,725** and Bookcases lost $3,473, while Copiers
(Technology) made $55,618 profit at a 37.2% margin. **Action:** review
Tables pricing, discounts and delivery cost before promoting Furniture.

### 3. The West leads; the Central region earns the least per dollar
West: $725,458 revenue, $108,418 profit (14.9% margin, 37.9% of all
profit). East: $678,781 / $91,523 (13.5%). South is smallest by revenue
($391,722) but earns a 11.9% margin. Central is the concern: $501,240
revenue but only $39,706 profit — a **7.92% margin, the lowest of any
region**. **Action:** check Central's product mix and discounting; it is
not a sales problem, it is a margin problem.

### 4. Sales are strongly seasonal — November is the month that matters
The best month in the whole dataset is **November 2018: $118,448**;
the worst is February 2015: $4,520. October–December (Q4) is **38.2% of
all four years' revenue**, and November + December alone are 29.5%.
Average monthly revenue rose from $40,354 in 2015 to $61,101 in 2018.
**Action:** stock up, staff up and plan promotions for October–November;
do not judge the business on a quiet February.

### 5. Discounts are eating the profit
Order lines with a discount made a **−2.86% margin** on average, while
lines with no discount made **+29.5%**. The average discount is 15.6%,
and **1,871 of 9,994 lines (18.7%) lost money**. Discounts do not prove
the loss by themselves (discounted items may also be the costly ones),
but the gap is too big to ignore. **Action:** cap discounts, especially
on Furniture / Tables, and check every discounted line's profit before
repeating a promotion.

## What's in this folder

Only the raw input, the code, the docs and this README ship with
the project. Everything else is made when you run the commands
in "No outputs yet — run it first" above.

```
01-retail-sales-dashboard/
├── README.md                          <- you are here
├── .gitignore                         <- generated files are not committed
├── clean_data.py                      <- cleaning script (makes the cleaned Excel file)
├── build_workbook.py                  <- builds Retail_Sales_Dashboard.xlsx
├── build_dashboard.py                 <- builds the HTML dashboard + PNG
├── requirements.txt                   <- pandas, openpyxl, plotly, matplotlib
├── data/
│   └── raw_superstore.csv             <- downloaded file, never edited (10,800 rows)
├── docs/
│   ├── power-query-steps.md           <- exact Excel Power Query steps
│   ├── power-query-m-code.txt         <- full M code to paste into Power Query
│   └── dax-measures.md                <- DAX: Revenue, Profit, Margin, YoY, MoM, AOV
├── dashboard/                         <- EMPTY until you run build_dashboard.py
│   └── (index.html and dashboard.png appear here)
└── outputs/                           <- EMPTY until you run clean_data.py
    └── (sales_summary.xlsx appears here, with 3 sheets)
```

After running, you will also have:
- `data/cleaned_sales.xlsx` — cleaned file (9,994 rows, sheet Cleaned_Data)
- `Retail_Sales_Dashboard.xlsx` — Excel workbook (6 sheets, with charts)
- `outputs/sales_summary.xlsx` — Monthly_Trend (48 months),
  Category_Summary and Region_Summary sheets. **Excel files,
  not CSV files.**

### Excel workbook sheets
- **Raw_Data** — the downloaded file as-is, with filters.
- **Cleaned_Data** — the 9,994 clean rows, with filters.
- **Summary** — KPIs as Excel formulas over Cleaned_Data, plus revenue
  and profit by year with YoY growth.
- **Monthly_Trend** — 48-month table + line chart.
- **Category_Performance** — table + bar chart.
- **Region_Performance** — table + bar chart.

## How to open it (Windows, beginner)

First run the 3 commands in "No outputs yet — run it first" above.
Then:

### Option A — look at the Excel workbook
1. Double-click **`Retail_Sales_Dashboard.xlsx`**.
2. Start on the **Summary** sheet, then look at the charts.
3. Double-click **`dashboard/index.html`** to open the interactive
   dashboard in your browser. Use the dropdown above the monthly chart
   to filter it by Region; hover over any chart for exact values.

### Option B — rebuild it in Power BI (the real skill in this project)
1. After running `python clean_data.py`, open **Power BI Desktop** >
   Get Data > Excel > pick `data/cleaned_sales.xlsx`
   (sheet Cleaned_Data).
   - Or start from the raw file and follow `docs/power-query-steps.md`
     (the M code is in `docs/power-query-m-code.txt`).
2. Add the measures from `docs/dax-measures.md` (Modeling > New measure).
3. Build visuals: a line chart of Revenue by Year-Month, a bar chart of
   Revenue and Profit by Category, a bar chart by Region, and cards for
   Total Revenue / Total Profit / Profit Margin. Add slicers for
   Region, Category and Year.
4. Check the cards against the Key figures table above — if they do not
   match, the table is probably the 10,800-row raw file, not the cleaned one.

### Option C — rerun the Python steps (any time)
```powershell
cd 01-retail-sales-dashboard
pip install -r requirements.txt
python clean_data.py        # makes data/cleaned_sales.xlsx + outputs/sales_summary.xlsx
python build_workbook.py    # makes Retail_Sales_Dashboard.xlsx
python build_dashboard.py   # makes dashboard/index.html + dashboard.png
```
You can run these again any time — they overwrite the old outputs
with fresh ones. Nothing is lost: the raw file is never changed.

## If you see garbled text like in the photo

If you open a file and see page after page of strange symbols,
letters and red blocks (like the photo of garbled text), **you opened
a binary file in the wrong program. Close it — the file is not
broken.**

- **The photo shows `Retail_Sales_Dashboard.xlsx` opened in
  VS Code.** That is exactly what happened: `.xlsx` files are
  binary, so VS Code shows garbled text — page after page of
  strange symbols and red blocks. The file is not broken.
  Do NOT open `.xlsx` files in VS Code. Open them in **Excel**
  instead (double-click the file). VS Code is for text files
  like `.py`, `.md` and `.txt` only.
- **`.db` files are binary too.** Project 3's `ecommerce.db`
  would look the same in VS Code. Do NOT open it in VS Code.
  Open it in **DB Browser for SQLite** (free, sqlitebrowser.org).
- **`.csv` files are plain text**, so they look normal in VS Code —
  but in this project the outputs are Excel files, not CSV, so
  open them in Excel.
- **`.html` files** open in a **browser**, not in VS Code's editor
  view, if you want to see the dashboard. Double-click
  `dashboard/index.html`.

## Limitations
- Practice dataset for a fictitious company; results are not real-market
  findings.
- Only US sales, 2015–2018. No store costs, staff costs or marketing
  spend are in the file — "Profit" here is the file's own profit column.
- Discounts and losses are linked in the data, but this project does not
  prove discounts *caused* the losses.
