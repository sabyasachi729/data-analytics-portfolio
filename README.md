# Data Analytics Portfolio

Personal portfolio projects built to demonstrate
data analysis skills for job applications. Three finished projects, each
using a different toolset and a real-world dataset. No project here is
presented as professional work for a client — they are practice projects,
built end to end and tested, with the findings computed from the data.

## The three projects

| Project | Tools | Dataset | Headline result |
|---|---|---|---|
| [Retail Sales Dashboard](retail-sales-dashboard/) | Excel, Power Query, Power BI (DAX) | Superstore sales, 9,994 cleaned orders, Jan 2015–Dec 2018 | $2,297,200.86 revenue, $286,397.02 profit, 12.47% margin |
| [Customer Data Analysis](customer-data-analysis/) | Python, Pandas, Matplotlib, Seaborn, scikit-learn | Mall Customers, 200 customers | 5 K-Means segments; income barely predicts spending (r = 0.01), age does (r = -0.33) |
| [E-commerce Business Analysis](ecommerce-business-analysis/) | SQL (SQLite), CTEs, window functions | Brazilian Olist e-commerce, 20,000-customer sample, 20,621 orders | R$ 3,256,540.93 revenue, AOV R$ 157.93, only 2.92% repeat customers |

## Skills demonstrated

- **Data cleaning:** Power Query, Pandas (missing values, duplicates, types, renaming)
- **Analysis:** revenue / profit / growth measures, DAX, segmentation (K-Means, elbow method), monthly trends, cohort-style repeat-customer analysis
- **SQL:** 12 business queries with CTEs and window functions (`RANK`, `ROW_NUMBER`, `LAG`, running totals)
- **Visualisation:** Excel dashboards with charts and filters, Matplotlib / Seaborn charts, an interactive Plotly dashboard
- **Reproducibility:** every number in every README was computed from the data by running the code — nothing was typed in by hand

## Languages

- **Python 74%** (69,694 bytes) — all the `.py` scripts
- **Jupyter Notebook 26%** (24,534 bytes) — the Customer Data Analysis notebook

This is the ratio GitHub shows for this repository, counted the way
GitHub counts it: code files only. Documentation (`.md`), data
(`.csv`) and SQL (`.sql`) files do not count towards it.

## How to run them

No outputs are shipped in this repository. Each project folder is clean
on purpose: run the code and the outputs appear. That is how they were
tested.

**Retail Sales Dashboard**
```text
cd retail-sales-dashboard
pip install -r requirements.txt
python clean_data.py
python build_workbook.py
python build_dashboard.py
```
Creates the cleaned Excel data, the summary workbook, the dashboard
workbook (`Retail_Sales_Dashboard.xlsx`, open in Excel) and the
interactive dashboard in `dashboard/`.

**Customer Data Analysis**
```text
cd customer-data-analysis
pip install -r requirements.txt
python customer_analysis.py
```
Or open `customer_analysis.ipynb` and click **Run > Run All Cells**.
The script saves 2 Excel files and 7 charts in `outputs/`; the
notebook also shows every chart and table right below the code
that made it. No `.venv` is required — it is optional.

**E-commerce Business Analysis**
```text
cd ecommerce-business-analysis
pip install -r requirements.txt
python load_data.py
python run_queries.py
```
Creates the SQLite database, then one Excel workbook
(`outputs/ecommerce_results.xlsx`, 12 sheets, one per query)
and a generated `outputs/results_summary.md`.

## A note on opening the files

- `.xlsx` files are binary — open them in **Excel**, not in VS Code.
  In a text editor they look like garbled symbols; that is normal.
- `.db` files are binary too — open them in **DB Browser for SQLite**.
- `.py`, `.sql`, `.md`, `.ipynb` and the raw `.csv` data files are
  plain text and open fine in VS Code.

## Datasets and honest limits

- **Retail:** the Superstore dataset is a teaching dataset covering
  Jan 2015–Dec 2018 (not 2019–2022). 10,800 raw rows → 9,994 cleaned.
- **Customer:** 200 Mall Customers, 0 missing values. Small sample,
  one mall, no purchase history; Spending Score is a 1–100 score,
  not money spent.
- **E-commerce:** a 20,000-customer random sample (seed 42) of the
  Brazilian Olist dataset, sampled by real customer so the
  repeat-customer analysis stays valid. Totals are sample totals.
  See `ecommerce-business-analysis/make_sample.py` for how the
  sample was made. No product names or profit data exist in Olist.

Each project's own README has the full findings, the exact commands,
and its limitations.
