# E-commerce Business Analysis — SQL

**Project 3 of the portfolio · SQL · SQLite + Python**

## No outputs yet — run it first

This folder ships with **no results in it on purpose**. There is
no database file and no results file here yet. The results only
appear when you run the project yourself. That is how you know
they really came from the code.

```text
1. pip install -r requirements.txt
   (only once — installs openpyxl, for the Excel results file)
2. python load_data.py
   -> creates ecommerce.db (the database, about 21 MB)
3. python run_queries.py
   -> creates outputs/ecommerce_results.xlsx
      (one Excel workbook, 12 sheets, one per query)
   -> creates outputs/results_summary.md
      (the headline numbers, in plain words)
```

After step 2, open `ecommerce.db` **only** in DB Browser for
SQLite (free, https://sqlitebrowser.org/). After step 3, open
`outputs/ecommerce_results.xlsx` in Excel. Do not open either
file in VS Code — see the next section.

## If you see garbled text like in your photo — read this first

Your photo showed a screen full of strange symbols, red blocks
and diamond shapes in VS Code, with the word **"Binary"** at the
bottom right. That was `Retail_Sales_Dashboard.xlsx` — Project 1's
Excel file — opened in VS Code. It was **not** `ecommerce.db`.

**That garbled screen is normal. It is NOT an error, and the
file is NOT broken.**

Here is why, in simple words:

- An `.xlsx` file is **binary**. In fact, an `.xlsx` file *is*
  a zip file in disguise — inside it are compressed files that
  Excel knows how to read. It is not plain text, so a text
  editor cannot read it.
- VS Code and Notepad are **text editors**. When you open a
  binary file in a text editor, it tries to show the raw bytes
  as letters, and you get that garbled mess of symbols. VS Code
  even tells you this itself — it says **"Binary"** at the
  bottom of the screen.
- The same rule applies to this project's database file:
  `ecommerce.db` is also binary. Open it **only** in DB Browser
  for SQLite, never in VS Code or Notepad.

**The rule is simple:**

| File | Open it in | Never open it in |
|---|---|---|
| `Retail_Sales_Dashboard.xlsx` (Project 1) | Excel | VS Code, Notepad |
| `ecommerce_results.xlsx` (this project) | Excel | VS Code, Notepad |
| `ecommerce.db` | DB Browser for SQLite (free) | VS Code, Notepad |
| `.py`, `.sql`, `.md`, `.txt` | VS Code (these ARE text) | — |

So if you ever see that garbled screen again, just close the
file without saving anything. Nothing is wrong. Open an Excel
file in Excel, and open the database in DB Browser for SQLite
instead: Open Database → choose `ecommerce.db` → Browse Data
to see a table, or Execute SQL to paste a query from
`queries.sql`.

**This folder does not ship `ecommerce.db` or
`ecommerce_results.xlsx` any more**, so you cannot open either
of them by mistake before running the project. The database is
only created by `python load_data.py`, and the Excel results
file only by `python run_queries.py`.

## The business problem

Imagine you are a data analyst at Olist, a Brazilian online
marketplace (like Amazon, but in Brazil). The company wants to
know, in plain numbers:

1. How much money are we making each month, and is it growing?
2. Which products and categories actually earn the most?
3. Do customers come back, or do they buy once and disappear?
4. Where do our customers live, and which states matter most?
5. How long does delivery take, and how often are we late?

This project answers those questions with SQL — 12 queries,
including CTEs and window functions — run on **real order data**,
not made-up numbers.

## The dataset — real data, not invented

**Brazilian E-Commerce Public Dataset by Olist**
- Original source (Kaggle): https://www.kaggle.com/datasets/olistbr/brazilian-ecommerce
- Downloaded from (public Hugging Face mirror of the same
  Kaggle dataset, no login needed):
  https://huggingface.co/datasets/aviahYadler/Olist_Ecommerce_Dataset
  — file `olist_customers_dataset.csv`, etc., under `resolve/main/`
- Licence: CC BY-NC-SA 4.0 (Olist). This is a practice project;
  it is not professional work for Olist.
- **Period covered: orders from 2016-09-15 to 2018-09-20**
  (in this sample). 2016 is almost empty (only 64 orders) and
  2018 ends in mid-September, so treat year comparisons carefully.
- Money is in **Brazilian reais (R$)**.

### A smaller sample — on purpose

The full Olist dataset is 99,441 orders and about 146 MB with
the database built. This project uses a **smaller but still
valuable sample: 20,000 real customers**, chosen at random
(seed 42) from the full data. `make_sample.py` shows exactly
how it was made, and you can rebuild it from the full CSVs.

Why sample by customer, not by order? Sampling by order would
break the repeat-customer analysis — a customer's second order
might be left out. Sampling by `customer_unique_id` (the real
person) and taking *all* of their orders keeps that analysis
valid. All totals in this project are totals *for this sample*.

### Tables loaded (row counts verified by `load_data.py`)

| Table / file | Rows | One row is… |
|---|---:|---|
| `olist_customers_dataset.csv` | 20,621 | one order-level customer id |
| `olist_orders_dataset.csv` | 20,621 | one order |
| `olist_order_items_dataset.csv` | 23,317 | one product inside one order |
| `olist_products_dataset.csv` | 11,657 | one product |
| `olist_order_payments_dataset.csv` | 21,574 | one payment for one order |
| `product_category_name_translation.csv` | 71 | one category, Portuguese → English |

The CSVs in `data/` are the sampled files. `load_data.py`
prints the count for every table and warns if a count does not
match the table above.

## How the tables fit together (ER diagram, in words)

```
olist_customers                olist_orders
  customer_id (PK) ──────┐       order_id (PK)
  customer_unique_id     └────── customer_id (FK)
  customer_city                  order_status
  customer_state                 order_purchase_timestamp
                                 order_delivered_customer_date
                                        │  ▲
                                        │  │
                    olist_order_items   │  │   olist_order_payments
                      order_id (FK) ────┘  └──── order_id (FK)
                      order_item_id (PK, with order_id)
                      product_id (FK) ────► olist_products
                      price                    product_id (PK)
                      freight_value            product_category_name ──►
                    olist_order_payments           product_category_name_translation
                      order_id (FK)                  product_category_name (PK)
                      payment_sequential (PK, with order_id)   product_category_name_english
                      payment_type
                      payment_value
```

In plain words:

- **One customer can place many orders.** `olist_orders.customer_id`
  points to `olist_customers.customer_id`.
- **One order can contain many products.** Each row of
  `olist_order_items` is one product in one order, and its
  `order_id` points to `olist_orders`.
- **One order can have many payments** (for example, part credit
  card and part voucher). Each row of `olist_order_payments`
  points to `olist_orders` by `order_id`.
- **Each product has one category.** `olist_order_items.product_id`
  points to `olist_products.product_id`. The category name there
  is in Portuguese; `product_category_name_translation` gives
  the English name.
- **Important trap:** `customer_id` is *not* a real person. One
  real person can have several `customer_id` values. The real
  person is `customer_unique_id`. That is why Q04 and Q05 group
  by `customer_unique_id` — grouping by `customer_id` would
  wrongly make almost everyone look like a one-time buyer.
- **Two kinds of "revenue" in this project:**
  - *Revenue* = `SUM(payment_value)` — money actually paid.
    Used in Q01, Q05, Q06, Q10. Total: **R$ 3,256,540.93**.
  - *Product revenue* = `SUM(price)` from order items — product
    price only, no freight. Used in Q02, Q03, Q07, Q11.
    Total: **R$ 2,759,983.67**. The gap is mainly freight
    (R$ 467,477.93).

## How to run it (Windows, beginner steps)

You need **Python 3.11 or newer**. Install the one extra package
first (`openpyxl`, for the Excel results file), then run the
two scripts in order. Optional: DB Browser for SQLite
(free, from https://sqlitebrowser.org/) to open the database
and click through the tables.

```text
1. Open a terminal / PowerShell in this folder
   (the folder that contains load_data.py).
2. pip install -r requirements.txt
   - Only once. Installs openpyxl.
3. python load_data.py
   - Deletes ecommerce.db if it exists and rebuilds it from
     the CSVs in data/ (about 1 minute).
   - Prints the row count for every table. All should say [OK].
   - This step creates ecommerce.db (about 21 MB).
4. python run_queries.py
   - Runs all 12 queries in queries.sql against ecommerce.db.
   - Creates outputs/ecommerce_results.xlsx
     (12 sheets, one per query).
   - Creates outputs/results_summary.md
     (the headline numbers, computed from the database).
5. Open outputs/ecommerce_results.xlsx in Excel to see
   every result, or open outputs/results_summary.md
   to read the findings in plain words.
```

To look at the database yourself: open **DB Browser for SQLite**
→ Open Database → choose `ecommerce.db` → Browse Data tab to
see a table, Execute SQL tab to paste any query from
`queries.sql` and press Run. Never open `ecommerce.db` in
VS Code or Notepad — see "If you see garbled text" above.

To run a single query from the command line instead:

```text
sqlite3 ecommerce.db < queries.sql
```

## Files in this folder

| File / folder | What it is |
|---|---|
| `README.md` | This file. |
| `data/` | The 6 sampled Olist CSVs (11 MB) — 20,000 customers. These are the only data files shipped. They are *inputs*, not results. |
| `make_sample.py` | Makes the sample from the full Olist CSVs (in `data_full/`). Run it only if you want to rebuild the sample. |
| `schema.sql` | `CREATE TABLE` statements for all 6 tables, with primary keys, foreign keys and indexes. |
| `load_data.py` | Loads the CSVs into `ecommerce.db`, prints row counts and sanity checks. Run it first. |
| `queries.sql` | The 12 business queries, numbered Q01–Q12, each commented. |
| `run_queries.py` | Runs `queries.sql` and writes every result to `outputs/ecommerce_results.xlsx` (12 sheets), plus `outputs/results_summary.md`. |
| `outputs/` | Empty when you get this folder. After you run the project it holds `ecommerce_results.xlsx` and `results_summary.md`. |
| `ecommerce.db` | **Not shipped.** Created by `python load_data.py` (about 21 MB). Rebuild it any time by running that script again. |
| `requirements.txt` | One package to install: `openpyxl` (`pip install -r requirements.txt`). |
| `.gitignore` | Keeps generated files out of Git: `ecommerce.db`, `outputs/`, `data_full/`, `__pycache__/`. The sampled `data/` folder IS committed. |

## The 12 queries

| # | Question | Sheet in `ecommerce_results.xlsx` | SQL techniques |
|---|---|---|---|
| Q01 | Monthly revenue, orders, AOV, month-on-month growth, running total | `q01_monthly_revenue` | CTE, `LAG()`, running `SUM() OVER ()` |
| Q02 | Top 10 products by revenue | `q02_top_products_by_revenue` | CTE, `RANK()` |
| Q03 | Top 10 products by quantity sold | `q03_top_products_by_quantity` | `GROUP BY`, `ORDER BY` |
| Q04 | Repeat customers — orders per real customer | `q04_repeat_customers` | CTE, window `SUM(COUNT(*)) OVER ()` |
| Q05 | Top 10 customers by lifetime value | `q05_top_customers_lifetime` | CTE, `RANK()` |
| Q06 | Revenue by state | `q06_revenue_by_state` | CTE, `RANK()`, share of total |
| Q07 | Revenue by product category | `q07_revenue_by_category` | CTE, `RANK()` |
| Q08 | Order status breakdown | `q08_order_status_breakdown` | Window share of total |
| Q09 | Average delivery time, by year | `q09_average_delivery_time` | `julianday()` date difference |
| Q10 | Payment types — how customers pay | `q10_payment_types` | `GROUP BY`, window share |
| Q11 | Top 3 categories in each of the top 5 states | `q11_top_categories_per_state` | 3 CTEs, `ROW_NUMBER() OVER (PARTITION BY …)` |
| Q12 | Delivery performance by state | `q12_delivery_by_state` | CTE, late-delivery flag |

Sheet names are 31 characters or fewer, as Excel requires — so Q05 uses `q05_top_customers_lifetime` (shortened from `..._lifetime_value`).

That is **8 queries using CTEs** (Q01, Q02, Q04, Q05, Q06, Q07,
Q11, Q12) and **9 using window functions** (Q01, Q02, Q04, Q05,
Q06, Q07, Q08, Q10, Q11 — `RANK`, `ROW_NUMBER`, `LAG`, running
total and share-of-total). Both requirements are comfortably met.

## Findings — the headline numbers

These are the numbers you should get when you run the project.
Full detail with one line per query is generated for you as
`outputs/results_summary.md` when you run `run_queries.py`.
The headlines:

- **Total revenue: R$ 3,256,540.93 from 20,621 orders**
  (20,620 orders have a payment; 1 order has no payment row).
  **Average order value: R$ 157.93.** These are sample totals —
  the full Olist dataset is about 5x larger.
- **Best month: March 2018 — 1,564 orders, R$ 249,707.46**
  (+25.00% on February 2018). Revenue grew from R$ 11,175.07
  in 2016 to R$ 1,479,380.99 in 2017 and R$ 1,765,984.87
  in 2018 (partial year).
- **Top category: watches_gifts, R$ 251,850.28** (9.13% of
  product revenue), then health_beauty (R$ 245,072.62) and
  bed_bath_table (R$ 207,236.25).
- **Top product by revenue:** `d6160fb7873f184099d9bc95e30376af`
  (computers), 12 units, **R$ 16,099.57**. Olist has no
  product-name column, so products are shown by product_id.
  In a sample this size, single-product rankings are noisy.
- **Top product by quantity:** `aca2eb7d00ea1a7b8ebd4e68314663af`
  (furniture_decor), **118 units**, R$ 8,430.20 — most units
  sold, but not in the top 10 by revenue.
- **Repeat customers: only 2.92% came back.** 19,417 of 20,000
  real customers (97.08%) ordered exactly once; 583 ordered
  more than once. Getting a second order is the big opportunity.
- **Top customer by lifetime value: R$ 6,929.31**, from a
  single order on 2017-02-12.
- **Top state: São Paulo (SP), R$ 1,203,710.35 (36.96%).**
  SP + RJ + MG together are 61.8% of revenue.
- **Delivery: 19,997 orders delivered (96.97%), average
  12.52 days, 7.93% delivered late.** Delivery got faster
  (12.90 days in 2017 → 12.18 in 2018) but late deliveries
  rose (6.33% → 9.26%). SP is fastest of the big states
  (8.71 days, 5.58% late); BA is slowest (19.67 days,
  14.61% late).
- **Payment: credit card is 79.16% of revenue**
  (R$ 2,577,792.86, average 3.49 installments); boleto
  (bank slip) is 17.35%.

## How the numbers were checked

- `load_data.py` prints every table's row count and compares
  it with the expected sample counts; all 6 tables say `[OK]`.
  It also checks that no order item points to a missing order
  (0) and no order points to a missing customer (0).
- The total revenue R$ 3,256,540.93 is reached three
  independent ways: Q01 (by month), Q06 (by state) and Q10
  (by payment type) all sum to exactly that amount.
  Product revenue R$ 2,759,983.67 is confirmed by Q07.
  `run_queries.py` checks this itself and prints the three
  totals in the generated `results_summary.md`.
- `run_queries.py` ran all 12 queries with **no SQL errors**;
  all 12 sheets in `ecommerce_results.xlsx` are non-empty.

## Limitations — read before presenting this

1. Practice project on public data, not work for Olist.
2. This is a 20,000-customer sample, not the full dataset.
   Totals are sample totals, and single-product rankings are
   noisier in a sample than category and state rankings.
3. 2016 is almost empty and the sample ends 2018-09-20;
   September 2018 has only 2 orders in the sample.
4. No product names and no cost/profit data, so "top product"
   means top by revenue, not by profit.
5. 208 of 11,657 products in the sample have no category,
   shown as "unknown".
6. 1 order has no payment row; 2 delivered orders have no
   delivery date. Both are tiny and are noted, not hidden.
