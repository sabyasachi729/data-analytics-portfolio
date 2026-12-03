# Power Query steps — Retail Sales Dashboard

Follow these steps in **Excel** (Data tab > Get Data). No coding needed —
the full M code is in `power-query-m-code.txt` if you want to paste it in
instead (Advanced Editor).

## Before you start

- File to load: `data/raw_superstore.csv`
- Goal: turn it into the clean table in `data/cleaned_sales.xlsx`
  (sheet Cleaned_Data, 9,994 rows, 3 Jan 2015 – 30 Dec 2018).
  That file only appears after you run `python clean_data.py`.

## Step-by-step

### 1. Get the data
1. Open Excel > **Data** tab > **Get Data** > **From File** > **From Text/CSV**.
2. Pick `data/raw_superstore.csv` > **Import**.
3. In the preview, check the delimiter is **Comma** and click **Transform Data**
   (not Load — we need to clean it first).

### 2. Remove the junk rows
1. Click the filter arrow on **Order Date** > uncheck **(null)** / blank > OK.
   - This removes 806 rows. They are not sales: a few "Person / Region"
     rows and about 800 "Returned / Yes" rows from other sheets that were
     pasted under the sales table in this download.
   - Row count after this step: **10,800 → 9,994**.
2. **Home** tab > **Remove Rows** > **Remove Duplicates**.
   - Result: 0 duplicates removed after step 1 (check the row count stays 9,994).

### 3. Fix the data types
1. Select **Order Date** and **Ship Date** > **Transform** tab >
   **Data Type** > **Date**.
   - If a date shows as an error, check it is in month/day/year format
     (for example 11/8/2017). Do not type the dates again by hand.
2. Select **Sales**, **Quantity**, **Discount**, **Profit** >
   **Data Type** > **Decimal Number**.
3. Select **Row ID** > **Data Type** > **Whole Number**.
4. Select **Postal Code** > **Data Type** > **Text**.
   - Why Text? A postcode is a code, not a number — Excel would drop
     a leading 0 if it stayed a number.

### 4. Handle the missing postcodes
1. Click the filter on **Postal Code** and look at the blank rows.
   - There are **11** missing postcodes, all for Burlington, Vermont.
2. **Leave them blank.** Do not guess or fill in a postcode — that would
   be inventing data. Power BI / Excel charts in this project do not use
   Postal Code, so blanks are harmless.

### 5. Add helper columns (for the dashboard)
1. **Add Column** tab > **Custom Column**, name it `Year`,
   formula: `Date.Year([Order Date])`
2. **Add Column** > **Custom Column**, name it `Month`,
   formula: `Date.Month([Order Date])`
3. **Add Column** > **Custom Column**, name it `Month Name`,
   formula: `Date.ToText([Order Date], "MMMM")`
4. **Add Column** > **Custom Column**, name it `Year-Month`,
   formula: `Date.ToText([Order Date], "yyyy-MM")`
5. **Add Column** > **Custom Column**, name it `Profit Margin`,
   formula: `if [Sales] = 0 then null else [Profit] / [Sales]`
   - Then set its **Data Type** to **Percentage**.

### 6. Check your work, then load
1. Bottom-left of the Power Query window: check the row count is **9,994**.
2. **Home** tab > **Close & Load** > **Close & Load To…** >
   **Table** in a new worksheet. Name the sheet `Cleaned_Data`.
3. Compare with `data/cleaned_sales.xlsx` (after running
   `python clean_data.py`) — the totals should match:
   Total Revenue **$2,297,200.86**, Total Profit **$286,397.02**.

## If something looks wrong

| Problem | Fix |
|---|---|
| Row count is 10,800, not 9,994 | Step 2 was skipped — filter out blank Order Dates |
| Dates show as numbers like 42370 | Change the type to Date (step 3) |
| Sales shows as text / will not add up | Change the type to Decimal Number (step 3) |
| Profit Margin shows 0.12 instead of 12% | Change the type to Percentage (step 5) |
| Errors in a column | Click the column, look at the error rows — usually a blank or text value in a number column; remove that row only if it has no Order Date |

## What cleaning changed — summary

| | Rows |
|---|---|
| Raw file downloaded | 10,800 |
| Junk rows removed (no Order Date / Sales) | −806 |
| Exact duplicates removed | 0 |
| **Cleaned file** | **9,994** |

Nothing else was deleted. No sales values were changed, and no missing
values were filled in with guesses.
