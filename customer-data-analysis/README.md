# Customer Data Analysis — Mall Customers Dataset

**Project 2 · Python + Pandas**

A beginner-friendly analysis of 200 mall customers: who they are, how they spend, and which customer segments a mall should target.

## No outputs yet — run it first

This folder ships **with no results in it**. The `outputs/` folder is empty when you open it, and the notebook has no outputs saved inside it. That is on purpose.

The results only appear **after you run the code**:

1. Install the libraries (only needed once):
   ```
   pip install -r requirements.txt
   ```
2. Run the whole analysis:
   ```
   python customer_analysis.py
   ```
   Or run the notebook instead: open `customer_analysis.ipynb` in Jupyter and click **Run > Run All Cells**.

After running, you will see in `outputs/`:
- `customer_analysis_results.xlsx` — one Excel file with 3 sheets: `Summary_Stats`, `Segment_Summary`, `Cleaning_Report`
- `cleaned_customers.xlsx` — the cleaned data (200 rows), sheet `Cleaned_Customers`
- 7 charts as PNG pictures: age, income, income vs spending, spending by gender, age group spending, elbow method, customer segments

Nothing is hidden or pre-made. If `outputs/` is empty, it just means you have not run the code yet.

## Two ways to run it — PowerShell vs notebook

They run the same analysis. Only *where* you see the results is different:

- **PowerShell (`python customer_analysis.py`):** nothing pops up on screen. All outputs are saved as files in the `outputs/` folder inside this project folder — 2 Excel files + 7 chart pictures. The script prints the full path of the `outputs/` folder at the end, so you can find it. It works no matter which folder you start PowerShell from, because the paths are based on the script's own folder.
- **Notebook (`customer_analysis.ipynb`, Run All):** the same files are saved in `outputs/`, AND every chart and table also appears right below the code cell that made it — the chart picture under the chart code, the table under the table code. That is the point of the notebook: you see each result under its step, instead of only finding it later as a file.

The notebook ships with no outputs saved inside it. After you click **Run > Run All Cells**, the outputs appear below each cell, and the files appear in `outputs/` at the same time.

## The business problem

A mall wants to understand its customers instead of treating everyone the same. Which customers spend the most? Does a higher income mean higher spending? Are younger customers different from older ones? This project answers those questions with real data and groups customers into 5 segments the mall can actually use for offers and marketing.

## Dataset — real data, not made up

- **Dataset:** Kaggle "Mall Customers" — 200 customers.
- **Columns:** `CustomerID`, `Gender`, `Age`, `Annual Income (k$)` (income in thousands of dollars, so 60 = $60,000), `Spending Score (1-100)` (a score for how much a customer spends, 1 = very low, 100 = very high).
- **Downloaded from (public mirror, no login needed):**
  `https://raw.githubusercontent.com/Solrys/Mall_customer_segmentation/main/Mall_Customers.csv`
- **Original source:** Kaggle, "Mall Customers" dataset (search "Mall Customers" on kaggle.com). Kaggle itself needs a login to download, which is why the file in `data/` comes from the public GitHub mirror above.
- **Checked on download:** 200 rows, 5 columns, 0 missing values, 0 duplicate rows, 0 duplicate CustomerIDs. Age 18–70, income $15k–$137k, spending score 1–99. First and last rows were checked against the known dataset (Customer 1: Male, 19, $15k, score 39; Customer 200: Male, 30, $137k, score 83).
- **One quirk:** this copy of the file calls the gender column `Genre` instead of `Gender`. The code renames it to `Gender` during cleaning — nothing else about the data is changed.

## How to run it (Windows, beginner steps)

You need Python 3.10 or newer installed (tick "Add Python to PATH" during install).

1. Open this project folder in PowerShell or Command Prompt.
2. Install the libraries (only needed once):
   ```
   pip install -r requirements.txt
   ```
3. Run the whole analysis:
   ```
   python customer_analysis.py
   ```
   This prints the findings and creates all charts in `outputs/`, plus the two Excel files `outputs/customer_analysis_results.xlsx` and `outputs/cleaned_customers.xlsx`.
4. To run the notebook instead, open it in Jupyter:
   ```
   jupyter notebook customer_analysis.ipynb
   ```
   Then click **Run > Run All Cells**. It runs top to bottom with no errors, and creates the same Excel files and charts. The notebook ships with no outputs saved inside it — the outputs appear only after you run it.

## What each file is

| File | What it is |
|---|---|
| `data/mall_customers.csv` | The original downloaded dataset (200 rows, unchanged). This is the only data file shipped. |
| `customer_analysis.py` | The full analysis as a plain Python script. Run it, get all outputs. |
| `customer_analysis.ipynb` | The same analysis as a Jupyter notebook, with explanations between the code cells. It ships with no outputs — run it to create them. |
| `requirements.txt` | The Python libraries needed: pandas, numpy, matplotlib, seaborn, scikit-learn, openpyxl (for Excel files), jupyter, nbconvert. |
| `outputs/` | Empty when you first open the project. After you run the code, the charts and Excel files below appear here. |
| `outputs/customer_analysis_results.xlsx` | One Excel file, 3 sheets: `Summary_Stats` (mean, median, min, max etc. for Age, Income and Spending Score), `Segment_Summary` (one row per segment: size, average age, income, spending, and % female), `Cleaning_Report` (what the data-quality check found: missing values, duplicates, rows kept). Created only after running. |
| `outputs/cleaned_customers.xlsx` | The cleaned dataset (200 rows), sheet `Cleaned_Customers`: `Genre` renamed to `Gender`, plus added `AgeGroup`, `IncomeGroup`, `Cluster` and `Segment` columns. Created only after running. |
| `outputs/age_distribution.png` | Histogram of customer ages. Created only after running. |
| `outputs/income_distribution.png` | Histogram of annual incomes. Created only after running. |
| `outputs/income_vs_spending.png` | Scatter plot: income vs spending score, coloured by gender. Created only after running. |
| `outputs/spending_by_gender.png` | Boxplot: spending score for women vs men. Created only after running. |
| `outputs/age_group_spending.png` | Bar chart: average spending score by age group. Created only after running. |
| `outputs/elbow_method.png` | Elbow chart used to choose 5 clusters. Created only after running. |
| `outputs/customer_segments.png` | Scatter plot: the 5 K-Means customer segments. Created only after running. |

## What the analysis does (step by step)

1. **Load** the CSV with pandas and look at its shape, columns and data types.
2. **Check data quality:** count missing values and duplicate rows / CustomerIDs.
3. **Clean:** rename `Genre` to `Gender`, convert CustomerID to a number, drop duplicates and missing rows (there were none, so all 200 rows are kept).
4. **Describe:** average age, income and spending; compare women vs men; compare age groups (18–25, 26–35, 36–45, 46–55, 56–70) and income groups.
5. **Correlations:** check whether income or age predicts the spending score.
6. **Segment:** run K-Means clustering on Annual Income + Spending Score. The elbow method (k = 1 to 10) bends at k = 5, so 5 clusters are used (`random_state=42`, so the result is the same every run). Each cluster gets a plain-English name and a profile.
7. **Save** the cleaned data and summary tables as Excel files in `outputs/` (the charts are saved there too), and print the findings.

## Key findings (all numbers computed from the data)

- **200 customers: 112 women (56%) and 88 men (44%).** Average age 38.85 years (median 36), average income $60.56k (median $61.5k), average spending score 50.2 out of 100 (median 50).
- **Income does NOT predict spending.** Correlation between annual income and spending score is **0.010** — almost zero. Average spending is about the same in every income band: $15–40k → 49.5, $41–70k → 50.7, $71–100k → 50.5, $101–137k → 48.8. Richer customers do not spend more.
- **Age DOES relate to spending.** Correlation between age and spending score is **-0.327** — younger customers tend to spend more. The 26–35 group spends the most (average 64.5, the largest group with 60 customers); the 46–55 group spends the least (average 36.7). The 18–25 group averages 54.9, 36–45 averages 44.8, and 56–70 averages 38.4.
- **Women spend slightly more than men** on average (51.53 vs 48.51), but both groups have the same median spending score (50), so the gap is small — gender alone is not a useful way to target offers.
- **5 customer segments (K-Means, k=5):**

  | Segment | Customers | Avg age | Avg income | Avg spending |
  |---|---:|---:|---:|---:|
  | Average Spenders | 81 (40.5%) | 42.7 | $55.3k | 49.5 |
  | High Income, High Spenders | 39 (19.5%) | 32.7 | $86.5k | 82.1 |
  | Low Income, High Spenders | 22 (11.0%) | 25.3 | $25.7k | 79.4 |
  | High Income, Low Spenders | 35 (17.5%) | 41.1 | $88.2k | 17.1 |
  | Low Income, Low Spenders | 23 (11.5%) | 45.2 | $26.3k | 20.9 |

  Cluster sizes add up to 200 (81 + 39 + 22 + 35 + 23).
- **What the mall should do:** target **High Income, High Spenders** (39 customers) with premium products and loyalty offers — they have money and they spend it. Target **Low Income, High Spenders** (22 customers, average age 25.3) with trendy, affordable offers — they spend a lot despite low income. **High Income, Low Spenders** (35 customers) have money but barely spend (average 17.1) — they need a reason to spend, not a luxury discount. The biggest group, **Average Spenders** (81 customers), is the steady middle.

## If you see garbled text like in the photo

If you open a file and see page after page of strange symbols, diamonds and red blocks (like the photo of garbled text), you have opened a **binary file** in the wrong program. That is not broken code, and the file is not damaged.

- **`.xlsx` files are binary.** Do NOT open `customer_analysis_results.xlsx` or `cleaned_customers.xlsx` in VS Code. Open them in **Microsoft Excel** (or LibreOffice Calc / Google Sheets). In VS Code they will look like garbled text.
- The same is true for any `.db` database file in other projects: open it in DB Browser for SQLite, not in VS Code.
- Files you *can* open in VS Code are the text files: `.py`, `.md`, `.txt`, `.ipynb` and the raw input `.csv` in `data/`.

## Limitations — read this before quoting the results

- **Small sample:** only 200 customers from a single mall. The results describe these 200 people, not all shoppers everywhere.
- **No time or purchase history:** there are no dates, no list of what anyone bought, and no total money spent. So we cannot see trends over time, seasonal patterns, or which products sell.
- **Spending Score is a score, not money:** it is a 1–100 rating (survey-style), not actual dollars spent. A score of 80 does not mean someone spent $80.
- **K-Means groups are descriptive, not predictions:** the segments describe patterns in this data. They do not prove a customer will keep behaving that way, and a different number of clusters would give different groups.
- **Income is in thousands of dollars** and the mall / country are not named in the dataset, so do not present the dollar figures as Indian rupees or as a specific store's sales.
- **No causation:** "younger customers spend more" is a correlation in this sample, not proof that age causes spending.

## Skills demonstrated

Pandas data cleaning and grouping, descriptive statistics, correlation analysis, data visualisation with Matplotlib/Seaborn, and unsupervised segmentation with scikit-learn K-Means (elbow method).
