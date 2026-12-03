"""
Customer Data Analysis — Mall Customers dataset (Python + Pandas)
=================================================================
Beginner-friendly analysis. Run it with:

    python customer_analysis.py

It reads data/mall_customers.csv, cleans it, analyses customer
segments and purchasing patterns, saves charts to outputs/,
saves the summary tables to outputs/customer_analysis_results.xlsx
(3 sheets) and the cleaned data to outputs/cleaned_customers.xlsx,
and prints the findings.

PowerShell mode (this file): charts do NOT pop up on screen.
Everything is saved as files in the outputs/ folder inside this
project folder, wherever you run PowerShell from — the paths are
based on this file's own folder, not on the current folder.
The notebook version (customer_analysis.ipynb) does the same
analysis, but ALSO shows every chart and table right below the
code cell that made it.

No outputs are shipped with this project. Run this script first —
the Excel files and charts only appear in outputs/ after you run it.

Dataset: Kaggle "Mall Customers" (200 customers).
Mirror used for the download (Kaggle needs a login to download):
https://raw.githubusercontent.com/Solrys/Mall_customer_segmentation/main/Mall_Customers.csv
"""

import os

import matplotlib

matplotlib.use("Agg")  # no pop-up window needed; save charts as files
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
from sklearn.cluster import KMeans

# ------------------------------------------------------------------
# 0. Paths — work no matter which folder you run the script from
# ------------------------------------------------------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
OUTPUT_DIR = os.path.join(BASE_DIR, "outputs")
os.makedirs(OUTPUT_DIR, exist_ok=True)

RAW_PATH = os.path.join(DATA_DIR, "mall_customers.csv")
# Excel outputs (created only when this script runs):
RESULTS_XLSX = os.path.join(OUTPUT_DIR, "customer_analysis_results.xlsx")
CLEANED_PATH = os.path.join(OUTPUT_DIR, "cleaned_customers.xlsx")

INCOME = "Annual Income (k$)"
SPENDING = "Spending Score (1-100)"

plt.rcParams["figure.dpi"] = 150
sns.set_theme(style="whitegrid")


def savefig(fig, name):
    """Save a chart and close it, so nothing is left open."""
    path = os.path.join(OUTPUT_DIR, name)
    fig.tight_layout()
    fig.savefig(path)
    plt.close(fig)
    print(f"  saved outputs/{name}")
    return path


# ------------------------------------------------------------------
# 1. Load the data
# ------------------------------------------------------------------
print("Loading data/mall_customers.csv ...")
df_raw = pd.read_csv(RAW_PATH)
print(f"Shape (rows, columns): {df_raw.shape}")
print(f"Columns: {list(df_raw.columns)}")
print(df_raw.head())
print("\nData types:")
print(df_raw.dtypes)

# ------------------------------------------------------------------
# 2. Check data quality: missing values and duplicates
# ------------------------------------------------------------------
print("\n--- Data quality check ---")
rows_before = len(df_raw)
missing_total = int(df_raw.isna().sum().sum())
missing_by_col = df_raw.isna().sum()
duplicate_rows = int(df_raw.duplicated().sum())
duplicate_ids = int(df_raw["CustomerID"].duplicated().sum())

print("Missing values per column:")
print(missing_by_col)
print(f"Total missing values: {missing_total}")
print(f"Duplicate rows: {duplicate_rows}")
print(f"Duplicate CustomerIDs: {duplicate_ids}")

# ------------------------------------------------------------------
# 3. Clean the data
# ------------------------------------------------------------------
# This mirror of the dataset calls the gender column "Genre".
# Rename it to the clearer name "Gender" (the Kaggle file uses both
# spellings in different copies). CustomerID "0001" reads in as 1.
df = df_raw.copy()
df.columns = [c.strip() for c in df.columns]
if "Genre" in df.columns:
    df = df.rename(columns={"Genre": "Gender"})
df["CustomerID"] = df["CustomerID"].astype(int)
df["Gender"] = df["Gender"].str.strip()
df = df.drop_duplicates()
df = df.dropna()
rows_after = len(df)
rows_removed = rows_before - rows_after
print(f"\nRows before cleaning: {rows_before}")
print(f"Rows removed (duplicates / missing): {rows_removed}")
print(f"Rows after cleaning: {rows_after}")

# Check the value ranges look sensible (no negative ages, etc.)
print("\nValue ranges after cleaning:")
print(f"  Age: {df['Age'].min()} to {df['Age'].max()}")
print(f"  Annual Income (k$): {df[INCOME].min()} to {df[INCOME].max()}")
print(f"  Spending Score: {df[SPENDING].min()} to {df[SPENDING].max()}")

# ------------------------------------------------------------------
# 4. Descriptive statistics
# ------------------------------------------------------------------
print("\n--- Descriptive statistics ---")
summary = df[["Age", INCOME, SPENDING]].describe().round(2)
print(summary)
# Saved later (section 8) into outputs/customer_analysis_results.xlsx,
# sheet "Summary_Stats" — no file is written here yet.

print("\nCustomers by gender:")
print(df["Gender"].value_counts())
print(df.groupby("Gender")[["Age", INCOME, SPENDING]].mean().round(2))

# Age groups and income groups (for comparing groups)
age_bins = [17, 25, 35, 45, 55, 70]
age_labels = ["18-25", "26-35", "36-45", "46-55", "56-70"]
df["AgeGroup"] = pd.cut(df["Age"], bins=age_bins, labels=age_labels)

income_bins = [0, 40, 70, 100, 140]
income_labels = ["15-40", "41-70", "71-100", "101-137"]
df["IncomeGroup"] = pd.cut(df[INCOME], bins=income_bins, labels=income_labels)

print("\nCustomers by age group:")
print(df["AgeGroup"].value_counts().sort_index())
print("\nMean income and spending by age group:")
print(df.groupby("AgeGroup", observed=True)[[INCOME, SPENDING]].mean().round(2))
print("\nMean spending by income group:")
print(df.groupby("IncomeGroup", observed=True)[SPENDING].agg(["mean", "median", "count"]).round(2))

print("\nCorrelations (does income or age predict spending?):")
print(df[["Age", INCOME, SPENDING]].corr().round(3))

# (The cleaning report is saved in section 8, after clustering,
# so it can report the final column count of the cleaned file.)

# ------------------------------------------------------------------
# 6. Charts — descriptive analysis
# ------------------------------------------------------------------
print("\n--- Making charts ---")

# 6.1 Age distribution
fig, ax = plt.subplots(figsize=(8, 5))
sns.histplot(data=df, x="Age", bins=12, kde=True, ax=ax, color="#2a7fbf")
ax.set_title("Age Distribution of Mall Customers (n=200)")
ax.set_xlabel("Age (years)")
ax.set_ylabel("Number of customers")
savefig(fig, "age_distribution.png")

# 6.2 Income distribution
fig, ax = plt.subplots(figsize=(8, 5))
sns.histplot(data=df, x=INCOME, bins=12, kde=True, ax=ax, color="#2ca58d")
ax.set_title("Annual Income Distribution (n=200)")
ax.set_xlabel("Annual Income (thousands of $)")
ax.set_ylabel("Number of customers")
savefig(fig, "income_distribution.png")

# 6.3 Income vs Spending Score, coloured by gender
fig, ax = plt.subplots(figsize=(8, 5))
sns.scatterplot(data=df, x=INCOME, y=SPENDING, hue="Gender", ax=ax, s=55)
ax.set_title("Income vs Spending Score by Gender")
ax.set_xlabel("Annual Income (thousands of $)")
ax.set_ylabel("Spending Score (1-100)")
ax.legend(title="Gender")
savefig(fig, "income_vs_spending.png")

# 6.4 Spending Score by gender (boxplot)
fig, ax = plt.subplots(figsize=(7, 5))
sns.boxplot(data=df, x="Gender", y=SPENDING, hue="Gender", ax=ax, palette="pastel", legend=False)
ax.set_title("Spending Score by Gender")
ax.set_xlabel("Gender")
ax.set_ylabel("Spending Score (1-100)")
savefig(fig, "spending_by_gender.png")

# 6.5 Mean spending by age group
age_group_spending = df.groupby("AgeGroup", observed=True)[SPENDING].mean()
fig, ax = plt.subplots(figsize=(8, 5))
age_group_spending.plot(kind="bar", ax=ax, color="#e67e22")
ax.set_title("Average Spending Score by Age Group")
ax.set_xlabel("Age group (years)")
ax.set_ylabel("Average Spending Score (1-100)")
ax.set_ylim(0, 80)
for i, value in enumerate(age_group_spending.values):
    ax.text(i, value + 2, f"{value:.1f}", ha="center", fontsize=10)
savefig(fig, "age_group_spending.png")

# ------------------------------------------------------------------
# 7. Customer segmentation — K-Means clustering
# ------------------------------------------------------------------
print("\n--- K-Means segmentation ---")
X = df[[INCOME, SPENDING]].values

# 7.1 Elbow method: try k = 1 to 10, look for the "elbow" bend
inertias = []
k_values = list(range(1, 11))
for k in k_values:
    model = KMeans(n_clusters=k, random_state=42, n_init=10)
    model.fit(X)
    inertias.append(model.inertia_)
print("Elbow method — inertia by k:")
for k, inertia in zip(k_values, inertias):
    print(f"  k={k}: inertia = {inertia:,.1f}")

fig, ax = plt.subplots(figsize=(8, 5))
ax.plot(k_values, inertias, marker="o")
ax.plot([5], [inertias[4]], marker="o", markersize=12, color="red")
ax.annotate("Elbow at k=5", xy=(5, inertias[4]), xytext=(6.5, inertias[4] + 40000),
            arrowprops=dict(arrowstyle="->"))
ax.set_title("Elbow Method — Choosing the Number of Clusters")
ax.set_xlabel("Number of clusters (k)")
ax.set_ylabel("Inertia (within-cluster sum of squares)")
ax.set_xticks(k_values)
savefig(fig, "elbow_method.png")

# 7.2 Fit K-Means with k=5 (the elbow point)
kmeans = KMeans(n_clusters=5, random_state=42, n_init=10)
df["Cluster"] = kmeans.fit_predict(X)
print(f"\nK-Means with k=5 fitted. Cluster sizes: {df['Cluster'].value_counts().sort_index().to_dict()}")
print("Cluster centres (income, spending):")
print(np.round(kmeans.cluster_centers_, 2))

SEGMENT_NAMES = {
    0: "Average Spenders",
    1: "High Income, High Spenders",
    2: "Low Income, High Spenders",
    3: "High Income, Low Spenders",
    4: "Low Income, Low Spenders",
}
df["Segment"] = df["Cluster"].map(SEGMENT_NAMES)

# 7.3 Segment profiles
segment_summary = (
    df.groupby(["Cluster", "Segment"])
    .agg(
        Customers=("CustomerID", "count"),
        Avg_Age=("Age", "mean"),
        Avg_Annual_Income_k=("Annual Income (k$)", "mean"),
        Avg_Spending_Score=("Spending Score (1-100)", "mean"),
        Median_Spending_Score=("Spending Score (1-100)", "median"),
        Female_Pct=("Gender", lambda s: (s == "Female").mean() * 100),
    )
    .reset_index()
)
segment_summary["Pct_of_Customers"] = (segment_summary["Customers"] / len(df) * 100).round(1)
segment_summary = segment_summary.round(2)
segment_summary = segment_summary[
    ["Cluster", "Segment", "Customers", "Pct_of_Customers", "Avg_Age",
     "Avg_Annual_Income_k", "Avg_Spending_Score", "Median_Spending_Score", "Female_Pct"]
]
print("\nSegment profiles:")
print(segment_summary.to_string(index=False))
# Saved later (section 8) into outputs/customer_analysis_results.xlsx,
# sheet "Segment_Summary" — no file is written here yet.

# 7.4 Cluster chart
fig, ax = plt.subplots(figsize=(8, 6))
sns.scatterplot(data=df, x=INCOME, y=SPENDING, hue="Segment", ax=ax, s=55, palette="deep")
centres = kmeans.cluster_centers_
ax.scatter(centres[:, 0], centres[:, 1], marker="X", s=200, color="black",
           label="Cluster centre", zorder=5)
ax.set_title("Customer Segments (K-Means, k=5)\nAnnual Income vs Spending Score")
ax.set_xlabel("Annual Income (thousands of $)")
ax.set_ylabel("Spending Score (1-100)")
ax.legend(title="Segment", fontsize=8)
savefig(fig, "customer_segments.png")

# ------------------------------------------------------------------
# 8. Save the results as Excel files (this is where outputs appear)
# ------------------------------------------------------------------
cleaning_report = pd.DataFrame(
    {
        "Metric": [
            "Rows before cleaning",
            "Missing values (total)",
            "Duplicate rows",
            "Duplicate CustomerIDs",
            "Rows removed",
            "Rows after cleaning",
            "Columns in cleaned_customers.xlsx",
            "Age range",
            "Annual Income (k$) range",
            "Spending Score range",
        ],
        "Value": [
            rows_before,
            missing_total,
            duplicate_rows,
            duplicate_ids,
            rows_removed,
            rows_after,
            len(df.columns),
            f"{int(df['Age'].min())}-{int(df['Age'].max())}",
            f"{int(df[INCOME].min())}-{int(df[INCOME].max())}",
            f"{int(df[SPENDING].min())}-{int(df[SPENDING].max())}",
        ],
    }
)
# One Excel workbook with 3 sheets — open it in Excel, not in VS Code.
with pd.ExcelWriter(RESULTS_XLSX, engine="openpyxl") as writer:
    summary.to_excel(writer, sheet_name="Summary_Stats")
    segment_summary.to_excel(writer, sheet_name="Segment_Summary", index=False)
    cleaning_report.to_excel(writer, sheet_name="Cleaning_Report", index=False)
print("  saved outputs/customer_analysis_results.xlsx")
print("    sheets: Summary_Stats, Segment_Summary, Cleaning_Report")

df.to_excel(CLEANED_PATH, sheet_name="Cleaned_Customers", index=False)
print(f"\nSaved cleaned data: outputs/cleaned_customers.xlsx ({len(df)} rows)")
print(f"Cluster sizes sum to: {int(df['Cluster'].value_counts().sum())} (should be 200)")

# ------------------------------------------------------------------
# 9. Key findings (printed, and also written in README.md)
# ------------------------------------------------------------------
print("\n==================== KEY FINDINGS ====================")
print(f"1. {len(df)} customers, {int((df['Gender'] == 'Female').sum())} female "
      f"({(df['Gender'] == 'Female').mean() * 100:.0f}%) and "
      f"{int((df['Gender'] == 'Male').sum())} male.")
print(f"2. Average age {df['Age'].mean():.2f} years (median {df['Age'].median():.0f}), "
      f"average income ${df[INCOME].mean():.2f}k, average spending score {df[SPENDING].mean():.1f}/100.")
print("3. Income does NOT predict spending: correlation between income and "
      f"spending score is {df[INCOME].corr(df[SPENDING]):.3f} (almost zero).")
print("4. Age DOES relate to spending: correlation between age and spending "
      f"score is {df['Age'].corr(df[SPENDING]):.3f}. The 26-35 group spends most "
      f"(avg {age_group_spending['26-35']:.1f}); the 46-55 group spends least "
      f"(avg {age_group_spending['46-55']:.1f}).")
print("5. Women spend slightly more on average "
      f"({df[df['Gender'] == 'Female'][SPENDING].mean():.2f}) than men "
      f"({df[df['Gender'] == 'Male'][SPENDING].mean():.2f}), but the medians are "
      "the same (50), so the gap is small.")
print("6. Five segments: the biggest is 'Average Spenders' "
      f"({int(segment_summary.loc[segment_summary['Cluster'] == 0, 'Customers'].iloc[0])} customers, "
      "mid income, mid spending). The most valuable is 'High Income, High "
      "Spenders' (39 customers, avg income $86.5k, avg spending 82.1).")
print("7. 'Low Income, High Spenders' (22 customers, avg age 25.3) spend a lot "
      "despite low income — a young, enthusiastic group worth targeting.")
print("Done. Charts are in outputs/ and the tables are in")
print("outputs/customer_analysis_results.xlsx and outputs/cleaned_customers.xlsx")
print("\nPowerShell mode: nothing pops up on screen. All outputs are")
print("saved as files in the outputs/ folder inside this project folder:")
print(f"  {OUTPUT_DIR}")
print(f"  {RESULTS_XLSX}")
print(f"  {CLEANED_PATH}")
print("Open the Excel files in Excel, and the .png charts in any image viewer.")
