"""
Build the interactive dashboard:
  dashboard/index.html  - Plotly (open in any browser, no install needed)
  dashboard/dashboard.png - static screenshot-style image (matplotlib)
Run:  python build_dashboard.py   (run clean_data.py first)
"""
import pandas as pd
import plotly.graph_objects as go
import plotly.io as pio
from plotly.subplots import make_subplots
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker

BASE = Path(__file__).resolve().parent
CLEANED = BASE / "data" / "cleaned_sales.xlsx"
SUMMARY_XLSX = BASE / "outputs" / "sales_summary.xlsx"
OUT = BASE / "outputs"
DASH = BASE / "dashboard"
DASH.mkdir(parents=True, exist_ok=True)

if not CLEANED.exists() or not SUMMARY_XLSX.exists():
    raise SystemExit(
        "Cleaned Excel files not found.\n"
        "Run this first, from this folder:\n"
        "    python clean_data.py\n"
        "It creates data/cleaned_sales.xlsx and outputs/sales_summary.xlsx."
    )

clean = pd.read_excel(CLEANED, sheet_name="Cleaned_Data")
monthly = pd.read_excel(SUMMARY_XLSX, sheet_name="Monthly_Trend")
category = pd.read_excel(SUMMARY_XLSX, sheet_name="Category_Summary")
region = pd.read_excel(SUMMARY_XLSX, sheet_name="Region_Summary")

total_revenue = clean["Sales"].sum()
total_profit = clean["Profit"].sum()
margin = total_profit / total_revenue
n_orders = clean["Order ID"].nunique()
aov = total_revenue / n_orders
best_month = monthly.loc[monthly["Revenue"].idxmax()]
worst_month = monthly.loc[monthly["Revenue"].idxmin()]

# ---------- Monthly revenue by region (for the filter dropdown) ----------
reg_monthly = (
    clean.groupby(["Year-Month", "Region"])["Sales"].sum().reset_index()
)
months_sorted = sorted(clean["Year-Month"].unique())
regions = ["West", "East", "Central", "South"]

fig = make_subplots(
    rows=2, cols=2,
    subplot_titles=("Monthly Revenue (use the dropdown to filter by Region)",
                    "Revenue and Profit by Category",
                    "Revenue by Region", "Profit by Sub-Category"),
    specs=[[{"secondary_y": False}, {"secondary_y": False}],
           [{"secondary_y": False}, {"secondary_y": False}]],
    vertical_spacing=0.18, horizontal_spacing=0.12,
)

# Monthly: one trace per region + an "All regions" trace
all_monthly = clean.groupby("Year-Month")["Sales"].sum().reindex(months_sorted)
fig.add_trace(go.Scatter(x=months_sorted, y=all_monthly.values, mode="lines+markers",
                         name="All regions", line=dict(color="#1F3864", width=2)),
              row=1, col=1)
for reg in regions:
    s = reg_monthly[reg_monthly["Region"] == reg].set_index("Year-Month")["Sales"].reindex(months_sorted).fillna(0)
    fig.add_trace(go.Scatter(x=months_sorted, y=s.values, mode="lines+markers",
                             name=reg, visible=False), row=1, col=1)
# Dropdown: trace 0 = All, traces 1-4 = one region each
buttons = [dict(label="All regions", method="update",
                args=[{"visible": [True, False, False, False, False] + [True] * 8}])]
for i, reg in enumerate(regions):
    vis = [False] * 5 + [True] * 8
    vis[i + 1] = True
    buttons.append(dict(label=reg, method="update", args=[{"visible": vis}]))
fig.update_layout(updatemenus=[dict(buttons=buttons, direction="down",
                                     x=0.0, y=1.18, showactive=True)])

# Category: revenue bars + profit line/markers (two traces)
fig.add_trace(go.Bar(x=category["Category"], y=category["Revenue"], name="Revenue",
                     marker_color="#2E75B6"), row=1, col=2)
fig.add_trace(go.Bar(x=category["Category"], y=category["Profit"], name="Profit",
                     marker_color="#70AD47"), row=1, col=2)
# Region bars
fig.add_trace(go.Bar(x=region["Region"], y=region["Revenue"], name="Region Revenue",
                     marker_color="#ED7D31", showlegend=False), row=2, col=1)
# Sub-category profit (horizontal, sorted)
sub = clean.groupby("Sub-Category")["Profit"].sum().sort_values()
fig.add_trace(go.Bar(x=sub.values, y=sub.index, orientation="h", name="Sub-Category Profit",
                     marker_color=["#C00000" if v < 0 else "#70AD47" for v in sub.values],
                     showlegend=False), row=2, col=2)

fig.update_layout(
    title=(f"Retail Sales Dashboard - Sample Superstore, Jan 2015 - Dec 2018<br>"
           f"<sup>Total Revenue ${total_revenue:,.0f} &nbsp;|&nbsp; Total Profit ${total_profit:,.0f} "
           f"&nbsp;|&nbsp; Profit Margin {margin:.1%} &nbsp;|&nbsp; {n_orders:,} orders "
           f"&nbsp;|&nbsp; Avg Order Value ${aov:,.2f}</sup>"),
    height=900, template="plotly_white", barmode="group",
    legend=dict(orientation="h", y=-0.05),
)
fig.update_xaxes(tickangle=45, row=1, col=1)
fig.update_yaxes(tickprefix="$", row=1, col=1)
fig.update_yaxes(tickprefix="$", row=1, col=2)
fig.update_yaxes(tickprefix="$", row=2, col=1)
fig.update_xaxes(tickprefix="$", row=2, col=2)

html_path = DASH / "index.html"
pio.write_html(fig, file=str(html_path), auto_open=False,
               include_plotlyjs="cdn",
               full_html=True)
print(f"Saved: {html_path}")

# ---------- PNG screenshot (matplotlib, same four views) ----------
plt.rcParams["font.family"] = "DejaVu Sans"
fig2, axes = plt.subplots(2, 2, figsize=(16, 10))
fig2.suptitle(
    f"Retail Sales Dashboard - Sample Superstore (Jan 2015 - Dec 2018)\n"
    f"Total Revenue ${total_revenue:,.0f}  |  Total Profit ${total_profit:,.0f}  |  "
    f"Profit Margin {margin:.1%}  |  {n_orders:,} orders  |  Avg Order Value ${aov:,.2f}",
    fontsize=14, fontweight="bold", color="#1F3864")
ax = axes[0, 0]
ax.plot(months_sorted, all_monthly.values, color="#1F3864", marker="o", markersize=2)
ax.set_title("Monthly Revenue")
ax.set_ylabel("$")
ax.tick_params(axis="x", rotation=45, labelsize=7)
ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"${v/1000:,.0f}k"))
ax.grid(alpha=0.3)
ax.annotate(f"Best: {best_month['Year-Month']} ${best_month['Revenue']:,.0f}",
            xy=(list(months_sorted).index(best_month["Year-Month"]), best_month["Revenue"]),
            xytext=(5, 12), textcoords="offset points", fontsize=8, color="#C00000")
ax = axes[0, 1]
x = range(len(category))
ax.bar([i - 0.2 for i in x], category["Revenue"], width=0.4, label="Revenue", color="#2E75B6")
ax.bar([i + 0.2 for i in x], category["Profit"], width=0.4, label="Profit", color="#70AD47")
ax.set_xticks(list(x)); ax.set_xticklabels(category["Category"], fontsize=9)
ax.set_title("Revenue and Profit by Category")
ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"${v/1000:,.0f}k"))
ax.legend(fontsize=8); ax.grid(axis="y", alpha=0.3)
ax = axes[1, 0]
ax.bar(region["Region"], region["Revenue"], color="#ED7D31")
ax.set_title("Revenue by Region")
ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"${v/1000:,.0f}k"))
ax.grid(axis="y", alpha=0.3)
for i, v in enumerate(region["Revenue"]):
    ax.text(i, v + 15000, f"${v:,.0f}", ha="center", fontsize=8)
ax = axes[1, 1]
colors = ["#C00000" if v < 0 else "#70AD47" for v in sub.values]
ax.barh(sub.index, sub.values, color=colors)
ax.set_title("Profit by Sub-Category (red = loss-making)")
ax.xaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"${v/1000:,.0f}k"))
ax.grid(axis="x", alpha=0.3)
fig2.tight_layout(rect=[0, 0, 1, 0.94])
png_path = DASH / "dashboard.png"
fig2.savefig(png_path, dpi=150)
print(f"Saved: {png_path}")
print(f"Best month: {best_month['Year-Month']} ${best_month['Revenue']:,.2f} | "
      f"Worst month: {worst_month['Year-Month']} ${worst_month['Revenue']:,.2f}")
print("Done - no errors.")
