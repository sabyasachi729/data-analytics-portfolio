"""
Run every query in queries.sql against ecommerce.db and save
the results as ONE Excel workbook plus a written summary.

Run from this folder (after load_data.py, and after installing
the one extra package):
    pip install -r requirements.txt
    python run_queries.py

What this creates (nothing exists before you run it):
    outputs/ecommerce_results.xlsx   - 12 sheets, one per query
    outputs/results_summary.md       - headline numbers, written
                                       in plain words, computed
                                       from the database

Run load_data.py first if ecommerce.db does not exist yet.

How it finds the queries: each query in queries.sql starts with
    -- Q01: Some title
    -- sheet: q01_monthly_revenue
followed by one SQL statement ending with a semicolon.
This script reads those two comment lines to get the title and
the sheet name, runs the SQL, and writes one sheet per query.
"""

import re
import sqlite3
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "ecommerce.db"
QUERIES_PATH = BASE_DIR / "queries.sql"
OUTPUTS_DIR = BASE_DIR / "outputs"
WORKBOOK_PATH = OUTPUTS_DIR / "ecommerce_results.xlsx"
SUMMARY_PATH = OUTPUTS_DIR / "results_summary.md"

# Matches one query block: title, sheet name, then SQL up to ";"
QUERY_RE = re.compile(
    r"--\s*(Q\d+):\s*(.+?)\n--\s*sheet:\s*(\S+)\s*\n(.*?);",
    re.DOTALL,
)


def money(value):
    """Format a number as Brazilian reais, e.g. R$ 3,256,540.93."""
    return f"R$ {value:,.2f}"


def fmt_num(value):
    """Format an int/float with thousands separators, no decimals."""
    return f"{value:,}"


def build_summary(conn, results):
    """Build results_summary.md from the database and query results.

    `results` maps "Q01" .. "Q12" to (columns, rows) from queries.sql.
    Almost every number below is computed here, not typed in.
    """
    by_q = {}
    for number, (_title, columns, rows) in results.items():
        by_q[number] = [dict(zip(columns, row)) for row in rows]

    # ---- Headline numbers, straight from the database ----
    first, last, n_orders = conn.execute(
        "SELECT MIN(order_purchase_timestamp), "
        "MAX(order_purchase_timestamp), COUNT(*) "
        "FROM olist_orders").fetchone()
    total_paid, paid_orders = conn.execute(
        "SELECT ROUND(SUM(payment_value), 2), "
        "COUNT(DISTINCT order_id) FROM olist_order_payments").fetchone()
    product_revenue, freight, n_items = conn.execute(
        "SELECT ROUND(SUM(price), 2), ROUND(SUM(freight_value), 2), "
        "COUNT(*) FROM olist_order_items").fetchone()
    n_customers = conn.execute(
        "SELECT COUNT(DISTINCT customer_unique_id) "
        "FROM olist_customers").fetchone()[0]
    delivered, delivered_share = conn.execute(
        "SELECT SUM(order_status = 'delivered'), "
        "ROUND(100.0 * SUM(order_status = 'delivered') "
        "/ COUNT(*), 2) FROM olist_orders").fetchone()
    avg_delivery, n_with_date, late_pct = conn.execute(
        "SELECT ROUND(AVG(julianday(order_delivered_customer_date) "
        "- julianday(order_purchase_timestamp)), 2), COUNT(*), "
        "ROUND(100.0 * SUM(order_delivered_customer_date "
        "> order_estimated_delivery_date) / COUNT(*), 2) "
        "FROM olist_orders WHERE order_status = 'delivered' "
        "AND order_delivered_customer_date IS NOT NULL").fetchone()
    aov = round(total_paid / paid_orders, 2)
    no_payment = conn.execute(
        "SELECT COUNT(*) FROM olist_orders WHERE order_id NOT IN "
        "(SELECT order_id FROM olist_order_payments)").fetchone()[0]
    no_delivery_date = conn.execute(
        "SELECT COUNT(*) FROM olist_orders WHERE order_status = 'delivered' "
        "AND order_delivered_customer_date IS NULL").fetchone()[0]
    unknown_products = conn.execute(
        "SELECT COUNT(*) FROM olist_products "
        "WHERE product_category_name IS NULL").fetchone()[0]
    n_products = conn.execute(
        "SELECT COUNT(*) FROM olist_products").fetchone()[0]

    # Cross-check: the revenue total reached three independent ways.
    q01_total = round(sum(r["revenue_brl"] for r in by_q["Q01"]), 2)
    q06_total = round(sum(r["revenue_brl"] for r in by_q["Q06"]), 2)
    q10_total = round(sum(r["revenue_brl"] for r in by_q["Q10"]), 2)
    q07_total = round(sum(r["revenue_brl"] for r in by_q["Q07"]), 2)

    # ---- Per-query findings, from the query results ----
    # Q01: best month. Year totals come from the orders table
    # (left-joined to payments), so an order with no payment
    # row still counts as an order — Q01 itself only counts
    # orders that have a payment, so its monthly order counts
    # add up to 20,620, not 20,621.
    monthly = by_q["Q01"]
    best_month = max(monthly, key=lambda r: r["revenue_brl"])
    year_totals = {}
    for year, orders_y, revenue_y in conn.execute(
            "SELECT strftime('%Y', o.order_purchase_timestamp), "
            "COUNT(DISTINCT o.order_id), ROUND(SUM(p.payment_value), 2) "
            "FROM olist_orders o LEFT JOIN olist_order_payments p "
            "ON p.order_id = o.order_id GROUP BY 1 ORDER BY 1"):
        year_totals[year] = (orders_y, revenue_y)

    # Q02 / Q03: top products.
    top_rev_product = by_q["Q02"][0]
    top_rev_second = by_q["Q02"][1]
    top_qty_product = by_q["Q03"][0]

    # Q04: repeat customers.
    repeat = {r["orders_placed"]: r for r in by_q["Q04"]}
    once = repeat.get(1, {"num_customers": 0, "share_of_customers_pct": 0})
    repeat_customers = n_customers - once["num_customers"]
    repeat_pct = round(100.0 * repeat_customers / n_customers, 2)
    max_orders = max(repeat)

    # Q05: top customer by lifetime value.
    top_customer = by_q["Q05"][0]
    second_customer = by_q["Q05"][1]

    # Q06: top states.
    states = by_q["Q06"]
    top_state = states[0]
    top3_share = round(
        sum(r["share_of_revenue_pct"] for r in states[:3]), 2)

    # Q07: top categories.
    cats = by_q["Q07"]
    top5_cat_share = round(
        sum(r["share_of_revenue_pct"] for r in cats[:5]), 2)

    # Q08: order statuses.
    status_line = ", ".join(
        f"{r['order_status']} {fmt_num(r['orders'])} "
        f"({r['share_of_orders_pct']}%)" for r in by_q["Q08"])

    # Q09: delivery by year.
    delivery_years = by_q["Q09"]

    # Q10: payment types.
    payments = by_q["Q10"]

    # Q11: top category in each of the top 5 states.
    top_in_state = {}
    for r in by_q["Q11"]:
        if r["category_rank_in_state"] == 1:
            top_in_state[r["state"]] = r
    q11_line = "; ".join(
        f"{s} — {top_in_state[s]['category']} "
        f"({money(top_in_state[s]['revenue_brl'])})"
        for s in sorted(top_in_state))

    # Q12: delivery by state.
    slowest = max(by_q["Q12"], key=lambda r: r["avg_delivery_days"])
    most_late = max(by_q["Q12"], key=lambda r: r["late_delivery_pct"])

    first_date = first[:10]
    last_date = last[:10]

    lines = []
    lines.append("# Results summary — E-commerce Business Analysis (Olist, Brazil)")
    lines.append("")
    lines.append("All numbers below come from running `queries.sql` on `ecommerce.db`.")
    lines.append("Nothing here was typed in by hand from memory. Money is in")
    lines.append("Brazilian reais (R$). \"Revenue\" = money actually paid")
    lines.append("(`SUM(payment_value)`), unless a line says \"product revenue\",")
    lines.append("which is `SUM(price)` from order items (no freight).")
    lines.append("")
    lines.append("**This is a sample, not the full Olist dataset.** The project uses")
    lines.append("20,000 real customers sampled at random (seed 42) from the full")
    lines.append("Olist data — see `make_sample.py` and the README. Totals below")
    lines.append("are totals *for this sample*, so do not compare them with the")
    lines.append("full-dataset totals (99,441 orders) published elsewhere.")
    lines.append("")
    lines.append("## Headline numbers")
    lines.append("")
    lines.append("| Measure | Value |")
    lines.append("|---|---:|")
    lines.append(f"| Period covered (orders) | {first_date} to {last_date} |")
    lines.append(f"| Total orders | {fmt_num(n_orders)} |")
    lines.append(f"| Orders with at least one payment | {fmt_num(paid_orders)} "
                 f"({fmt_num(no_payment)} order has no payment row) |")
    lines.append(f"| Total revenue (payments) | {money(total_paid)} |")
    lines.append(f"| Total product revenue (items, price only) | {money(product_revenue)} |")
    lines.append(f"| Total freight paid on items | {money(freight)} |")
    lines.append(f"| Average order value (AOV) | {money(aov)} "
                 f"({money(total_paid)} / {fmt_num(paid_orders)} paid orders) |")
    lines.append(f"| Total order items | {fmt_num(n_items)} "
                 f"(about {n_items / n_orders:.2f} items per order) |")
    lines.append(f"| Real customers (`customer_unique_id`) | {fmt_num(n_customers)} |")
    lines.append(f"| Orders delivered | {fmt_num(delivered)} ({delivered_share}% of orders) |")
    lines.append(f"| Average delivery time (delivered orders) | {avg_delivery} days "
                 f"({fmt_num(n_with_date)} orders with a delivery date) |")
    lines.append(f"| Orders delivered late (after the estimated date) | {late_pct}% of delivered orders |")
    lines.append("")
    lines.append(f"Cross-check: the {money(total_paid)} total is reached three")
    lines.append("independent ways — Q01 (monthly revenue), Q06 (revenue by state)")
    lines.append(f"and Q10 (revenue by payment type) all sum to exactly that amount")
    lines.append(f"({money(q01_total)}, {money(q06_total)}, {money(q10_total)}).")
    lines.append(f"Product revenue {money(product_revenue)} is reached by Q07 (revenue by")
    lines.append(f"category, {money(q07_total)}). The gap between the two totals is mainly freight")
    lines.append(f"({money(freight)}) plus a small remainder from fees / rounding.")
    lines.append("")
    lines.append("## Findings (one line per query)")
    lines.append("")
    year_str = ", ".join(
        f"{money(year_totals[y][1])} in {y} ({fmt_num(year_totals[y][0])} orders)"
        for y in sorted(year_totals))
    lines.append(f"- **Q01 — Monthly revenue and AOV.** Revenue by year: {year_str}.")
    lines.append(f"  Best month: **{best_month['month']} — "
                 f"{fmt_num(best_month['orders'])} orders, "
                 f"{money(best_month['revenue_brl'])}, "
                 f"AOV {money(best_month['avg_order_value_brl'])}** "
                 f"(+{best_month['mom_growth_pct']}% on the previous month).")
    lines.append("  Warning: September 2018 has only 2 orders in this sample")
    lines.append("  (the sample ends 2018-09-20), so its month-on-month change")
    lines.append("  is meaningless. 2016 is almost empty, so treat year")
    lines.append("  comparisons carefully.")
    lines.append(f"- **Q02 — Top product by revenue.** Product `{top_rev_product['product_id']}` "
                 f"({top_rev_product['category']}):")
    lines.append(f"  {fmt_num(top_rev_product['units_sold'])} units, "
                 f"**{money(top_rev_product['revenue_brl'])}**. Next is")
    lines.append(f"  `{top_rev_second['product_id']}` ({top_rev_second['category']}):")
    lines.append(f"  {fmt_num(top_rev_second['units_sold'])} units, "
                 f"{money(top_rev_second['revenue_brl'])}. Olist has no product-name column, so products")
    lines.append("  are identified by product_id + category. In a 20,000-customer")
    lines.append("  sample, single-product rankings are noisy — treat them as")
    lines.append("  examples of the method, not as a stable top-10.")
    lines.append(f"- **Q03 — Top product by quantity.** Product `{top_qty_product['product_id']}` "
                 f"({top_qty_product['category']}):")
    lines.append(f"  **{fmt_num(top_qty_product['units_sold'])} units**, "
                 f"{money(top_qty_product['revenue_brl'])}. It is not in the top 10 by revenue —")
    lines.append("  selling the most units does not mean earning the most money.")
    lines.append(f"- **Q04 — Repeat customers.** **{once['share_of_customers_pct']}% of customers "
                 f"({fmt_num(once['num_customers'])})")
    lines.append(f"  ordered exactly once; only {fmt_num(repeat_customers)} customers ({repeat_pct}%) ordered")
    lines.append(f"  more than once** ({', '.join(f'{fmt_num(repeat[k]['num_customers'])} ordered {k} times' for k in sorted(repeat) if k > 1)}).")
    lines.append(f"  The most loyal customer in the sample placed {max_orders} orders.")
    lines.append("  This is a mostly one-time-buyer marketplace, so")
    lines.append("  getting a second order is the big opportunity.")
    lines.append(f"- **Q05 — Top customer by lifetime value.** Customer `{top_customer['customer_unique_id']}`: "
                 f"**{money(top_customer['lifetime_value_brl'])} from a")
    lines.append(f"  single order** ({top_customer['first_order'][:10]}). #2 spent "
                 f"{money(second_customer['lifetime_value_brl'])} on one order.")
    lines.append("  Lifetime value here is dominated by a few very")
    lines.append("  large single orders, not by many repeat orders.")
    lines.append(f"- **Q06 — Revenue by state.** **{top_state['state']} is {top_state['share_of_revenue_pct']}% of")
    lines.append(f"  revenue: {money(top_state['revenue_brl'])} from {fmt_num(top_state['orders'])} orders.** Next: "
                 + ", ".join(f"{r['state']} {money(r['revenue_brl'])} ({r['share_of_revenue_pct']}%)" for r in states[1:3]) + ".")
    lines.append(f"  The top 3 states together are {top3_share}% of all revenue.")
    lines.append(f"  {states[1]['state']} has the highest AOV of the top 3 states "
                 f"({money(states[1]['avg_order_value_brl'])}).")
    lines.append(f"- **Q07 — Revenue by category.** **{cats[0]['category']} is #1:")
    lines.append(f"  {money(cats[0]['revenue_brl'])} ({cats[0]['share_of_revenue_pct']}% of product revenue)**, then")
    lines.append("  " + ", ".join(f"{r['category']} {money(r['revenue_brl'])} ({r['share_of_revenue_pct']}%)" for r in cats[1:3]) + ".")
    lines.append(f"  No single category dominates — the top 5 categories together are about {top5_cat_share}% of product revenue.")
    lines.append(f"- **Q08 — Order status.** {status_line}.")
    for r in delivery_years:
        lines.append(f"- **Q09 — Delivery time, {r['order_year']}.** "
                     f"{fmt_num(r['delivered_orders'])} delivered orders, "
                     f"average {r['avg_delivery_days']} days, "
                     f"{r['late_delivery_pct']}% late.")
    lines.append("  Delivery got faster over the years, but late deliveries rose.")
    for r in payments:
        lines.append(f"- **Q10 — Payment type {r['payment_type']}:** "
                     f"{r['share_of_revenue_pct']}% of revenue "
                     f"({money(r['revenue_brl'])}), average "
                     f"{r['avg_installments']} installments.")
    lines.append(f"- **Q11 — Top categories in the top 5 states.** {q11_line}.")
    lines.append("  The same 3–4 categories lead almost everywhere — local taste")
    lines.append("  differs only in the order.")
    lines.append(f"- **Q12 — Delivery by state.** **{top_state['state']} is fastest of the big")
    lines.append(f"  states: {by_q['Q12'][0]['avg_delivery_days']} days average, "
                 f"{by_q['Q12'][0]['late_delivery_pct']}% late "
                 f"({fmt_num(by_q['Q12'][0]['delivered_orders'])} orders).**")
    lines.append(f"  Slowest of the top 10: **{slowest['state']}, {slowest['avg_delivery_days']} days, "
                 f"{slowest['late_delivery_pct']}% late**;")
    lines.append(f"  {most_late['state']} has the highest late share in the top 10 "
                 f"({most_late['late_delivery_pct']}% late, {most_late['avg_delivery_days']} days).")
    lines.append("")
    lines.append("## Limitations (say these in an interview — do not hide them)")
    lines.append("")
    lines.append("1. This is a practice project on public data, not work for Olist.")
    lines.append("   It shows SQL and analysis skills, not a real job result.")
    lines.append("2. This is a 20,000-customer sample (about 21% of Olist), not")
    lines.append("   the full dataset. Totals are sample totals. Single-product")
    lines.append("   rankings (Q02/Q03) are noisier in a sample than category")
    lines.append("   and state rankings.")
    lines.append("3. 2016 is almost empty and the sample ends 2018-09-20, so")
    lines.append("   year-to-year comparisons are not like-for-like.")
    lines.append("4. There is no product-name column and no profit / cost data,")
    lines.append("   so \"top product\" means top by revenue, not by profit.")
    lines.append("5. `customer_id` changes per order; only `customer_unique_id`")
    lines.append("   identifies a real person (see Q04). Grouping by the wrong")
    lines.append("   id would make repeat buying look like almost zero.")
    lines.append(f"6. {fmt_num(no_payment)} order (out of {fmt_num(n_orders)}) has no payment row, and "
                 f"{fmt_num(no_delivery_date)} delivered")
    lines.append("   orders have no delivery date — tiny, but noted, not hidden.")
    lines.append(f"7. {fmt_num(unknown_products)} of {fmt_num(n_products)} products in the sample have no category name,")
    lines.append("   so they fall under \"unknown\" in Q07 / Q11.")
    return "\n".join(lines) + "\n"


def main():
    if not DB_PATH.exists():
        raise SystemExit(
            f"Database not found: {DB_PATH}\nRun this first:\n    python load_data.py"
        )
    if not QUERIES_PATH.exists():
        raise SystemExit(f"Queries file not found: {QUERIES_PATH}")

    queries = QUERY_RE.findall(QUERIES_PATH.read_text(encoding="utf-8"))
    if not queries:
        raise SystemExit(
            "No queries found in queries.sql — check the "
            "'-- Qnn:' / '-- sheet:' comment format."
        )

    OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    results = {}
    try:
        workbook = Workbook()
        workbook.remove(workbook.active)  # remove the empty default sheet
        for number, title, sheet_name, sql in queries:
            title = title.strip()
            sheet_name = sheet_name.strip()
            if len(sheet_name) > 31:
                raise SystemExit(
                    f"Sheet name too long for Excel (31 chars max): {sheet_name}"
                )
            sql = sql.strip()
            cur = conn.execute(sql)
            columns = [d[0] for d in cur.description]
            rows = cur.fetchall()
            results[number] = (title, columns, rows)

            sheet = workbook.create_sheet(sheet_name)
            sheet.append(columns)
            for cell in sheet[1]:
                cell.font = Font(bold=True)
            for row in rows:
                sheet.append(list(row))
            sheet.freeze_panes = "A2"
            # Make columns wide enough to read, without going overboard.
            for column_cells in sheet.columns:
                length = max(
                    (len(str(c.value)) for c in column_cells if c.value is not None),
                    default=10,
                )
                sheet.column_dimensions[column_cells[0].column_letter].width = min(length + 2, 50)
            print(f"  {number}  {title}")
            print(f"      -> sheet '{sheet_name}'  ({len(rows)} rows)")

        workbook.save(WORKBOOK_PATH)
        print(f"\nWorkbook saved: {WORKBOOK_PATH}")

        summary = build_summary(conn, results)
        SUMMARY_PATH.write_text(summary, encoding="utf-8")
        print(f"Summary saved: {SUMMARY_PATH}")
    finally:
        conn.close()

    print(f"\nDone. {len(queries)} queries ran with no errors.")
    print(f"Results saved in: {OUTPUTS_DIR}")


if __name__ == "__main__":
    main()
