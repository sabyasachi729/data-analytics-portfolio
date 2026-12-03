-- ============================================================
-- E-commerce Business Analysis — queries.sql
-- Brazilian E-Commerce Public Dataset by Olist (2016-2018)
-- Database: ecommerce.db (SQLite)
--
-- Run all queries and save every result as one Excel workbook with:
--     python run_queries.py
-- (outputs/ecommerce_results.xlsx — one sheet per query)
-- Or run one query at a time in DB Browser for SQLite.
--
-- How to read this file:
--   * Each query starts with "-- Qnn:" and a "-- sheet:" line.
--     The sheet name is where run_queries.py saves that result
--     inside outputs/ecommerce_results.xlsx.
--   * "Revenue" means money actually paid: SUM(payment_value)
--     from olist_order_payments, unless the query says "product
--     revenue", which is SUM(price) from olist_order_items
--     (product price only, no freight). The two totals differ
--     slightly because payments also include freight and fees.
--   * A CTE (WITH ... AS ...) is a named temporary result used
--     once inside a query. A window function (OVER ...) computes
--     a value across rows, e.g. a rank or a running total,
--     without collapsing the rows.
--   * Money is in Brazilian reais (R$).
-- ============================================================

-- Q01: Monthly revenue, orders and average order value (AOV)
-- sheet: q01_monthly_revenue
-- CTE + window functions: LAG() for month-on-month growth and
-- SUM() OVER () for the running total of revenue.
-- Only months with at least one order appear. 2016-09 and
-- 2018-10 are partial months (the dataset starts/ends mid-month).
WITH monthly AS (
    SELECT
        strftime('%Y-%m', o.order_purchase_timestamp) AS month,
        COUNT(DISTINCT o.order_id) AS orders,
        ROUND(SUM(p.payment_value), 2) AS revenue_brl
    FROM olist_orders o
    JOIN olist_order_payments p ON p.order_id = o.order_id
    GROUP BY month
)
SELECT
    month,
    orders,
    revenue_brl,
    ROUND(revenue_brl / orders, 2) AS avg_order_value_brl,
    ROUND(100.0 * (revenue_brl - LAG(revenue_brl) OVER (ORDER BY month))
          / LAG(revenue_brl) OVER (ORDER BY month), 2) AS mom_growth_pct,
    ROUND(SUM(revenue_brl) OVER (ORDER BY month), 2) AS running_total_revenue_brl
FROM monthly
ORDER BY month;

-- Q02: Top 10 products by revenue
-- sheet: q02_top_products_by_revenue
-- CTE + window function: RANK() over revenue.
-- "Product revenue" here is SUM(price) from order items.
-- Olist has no product-name column, so products are shown by
-- their product_id and category.
WITH product_revenue AS (
    SELECT
        i.product_id AS product_id,
        COALESCE(t.product_category_name_english, pr.product_category_name, 'unknown') AS category,
        COUNT(*) AS units_sold,
        ROUND(SUM(i.price), 2) AS revenue_brl
    FROM olist_order_items i
    LEFT JOIN olist_products pr ON pr.product_id = i.product_id
    LEFT JOIN product_category_name_translation t
        ON t.product_category_name = pr.product_category_name
    GROUP BY i.product_id, category
)
SELECT
    product_id,
    category,
    units_sold,
    revenue_brl,
    RANK() OVER (ORDER BY revenue_brl DESC) AS revenue_rank
FROM product_revenue
ORDER BY revenue_brl DESC
LIMIT 10;

-- Q03: Top 10 products by quantity sold
-- sheet: q03_top_products_by_quantity
-- Same grain as Q02, ranked by units instead of money.
-- A product can sell many cheap units and still earn less
-- than a product that sells a few expensive units.
SELECT
    i.product_id AS product_id,
    COALESCE(t.product_category_name_english, pr.product_category_name, 'unknown') AS category,
    COUNT(*) AS units_sold,
    ROUND(SUM(i.price), 2) AS revenue_brl,
    ROUND(AVG(i.price), 2) AS avg_price_brl
FROM olist_order_items i
LEFT JOIN olist_products pr ON pr.product_id = i.product_id
LEFT JOIN product_category_name_translation t
    ON t.product_category_name = pr.product_category_name
GROUP BY i.product_id, category
ORDER BY units_sold DESC, revenue_brl DESC
LIMIT 10;

-- Q04: Repeat customers — how many orders does each real customer place?
-- sheet: q04_repeat_customers
-- CTE. IMPORTANT: customer_unique_id is the real person.
-- customer_id changes from order to order, so grouping by
-- customer_id would wrongly count almost everyone as a
-- one-time buyer. Repeat rate = customers with 2+ orders.
WITH customer_orders AS (
    SELECT
        c.customer_unique_id AS customer_unique_id,
        COUNT(DISTINCT o.order_id) AS orders_placed
    FROM olist_customers c
    JOIN olist_orders o ON o.customer_id = c.customer_id
    GROUP BY c.customer_unique_id
)
SELECT
    orders_placed,
    COUNT(*) AS num_customers,
    ROUND(100.0 * COUNT(*) / SUM(COUNT(*)) OVER (), 2) AS share_of_customers_pct
FROM customer_orders
GROUP BY orders_placed
ORDER BY orders_placed;

-- Q05: Top 10 customers by lifetime value (total amount paid)
-- sheet: q05_top_customers_lifetime
-- CTE + window function: RANK() over lifetime value.
-- Lifetime value = total payment_value across all of a
-- customer's orders (grouped by customer_unique_id).
WITH customer_value AS (
    SELECT
        c.customer_unique_id AS customer_unique_id,
        COUNT(DISTINCT o.order_id) AS orders_placed,
        MIN(o.order_purchase_timestamp) AS first_order,
        MAX(o.order_purchase_timestamp) AS last_order,
        ROUND(SUM(p.payment_value), 2) AS lifetime_value_brl
    FROM olist_customers c
    JOIN olist_orders o ON o.customer_id = c.customer_id
    JOIN olist_order_payments p ON p.order_id = o.order_id
    GROUP BY c.customer_unique_id
)
SELECT
    customer_unique_id,
    orders_placed,
    first_order,
    last_order,
    lifetime_value_brl,
    RANK() OVER (ORDER BY lifetime_value_brl DESC) AS lifetime_value_rank
FROM customer_value
ORDER BY lifetime_value_brl DESC
LIMIT 10;

-- Q06: Revenue by state (where the customer lives)
-- sheet: q06_revenue_by_state
-- CTE + window function: RANK() over revenue, plus each
-- state's share of total revenue.
WITH state_revenue AS (
    SELECT
        c.customer_state AS state,
        COUNT(DISTINCT o.order_id) AS orders,
        COUNT(DISTINCT c.customer_unique_id) AS customers,
        ROUND(SUM(p.payment_value), 2) AS revenue_brl
    FROM olist_customers c
    JOIN olist_orders o ON o.customer_id = c.customer_id
    JOIN olist_order_payments p ON p.order_id = o.order_id
    GROUP BY c.customer_state
)
SELECT
    state,
    orders,
    customers,
    revenue_brl,
    ROUND(100.0 * revenue_brl / SUM(revenue_brl) OVER (), 2) AS share_of_revenue_pct,
    ROUND(revenue_brl / orders, 2) AS avg_order_value_brl,
    RANK() OVER (ORDER BY revenue_brl DESC) AS revenue_rank
FROM state_revenue
ORDER BY revenue_brl DESC;

-- Q07: Revenue by product category
-- sheet: q07_revenue_by_category
-- CTE + window function: RANK() over revenue.
-- "Product revenue" is SUM(price) from order items, so the
-- total here is lower than the payments total in Q01/Q06.
WITH category_revenue AS (
    SELECT
        COALESCE(t.product_category_name_english, pr.product_category_name, 'unknown') AS category,
        COUNT(*) AS units_sold,
        COUNT(DISTINCT i.order_id) AS orders,
        ROUND(SUM(i.price), 2) AS revenue_brl
    FROM olist_order_items i
    LEFT JOIN olist_products pr ON pr.product_id = i.product_id
    LEFT JOIN product_category_name_translation t
        ON t.product_category_name = pr.product_category_name
    GROUP BY category
)
SELECT
    category,
    units_sold,
    orders,
    revenue_brl,
    ROUND(100.0 * revenue_brl / SUM(revenue_brl) OVER (), 2) AS share_of_revenue_pct,
    RANK() OVER (ORDER BY revenue_brl DESC) AS revenue_rank
FROM category_revenue
ORDER BY revenue_brl DESC;

-- Q08: Order status breakdown
-- sheet: q08_order_status_breakdown
-- Window function: SUM(COUNT(*)) OVER () gives the total
-- number of orders, so each status can be shown as a share.
SELECT
    order_status,
    COUNT(*) AS orders,
    ROUND(100.0 * COUNT(*) / SUM(COUNT(*)) OVER (), 2) AS share_of_orders_pct
FROM olist_orders
GROUP BY order_status
ORDER BY orders DESC;

-- Q09: Average delivery time, by year
-- sheet: q09_average_delivery_time
-- Only delivered orders have a delivery date.
-- Delivery time = delivered date minus purchase date, in days.
-- "Late" means delivered after the estimated delivery date.
SELECT
    strftime('%Y', order_purchase_timestamp) AS order_year,
    COUNT(*) AS delivered_orders,
    ROUND(AVG(julianday(order_delivered_customer_date) - julianday(order_purchase_timestamp)), 2) AS avg_delivery_days,
    ROUND(MIN(julianday(order_delivered_customer_date) - julianday(order_purchase_timestamp)), 2) AS min_delivery_days,
    ROUND(MAX(julianday(order_delivered_customer_date) - julianday(order_purchase_timestamp)), 2) AS max_delivery_days,
    ROUND(100.0 * SUM(order_delivered_customer_date > order_estimated_delivery_date) / COUNT(*), 2) AS late_delivery_pct
FROM olist_orders
WHERE order_status = 'delivered'
  AND order_delivered_customer_date IS NOT NULL
GROUP BY order_year
ORDER BY order_year;

-- Q10: Payment types — how do customers pay?
-- sheet: q10_payment_types
SELECT
    payment_type,
    COUNT(*) AS payment_transactions,
    COUNT(DISTINCT order_id) AS orders,
    ROUND(SUM(payment_value), 2) AS revenue_brl,
    ROUND(100.0 * SUM(payment_value) / SUM(SUM(payment_value)) OVER (), 2) AS share_of_revenue_pct,
    ROUND(AVG(payment_value), 2) AS avg_payment_value_brl,
    ROUND(AVG(payment_installments), 2) AS avg_installments
FROM olist_order_payments
GROUP BY payment_type
ORDER BY revenue_brl DESC;

-- Q11: Top 3 product categories in each of the top 5 states
-- sheet: q11_top_categories_per_state
-- CTEs + window function: ROW_NUMBER() partitioned by state.
-- First find the top 5 states by product revenue, then rank
-- categories inside each of those states and keep the top 3.
WITH state_category AS (
    SELECT
        c.customer_state AS state,
        COALESCE(t.product_category_name_english, pr.product_category_name, 'unknown') AS category,
        COUNT(*) AS units_sold,
        ROUND(SUM(i.price), 2) AS revenue_brl
    FROM olist_order_items i
    JOIN olist_orders o ON o.order_id = i.order_id
    JOIN olist_customers c ON c.customer_id = o.customer_id
    LEFT JOIN olist_products pr ON pr.product_id = i.product_id
    LEFT JOIN product_category_name_translation t
        ON t.product_category_name = pr.product_category_name
    GROUP BY c.customer_state, category
),
top_states AS (
    SELECT state
    FROM state_category
    GROUP BY state
    ORDER BY SUM(revenue_brl) DESC
    LIMIT 5
),
ranked AS (
    SELECT
        sc.state,
        sc.category,
        sc.units_sold,
        sc.revenue_brl,
        ROW_NUMBER() OVER (PARTITION BY sc.state ORDER BY sc.revenue_brl DESC) AS category_rank_in_state
    FROM state_category sc
    JOIN top_states ts ON ts.state = sc.state
)
SELECT state, category, units_sold, revenue_brl, category_rank_in_state
FROM ranked
WHERE category_rank_in_state <= 3
ORDER BY state, category_rank_in_state;

-- Q12: Delivery performance by state (top 10 states by delivered orders)
-- sheet: q12_delivery_by_state
-- CTE. Shows where deliveries are slowest and most often late.
-- Only delivered orders with a delivery date are included.
WITH delivered AS (
    SELECT
        c.customer_state AS state,
        julianday(order_delivered_customer_date) - julianday(order_purchase_timestamp) AS delivery_days,
        CASE WHEN order_delivered_customer_date > order_estimated_delivery_date THEN 1 ELSE 0 END AS is_late
    FROM olist_orders o
    JOIN olist_customers c ON c.customer_id = o.customer_id
    WHERE o.order_status = 'delivered'
      AND o.order_delivered_customer_date IS NOT NULL
)
SELECT
    state,
    COUNT(*) AS delivered_orders,
    ROUND(AVG(delivery_days), 2) AS avg_delivery_days,
    ROUND(100.0 * SUM(is_late) / COUNT(*), 2) AS late_delivery_pct
FROM delivered
GROUP BY state
ORDER BY delivered_orders DESC
LIMIT 10;
