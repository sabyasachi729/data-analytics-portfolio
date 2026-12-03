"""
Load the Olist CSVs in data/ into ecommerce.db (SQLite).

Run from this folder:
    python load_data.py

Only the Python standard library is used (csv, sqlite3, pathlib).
No extra packages to install.

What it does:
  1. Deletes ecommerce.db if it already exists, so every run is a
     clean rebuild from the CSVs.
  2. Runs schema.sql to create the tables.
  3. Loads each CSV row by row, converting empty strings to NULL
     and numbers to int / float where the column is numeric.
  4. Prints the row count for every table, plus a few sanity checks
     (date range of orders, total payment value, delivered share).
     If a count does not match the CSV, it says so loudly.
"""

import csv
import sqlite3
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DB_PATH = BASE_DIR / "ecommerce.db"
SCHEMA_PATH = BASE_DIR / "schema.sql"

# (csv file, table name, columns in CSV order, numeric columns)
# Numeric columns are converted; everything else stays as text.
# Empty strings become NULL (None) so SQLite treats them as missing.
TABLES = [
    (
        "olist_customers_dataset.csv",
        "olist_customers",
        ["customer_id", "customer_unique_id", "customer_zip_code_prefix",
         "customer_city", "customer_state"],
        set(),
    ),
    (
        "olist_products_dataset.csv",
        "olist_products",
        ["product_id", "product_category_name", "product_name_lenght",
         "product_description_lenght", "product_photos_qty",
         "product_weight_g", "product_length_cm", "product_height_cm",
         "product_width_cm"],
        {"product_name_lenght", "product_description_lenght",
         "product_photos_qty", "product_weight_g",
         "product_length_cm", "product_height_cm", "product_width_cm"},
    ),
    (
        "olist_orders_dataset.csv",
        "olist_orders",
        ["order_id", "customer_id", "order_status",
         "order_purchase_timestamp", "order_approved_at",
         "order_delivered_carrier_date", "order_delivered_customer_date",
         "order_estimated_delivery_date"],
        set(),
    ),
    (
        "olist_order_items_dataset.csv",
        "olist_order_items",
        ["order_id", "order_item_id", "product_id", "seller_id",
         "shipping_limit_date", "price", "freight_value"],
        {"order_item_id", "price", "freight_value"},
    ),
    (
        "olist_order_payments_dataset.csv",
        "olist_order_payments",
        ["order_id", "payment_sequential", "payment_type",
         "payment_installments", "payment_value"],
        {"payment_sequential", "payment_installments", "payment_value"},
    ),
    (
        "product_category_name_translation.csv",
        "product_category_name_translation",
        ["product_category_name", "product_category_name_english"],
        set(),
    ),
]

# Expected row counts (data rows, not counting the header) for the
# Olist dataset as published. If a file ever changes upstream,
# the script prints a warning instead of failing silently.
EXPECTED_ROWS = {
    # Sampled dataset: 20,000 real customers (customer_unique_id),
    # sampled at random (seed 42) from the full Olist data.
    # See make_sample.py for how this sample was made.
    "olist_customers": 20621,
    "olist_products": 11657,
    "olist_orders": 20621,
    "olist_order_items": 23317,
    "olist_order_payments": 21574,
    "product_category_name_translation": 71,
}


def _convert(value, column, numeric_columns):
    """'' -> None; numeric columns -> int/float; otherwise keep the text."""
    if value is None or value == "":
        return None
    if column not in numeric_columns:
        return value
    try:
        return int(value)
    except ValueError:
        return float(value)


def main():
    for csv_name, _table, _cols, _nums in TABLES:
        path = DATA_DIR / csv_name
        if not path.exists():
            raise SystemExit(
                f"Missing file: {path}\n"
                "Download the Olist CSVs into the data/ folder first.\n"
                "See README.md > 'Where the data comes from'."
            )

    if DB_PATH.exists():
        print(f"Removing old database: {DB_PATH.name}")
        DB_PATH.unlink()

    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA foreign_keys = ON")
    try:
        print("Creating tables from schema.sql ...")
        conn.executescript(SCHEMA_PATH.read_text(encoding="utf-8"))
        conn.commit()

        for csv_name, table, columns, numeric_columns in TABLES:
            path = DATA_DIR / csv_name
            # utf-8-sig handles the BOM at the start of the translation file.
            with path.open(newline="", encoding="utf-8-sig") as f:
                reader = csv.DictReader(f)
                rows = [
                    tuple(_convert(row.get(col), col, numeric_columns)
                          for col in columns)
                    for row in reader
                ]
            placeholders = ", ".join("?" for _ in columns)
            conn.executemany(
                f"INSERT INTO {table} ({', '.join(columns)}) "
                f"VALUES ({placeholders})",
                rows,
            )
            conn.commit()
            loaded = conn.execute(
                f"SELECT COUNT(*) FROM {table}").fetchone()[0]
            expected = EXPECTED_ROWS.get(table)
            status = "OK"
            if expected is not None and loaded != expected:
                status = f"WARNING: expected {expected:,}"
            print(f"  {table:<38} {loaded:>7,} rows  [{status}]")

        # ---- Sanity checks (printed, not just assumed) ----
        print("\nSanity checks:")
        cur = conn.execute(
            "SELECT MIN(order_purchase_timestamp), "
            "MAX(order_purchase_timestamp), COUNT(*) "
            "FROM olist_orders")
        first, last, n_orders = cur.fetchone()
        print(f"  Orders: {n_orders:,}  from {first} to {last}")
        cur = conn.execute(
            "SELECT ROUND(SUM(payment_value), 2), COUNT(DISTINCT order_id) "
            "FROM olist_order_payments")
        total_paid, paid_orders = cur.fetchone()
        print(f"  Total paid (payments table): R$ {total_paid:,.2f} "
              f"across {paid_orders:,} orders")
        cur = conn.execute(
            "SELECT ROUND(100.0 * SUM(order_status = 'delivered') "
            "/ COUNT(*), 2) FROM olist_orders")
        print(f"  Share of orders delivered: {cur.fetchone()[0]}%")
        cur = conn.execute(
            "SELECT COUNT(*) FROM olist_order_items "
            "WHERE order_id NOT IN (SELECT order_id FROM olist_orders)")
        print(f"  Order items with no matching order: {cur.fetchone()[0]}")
        cur = conn.execute(
            "SELECT COUNT(*) FROM olist_orders "
            "WHERE customer_id NOT IN (SELECT customer_id "
            "FROM olist_customers)")
        print(f"  Orders with no matching customer: {cur.fetchone()[0]}")
    finally:
        conn.close()

    print(f"\nDone. Database created: {DB_PATH} "
          f"({DB_PATH.stat().st_size / 1024 / 1024:.1f} MB)")


if __name__ == "__main__":
    main()
