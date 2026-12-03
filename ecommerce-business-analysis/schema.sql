-- ============================================================
-- E-commerce Business Analysis — schema.sql
-- Brazilian E-Commerce Public Dataset by Olist (Kaggle)
-- Database: SQLite (file: ecommerce.db)
-- Run with:  python load_data.py   (this file is run by that script)
-- Or manually: sqlite3 ecommerce.db < schema.sql
-- ============================================================
-- Dates are stored as TEXT in the form 'YYYY-MM-DD HH:MM:SS'
-- (that is how they come in the CSVs). SQLite date functions
-- such as strftime() and julianday() work directly on that text.

PRAGMA foreign_keys = ON;

DROP TABLE IF EXISTS olist_order_payments;
DROP TABLE IF EXISTS olist_order_items;
DROP TABLE IF EXISTS olist_orders;
DROP TABLE IF EXISTS olist_customers;
DROP TABLE IF EXISTS olist_products;
DROP TABLE IF EXISTS product_category_name_translation;

-- One row per order-level customer id.
-- NOTE: customer_id is NOT a real person. One real person can have
-- several customer_id values (one per order). The real person is
-- customer_unique_id — see Q04 / Q05.
CREATE TABLE olist_customers (
    customer_id            TEXT PRIMARY KEY,
    customer_unique_id     TEXT NOT NULL,
    customer_zip_code_prefix TEXT,
    customer_city          TEXT,
    customer_state         TEXT
);

-- One row per order.
CREATE TABLE olist_orders (
    order_id                      TEXT PRIMARY KEY,
    customer_id                   TEXT NOT NULL,
    order_status                  TEXT,
    order_purchase_timestamp      TEXT,
    order_approved_at             TEXT,
    order_delivered_carrier_date  TEXT,
    order_delivered_customer_date TEXT,
    order_estimated_delivery_date TEXT,
    FOREIGN KEY (customer_id) REFERENCES olist_customers (customer_id)
);

-- One row per product in one order.
-- An order can have several items, so the key is (order_id, order_item_id).
CREATE TABLE olist_order_items (
    order_id            TEXT NOT NULL,
    order_item_id       INTEGER NOT NULL,
    product_id          TEXT,
    seller_id           TEXT,
    shipping_limit_date TEXT,
    price               REAL,
    freight_value       REAL,
    PRIMARY KEY (order_id, order_item_id),
    FOREIGN KEY (order_id) REFERENCES olist_orders (order_id),
    FOREIGN KEY (product_id) REFERENCES olist_products (product_id)
);

-- One row per product. product_category_name is in Portuguese;
-- see product_category_name_translation for the English name.
-- (The CSV spells these two columns "lenght" — we keep that spelling
-- so the column names match the source file exactly.)
CREATE TABLE olist_products (
    product_id               TEXT PRIMARY KEY,
    product_category_name    TEXT,
    product_name_lenght      INTEGER,
    product_description_lenght INTEGER,
    product_photos_qty       INTEGER,
    product_weight_g         INTEGER,
    product_length_cm        REAL,
    product_height_cm        REAL,
    product_width_cm         REAL
);

-- One row per payment for an order (an order can be paid in
-- more than one payment, e.g. credit card + voucher).
CREATE TABLE olist_order_payments (
    order_id             TEXT NOT NULL,
    payment_sequential   INTEGER NOT NULL,
    payment_type         TEXT,
    payment_installments INTEGER,
    payment_value        REAL,
    PRIMARY KEY (order_id, payment_sequential),
    FOREIGN KEY (order_id) REFERENCES olist_orders (order_id)
);

-- Small lookup table: Portuguese category name -> English name.
CREATE TABLE product_category_name_translation (
    product_category_name         TEXT PRIMARY KEY,
    product_category_name_english TEXT
);

-- Indexes: they make the joins in queries.sql fast.
CREATE INDEX idx_orders_customer_id ON olist_orders (customer_id);
CREATE INDEX idx_orders_purchase ON olist_orders (order_purchase_timestamp);
CREATE INDEX idx_items_product_id ON olist_order_items (product_id);
CREATE INDEX idx_items_order_id ON olist_order_items (order_id);
CREATE INDEX idx_payments_order_id ON olist_order_payments (order_id);
CREATE INDEX idx_customers_unique_id ON olist_customers (customer_unique_id);
CREATE INDEX idx_products_category ON olist_products (product_category_name);
