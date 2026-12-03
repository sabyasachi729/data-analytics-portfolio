"""
Make the smaller sample used by this project from the FULL Olist data.

Why a sample? The full Olist dataset is 99,441 orders / 146 MB with
the database built. This project uses a smaller but still valuable
sample: 20,000 real customers, chosen at random (seed 42).

How to reproduce it:
  1. Download the full Olist CSVs from
     https://huggingface.co/datasets/aviahYadler/Olist_Ecommerce_Dataset
     into a folder called data_full/ (next to this file).
  2. Run:  python make_sample.py
  3. It writes the sampled CSVs into data/ (replacing what is there).

Sampling method (important, so the analysis stays valid):
  - Sample by customer_unique_id (the real person), NOT by order.
    Sampling by order would break repeat-customer analysis, because
    a customer's second order might be left out.
  - Take ALL orders, items and payments for those 20,000 customers,
    and ALL products those items refer to.
  - Keep the full 71-row category translation table.
  - Random seed is fixed (42), so the sample is reproducible.

Result: 20,000 unique customers, 20,621 orders, 23,317 order items,
21,574 payments, 11,657 products. Total paid: R$ 3,256,540.93.
"""
import pandas as pd
from pathlib import Path

BASE = Path(__file__).resolve().parent
FULL = BASE / "data_full"
OUT = BASE / "data"

def main():
    cust = pd.read_csv(FULL / "olist_customers_dataset.csv")
    sampled = cust.customer_unique_id.drop_duplicates().sample(n=20000, random_state=42)
    cust_s = cust[cust.customer_unique_id.isin(set(sampled))]
    cust_ids = set(cust_s.customer_id)
    orders = pd.read_csv(FULL / "olist_orders_dataset.csv")
    orders_s = orders[orders.customer_id.isin(cust_ids)]
    order_ids = set(orders_s.order_id)
    items = pd.read_csv(FULL / "olist_order_items_dataset.csv")
    items_s = items[items.order_id.isin(order_ids)]
    pay = pd.read_csv(FULL / "olist_order_payments_dataset.csv")
    pay_s = pay[pay.order_id.isin(order_ids)]
    prods = pd.read_csv(FULL / "olist_products_dataset.csv")
    prods_s = prods[prods.product_id.isin(set(items_s.product_id))]
    OUT.mkdir(exist_ok=True)
    cust_s.to_csv(OUT / "olist_customers_dataset.csv", index=False)
    orders_s.to_csv(OUT / "olist_orders_dataset.csv", index=False)
    items_s.to_csv(OUT / "olist_order_items_dataset.csv", index=False)
    pay_s.to_csv(OUT / "olist_order_payments_dataset.csv", index=False)
    prods_s.to_csv(OUT / "olist_products_dataset.csv", index=False)
    import shutil
    shutil.copy(FULL / "product_category_name_translation.csv",
                OUT / "product_category_name_translation.csv")
    print(f"Sample written to {OUT}: {len(cust_s):,} customers, "
          f"{len(orders_s):,} orders, {len(items_s):,} items, "
          f"{len(pay_s):,} payments, {len(prods_s):,} products")

if __name__ == "__main__":
    main()
