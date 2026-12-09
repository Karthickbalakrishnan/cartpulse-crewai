import os
import pandas as pd
import chromadb
from chromadb.utils import embedding_functions

DATA_DIR = "data"
ORDERS_XLSX = os.path.join(DATA_DIR, "orders.xlsx")
CART_XLSX = os.path.join(DATA_DIR, "cart.xlsx")
PRODUCTS_XLSX = os.path.join(DATA_DIR, "products.xlsx")
ESCALATIONS_XLSX = os.path.join(DATA_DIR, "escalations_log.xlsx")
CHROMA_DIR = os.path.join(DATA_DIR, "faq_chroma_db")

ORDER_COLUMNS = [
    "order_id",
    "customer_id",
    "customer_name",
    "email",
    "product",
    "amount_inr",
    "status",
    "carrier",
    "eta",
]

PRODUCT_COLUMNS = [
    "product_id",
    "item_name",
    "category",
    "unit_price_inr",
    "stock",
    "warranty",
]

CART_COLUMNS = [
    "customer_id",
    "item_name",
    "qty",
    "unit_price_inr",
    "added_at",
]

ESCALATION_COLUMNS = [
    "ticket_id",
    "timestamp",
    "customer_id",
    "customer_email",
    "order_id",
    "priority",
    "issue_summary",
    "delivery_status",
]


def initialize_data_stores() -> None:
    os.makedirs(DATA_DIR, exist_ok=True)

    # 1. Orders Ledger (10 entries)
    if not os.path.exists(ORDERS_XLSX):
        orders_data = [
            {
                "order_id": "ORD-101",
                "customer_id": "CUST-01",
                "customer_name": "Ananya Sharma",
                "email": "ananya@example.com",
                "product": "Noise-Cancelling Headphones",
                "amount_inr": 7499,
                "status": "Delivered",
                "carrier": "BlueDart",
                "eta": "Delivered",
            },
            {
                "order_id": "ORD-102",
                "customer_id": "CUST-02",
                "customer_name": "Karthick B",
                "email": "karthick@example.com",
                "product": "Mechanical Keyboard",
                "amount_inr": 4599,
                "status": "Delayed - Hub Hold",
                "carrier": "delivery",
                "eta": "Delayed by 48 hrs",
            },
            {
                "order_id": "ORD-103",
                "customer_id": "CUST-03",
                "customer_name": "Vikram Rao",
                "email": "vikram@example.com",
                "product": "USB-C Docking Station",
                "amount_inr": 3299,
                "status": "In Transit",
                "carrier": "BlueDart",
                "eta": "Tomorrow",
            },
            {
                "order_id": "ORD-104",
                "customer_id": "CUST-04",
                "customer_name": "Priya Nair",
                "email": "priya@example.com",
                "product": "4K Webcam Pro",
                "amount_inr": 5899,
                "status": "Delayed - Weather",
                "carrier": "DTDC",
                "eta": "Delayed by 24 hrs",
            },
            {
                "order_id": "ORD-105",
                "customer_id": "CUST-05",
                "customer_name": "Rohan Mehta",
                "email": "rohan@example.com",
                "product": "Ergonomic Mouse",
                "amount_inr": 2499,
                "status": "Delivered",
                "carrier": "delivery",
                "eta": "Delivered",
            },
            {
                "order_id": "ORD-106",
                "customer_id": "CUST-06",
                "customer_name": "Sneha Iyer",
                "email": "sneha@example.com",
                "product": "Laptop Stand Aluminum",
                "amount_inr": 1499,
                "status": "Processing",
                "carrier": "Pending",
                "eta": "In 3 days",
            },
            {
                "order_id": "ORD-107",
                "customer_id": "CUST-02",
                "customer_name": "Karthick B",
                "email": "karthick@example.com",
                "product": "27-inch IPS Monitor",
                "amount_inr": 18999,
                "status": "Out for Delivery",
                "carrier": "BlueDart",
                "eta": "Today by 7 PM",
            },
            {
                "order_id": "ORD-108",
                "customer_id": "CUST-08",
                "customer_name": "Deepa Krishnan",
                "email": "deepa@example.com",
                "product": "Portable SSD 1TB",
                "amount_inr": 6999,
                "status": "Cancelled - Refund Pending",
                "carrier": "delivery",
                "eta": "N/A",
            },
            {
                "order_id": "ORD-109",
                "customer_id": "CUST-09",
                "customer_name": "Arjun Das",
                "email": "arjun@example.com",
                "product": "Smart Desk Lamp",
                "amount_inr": 2199,
                "status": "Delivered",
                "carrier": "DTDC",
                "eta": "Delivered",
            },
            {
                "order_id": "ORD-110",
                "customer_id": "CUST-10",
                "customer_name": "Meera Joshi",
                "email": "meera@example.com",
                "product": "Wireless Charger Pad",
                "amount_inr": 1799,
                "status": "In Transit",
                "carrier": "BlueDart",
                "eta": "In 2 days",
            },
        ]
        pd.DataFrame(orders_data, columns=ORDER_COLUMNS).to_excel(ORDERS_XLSX, index=False)

    # 2. Product Catalog (products.xlsx)
    if not os.path.exists(PRODUCTS_XLSX):
        products_data = [
            {
                "product_id": "PROD-01",
                "item_name": "USB-C Hub",
                "category": "Accessories",
                "unit_price_inr": 1999.0,
                "stock": 42,
                "warranty": "1 Year",
            },
            {
                "product_id": "PROD-02",
                "item_name": "Wireless Ergonomic Mouse",
                "category": "Peripherals",
                "unit_price_inr": 3499.0,
                "stock": 25,
                "warranty": "2 Years",
            },
            {
                "product_id": "PROD-03",
                "item_name": "Mechanical Keyboard",
                "category": "Peripherals",
                "unit_price_inr": 4599.0,
                "stock": 18,
                "warranty": "2 Years",
            },
            {
                "product_id": "PROD-04",
                "item_name": "Noise-Cancelling Headphones",
                "category": "Audio",
                "unit_price_inr": 7499.0,
                "stock": 15,
                "warranty": "1 Year",
            },
            {
                "product_id": "PROD-05",
                "item_name": "Laptop Stand Aluminum",
                "category": "Workspace",
                "unit_price_inr": 1499.0,
                "stock": 60,
                "warranty": "1 Year",
            },
            {
                "product_id": "PROD-06",
                "item_name": "Portable SSD 1TB",
                "category": "Storage",
                "unit_price_inr": 6999.0,
                "stock": 30,
                "warranty": "3 Years",
            },
        ]
        pd.DataFrame(products_data, columns=PRODUCT_COLUMNS).to_excel(PRODUCTS_XLSX, index=False)

    # 3. Empty Cart Ledger (cart.xlsx)
    if not os.path.exists(CART_XLSX):
        pd.DataFrame(columns=CART_COLUMNS).to_excel(CART_XLSX, index=False)

    # 4. Empty Escalation Audit Ledger (escalations_log.xlsx)
    if not os.path.exists(ESCALATIONS_XLSX):
        pd.DataFrame(columns=ESCALATION_COLUMNS).to_excel(ESCALATIONS_XLSX, index=False)

    # 5. FAQ Policy Vector Store (ChromaDB)
    client = chromadb.PersistentClient(path=CHROMA_DIR)
    ef = embedding_functions.DefaultEmbeddingFunction()
    collection = client.get_or_create_collection(name="ecommerce_faqs", embedding_function=ef)
    if collection.count() == 0:
        faqs = [
            "Delayed Shipment Retention Policy: If an order is delayed more than 24 hours past its promised ETA, customers receive an instant INR 300 loyalty wallet credit plus priority human escalation with a 2-hour resolution SLA.",
            "Return and Exchange Policy: Electronics and accessories can be returned or exchanged within 14 days of delivery in original packaging with zero restocking fee.",
            "Refund Processing SLA: Cancelled or returned orders are refunded to the original payment method within 3 to 5 business days after pickup verification.",
            "Warranty Coverage Policy: All audio and peripheral products carry a 1-to-3-year manufacturer replacement warranty covering hardware defects.",
            "Express Cart Checkout Benefit: Adding in-stock accessories to an active account qualifies for free express shipping on orders above INR 1,500.",
        ]
        collection.add(
            documents=faqs,
            ids=[f"faq_{i}" for i in range(len(faqs))],
            metadatas=[{"category": "policy"} for _ in faqs],
        )


if __name__ == "__main__":
    initialize_data_stores()
    print("Data stores initialized: orders.xlsx, products.xlsx, cart.xlsx, escalations_log.xlsx, and faq_chroma_db.")