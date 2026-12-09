import html
import json
import os
import re
import time
from datetime import datetime
import pandas as pd
import requests
import streamlit as st
from dotenv import load_dotenv
from src.data_setup import (
    CART_COLUMNS,
    CART_XLSX,
    ESCALATIONS_XLSX,
    ORDERS_XLSX,
    PRODUCTS_XLSX,
    initialize_data_stores,
)
from src.tools import (
    _load_xlsx_safe,
    _save_xlsx_safe,
    _send_escalation_email,
    compare_products_and_related,
    search_catalog_products,
    search_store_faq,
)

load_dotenv(override=True)

DATA_DIR = os.path.dirname(CART_XLSX)
ESCALATIONS_JSON = os.path.join(DATA_DIR, "escalations_log.json")

API_ROOT = "http://127.0.0.1:8000"
API_BASE = f"{API_ROOT}/api/v1"
CHAT_URL = f"{API_ROOT}/chat"
HEALTH_URL = f"{API_ROOT}/health"

PRIMARY_SHOPPER = {
    "customer_id": "CUST-02",
    "name": "Karthick B",
    "email": "karthick@example.com",
    "hub": "Chennai · Nanganallur Hub",
}

QUICK_CHAT_CHIPS = [
    ("Wireless Mouses", "Show me wireless mouses in the list"),
    ("Multi Add", "Add Wireless Ergonomic Mouse and USB-C Hub to my cart."),
    ("Remove 1 Item", "Remove only one item from my cart."),
    ("Meta Quest Compare", "Compare Meta Quest 3 Link Cable across brands and show related XR gear."),
    ("Order & FAQ", "Check order ORD-102 status and explain return & warranty policy."),
    ("Escalate Mail", "Order ORD-102 is delayed again and I am really frustrated. Please escalate via email!"),
]

FRUSTRATION_WORDS = [
    "frustrated", "angry", "upset", "annoyed", "ridiculous", "unacceptable",
    "worst", "terrible", "horrible", "fed up", "sick of", "escalate", "human",
    "manager", "complaint", "still not", "delayed again", "late", "mail", "email",
]

PHOTO_MAP = {
    "quest": [
        "https://images.unsplash.com/photo-1622979135225-d2ba269cf1ac?auto=format&fit=crop&w=480&q=80",
        "https://images.unsplash.com/photo-1593508512255-86ab42a8e620?auto=format&fit=crop&w=480&q=80",
    ],
    "vr": [
        "https://images.unsplash.com/photo-1622979135225-d2ba269cf1ac?auto=format&fit=crop&w=480&q=80",
        "https://images.unsplash.com/photo-1593508512255-86ab42a8e620?auto=format&fit=crop&w=480&q=80",
    ],
    "mouse": [
        "https://images.unsplash.com/photo-1527864550417-7fd91fc51a46?auto=format&fit=crop&w=480&q=80",
        "https://images.unsplash.com/photo-1615663245857-ac93bb7c39e7?auto=format&fit=crop&w=480&q=80",
    ],
    "keyboard": [
        "https://images.unsplash.com/photo-1587829741301-dc798b83add3?auto=format&fit=crop&w=480&q=80",
        "https://images.unsplash.com/photo-1595225476474-87563907a212?auto=format&fit=crop&w=480&q=80",
    ],
    "headphone": [
        "https://images.unsplash.com/photo-1505740420928-5e560c06d30e?auto=format&fit=crop&w=480&q=80",
        "https://images.unsplash.com/photo-1583394838336-acd977736f90?auto=format&fit=crop&w=480&q=80",
    ],
    "earbud": [
        "https://images.unsplash.com/photo-1590658268037-6bf12165a8df?auto=format&fit=crop&w=480&q=80",
    ],
    "mic": [
        "https://images.unsplash.com/photo-1590602847861-f357a9332bbc?auto=format&fit=crop&w=480&q=80",
    ],
    "speaker": [
        "https://images.unsplash.com/photo-1545454675-3531b543be5d?auto=format&fit=crop&w=480&q=80",
    ],
    "monitor": [
        "https://images.unsplash.com/photo-1527443224154-c4a3942d3acf?auto=format&fit=crop&w=480&q=80",
    ],
    "lamp": [
        "https://images.unsplash.com/photo-1507473885765-e6ed057f782c?auto=format&fit=crop&w=480&q=80",
    ],
    "camera": [
        "https://images.unsplash.com/photo-1516035069371-29a1b244cc32?auto=format&fit=crop&w=480&q=80",
    ],
    "hub": [
        "https://images.unsplash.com/photo-1625842268584-8f3296236761?auto=format&fit=crop&w=480&q=80",
    ],
    "ssd": [
        "https://images.unsplash.com/photo-1597872200969-2b65d56bd16b?auto=format&fit=crop&w=480&q=80",
    ],
    "charger": [
        "https://images.unsplash.com/photo-1583863788434-e58a36330cf0?auto=format&fit=crop&w=480&q=80",
    ],
    "stand": [
        "https://images.unsplash.com/photo-1593642632823-8f785ba67e45?auto=format&fit=crop&w=480&q=80",
    ],
    "coffee": [
        "https://images.unsplash.com/photo-1517668808822-9ebb02f2a0e6?auto=format&fit=crop&w=480&q=80",
    ],
    "kettle": [
        "https://images.unsplash.com/photo-1594212699903-ec8a3eca50f5?auto=format&fit=crop&w=480&q=80",
    ],
    "kitchen": [
        "https://images.unsplash.com/photo-1556911220-bff31c812dba?auto=format&fit=crop&w=480&q=80",
    ],
    "office": [
        "https://images.unsplash.com/photo-1497032628192-86f99bcd76bc?auto=format&fit=crop&w=480&q=80",
    ],
    "notebook": [
        "https://images.unsplash.com/photo-1531346878377-a5be20888e57?auto=format&fit=crop&w=480&q=80",
    ],
}

CATEGORY_DEFAULT_PHOTO = {
    "All": "https://images.unsplash.com/photo-1607082348824-0a96f2a4b9da?auto=format&fit=crop&w=480&q=80",
    "Accessories": "https://images.unsplash.com/photo-1625842268584-8f3296236761?auto=format&fit=crop&w=480&q=80",
    "Audio": "https://images.unsplash.com/photo-1505740420928-5e560c06d30e?auto=format&fit=crop&w=480&q=80",
    "Audio & Wearables": "https://images.unsplash.com/photo-1505740420928-5e560c06d30e?auto=format&fit=crop&w=480&q=80",
    "Electronics": "https://images.unsplash.com/photo-1498049794561-7780e7231661?auto=format&fit=crop&w=480&q=80",
    "Home & Kitchen": "https://images.unsplash.com/photo-1556911220-bff31c812dba?auto=format&fit=crop&w=480&q=80",
    "Office & Desk": "https://images.unsplash.com/photo-1497032628192-86f99bcd76bc?auto=format&fit=crop&w=480&q=80",
    "Peripherals": "https://images.unsplash.com/photo-1587829741301-dc798b83add3?auto=format&fit=crop&w=480&q=80",
    "Storage": "https://images.unsplash.com/photo-1597872200969-2b65d56bd16b?auto=format&fit=crop&w=480&q=80",
    "Storage & Power": "https://images.unsplash.com/photo-1597872200969-2b65d56bd16b?auto=format&fit=crop&w=480&q=80",
    "VR & XR Gear": "https://images.unsplash.com/photo-1622979135225-d2ba269cf1ac?auto=format&fit=crop&w=480&q=80",
    "Workspace": "https://images.unsplash.com/photo-1593642632823-8f785ba67e45?auto=format&fit=crop&w=480&q=80",
}

HERO_CREATIVES = [
    {
        "kicker": "VR & XR Gear Spotlight",
        "title": "Meta Quest & XR picks",
        "cta": "Compare Quest gear",
        "img": "https://images.unsplash.com/photo-1622979135225-d2ba269cf1ac?auto=format&fit=crop&w=900&q=80",
        "tint": "linear-gradient(95deg, rgba(0,30,96,0.90) 0%, rgba(0,83,226,0.62) 58%, rgba(0,30,96,0.22) 100%)",
    },
    {
        "kicker": "Multi-Brand Price Check",
        "title": "Same item, top brands",
        "cta": "Compare side by side",
        "img": "https://images.unsplash.com/photo-1587829741301-dc798b83add3?auto=format&fit=crop&w=900&q=80",
        "tint": "linear-gradient(95deg, rgba(122,16,32,0.90) 0%, rgba(168,24,46,0.62) 58%, rgba(74,8,18,0.20) 100%)",
    },
    {
        "kicker": "Instant Multi-Agent Care",
        "title": "Orders, FAQ RAG & mail alerts",
        "cta": "Open CrewAI Assistant",
        "img": "https://images.unsplash.com/photo-1556742049-0cfed4f6a45d?auto=format&fit=crop&w=900&q=80",
        "tint": "linear-gradient(95deg, rgba(0,45,122,0.90) 0%, rgba(0,83,226,0.65) 58%, rgba(0,30,96,0.25) 100%)",
    },
]


def _get_realistic_photo(name: str, category: str = "", variant: int = 0) -> str:
    n_low = (name or "").strip().lower()
    c_clean = (category or "").strip()
    for kw, urls in PHOTO_MAP.items():
        if kw in n_low:
            return urls[variant % len(urls)]
    if c_clean in CATEGORY_DEFAULT_PHOTO:
        return CATEGORY_DEFAULT_PHOTO[c_clean]
    c_low = c_clean.lower()
    for kw, urls in PHOTO_MAP.items():
        if kw in c_low:
            return urls[variant % len(urls)]
    return CATEGORY_DEFAULT_PHOTO["Electronics"]


def _clean_field(val, fallback: str) -> str:
    s = str(val if val is not None else "").strip()
    return fallback if (not s or s.lower() == "nan") else s


def _build_multi_brand_offers(prod: dict) -> list[dict]:
    """Build realistic multi-brand / multi-seller offers for the same product name."""
    nm = _clean_field(prod.get("item_name"), "Meta Quest 3 Link Cable")
    cat = _clean_field(prod.get("category"), "VR & XR Gear")
    base_price = float(prod.get("unit_price_inr", 0) or 1999)
    base_stock = int(float(prod.get("stock", 15) or 15))
    base_eta = _clean_field(prod.get("delivery_eta"), "2-3 Days")
    base_warr = _clean_field(prod.get("warranty"), "1-Year Warranty")

    is_quest = "quest" in nm.lower() or "vr" in nm.lower() or "xr" in cat.lower()
    brands = (
        [
            ("Meta Official Store", 1.00, "4.9", "1-2 Days", "2-Year Meta Care", max(8, base_stock), "https://images.unsplash.com/photo-1622979135225-d2ba269cf1ac?auto=format&fit=crop&w=480&q=80"),
            ("Anker XR Direct", 0.84, "4.7", "2-3 Days", "18-Month Warranty", max(12, base_stock + 6), "https://images.unsplash.com/photo-1593508512255-86ab42a8e620?auto=format&fit=crop&w=480&q=80"),
            ("Logitech VR Partner", 0.93, "4.8", "2-4 Days", "2-Year Warranty", max(5, base_stock - 2), "https://images.unsplash.com/photo-1625842268584-8f3296236761?auto=format&fit=crop&w=480&q=80"),
        ]
        if is_quest
        else [
            ("CartPulse Flagship Brand", 1.00, "4.8", base_eta, base_warr, max(6, base_stock), _get_realistic_photo(nm, cat, 0)),
            ("ProTech Value Partner", 0.86, "4.6", "2-3 Days", "1-Year Warranty", max(10, base_stock + 5), _get_realistic_photo(nm, cat, 1)),
            ("Apex Enterprise Seller", 0.94, "4.7", "1-2 Days", "2-Year Warranty", max(4, base_stock + 2), _get_realistic_photo(nm, cat, 2)),
        ]
    )

    offers = []
    for brand_name, mult, rating, eta, warr, stk, img in brands:
        offer_price = max(299.0, round((base_price * mult) / 10) * 10)
        avail = "In Stock" if stk > 5 else ("Low Stock" if stk > 0 else "Out of Stock")
        offers.append(
            {
                "brand": brand_name,
                "item_name": nm,
                "category": cat,
                "price": offer_price,
                "stock": stk,
                "availability": avail,
                "rating": rating,
                "eta": eta,
                "warranty": warr,
                "img": img,
            }
        )
    return offers


def _is_clear_cart_intent(q_lower: str) -> bool:
    return any(p in q_lower for p in ["clear cart", "empty cart", "remove all", "delete all"])


def _is_remove_intent(q_lower: str) -> bool:
    return _is_clear_cart_intent(q_lower) or any(k in q_lower for k in ["remove", "delete", "drop one", "remove one"])


def _is_add_intent(q_lower: str) -> bool:
    return (not _is_remove_intent(q_lower)) and any(k in q_lower for k in ["add to cart", "add ", "buy"])


def _is_browse_intent(q_lower: str) -> bool:
    return any(
        k in q_lower
        for k in [
            "show me", "list ", "search ", "find ", "in the list", "catalog",
            "mouse", "mouses", "mice", "keyboard", "lamp", "hub", "ssd", "vr", "quest",
        ]
    )


def _extract_qty_from_query(q_lower: str, default_qty: int = 1) -> int:
    if "only one" in q_lower or "one item" in q_lower or "1 item" in q_lower or "1 unit" in q_lower:
        return 1
    match = re.search(r"\bqty\s*(\d+)\b|\b(\d+)\s*(?:items?|units?|pcs?)\b", q_lower)
    if match:
        num_str = match.group(1) or match.group(2)
        if num_str:
            return max(1, int(num_str))
    return default_qty


def detect_chat_categories(query: str) -> list[str]:
    q = (query or "").lower()
    matched: list[str] = []
    if _is_clear_cart_intent(q):
        matched.append("Order Agent · Clear Cart")
    elif _is_remove_intent(q):
        matched.append("Order Agent · Single/Multi Remove")
    elif _is_add_intent(q):
        matched.append("Order Agent · Single/Multi Add")
    elif _is_browse_intent(q):
        matched.append("Order Agent · Catalog Search")
    elif any(k in q for k in ["compare", "related", "similar", "alternative", "cart", "brand"]):
        matched.append("Order Agent · Compare & Related")
    if any(k in q for k in ["order", "ord-", "eta", "delivery", "shipped", "tracking", "where is my"]):
        matched.append("Order Agent · Delivery & ETA")
    if any(k in q for k in ["faq", "policy", "return", "refund", "warranty", "exchange", "cancel"]):
        matched.append("Support Agent · FAQ RAG")
    if any(k in q for k in FRUSTRATION_WORDS):
        matched.append("Support Agent · Mail Escalation")
    return matched or ["CrewAI Manager · Auto-Route"]


def _set_chat_text(text: str) -> None:
    st.session_state["chat_box"] = text
    st.session_state["chat_open"] = True


def _select_category(cat_name: str) -> None:
    st.session_state["home_cat"] = cat_name
    st.session_state["cat_page"] = 1


def _toggle_chat_drawer() -> None:
    st.session_state["chat_open"] = not st.session_state.get("chat_open", True)


def _open_compare_for_product(prod_name: str, same_item_multi_brand: bool = True) -> None:
    st.session_state["show_compare"] = True
    st.session_state["compare_mode"] = "Same Item · Multi-Brand" if same_item_multi_brand else "Different Items"
    st.session_state["focus_compare_item"] = prod_name


def _read_escalations_local(customer_id: str) -> list[dict]:
    df = _load_xlsx_safe(ESCALATIONS_XLSX)
    rows = df.fillna("").to_dict(orient="records") if not df.empty else []
    if not rows and os.path.exists(ESCALATIONS_JSON):
        try:
            with open(ESCALATIONS_JSON, "r", encoding="utf-8") as f:
                raw = json.load(f)
            if isinstance(raw, list):
                rows = raw
        except Exception:
            rows = []
    cid_u = customer_id.strip().upper()
    return [r for r in rows if str(r.get("customer_id", "")).strip().upper() == cid_u]


def _local_fallback_state(customer_id: str) -> dict:
    cid_u = customer_id.strip().upper()
    all_orders = _load_xlsx_safe(ORDERS_XLSX).fillna("").to_dict(orient="records")
    cust_orders = [o for o in all_orders if str(o.get("customer_id", "")).strip().upper() == cid_u]
    all_cart = _load_xlsx_safe(CART_XLSX, CART_COLUMNS).fillna("").to_dict(orient="records")
    cust_cart = [c for c in all_cart if str(c.get("customer_id", "")).strip().upper() == cid_u]
    products = _load_xlsx_safe(PRODUCTS_XLSX).fillna("").to_dict(orient="records")
    return {
        "customer_id": customer_id,
        "orders": cust_orders if cust_orders else all_orders,
        "products": products,
        "customer_cart": cust_cart,
        "escalations": _read_escalations_local(customer_id),
    }


def append_to_cart_excel(customer_id: str, item_name: str, qty: int, unit_price: float) -> None:
    cart_df = _load_xlsx_safe(CART_XLSX, CART_COLUMNS)
    cid_u = customer_id.strip().upper()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    mask = (
        (cart_df["customer_id"].astype(str).str.strip().str.upper() == cid_u)
        & (cart_df["item_name"].astype(str).str.strip().str.lower() == item_name.strip().lower())
    )
    if mask.any():
        idx = cart_df[mask].index[0]
        cart_df.at[idx, "qty"] = int(float(cart_df.at[idx, "qty"] or 0)) + max(1, int(qty))
        if unit_price > 0:
            cart_df.at[idx, "unit_price_inr"] = float(unit_price)
        cart_df.at[idx, "updated_at"] = now_str
    else:
        cart_df = pd.concat(
            [
                cart_df,
                pd.DataFrame(
                    [
                        {
                            "customer_id": cid_u,
                            "item_name": item_name.strip(),
                            "qty": max(1, int(qty)),
                            "unit_price_inr": float(unit_price),
                            "updated_at": now_str,
                        }
                    ]
                ),
            ],
            ignore_index=True,
        )
    _save_xlsx_safe(cart_df, CART_XLSX)


def update_cart_row_qty(customer_id: str, row_idx: int, delta: int) -> None:
    cart_df = _load_xlsx_safe(CART_XLSX, CART_COLUMNS)
    if cart_df.empty:
        return
    mask = cart_df["customer_id"].astype(str).str.strip().str.upper() == customer_id.upper()
    indices = list(cart_df[mask].index)
    if 0 <= row_idx < len(indices):
        target_idx = indices[row_idx]
        cur_q = int(float(cart_df.at[target_idx, "qty"] or 1))
        new_q = cur_q + delta
        if new_q <= 0:
            cart_df = cart_df.drop(index=target_idx).reset_index(drop=True)
        else:
            cart_df.at[target_idx, "qty"] = new_q
            cart_df.at[target_idx, "updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        _save_xlsx_safe(cart_df, CART_XLSX)


def remove_cart_item_by_name(customer_id: str, query_lower: str, qty_to_remove: int = 1) -> str:
    cart_df = _load_xlsx_safe(CART_XLSX, CART_COLUMNS)
    cid_u = customer_id.strip().upper()
    cid_mask = cart_df["customer_id"].astype(str).str.strip().str.upper() == cid_u
    cust_df = cart_df[cid_mask]
    if cust_df.empty:
        return "Your cart is already empty."

    if _is_clear_cart_intent(query_lower):
        cart_df = cart_df[~cid_mask].reset_index(drop=True)
        _save_xlsx_safe(cart_df, CART_XLSX)
        return f"Cleared all items from {cid_u}'s cart."

    matched_indices = []
    for idx, row in cust_df.iterrows():
        iname = str(row.get("item_name", "")).strip()
        if iname and iname.lower() in query_lower:
            matched_indices.append(idx)

    if not matched_indices:
        matched_indices = [cust_df.index[-1]]

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    msgs = []
    for idx in matched_indices:
        iname = str(cart_df.at[idx, "item_name"]).strip()
        cur_qty = int(float(cart_df.at[idx, "qty"] or 1))
        rem = 1 if len(matched_indices) > 1 else max(1, int(qty_to_remove))
        left = cur_qty - rem
        if left > 0:
            cart_df.at[idx, "qty"] = left
            cart_df.at[idx, "updated_at"] = now_str
            msgs.append(f"Removed {rem} of **{iname}** (remaining: {left}).")
        else:
            cart_df = cart_df.drop(index=idx).reset_index(drop=True)
            msgs.append(f"Removed **{iname}** from cart.")
    _save_xlsx_safe(cart_df, CART_XLSX)
    return " ".join(msgs)


def remove_cart_row(customer_id: str, row_idx: int) -> None:
    cart_df = _load_xlsx_safe(CART_XLSX, CART_COLUMNS)
    if cart_df.empty:
        return
    mask = cart_df["customer_id"].astype(str).str.strip().str.upper() == customer_id.upper()
    indices = list(cart_df[mask].index)
    if 0 <= row_idx < len(indices):
        cart_df = cart_df.drop(index=indices[row_idx]).reset_index(drop=True)
        _save_xlsx_safe(cart_df, CART_XLSX)


def fetch_customer_state(customer_id: str) -> tuple[bool, dict]:
    fallback = _local_fallback_state(customer_id)
    try:
        h = requests.get(HEALTH_URL, timeout=2)
        if h.status_code != 200:
            return False, fallback
        r = requests.get(f"{API_BASE}/state/{customer_id}", timeout=5)
        if r.status_code == 200:
            data = r.json()
            if len(data.get("products", [])) < 100 and len(fallback["products"]) >= 100:
                data["products"] = fallback["products"]
            return True, data
        return False, fallback
    except Exception:
        return False, fallback


def _run_local_chat_fallback(customer_id: str, message: str, products: list[dict], orders: list[dict]) -> str:
    q_low = message.lower()
    parts: list[str] = []
    qty_req = _extract_qty_from_query(q_low, default_qty=1)

    if _is_remove_intent(q_low):
        parts.append(remove_cart_item_by_name(customer_id, q_low, qty_to_remove=qty_req))
    elif _is_add_intent(q_low):
        matched_list = [
            p for p in products
            if str(p.get("item_name", "")).strip() and str(p.get("item_name", "")).strip().lower() in q_low
        ]
        if not matched_list and products:
            matched_list = [products[0]]
        added_notes = []
        for mp in matched_list[:5]:
            pname = str(mp.get("item_name", "Item")).strip()
            price = float(mp.get("unit_price_inr", 0) or 0)
            stock = int(float(mp.get("stock", 10) or 10))
            if stock <= 0:
                added_notes.append(f"**{pname}** is Out of Stock.")
            else:
                q_add = qty_req if len(matched_list) == 1 else 1
                append_to_cart_excel(customer_id, pname, q_add, price)
                added_notes.append(f"Added **{pname}** ×{q_add} (₹{price:,.0f}).")
        parts.append(" ".join(added_notes))
    elif _is_browse_intent(q_low):
        search_q = "VR" if "quest" in q_low else message
        parts.append(search_catalog_products.run(query=search_q, limit=10))

    if any(k in q_low for k in ["compare", "related", "similar", "alternative", "brand"]):
        parts.append(compare_products_and_related.run(product_names_or_query=message))

    if any(k in q_low for k in ["order", "ord-", "eta", "delivery", "shipped", "tracking"]):
        matched_ord = next(
            (o for o in orders if str(o.get("order_id", "")).strip().lower() in q_low),
            orders[0] if orders else None,
        )
        if matched_ord:
            parts.append(
                f"**Order {matched_ord.get('order_id')}:** Status is **{matched_ord.get('status', 'In Transit')}** via "
                f"{matched_ord.get('carrier', 'Courier')} (ETA: **{matched_ord.get('eta', 'Soon')}**)."
            )

    if any(k in q_low for k in ["faq", "policy", "return", "refund", "warranty", "exchange", "cancel"]):
        parts.append("**FAQ Policy:**\n" + search_store_faq.run(question=message))

    if any(k in q_low for k in FRUSTRATION_WORDS):
        ticket_id = f"ESC-{datetime.now().strftime('%Y%m%d-%H%M%S')}"
        rec = {
            "ticket_id": ticket_id,
            "customer_id": customer_id.strip().upper(),
            "order_id": "ORD-102" if "ord-102" in q_low else "GENERAL",
            "reason": message.strip(),
            "status": "Escalated - Priority Support",
            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        esc_df = _load_xlsx_safe(ESCALATIONS_XLSX)
        _save_xlsx_safe(pd.concat([esc_df, pd.DataFrame([rec])], ignore_index=True), ESCALATIONS_XLSX)
        _, mail_info = _send_escalation_email(rec)
        parts.append(f"**Escalation {ticket_id}:** {mail_info}")

    if not parts:
        parts.append("I can list/search products, add or remove single/multiple cart items, compare same items across brands or different items side by side, check delivery ETA, answer FAQs via RAG, or send email escalations.")

    return "\n\n".join(parts)


def dispatch_chat(customer_id: str, message: str, online: bool, products: list[dict], orders: list[dict]) -> None:
    cats = detect_chat_categories(message)
    t0 = time.perf_counter()
    if online:
        try:
            resp = requests.post(
                CHAT_URL,
                json={
                    "customer_id": customer_id,
                    "query": message,
                    "history": st.session_state.get("chat_history", [])[-4:],
                },
                timeout=180,
            )
            dt = time.perf_counter() - t0
            if resp.status_code == 200:
                reply_text = resp.json().get("data", {}).get("final_response", "Done.")
                st.session_state["chat_history"].append(
                    {"user": message, "reply": str(reply_text), "categories": cats, "elapsed": f"{dt:.1f}s"}
                )
                return
        except Exception:
            pass

    dt = time.perf_counter() - t0
    reply_text = _run_local_chat_fallback(customer_id, message, products, orders)
    st.session_state["chat_history"].append(
        {
            "user": message,
            "reply": reply_text,
            "categories": cats + ["Local Store Sync"],
            "elapsed": f"{dt:.2f}s",
        }
    )


st.set_page_config(
    page_title="CartPulse — Karthick B Superstore & CrewAI",
    page_icon="✳️",
    layout="wide",
    initial_sidebar_state="collapsed",
)

try:
    initialize_data_stores()
    _load_xlsx_safe(PRODUCTS_XLSX)
except Exception:
    pass

active_cid = PRIMARY_SHOPPER["customer_id"]
if "chat_box" not in st.session_state:
    st.session_state["chat_box"] = ""
if "chat_history" not in st.session_state:
    st.session_state["chat_history"] = []
if "chat_open" not in st.session_state:
    st.session_state["chat_open"] = True
if "home_cat" not in st.session_state:
    st.session_state["home_cat"] = "All"
if "show_compare" not in st.session_state:
    st.session_state["show_compare"] = False
if "compare_mode" not in st.session_state:
    st.session_state["compare_mode"] = "Same Item · Multi-Brand"
if "focus_compare_item" not in st.session_state:
    st.session_state["focus_compare_item"] = "Meta Quest 3 Link Cable"

st.markdown(
    "<style>"
    "[data-testid='stToolbar'], [data-testid='stDecoration'], #MainMenu { display: none !important; }"
    "header[data-testid='stHeader'] { height: 0.35rem !important; min-height: 0.35rem !important; background: transparent !important; }"
    ".stApp { background-color: #F6F8FC; color: #111827; font-family: -apple-system, BlinkMacSystemFont, 'Inter', 'Segoe UI', Roboto, sans-serif; }"
    ".block-container { padding-top: 0.65rem; padding-bottom: 4rem; max-width: 1460px; }"
    ".wm-topbar { background: #0053E2; color: #FFFFFF; border-radius: 999px; padding: 9px 20px; margin-bottom: 10px; display: flex; justify-content: space-between; align-items: center; gap: 12px; box-shadow: 0 4px 14px rgba(0, 83, 226, 0.18); }"
    ".wm-topbar-left { display: flex; align-items: center; gap: 12px; flex-wrap: wrap; }"
    ".wm-spark { width: 36px; height: 36px; border-radius: 999px; background: #FFC220; color: #001E60; font-size: 20px; font-weight: 900; display: inline-flex; align-items: center; justify-content: center; }"
    ".wm-fulfillment-pill { background: #002D7A; color: #FFFFFF; border-radius: 999px; padding: 6px 15px; font-size: 12px; line-height: 1.25; }"
    ".wm-topbar-right { display: flex; align-items: center; gap: 12px; font-size: 13px; font-weight: 700; }"
    ".wm-live-tag { background: #FFC220; color: #001E60; padding: 4px 12px; border-radius: 999px; font-size: 11.5px; font-weight: 800; }"
    ".wm-local-tag { background: #EBF3FF; color: #001E60; padding: 4px 12px; border-radius: 999px; font-size: 11.5px; font-weight: 700; }"
    ".wm-subnav { background: #FFFFFF; border: 1px solid #DCE7F7; border-radius: 12px; padding: 8px 16px; margin-bottom: 12px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; font-size: 12.5px; font-weight: 700; color: #001E60; }"
    ".wm-hero-grid { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 14px; margin-bottom: 14px; }"
    "@media (max-width: 900px) { .wm-hero-grid { grid-template-columns: 1fr; } }"
    ".wm-hero-card { position: relative; border-radius: 16px; overflow: hidden; height: 156px; box-shadow: 0 6px 18px rgba(15, 23, 42, 0.08); }"
    ".wm-hero-card img { width: 100%; height: 100%; object-fit: cover; display: block; }"
    ".wm-hero-tint { position: absolute; inset: 0; }"
    ".wm-hero-overlay { position: absolute; inset: 0; padding: 16px 18px; color: #FFFFFF; display: flex; flex-direction: column; justify-content: space-between; }"
    ".wm-hero-kicker { font-size: 11px; font-weight: 700; letter-spacing: 0.02em; opacity: 0.95; }"
    ".wm-hero-title { font-size: 20px; font-weight: 900; line-height: 1.15; max-width: 260px; margin-top: 2px; }"
    ".wm-hero-cta { display: inline-block; width: fit-content; background: #FFFFFF; color: #001E60; padding: 4px 12px; border-radius: 999px; font-size: 11.5px; font-weight: 800; }"
    ".wm-cat-tile { display: flex; flex-direction: column; align-items: center; text-align: center; margin-bottom: 4px; }"
    ".wm-cat-photo { width: 70px; height: 70px; border-radius: 999px; object-fit: cover; border: 2.5px solid #DCE7F7; box-shadow: 0 3px 10px rgba(0, 83, 226, 0.10); }"
    ".wm-cat-photo-active { border: 3px solid #0053E2; box-shadow: 0 0 0 3px #FFC220; }"
    ".cmp-wrap { background: #FFFFFF; border: 1px solid #D6E4FA; border-radius: 14px; overflow-x: auto; margin: 10px 0 12px 0; box-shadow: 0 4px 14px rgba(0, 30, 96, 0.05); }"
    ".cmp-table { width: 100%; border-collapse: collapse; font-size: 13px; }"
    ".cmp-table th { background: #F4F8FD; padding: 12px 14px; text-align: left; vertical-align: top; border-bottom: 1.5px solid #D6E4FA; border-left: 1px solid #E5EEF9; min-width: 185px; }"
    ".cmp-table th:first-child { width: 140px; min-width: 140px; border-left: none; color: #001E60; font-weight: 800; font-size: 12px; text-transform: uppercase; letter-spacing: 0.04em; vertical-align: middle; }"
    ".cmp-table td { padding: 10px 14px; border-bottom: 1px solid #EEF3FA; border-left: 1px solid #EEF3FA; color: #1F2937; vertical-align: middle; }"
    ".cmp-table td:first-child { border-left: none; font-weight: 700; color: #4B5563; background: #FAFBFD; font-size: 12px; }"
    ".cmp-table tr:last-child td { border-bottom: none; }"
    ".cmp-prod-img { width: 82px; height: 58px; border-radius: 10px; object-fit: cover; margin-bottom: 6px; border: 1px solid #E5E7EB; }"
    ".cmp-prod-title { font-size: 13.5px; font-weight: 800; color: #001E60; line-height: 1.25; }"
    ".cmp-brand-sub { font-size: 11.5px; font-weight: 700; color: #0053E2; margin-top: 2px; }"
    ".cmp-badge-win { display: inline-block; background: #FFC220; color: #001E60; font-size: 10.5px; font-weight: 800; padding: 2px 8px; border-radius: 999px; margin-bottom: 5px; }"
    ".cmp-price { font-size: 16px; font-weight: 900; color: #111827; }"
    ".ops-table { width: 100%; border-collapse: collapse; background: #FFFFFF; border: 1px solid #DCE7F7; border-radius: 12px; overflow: hidden; font-size: 13px; margin-bottom: 10px; }"
    ".ops-table th { background: #F0F5FF; color: #001E60; font-weight: 800; font-size: 11.5px; text-transform: uppercase; letter-spacing: 0.03em; padding: 10px 12px; text-align: left; border-bottom: 1.5px solid #D6E4FA; }"
    ".ops-table td { padding: 10px 12px; border-bottom: 1px solid #EEF3FA; vertical-align: middle; color: #1F2937; }"
    ".ops-table tr:last-child td { border-bottom: none; }"
    ".ops-item-cell { display: flex; align-items: center; gap: 10px; }"
    ".ops-thumb { width: 46px; height: 36px; border-radius: 8px; object-fit: cover; border: 1px solid #E5E7EB; flex-shrink: 0; }"
    ".ops-subtotal-bar { background: #F0F5FF; border: 1px solid #C5DCFF; border-radius: 10px; padding: 10px 14px; display: flex; justify-content: space-between; align-items: center; font-weight: 800; color: #001E60; }"
    ".wm-card { background: #FFFFFF; border: 1px solid #DCE7F7; border-radius: 14px; padding: 10px 12px; margin-bottom: 8px; transition: box-shadow 0.15s ease; }"
    ".wm-card:hover { box-shadow: 0 6px 16px rgba(0, 83, 226, 0.09); }"
    ".wm-card-top { display: flex; gap: 11px; align-items: center; }"
    ".wm-thumb { width: 92px; height: 70px; border-radius: 10px; object-fit: cover; flex-shrink: 0; border: 1px solid #E5E7EB; }"
    ".wm-pname { font-size: 13.5px; font-weight: 800; color: #001E60; line-height: 1.25; }"
    ".wm-pprice { font-size: 15.5px; font-weight: 900; color: #111827; margin-top: 2px; }"
    ".wm-pmeta { font-size: 11.5px; color: #4B5563; margin-top: 2px; }"
    ".wm-avail-ok { color: #065F46; background: #ECFDF5; border: 1px solid #A7F3D0; padding: 1px 7px; border-radius: 999px; font-size: 11px; font-weight: 700; }"
    ".wm-avail-low { color: #92400E; background: #FFFBEB; border: 1px solid #FDE68A; padding: 1px 7px; border-radius: 999px; font-size: 11px; font-weight: 700; }"
    ".wm-avail-out { color: #991B1B; background: #FEF2F2; border: 1px solid #FECACA; padding: 1px 7px; border-radius: 999px; font-size: 11px; font-weight: 700; }"
    ".wm-chip { background: #EBF3FF; color: #001E60; border: 1px solid #C5DCFF; padding: 3px 9px; border-radius: 999px; font-size: 11px; font-weight: 700; display: inline-block; margin-right: 5px; margin-bottom: 5px; }"
    ".wm-user { background: #001E60; color: #FFFFFF; border-radius: 12px 12px 4px 12px; padding: 9px 13px; margin: 7px 0; font-size: 13.5px; }"
    ".wm-bot { background: #F4F8FD; border: 1px solid #D6E4FA; border-left: 3px solid #0053E2; border-radius: 12px 12px 12px 4px; padding: 9px 13px; margin: 7px 0 4px 0; font-size: 13px; }"
    "div.stButton > button { min-height: 34px !important; border-radius: 999px !important; font-size: 12px !important; font-weight: 700 !important; border: 1.5px solid #0053E2 !important; background: #FFFFFF !important; color: #0053E2 !important; }"
    "div.stButton > button:hover { background: #EBF3FF !important; color: #001E60 !important; }"
    "div.stButton > button[kind='primary'] { background: #0053E2 !important; color: #FFFFFF !important; border-color: #0053E2 !important; }"
    "div.stButton > button[kind='primary']:hover { background: #003FB0 !important; border-color: #003FB0 !important; }"
    "</style>",
    unsafe_allow_html=True,
)

online, state = fetch_customer_state(active_cid)
orders = state.get("orders", [])
products = state.get("products", [])
cart = state.get("customer_cart", [])
escalations = state.get("escalations", [])

cart_qty_total = sum(int(float(item.get("qty", 1) or 1)) for item in cart)
cart_total = sum(
    float(item.get("qty", 1) or 1) * float(item.get("unit_price_inr", 0) or 0)
    for item in cart
)

status_tag = (
    "<span class='wm-live-tag'>★ CrewAI Live</span>"
    if online
    else "<span class='wm-local-tag'>● Local Excel</span>"
)

topbar_html = (
    "<div class='wm-topbar'>"
    "<div class='wm-topbar-left'>"
    "<span class='wm-spark' aria-hidden='true'>✳</span>"
    f"<div class='wm-fulfillment-pill'><strong>{html.escape(PRIMARY_SHOPPER['name'])} ({active_cid})</strong><br/><span>{html.escape(PRIMARY_SHOPPER['hub'])} · {len(products)} items</span></div>"
    "</div>"
    f"<div class='wm-topbar-right'>{status_tag}<span>🛒 {cart_qty_total} · ₹{cart_total:,.0f}</span><span>🎫 {len(escalations)}</span></div>"
    "</div>"
    "<div class='wm-subnav'>"
    "<span>Departments: Electronics · Peripherals · VR &amp; XR Gear · Home &amp; Kitchen · Office &amp; Desk · Audio · Storage &amp; Power</span>"
    "<span>Fast Delivery · 7-Day Returns · Priority Email Escalation</span>"
    "</div>"
)
st.markdown(topbar_html, unsafe_allow_html=True)

hero_items_html = "".join(
    f"<div class='wm-hero-card'>"
    f"<img src='{hc['img']}' alt='{html.escape(hc['title'])}' />"
    f"<div class='wm-hero-tint' style=\"background:{hc['tint']};\"></div>"
    f"<div class='wm-hero-overlay'>"
    f"<div><div class='wm-hero-kicker'>{html.escape(hc['kicker'])}</div><div class='wm-hero-title'>{html.escape(hc['title'])}</div></div>"
    f"<span class='wm-hero-cta'>{html.escape(hc['cta'])}</span>"
    f"</div></div>"
    for hc in HERO_CREATIVES
)
st.markdown(f"<div class='wm-hero-grid'>{hero_items_html}</div>", unsafe_allow_html=True)

# Compact Action Strip (Single Shopper Summary + Compare Trigger + CrewAI Drawer Toggle)
ctl_left, ctl_mid, ctl_right = st.columns([1.8, 0.9, 1.0], vertical_alignment="center")
with ctl_left:
    st.caption(
        f"Shopper: **{PRIMARY_SHOPPER['name']}** (`{active_cid}`) · Orders: **{len(orders)}** · Cart: **₹{cart_total:,.2f}** · Escalations: **{len(escalations)}**"
    )
with ctl_mid:
    cmp_btn_label = "Hide Compare" if st.session_state["show_compare"] else "Compare Items"
    if st.button(cmp_btn_label, key="top_cmp_toggle", use_container_width=True):
        st.session_state["show_compare"] = not st.session_state["show_compare"]
        st.rerun()
with ctl_right:
    st.button(
        "✳️ Open CrewAI Chat" if not st.session_state["chat_open"] else "✳️ Hide CrewAI Chat",
        type="primary",
        use_container_width=True,
        on_click=_toggle_chat_drawer,
    )

# Circular Photographic Category Strip
cats_all = ["All"] + sorted({str(p.get("category", "General")).strip() or "General" for p in products})
cur_selected_cat = st.session_state.get("home_cat", "All")
cat_strip_cols = st.columns(len(cats_all))
for idx, c_name in enumerate(cats_all):
    with cat_strip_cols[idx]:
        photo_url = _get_realistic_photo(c_name, c_name, variant=idx)
        active_ring = " wm-cat-photo-active" if c_name == cur_selected_cat else ""
        st.markdown(
            f"<div class='wm-cat-tile'><img class='wm-cat-photo{active_ring}' src='{photo_url}' alt='{html.escape(c_name)}' /></div>",
            unsafe_allow_html=True,
        )
        st.button(
            c_name,
            key=f"strip_cat_{idx}",
            use_container_width=True,
            on_click=_select_category,
            args=(c_name,),
        )

st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

if st.session_state["chat_open"]:
    home_col, bot_col = st.columns([1.55, 1.05], gap="large")
else:
    home_col = st.container()
    bot_col = None

with home_col:
    # 1. On-Demand Comparison Table (Shown ONLY after clicking Compare)
    if st.session_state["show_compare"]:
        with st.container(border=True):
            cmp_hdr_l, cmp_hdr_r = st.columns([2.2, 1.2], vertical_alignment="center")
            with cmp_hdr_l:
                st.markdown("### Side-by-Side Comparison")
            with cmp_hdr_r:
                mode_choice = st.radio(
                    "Comparison Mode",
                    options=["Same Item · Multi-Brand", "Different Items"],
                    index=0 if st.session_state.get("compare_mode") == "Same Item · Multi-Brand" else 1,
                    horizontal=True,
                    label_visibility="collapsed",
                )
                st.session_state["compare_mode"] = mode_choice

            all_names = [str(p.get("item_name", "")) for p in products]
            quest_matches = [n for n in all_names if "quest" in n.lower()]
            default_focus = st.session_state.get("focus_compare_item") or (
                quest_matches[0] if quest_matches else (all_names[0] if all_names else "")
            )
            if default_focus not in all_names and all_names:
                default_focus = all_names[0]

            if st.session_state["compare_mode"] == "Same Item · Multi-Brand":
                selected_single = st.selectbox(
                    "Select an item (such as Meta Quest) to compare across different brands/sellers",
                    options=all_names,
                    index=all_names.index(default_focus) if default_focus in all_names else 0,
                    key="same_item_selector",
                )
                base_prod = next((p for p in products if str(p.get("item_name", "")) == selected_single), {})
                offers = _build_multi_brand_offers(base_prod)
                min_p = min(o["price"] for o in offers)
                max_r = max(float(o["rating"]) for o in offers)

                h_cells = ["<th>Attribute</th>"]
                p_cells = ["<td>Brand Price</td>"]
                a_cells = ["<td>Availability</td>"]
                r_cells = ["<td>Rating</td>"]
                e_cells = ["<td>Delivery ETA</td>"]
                w_cells = ["<td>Warranty</td>"]

                for o in offers:
                    badge = ""
                    if o["price"] == min_p:
                        badge = "<div class='cmp-badge-win'>★ Lowest Brand Price</div>"
                    elif float(o["rating"]) == max_r:
                        badge = "<div class='cmp-badge-win'>★ Highest Rated</div>"
                    av_cls = "wm-avail-ok" if o["availability"] == "In Stock" else ("wm-avail-low" if o["availability"] == "Low Stock" else "wm-avail-out")
                    h_cells.append(
                        f"<th>{badge}<br/><img class='cmp-prod-img' src='{o['img']}' alt='{html.escape(o['brand'])}' />"
                        f"<div class='cmp-prod-title'>{html.escape(o['item_name'])}</div>"
                        f"<div class='cmp-brand-sub'>{html.escape(o['brand'])}</div></th>"
                    )
                    p_cells.append(f"<td><span class='cmp-price'>₹{o['price']:,.0f}</span></td>")
                    a_cells.append(f"<td><span class='{av_cls}'>{html.escape(o['availability'])}</span> ({o['stock']} left)</td>")
                    r_cells.append(f"<td><strong>{html.escape(o['rating'])} ★</strong></td>")
                    e_cells.append(f"<td>🚚 <strong>{html.escape(o['eta'])}</strong></td>")
                    w_cells.append(f"<td>{html.escape(o['warranty'])}</td>")

                st.markdown(
                    "<div class='cmp-wrap'><table class='cmp-table'>"
                    f"<thead><tr>{''.join(h_cells)}</tr></thead>"
                    f"<tbody><tr>{''.join(p_cells)}</tr><tr>{''.join(a_cells)}</tr><tr>{''.join(r_cells)}</tr><tr>{''.join(e_cells)}</tr><tr>{''.join(w_cells)}</tr></tbody>"
                    "</table></div>",
                    unsafe_allow_html=True,
                )

                b_cols = st.columns(len(offers))
                for idx, o in enumerate(offers):
                    with b_cols[idx]:
                        if st.button(f"+ Add ({o['brand'].split()[0]})", key=f"brand_add_{idx}", use_container_width=True):
                            append_to_cart_excel(active_cid, f"{o['item_name']} ({o['brand']})", 1, o["price"])
                            st.rerun()
            else:
                default_multi = [n for n in ([default_focus] + quest_matches + all_names[:2]) if n in all_names][:3]
                cmp_pick = st.multiselect(
                    "Choose up to 4 different items to compare",
                    options=all_names,
                    default=default_multi,
                    max_selections=4,
                    key="diff_item_selector",
                )
                cmp_rows = [p for p in products if str(p.get("item_name", "")) in cmp_pick]
                if cmp_rows:
                    min_price = min(float(r.get("unit_price_inr", 0) or 0) for r in cmp_rows)
                    max_rating = max(float(_clean_field(r.get("rating"), "4.5")) for r in cmp_rows)

                    h_cells = ["<th>Attribute</th>"]
                    p_cells = ["<td>Price</td>"]
                    a_cells = ["<td>Availability</td>"]
                    r_cells = ["<td>Rating</td>"]
                    e_cells = ["<td>Delivery ETA</td>"]
                    c_cells = ["<td>Department</td>"]
                    w_cells = ["<td>Warranty</td>"]

                    for idx, r in enumerate(cmp_rows):
                        nm = _clean_field(r.get("item_name"), "Item")
                        cat = _clean_field(r.get("category"), "General")
                        pr = float(r.get("unit_price_inr", 0) or 0)
                        stk = int(float(r.get("stock", 0) or 0))
                        av = _clean_field(r.get("availability"), "In Stock" if stk > 5 else ("Low Stock" if stk > 0 else "Out of Stock"))
                        rt_str = _clean_field(r.get("rating"), "4.5")
                        eta = _clean_field(r.get("delivery_eta"), "2-3 Days")
                        warr = _clean_field(r.get("warranty"), "1-Year Warranty")
                        p_img = _get_realistic_photo(nm, cat, variant=idx)

                        badge = ""
                        if pr == min_price and len(cmp_rows) > 1:
                            badge = "<div class='cmp-badge-win'>★ Best Value</div>"
                        elif float(rt_str) == max_rating and len(cmp_rows) > 1:
                            badge = "<div class='cmp-badge-win'>★ Top Rated</div>"
                        av_cls = "wm-avail-ok" if av == "In Stock" else ("wm-avail-low" if av == "Low Stock" else "wm-avail-out")

                        h_cells.append(
                            f"<th>{badge}<br/><img class='cmp-prod-img' src='{p_img}' alt='{html.escape(nm)}' />"
                            f"<div class='cmp-prod-title'>{html.escape(nm)}</div></th>"
                        )
                        p_cells.append(f"<td><span class='cmp-price'>₹{pr:,.0f}</span></td>")
                        a_cells.append(f"<td><span class='{av_cls}'>{html.escape(av)}</span> ({stk} left)</td>")
                        r_cells.append(f"<td><strong>{html.escape(rt_str)} ★</strong></td>")
                        e_cells.append(f"<td>🚚 <strong>{html.escape(eta)}</strong></td>")
                        c_cells.append(f"<td>{html.escape(cat)}</td>")
                        w_cells.append(f"<td>{html.escape(warr)}</td>")

                    st.markdown(
                        "<div class='cmp-wrap'><table class='cmp-table'>"
                        f"<thead><tr>{''.join(h_cells)}</tr></thead>"
                        f"<tbody><tr>{''.join(p_cells)}</tr><tr>{''.join(a_cells)}</tr><tr>{''.join(r_cells)}</tr><tr>{''.join(e_cells)}</tr><tr>{''.join(c_cells)}</tr><tr>{''.join(w_cells)}</tr></tbody>"
                        "</table></div>",
                        unsafe_allow_html=True,
                    )

                    act_cols = st.columns(len(cmp_rows))
                    for idx, r in enumerate(cmp_rows):
                        nm = _clean_field(r.get("item_name"), "Item")
                        pr = float(r.get("unit_price_inr", 0) or 0)
                        stk = int(float(r.get("stock", 0) or 0))
                        with act_cols[idx]:
                            if st.button(f"+ Add {nm[:15]}", key=f"cmp_add_{idx}", use_container_width=True, disabled=stk <= 0):
                                append_to_cart_excel(active_cid, nm, 1, pr)
                                st.rerun()

    # 2. All Products Grid
    with st.container(border=True):
        st.markdown("### All Products & Availability")

        f_cat, f_avail, f_search = st.columns([1.1, 1.0, 1.4])
        with f_cat:
            st.selectbox("Category", options=cats_all, key="home_cat")
        with f_avail:
            sel_avail = st.selectbox("Availability", options=["All", "In Stock", "Low Stock", "Out of Stock"], key="home_avail")
        with f_search:
            search_q = st.text_input("Search products", placeholder="Search Meta Quest, mouse, SSD, lamp...", key="home_search")

        cur_cat = st.session_state.get("home_cat", "All")
        filtered = products
        if cur_cat != "All":
            filtered = [p for p in filtered if (str(p.get("category", "General")).strip() or "General") == cur_cat]
        if sel_avail != "All":
            filtered = [p for p in filtered if str(p.get("availability", "In Stock")) == sel_avail]
        if search_q and search_q.strip():
            sq = search_q.strip().lower()
            filtered = [
                p for p in filtered
                if sq in str(p.get("item_name", "")).lower() or sq in str(p.get("category", "")).lower()
            ]

        st.caption(f"Showing {len(filtered)} of {len(products)} products")

        page_size = 12
        total_pages = max(1, (len(filtered) + page_size - 1) // page_size)
        page_num = st.number_input("Catalog Page", min_value=1, max_value=total_pages, value=1, step=1, key="cat_page")
        start_i = (int(page_num) - 1) * page_size
        page_items = filtered[start_i : start_i + page_size]

        for row_start in range(0, len(page_items), 3):
            grid_cols = st.columns(3, gap="medium")
            for offset in range(3):
                if row_start + offset >= len(page_items):
                    break
                prod = page_items[row_start + offset]
                pname = _clean_field(prod.get("item_name"), "Item")
                pcat = _clean_field(prod.get("category"), "General")
                pprice = float(prod.get("unit_price_inr", 0) or 0)
                pstock = int(float(prod.get("stock", 0) or 0))
                pavail = _clean_field(prod.get("availability"), "In Stock" if pstock > 0 else "Out of Stock")
                prating = _clean_field(prod.get("rating"), "4.5")
                peta = _clean_field(prod.get("delivery_eta"), "2-3 Days")
                pwarr = _clean_field(prod.get("warranty"), "1-Year Warranty")
                img_src = _get_realistic_photo(pname, pcat, variant=start_i + row_start + offset)

                badge_cls = (
                    "wm-avail-ok" if pavail == "In Stock" else ("wm-avail-low" if pavail == "Low Stock" else "wm-avail-out")
                )

                with grid_cols[offset]:
                    card_html = (
                        "<div class='wm-card'><div class='wm-card-top'>"
                        f"<img class='wm-thumb' src='{img_src}' alt='{html.escape(pname)}' />"
                        "<div>"
                        f"<div class='wm-pname'>{html.escape(pname)}</div>"
                        f"<div class='wm-pprice'>₹{pprice:,.0f}</div>"
                        f"<div class='wm-pmeta'><span class='{badge_cls}'>{html.escape(pavail)}</span> · {pstock} left · {html.escape(prating)}★</div>"
                        f"<div class='wm-pmeta'>{html.escape(pcat)} · ETA {html.escape(peta)} · {html.escape(pwarr)}</div>"
                        "</div></div></div>"
                    )
                    st.markdown(card_html, unsafe_allow_html=True)
                    b1, b2 = st.columns(2)
                    with b1:
                        st.button(
                            "Add in Chat",
                            key=f"add_btn_{start_i + row_start + offset}",
                            use_container_width=True,
                            disabled=pstock <= 0,
                            on_click=_set_chat_text,
                            args=(f"Add '{pname}' (qty 1, ₹{pprice:,.0f}) to my cart.",),
                        )
                    with b2:
                        if st.button(
                            "Compare",
                            key=f"cmp_btn_{start_i + row_start + offset}",
                            use_container_width=True,
                        ):
                            _open_compare_for_product(pname, same_item_multi_brand=True)
                            st.rerun()

    # 3. Cart, Orders & Escalations Tables
    with st.container(border=True):
        t_cart, t_ord, t_esc = st.tabs([
            f"🛒 Cart ({len(cart)})",
            f"📦 Orders ({len(orders)})",
            f"🎫 Escalations ({len(escalations)})",
        ])

        with t_cart:
            if cart:
                table_rows_html = []
                for idx, item in enumerate(cart):
                    nm = _clean_field(item.get("item_name"), "Item")
                    q = int(float(item.get("qty", 1) or 1))
                    pr = float(item.get("unit_price_inr", 0) or 0)
                    line_sub = q * pr
                    upd = _clean_field(item.get("updated_at"), "Just now")
                    thumb = _get_realistic_photo(nm, "", variant=idx)
                    table_rows_html.append(
                        f"<tr>"
                        f"<td><div class='ops-item-cell'><img class='ops-thumb' src='{thumb}' alt='{html.escape(nm)}'/>"
                        f"<div><strong style='color:#001E60;'>{html.escape(nm)}</strong><br/>"
                        f"<span style='font-size:11px;color:#6B7280;'>Updated: {html.escape(upd)}</span></div></div></td>"
                        f"<td>₹{pr:,.0f}</td>"
                        f"<td><span class='wm-chip'>Qty: {q}</span></td>"
                        f"<td><strong>₹{line_sub:,.0f}</strong></td>"
                        f"</tr>"
                    )

                st.markdown(
                    "<table class='ops-table'>"
                    "<thead><tr><th>Product</th><th>Unit Price</th><th>Quantity</th><th>Line Total</th></tr></thead>"
                    f"<tbody>{''.join(table_rows_html)}</tbody>"
                    "</table>",
                    unsafe_allow_html=True,
                )

                for idx, item in enumerate(cart):
                    nm = _clean_field(item.get("item_name"), "Item")
                    q = int(float(item.get("qty", 1) or 1))
                    c_lbl, c_dec, c_inc, c_rm = st.columns([2.6, 0.6, 0.6, 0.9], vertical_alignment="center")
                    c_lbl.caption(f"**{nm}** · Currently {q} in cart")
                    if c_dec.button("−1", key=f"dec_row_{active_cid}_{idx}", use_container_width=True):
                        update_cart_row_qty(active_cid, idx, -1)
                        st.rerun()
                    if c_inc.button("+1", key=f"inc_row_{active_cid}_{idx}", use_container_width=True):
                        update_cart_row_qty(active_cid, idx, 1)
                        st.rerun()
                    if c_rm.button("Remove", key=f"rm_row_{active_cid}_{idx}", use_container_width=True):
                        remove_cart_row(active_cid, idx)
                        st.rerun()

                st.markdown(
                    f"<div class='ops-subtotal-bar'>"
                    f"<span>Total Items: {cart_qty_total}</span>"
                    f"<span>Cart Subtotal: ₹{cart_total:,.2f}</span>"
                    f"</div>",
                    unsafe_allow_html=True,
                )
            else:
                st.info("Your cart is empty. Click 'Add in Chat' on any product card or use the CrewAI Assistant.")

        with t_ord:
            if orders:
                ord_rows_html = []
                for idx, o in enumerate(orders):
                    oid = _clean_field(o.get("order_id"), "N/A")
                    oname = _clean_field(o.get("item_name"), "Order Item")
                    ostatus = _clean_field(o.get("status"), "In Transit")
                    ocarrier = _clean_field(o.get("carrier"), "Express Partner")
                    oeta = _clean_field(o.get("eta"), "2-3 Days")
                    thumb = _get_realistic_photo(oname, "", variant=idx)
                    st_low = ostatus.lower()
                    pill_cls = "wm-avail-out" if "delay" in st_low else ("wm-avail-ok" if "deliver" in st_low else "wm-avail-low")
                    ord_rows_html.append(
                        f"<tr>"
                        f"<td><strong>{html.escape(oid)}</strong></td>"
                        f"<td><div class='ops-item-cell'><img class='ops-thumb' src='{thumb}' alt='{html.escape(oname)}'/>"
                        f"<strong>{html.escape(oname)}</strong></div></td>"
                        f"<td><span class='{pill_cls}'>{html.escape(ostatus)}</span></td>"
                        f"<td>{html.escape(ocarrier)}</td>"
                        f"<td><strong>{html.escape(oeta)}</strong></td>"
                        f"</tr>"
                    )
                st.markdown(
                    "<table class='ops-table'>"
                    "<thead><tr><th>Order ID</th><th>Item</th><th>Status</th><th>Carrier</th><th>ETA</th></tr></thead>"
                    f"<tbody>{''.join(ord_rows_html)}</tbody>"
                    "</table>",
                    unsafe_allow_html=True,
                )
            else:
                st.info("No orders found for this customer.")

        with t_esc:
            if escalations:
                esc_rows_html = []
                for e in reversed(escalations):
                    tid = _clean_field(e.get("ticket_id"), "ESC-N/A")
                    oid = _clean_field(e.get("order_id"), "GENERAL")
                    estatus = _clean_field(e.get("status"), "Escalated - Priority Support")
                    created = _clean_field(e.get("created_at"), "Recent")
                    reason = _clean_field(e.get("reason"), "Customer support escalation.")
                    short_reason = reason if len(reason) <= 78 else reason[:75] + "..."
                    esc_rows_html.append(
                        f"<tr>"
                        f"<td><strong style='color:#001E60;'>{html.escape(tid)}</strong></td>"
                        f"<td><strong>{html.escape(oid)}</strong></td>"
                        f"<td><span class='wm-avail-low'>{html.escape(estatus)}</span></td>"
                        f"<td>{html.escape(short_reason)}</td>"
                        f"<td style='font-size:11.5px;color:#4B5563;'>{html.escape(created)}</td>"
                        f"</tr>"
                    )
                st.markdown(
                    "<table class='ops-table'>"
                    "<thead><tr><th>Ticket ID</th><th>Order</th><th>Priority Status</th><th>Issue Summary</th><th>Logged At</th></tr></thead>"
                    f"<tbody>{''.join(esc_rows_html)}</tbody>"
                    "</table>",
                    unsafe_allow_html=True,
                )
            else:
                st.info("No priority escalations logged for this customer.")

if bot_col is not None:
    with bot_col:
        with st.container(border=True):
            st.markdown("### ✳️ CartPulse CrewAI Assistant")
            st.caption("Browse items, single/multi add & remove, brand/product compare, order ETA, FAQ RAG, and email escalation.")

            chip_grid = st.columns(3)
            for idx, (lbl, prompt_txt) in enumerate(QUICK_CHAT_CHIPS):
                with chip_grid[idx % 3]:
                    st.button(lbl, key=f"qchip_{idx}", use_container_width=True, on_click=_set_chat_text, args=(prompt_txt,))

            msg_in = st.text_area(
                "Chat with CrewAI",
                key="chat_box",
                height=88,
                placeholder="Search Meta Quest or mouses, add/remove items, compare brands, check ETA/FAQ, or escalate via mail...",
            )
            cats_prev = detect_chat_categories(msg_in)
            st.markdown("".join(f"<span class='wm-chip'>{html.escape(c)}</span>" for c in cats_prev), unsafe_allow_html=True)

            s_col, c_col = st.columns([2.0, 1.0])
            with s_col:
                go_btn = st.button("Send to CrewAI", type="primary", use_container_width=True)
            with c_col:
                if st.button("Clear", key="clr_chat_btn", use_container_width=True):
                    st.session_state["chat_history"] = []
                    st.rerun()

            if go_btn:
                if not msg_in.strip():
                    st.warning("Type a message first.")
                else:
                    with st.spinner("Running CrewAI specialists..."):
                        dispatch_chat(active_cid, msg_in.strip(), online, products, orders)
                        st.rerun()

            for turn in reversed(st.session_state["chat_history"]):
                st.markdown(f"<div class='wm-user'><strong>You:</strong> {html.escape(turn['user'])}</div>", unsafe_allow_html=True)
                badges = "".join(f"<span class='wm-chip'>{html.escape(c)}</span>" for c in turn.get("categories", []))
                st.markdown(
                    f"<div class='wm-bot'>{badges}<span style='font-size:11px;color:#4B5563;'>{html.escape(turn.get('elapsed', ''))}</span></div>",
                    unsafe_allow_html=True,
                )
                st.markdown(turn["reply"])