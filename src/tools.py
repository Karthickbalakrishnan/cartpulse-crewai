import json
import math
import os
import re
import smtplib
from datetime import datetime
from email.message import EmailMessage
import pandas as pd
from crewai.tools import tool
from src.data_setup import (
    CART_COLUMNS,
    CART_XLSX,
    ESCALATIONS_XLSX,
    ORDERS_XLSX,
    PRODUCTS_XLSX,
    initialize_data_stores,
)

DATA_DIR = os.path.dirname(CART_XLSX)
FAQ_TXT = os.path.join(DATA_DIR, "faq.txt")
ESCALATIONS_JSON = os.path.join(DATA_DIR, "escalations_log.json")

STOP_WORDS = {
    "show", "me", "the", "in", "on", "at", "to", "for", "of", "a", "an",
    "list", "search", "find", "catalog", "products", "items",
}

PRODUCT_NOUNS = {
    "mouse", "keyboard", "lamp", "monitor", "webcam", "plug", "camera", "clock",
    "projector", "printer", "scanner", "router", "bulb", "fan", "purifier",
    "notepad", "switch", "stand", "riser", "tray", "clicker", "stylus", "arm",
    "mount", "cable", "strap", "visor", "charger", "clip", "battery", "mat",
    "pulleys", "kettle", "grinder", "fryer", "flask", "cooktop", "scale", "pot",
    "light", "mop", "blender", "board", "mug", "diffuser", "rack", "bin",
    "whiteboard", "pen", "footrest", "notebook", "headphones", "earbuds", "mic",
    "speakers", "headset", "mixer", "soundbar", "dongle", "hub", "ssd", "bank",
    "reader", "dock", "pad", "drive", "enclosure", "strip", "station",
}

CATEGORIES_SEED = [
    ("Electronics", ["Smart Desk Lamp", "Portable Monitor", "Webcam HD", "Smart Plug", "Action Camera", "Digital Clock", "Mini Projector", "Label Printer", "Barcode Scanner", "WiFi Router", "Smart Bulb Pack", "Surge Protector", "Desk Fan", "Air Purifier", "E-Ink Notepad", "HDMI Switch"]),
    ("Peripherals", ["Wireless Ergonomic Mouse", "Mechanical Keyboard", "Vertical Trackball Mouse", "Aluminum Mouse Pad", "Wrist Rest Pad", "Numeric Keypad", "Laptop Stand", "Monitor Riser", "Cable Organizer Tray", "Presenter Clicker", "Drawing Stylus Pad", "Quiet Office Mouse", "Split Ergonomic Keyboard", "Dual Monitor Arm", "CPU Under-Desk Mount", "Keycap Puller Kit"]),
    ("VR & XR Gear", ["Meta Quest 3 Link Cable", "VR Halo Strap", "Lens Protector Rings", "Breathable Facial Interface", "Controller Grip Straps", "VR Carrying Hard Case", "MR Passthrough Visor", "Spatial Dock Charger", "AR Glasses Clip", "Headset Battery Pack", "Tracking Sensor Stand", "Microfiber Lens Cloths", "VR Floor Mat", "Tether Ceiling Pulleys", "XR Dev Cable 5m", "Haptic Glove Liner"]),
    ("Home & Kitchen", ["Electric Kettle", "Coffee Grinder", "Air Fryer Compact", "Vacuum Flask", "Induction Cooktop", "Digital Kitchen Scale", "Glass Storage Set", "Herb Planter Pot", "LED Night Light", "Microfiber Mop Kit", "Cordless Hand Blender", "Bamboo Chopping Board", "Tea Infuser Mug", "Aroma Diffuser", "Magnetic Spice Rack", "Step Trash Bin"]),
    ("Office & Desk", ["Magnetic Whiteboard", "Sticky Note Pack", "Gel Pen Set", "Document Tray", "Task Timer Cube", "Fountain Pen", "Desk Calendar", "Ergonomic Footrest", "Pen Cup Holder", "Notebook A5", "Binder Clip Box", "Correction Tape", "Highlighter Set", "Clipboard Folio", "Index Tab Pack", "Cable Velcro Ties"]),
    ("Audio & Wearables", ["Studio Headphones", "Wireless Earbuds", "USB Conference Mic", "Desktop Speakers", "Boom Mic Headset", "Audio Mixer Mini", "TRRS Adapter Cable", "Soundbar Compact", "Clip-On Lavalier Mic", "Acoustic Foam Pack", "Headphone Stand", "Sports Neckband", "DAC Dongle", "XLR Cable 3m", "Ear Cushion Pair", "Podcast Pop Filter"]),
    ("Storage & Power", ["USB-C Hub 7-in-1", "1TB NVMe SSD", "65W GaN Charger", "20000mAh Power Bank", "SD Card Reader", "Braided USB-C Cable", "Thunderbolt Dock", "Magnetic Wireless Pad", "Flash Drive 128GB", "NAS Enclosure 2-Bay", "Car Fast Charger", "Battery Bank Case", "SATA Enclosure", "Power Strip 6-Port", "Charging Station", "USB-A to C Pack"]),
]


def build_hundred_plus_products() -> pd.DataFrame:
    rows = []
    idx = 1
    for cat, items in CATEGORIES_SEED:
        for base_name in items:
            for variant in ("Standard", "Pro"):
                if idx > 112:
                    break
                name = base_name if variant == "Standard" else f"{base_name} Pro"
                price = round((499 + (idx * 87) % 8400) / 10) * 10
                stock = 0 if idx % 19 == 0 else (3 if idx % 7 == 0 else 12 + (idx % 38))
                availability = "Out of Stock" if stock == 0 else ("Low Stock" if stock <= 5 else "In Stock")
                rating = round(3.8 + ((idx * 13) % 12) * 0.1, 1)
                delivery_days = 1 + (idx % 4)
                warranty = "2-Year Warranty" if idx % 2 == 0 else "1-Year Warranty"
                rows.append(
                    {
                        "product_id": f"SKU-{idx:03d}",
                        "item_name": name,
                        "category": cat,
                        "unit_price_inr": float(price),
                        "stock": int(stock),
                        "availability": availability,
                        "rating": min(rating, 5.0),
                        "delivery_eta": f"{delivery_days}-{delivery_days + 1} Days",
                        "warranty": warranty,
                    }
                )
                idx += 1
    return pd.DataFrame(rows)


def _ensure_catalog_100_plus(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty or len(df) < 100:
        seeded = build_hundred_plus_products()
        if not df.empty and "item_name" in df.columns:
            existing_names = set(df["item_name"].astype(str).str.strip().str.lower())
            extra = seeded[~seeded["item_name"].str.lower().isin(existing_names)]
            df = pd.concat([df, extra], ignore_index=True)
        else:
            df = seeded
    if "availability" not in df.columns:
        stks = pd.to_numeric(df.get("stock", 10), errors="coerce").fillna(10)
        df["availability"] = ["Out of Stock" if s <= 0 else ("Low Stock" if s <= 5 else "In Stock") for s in stks]
    if "rating" not in df.columns:
        df["rating"] = 4.4
    if "delivery_eta" not in df.columns:
        df["delivery_eta"] = "2-3 Days"
    return df


def _load_xlsx_safe(path: str, columns: list[str] | None = None) -> pd.DataFrame:
    if not os.path.exists(path):
        initialize_data_stores()
    try:
        df = pd.read_excel(path)
    except Exception:
        initialize_data_stores()
        try:
            df = pd.read_excel(path)
        except Exception:
            df = pd.DataFrame(columns=columns or [])

    if os.path.abspath(path) == os.path.abspath(PRODUCTS_XLSX):
        prev_len = len(df)
        df = _ensure_catalog_100_plus(df)
        if len(df) != prev_len:
            _save_xlsx_safe(df, PRODUCTS_XLSX)

    if columns:
        for col in columns:
            if col not in df.columns:
                df[col] = ""
        df = df[columns]
    return df


def _save_xlsx_safe(df: pd.DataFrame, path: str) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    df.to_excel(path, index=False)


def _normalize_search_tokens(query: str) -> list[str]:
    raw_tokens = re.findall(r"[a-z0-9]+", (query or "").lower())
    cleaned: list[str] = []
    for tok in raw_tokens:
        if tok in STOP_WORDS or len(tok) < 2:
            continue
        if tok in ("mouses", "mice"):
            tok = "mouse"
        elif len(tok) > 4 and tok.endswith("ies"):
            tok = tok[:-3] + "y"
        elif len(tok) > 4 and tok.endswith("s") and not tok.endswith("ss"):
            tok = tok[:-1]
        if tok not in STOP_WORDS and tok not in cleaned:
            cleaned.append(tok)
    return cleaned


def _get_order_context_for_email(customer_id: str, order_id: str) -> dict:
    cid_u = (customer_id or "").strip().upper()
    oid_u = (order_id or "").strip().upper()
    df = _load_xlsx_safe(ORDERS_XLSX)
    if df.empty:
        return {}

    matched = pd.DataFrame()
    if oid_u and oid_u != "GENERAL" and "order_id" in df.columns:
        matched = df[df["order_id"].astype(str).str.strip().str.upper() == oid_u]
    if matched.empty and cid_u and "customer_id" in df.columns:
        matched = df[df["customer_id"].astype(str).str.strip().str.upper() == cid_u]
    if matched.empty:
        return {}

    row = matched.iloc[0]
    return {
        "order_id": str(row.get("order_id", oid_u or "N/A")).strip(),
        "item_name": str(row.get("item_name", "N/A")).strip(),
        "status": str(row.get("status", "Delayed / In Transit")).strip(),
        "carrier": str(row.get("carrier", "Assigned Logistics Partner")).strip(),
        "eta": str(row.get("eta", "Past Due")).strip(),
    }


def _draft_detailed_escalation_email(ticket: dict, order_ctx: dict) -> tuple[str, str]:
    resolved_oid = order_ctx.get("order_id") or ticket.get("order_id") or "GENERAL"
    subject = (
        f"[PRIORITY ESCALATION | {ticket['ticket_id']}] "
        f"Delivery Delay on Order {resolved_oid} (Customer: {ticket['customer_id']})"
    )

    body = (
        f"Dear Customer Care & Logistics Escalation Team,\n\n"
        f"A customer has expressed dissatisfaction regarding a delayed shipment and requested "
        f"immediate priority escalation. Please review the complete case details below and respond "
        f"to the customer on priority.\n\n"
        f"============================================================\n"
        f"1. ESCALATION TICKET SUMMARY\n"
        f"============================================================\n"
        f"- Ticket ID        : {ticket['ticket_id']}\n"
        f"- Priority Level   : HIGH (Customer Dissatisfaction / Delivery Delay)\n"
        f"- Escalation Status: {ticket['status']}\n"
        f"- Logged Timestamp : {ticket['created_at']}\n"
        f"- Customer ID      : {ticket['customer_id']}\n"
        f"- Order ID         : {resolved_oid}\n\n"
        f"============================================================\n"
        f"2. ORDER & SHIPMENT DETAILS\n"
        f"============================================================\n"
        f"- Item(s) Ordered  : {order_ctx.get('item_name', 'Refer to Order Record')}\n"
        f"- Current Status   : {order_ctx.get('status', 'Delayed / Past Promised ETA')}\n"
        f"- Logistics Carrier: {order_ctx.get('carrier', 'Not Specified')}\n"
        f"- Promised ETA     : {order_ctx.get('eta', 'Past Due')}\n\n"
        f"============================================================\n"
        f"3. CUSTOMER COMPLAINT & SENTIMENT\n"
        f"============================================================\n"
        f"The customer is unhappy with the ongoing delivery delay and expects proactive resolution.\n"
        f"Customer Statement:\n"
        f"\"{ticket['reason']}\"\n\n"
        f"============================================================\n"
        f"4. RECOMMENDED CUSTOMER CARE ACTIONS\n"
        f"============================================================\n"
        f"1. Contact {order_ctx.get('carrier', 'the courier partner')} immediately for live hub scan & expedite delivery.\n"
        f"2. Share a revised, guaranteed delivery window with Customer {ticket['customer_id']}.\n"
        f"3. Per Store Delay Policy, offer expedited replacement dispatch or full refund if delivery cannot be completed within 24 hours.\n\n"
        f"Regards,\n"
        f"CartPulse Automated Retention & Support Engine\n"
    )
    return subject, body


def _send_escalation_email(ticket: dict) -> tuple[bool, str]:
    smtp_host = (os.getenv("SMTP_HOST") or "smtp.gmail.com").strip()
    smtp_port = int((os.getenv("SMTP_PORT") or "587").strip() or "587")
    smtp_user = (
        os.getenv("GMAIL_SENDER_EMAIL")
        or os.getenv("SMTP_USER")
        or os.getenv("GMAIL_USER")
        or os.getenv("GMAIL_ID")
        or os.getenv("EMAIL_USER")
        or ""
    ).strip()
    smtp_pass = (
        os.getenv("GMAIL_APP_PASSWORD")
        or os.getenv("SMTP_APP_PASSWORD")
        or os.getenv("SMTP_PASSWORD")
        or os.getenv("GMAIL_PASSWORD")
        or os.getenv("EMAIL_PASSWORD")
        or ""
    ).strip().replace(" ", "")
    recipient = (
        os.getenv("SUPPORT_ESCALATION_INBOX")
        or os.getenv("ESCALATION_TO")
        or smtp_user
    ).strip()

    order_ctx = _get_order_context_for_email(ticket.get("customer_id", ""), ticket.get("order_id", ""))
    subject, body = _draft_detailed_escalation_email(ticket, order_ctx)

    if not smtp_user or not smtp_pass or not recipient:
        return False, "Missing GMAIL_SENDER_EMAIL, GMAIL_APP_PASSWORD, or SUPPORT_ESCALATION_INBOX in .env; logged ticket locally."

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = smtp_user
    msg["To"] = recipient
    msg.set_content(body)

    try:
        with smtplib.SMTP(smtp_host, smtp_port, timeout=15) as server:
            server.starttls()
            server.login(smtp_user, smtp_pass)
            server.send_message(msg)
        return True, f"Detailed escalation email sent to {recipient} (Subject: {subject})."
    except Exception as exc:
        return False, f"Email send failed ({exc}); ticket saved locally."


def _match_product_row(prod_df: pd.DataFrame, query_name: str):
    if prod_df.empty or "item_name" not in prod_df.columns or not query_name.strip():
        return None
    q_l = query_name.strip().lower()
    exact = prod_df[prod_df["item_name"].astype(str).str.strip().str.lower() == q_l]
    if not exact.empty:
        return exact.iloc[0]
    contains = prod_df[prod_df["item_name"].astype(str).str.strip().str.lower().str.contains(q_l, regex=False)]
    if not contains.empty:
        return contains.iloc[0]
    tokens = [t for t in re.findall(r"[a-z0-9]+", q_l) if len(t) > 2]
    if not tokens:
        return None
    best_row = None
    best_score = 0
    for _, row in prod_df.iterrows():
        hay = f"{row.get('item_name', '')} {row.get('category', '')}".lower()
        score = sum(1 for tok in tokens if tok in hay)
        if score > best_score:
            best_score = score
            best_row = row
    return best_row if best_score > 0 else None


@tool("Search Catalog Products")
def search_catalog_products(query: str, limit: int = 10) -> str:
    """Search products.xlsx by keyword, category, or attribute (for example 'wireless mouse', 'keyboard', 'VR')."""
    df = _load_xlsx_safe(PRODUCTS_XLSX)
    if df.empty or "item_name" not in df.columns:
        return "Catalog is currently empty."

    tokens = _normalize_search_tokens(query)
    if not tokens:
        sample = [(i, r) for i, (_, r) in enumerate(df.head(max(1, int(limit))).iterrows())]
    else:
        req_nouns = [t for t in tokens if t in PRODUCT_NOUNS]
        scored = []
        for _, row in df.iterrows():
            name = str(row.get("item_name", "") or "")
            cat = str(row.get("category", "") or "")
            pid = str(row.get("product_id", "") or "")
            hay = f"{name} {cat} {pid}".lower()
            hay_norm = re.sub(r"\bmice\b", "mouse", hay)

            if req_nouns and not any(re.search(rf"\b{re.escape(n)}(?:es|s)?\b", hay_norm) for n in req_nouns):
                continue

            exact_hits = sum(1 for tok in tokens if re.search(rf"\b{re.escape(tok)}(?:es|s)?\b", hay_norm))
            sub_hits = sum(1 for tok in tokens if tok in hay_norm)
            if exact_hits > 0 or sub_hits > 0:
                scored.append((exact_hits, sub_hits, row))

        scored.sort(key=lambda x: (x[0], x[1]), reverse=True)
        sample = [(i, item[2]) for i, item in enumerate(scored[: max(1, int(limit))])]

    lines = [f"Matching Catalog Products for '{query}':"]
    count = 0
    for _, r in sample:
        price = float(r.get("unit_price_inr", 0) or 0)
        stock = int(float(r.get("stock", 0) or 0))
        raw_avail = str(r.get("availability", "") or "").strip()
        avail = raw_avail if raw_avail and raw_avail.lower() != "nan" else (
            "Out of Stock" if stock <= 0 else ("Low Stock" if stock <= 5 else "In Stock")
        )
        raw_eta = str(r.get("delivery_eta", "") or "").strip()
        eta = raw_eta if raw_eta and raw_eta.lower() != "nan" else "2-3 Days"
        lines.append(
            f"- {r.get('item_name')} [{r.get('product_id')}] | {r.get('category', 'General')} | "
            f"₹{price:,.0f} | {avail} ({stock} left) | ETA: {eta}"
        )
        count += 1

    return "\n".join(lines) if count else f"No products found matching '{query}'."


@tool("Get Customer Cart")
def get_customer_cart(customer_id: str) -> str:
    """Read current items, quantities, and unit prices in cart.xlsx for a customer_id."""
    df = _load_xlsx_safe(CART_XLSX, CART_COLUMNS)
    cid_u = customer_id.strip().upper()
    cust_df = df[df["customer_id"].astype(str).str.strip().str.upper() == cid_u]
    if cust_df.empty:
        return f"Cart for {cid_u} is empty."

    lines = []
    total = 0.0
    for _, row in cust_df.iterrows():
        qty = int(float(row.get("qty", 1) or 1))
        price = float(row.get("unit_price_inr", 0) or 0)
        subtotal = qty * price
        total += subtotal
        lines.append(f"- {row.get('item_name', 'Item')} | qty: {qty} | unit: ₹{price:,.0f} | subtotal: ₹{subtotal:,.0f}")
    return f"Cart for {cid_u} (Total: ₹{total:,.0f}):\n" + "\n".join(lines)


@tool("Add Or Multi-Add Cart Items")
def add_to_customer_cart(customer_id: str, items_json_or_name: str, qty: int = 1) -> str:
    """
    Add one or multiple products to cart.xlsx.
    Pass either a single product name (with qty) or a JSON list like '[{"item_name":"Mouse","qty":1},{"item_name":"Hub","qty":2}]'.
    """
    cid_u = customer_id.strip().upper()
    prod_df = _load_xlsx_safe(PRODUCTS_XLSX)
    cart_df = _load_xlsx_safe(CART_XLSX, CART_COLUMNS)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    requests_list: list[tuple[str, int]] = []
    raw_str = (items_json_or_name or "").strip()
    if raw_str.startswith("["):
        try:
            parsed = json.loads(raw_str)
            for entry in parsed:
                if isinstance(entry, dict):
                    requests_list.append((str(entry.get("item_name", "")).strip(), max(1, int(entry.get("qty", qty) or 1))))
        except Exception:
            pass
    if not requests_list:
        requests_list.append((raw_str, max(1, int(qty))))

    messages = []
    for req_name, req_qty in requests_list:
        if not req_name:
            continue
        matched = _match_product_row(prod_df, req_name)
        if matched is not None:
            actual_name = str(matched.get("item_name", req_name)).strip()
            price = float(matched.get("unit_price_inr", 0) or 0)
            stock = int(float(matched.get("stock", 999) or 999))
            if stock <= 0:
                messages.append(f"'{actual_name}' is currently Out of Stock.")
                continue
            if stock < req_qty:
                messages.append(f"Only {stock} unit(s) of '{actual_name}' available; added {stock}.")
                req_qty = stock
        else:
            actual_name = req_name
            price = 0.0

        mask = (
            (cart_df["customer_id"].astype(str).str.strip().str.upper() == cid_u)
            & (cart_df["item_name"].astype(str).str.strip().str.lower() == actual_name.lower())
        )
        if mask.any():
            idx = cart_df[mask].index[0]
            new_qty = int(float(cart_df.at[idx, "qty"] or 0)) + req_qty
            cart_df.at[idx, "qty"] = new_qty
            if price > 0:
                cart_df.at[idx, "unit_price_inr"] = price
            cart_df.at[idx, "updated_at"] = now_str
            messages.append(f"Updated '{actual_name}' -> qty {new_qty} (₹{price:,.0f} each).")
        else:
            new_row = {
                "customer_id": cid_u,
                "item_name": actual_name,
                "qty": req_qty,
                "unit_price_inr": price,
                "updated_at": now_str,
            }
            cart_df = pd.concat([cart_df, pd.DataFrame([new_row])], ignore_index=True)
            messages.append(f"Added {req_qty} x '{actual_name}' (₹{price:,.0f} each).")

    _save_xlsx_safe(cart_df, CART_XLSX)
    return "\n".join(messages) if messages else "No items added."


@tool("Single Or Multi Remove Cart Items")
def remove_from_customer_cart(customer_id: str, items_or_names: str = "", qty_to_remove: int = 1) -> str:
    """
    Remove or decrement quantity for ONE or MULTIPLE items in cart.xlsx without wiping unrelated items.
    Supports comma-separated item names or a JSON list of {"item_name": ..., "qty": ...}.
    """
    cid_u = customer_id.strip().upper()
    cart_df = _load_xlsx_safe(CART_XLSX, CART_COLUMNS)
    cid_mask = cart_df["customer_id"].astype(str).str.strip().str.upper() == cid_u
    cust_df = cart_df[cid_mask]
    if cust_df.empty:
        return f"Cart for {cid_u} is already empty."

    targets: list[tuple[str, int]] = []
    raw = (items_or_names or "").strip()
    if raw.startswith("["):
        try:
            for obj in json.loads(raw):
                if isinstance(obj, dict):
                    targets.append((str(obj.get("item_name", "")).strip(), max(1, int(obj.get("qty", qty_to_remove) or 1))))
        except Exception:
            pass
    elif raw:
        parts = [p.strip() for p in re.split(r",|\band\b", raw, flags=re.IGNORECASE) if p.strip()]
        if len(parts) > 1:
            for p in parts:
                targets.append((p, max(1, int(qty_to_remove))))
        else:
            targets.append((raw, max(1, int(qty_to_remove))))
    else:
        last_name = str(cust_df.iloc[-1]["item_name"]).strip()
        targets.append((last_name, max(1, int(qty_to_remove))))

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    notes = []
    for name_q, rem_n in targets:
        cur_cust = cart_df[cart_df["customer_id"].astype(str).str.strip().str.upper() == cid_u]
        if cur_cust.empty:
            break
        hit_idx = None
        for idx, row in cur_cust.iterrows():
            if name_q.lower() in str(row.get("item_name", "")).strip().lower():
                hit_idx = idx
                break
        if hit_idx is None and len(targets) == 1 and name_q.lower() in ("item", "one item", "an item", "it"):
            hit_idx = cur_cust.index[-1]
        if hit_idx is None:
            notes.append(f"'{name_q}' not found in cart.")
            continue

        actual_name = str(cart_df.at[hit_idx, "item_name"]).strip()
        cur_qty = int(float(cart_df.at[hit_idx, "qty"] or 1))
        left_qty = cur_qty - rem_n
        if left_qty > 0:
            cart_df.at[hit_idx, "qty"] = left_qty
            cart_df.at[hit_idx, "updated_at"] = now_str
            notes.append(f"Removed {rem_n} of '{actual_name}' (remaining: {left_qty}).")
        else:
            cart_df = cart_df.drop(index=hit_idx).reset_index(drop=True)
            notes.append(f"Removed '{actual_name}' from cart.")

    _save_xlsx_safe(cart_df, CART_XLSX)
    return "\n".join(notes) if notes else "Cart unchanged."


@tool("Clear Entire Cart")
def clear_customer_cart(customer_id: str) -> str:
    """Delete all items in cart.xlsx for customer_id. Use ONLY when explicitly asked to clear or empty the whole cart."""
    cid_u = customer_id.strip().upper()
    cart_df = _load_xlsx_safe(CART_XLSX, CART_COLUMNS)
    cart_df = cart_df[cart_df["customer_id"].astype(str).str.strip().str.upper() != cid_u].reset_index(drop=True)
    _save_xlsx_safe(cart_df, CART_XLSX)
    return f"Cleared all items from {cid_u}'s cart."


@tool("Compare Products & Related Delivery")
def compare_products_and_related(product_names_or_query: str) -> str:
    """Compare products side by side (price, availability, stock, rating, delivery ETA, warranty) and suggest related items."""
    df = _load_xlsx_safe(PRODUCTS_XLSX)
    if df.empty:
        return "No products available for comparison."

    raw = (product_names_or_query or "").strip()
    candidates = [p.strip() for p in re.split(r"\bvs\.?\b|\bversus\b|,|\band\b", raw, flags=re.IGNORECASE) if p.strip()]
    matched_rows = []
    for c in candidates:
        row = _match_product_row(df, c)
        if row is not None and row.get("product_id") not in {r.get("product_id") for r in matched_rows}:
            matched_rows.append(row)

    if not matched_rows:
        matched_rows = [df.iloc[i] for i in range(min(3, len(df)))]

    lines = ["Product Comparison & Delivery Details:"]
    categories_seen = set()
    for r in matched_rows[:4]:
        cat = str(r.get("category", "General") or "General")
        categories_seen.add(cat)
        price = float(r.get("unit_price_inr", 0) or 0)
        stock = int(float(r.get("stock", 0) or 0))
        raw_avail = str(r.get("availability", "") or "").strip()
        avail = raw_avail if raw_avail and raw_avail.lower() != "nan" else (
            "Out of Stock" if stock <= 0 else ("Low Stock" if stock <= 5 else "In Stock")
        )
        raw_rating = str(r.get("rating", "") or "").strip()
        rating = raw_rating if raw_rating and raw_rating.lower() != "nan" else "4.5"
        raw_eta = str(r.get("delivery_eta", "") or "").strip()
        eta = raw_eta if raw_eta and raw_eta.lower() != "nan" else "2-3 Days"
        warranty = str(r.get("warranty", "Standard Warranty") or "Standard Warranty")

        lines.append(
            f"- {r.get('item_name')} [{r.get('product_id')}] | Category: {cat} | Price: ₹{price:,.0f} | "
            f"Availability: {avail} ({stock} left) | Rating: {rating}★ | Delivery: {eta} | {warranty}"
        )

    related_df = df[df["category"].astype(str).isin(categories_seen)]
    if not related_df.empty:
        matched_ids = {r.get("product_id") for r in matched_rows}
        rel_items = related_df[~related_df["product_id"].isin(matched_ids)].head(4)
        if not rel_items.empty:
            lines.append("Related Products & Delivery:")
            for _, rr in rel_items.iterrows():
                r_stock = int(float(rr.get("stock", 10) or 10))
                r_raw_avail = str(rr.get("availability", "") or "").strip()
                r_avail = r_raw_avail if r_raw_avail and r_raw_avail.lower() != "nan" else (
                    "Out of Stock" if r_stock <= 0 else ("Low Stock" if r_stock <= 5 else "In Stock")
                )
                r_raw_eta = str(rr.get("delivery_eta", "") or "").strip()
                r_eta = r_raw_eta if r_raw_eta and r_raw_eta.lower() != "nan" else "2-3 Days"
                lines.append(
                    f"  * {rr.get('item_name')} — ₹{float(rr.get('unit_price_inr', 0) or 0):,.0f} "
                    f"({r_avail}, ETA {r_eta})"
                )

    return "\n".join(lines)


@tool("Lookup Order Status")
def lookup_order_status(customer_id: str, order_id: str = "") -> str:
    """Check order status, carrier, and ETA from orders.xlsx."""
    df = _load_xlsx_safe(ORDERS_XLSX)
    if df.empty:
        return "No orders found in orders.xlsx."

    if order_id and order_id.strip():
        oid_u = order_id.strip().upper()
        matched = df[df["order_id"].astype(str).str.strip().str.upper() == oid_u]
    else:
        cid_u = customer_id.strip().upper()
        matched = df[df["customer_id"].astype(str).str.strip().str.upper() == cid_u]

    if matched.empty:
        return f"No matching order found for customer '{customer_id}' / order '{order_id}'."

    lines = [
        f"- Order {row.get('order_id', 'N/A')} | Item: {row.get('item_name', 'N/A')} | "
        f"Status: {row.get('status', 'N/A')} | Carrier: {row.get('carrier', 'N/A')} | ETA: {row.get('eta', 'N/A')}"
        for _, row in matched.iterrows()
    ]
    return "\n".join(lines)


@tool("Search Store Policy FAQ (RAG)")
def search_store_faq(question: str) -> str:
    """Retrieve top relevant FAQ/policy passages from data/faq.txt using token-overlap/TF-IDF RAG scoring."""
    default_faq = (
        "Returns & Refunds: Eligible items can be returned within 7 days of delivery in original condition; refunds process within 3-5 business days after inspection.\n\n"
        "Warranty Coverage: Electronics and accessories carry 1-year to 2-year manufacturer warranty against hardware defects.\n\n"
        "Delayed Deliveries & Escalations: Orders delayed past ETA qualify for priority support and direct escalation to our care team."
    )
    if not os.path.exists(FAQ_TXT):
        return default_faq

    with open(FAQ_TXT, "r", encoding="utf-8") as f:
        raw_text = f.read().strip() or default_faq

    chunks = [c.strip() for c in re.split(r"\n\s*\n+", raw_text) if c.strip()]
    q_tokens = set(re.findall(r"[a-z0-9]+", (question or "").lower()))
    if not q_tokens or len(chunks) <= 1:
        return "\n\n".join(chunks[:3])

    scored = []
    for chunk in chunks:
        c_tokens = re.findall(r"[a-z0-9]+", chunk.lower())
        c_set = set(c_tokens)
        overlap = len(q_tokens & c_set)
        norm_score = overlap / math.sqrt(max(1, len(c_set)))
        scored.append((norm_score, overlap, chunk))

    scored.sort(key=lambda x: (x[0], x[1]), reverse=True)
    top_chunks = [item[2] for item in scored[:2] if item[1] > 0]
    return "\n\n".join(top_chunks) if top_chunks else "\n\n".join(chunks[:2])


@tool("Log Customer Escalation & Send Mail")
def log_customer_escalation(customer_id: str, order_id: str, reason: str) -> str:
    """Record a customer escalation ticket to Excel/JSON and send a detailed email alert via SMTP."""
    cid_u = customer_id.strip().upper()
    ticket_id = f"ESC-{datetime.now().strftime('%Y%m%d-%H%M%S')}"
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    record = {
        "ticket_id": ticket_id,
        "customer_id": cid_u,
        "order_id": (order_id or "GENERAL").strip().upper(),
        "reason": reason.strip(),
        "status": "Escalated - Priority Support",
        "created_at": now_str,
    }

    esc_df = _load_xlsx_safe(ESCALATIONS_XLSX)
    esc_df = pd.concat([esc_df, pd.DataFrame([record])], ignore_index=True)
    _save_xlsx_safe(esc_df, ESCALATIONS_XLSX)

    existing_json = []
    if os.path.exists(ESCALATIONS_JSON):
        try:
            with open(ESCALATIONS_JSON, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if isinstance(loaded, list):
                existing_json = loaded
        except Exception:
            existing_json = []
    existing_json.append(record)
    with open(ESCALATIONS_JSON, "w", encoding="utf-8") as f:
        json.dump(existing_json, f, indent=2)

    sent, mail_status = _send_escalation_email(record)
    state_label = "Email Dispatched" if sent else "Logged Locally"
    return f"Escalation {ticket_id} ({state_label}): {mail_status}"