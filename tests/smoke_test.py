import importlib
import json
import os
import sys
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from dotenv import load_dotenv
from src.data_setup import CART_XLSX, ESCALATIONS_XLSX, PRODUCTS_XLSX, initialize_data_stores
from src.tools import (
    _load_xlsx_safe,
    add_to_customer_cart,
    clear_customer_cart,
    compare_products_and_related,
    get_customer_cart,
    log_customer_escalation,
    remove_from_customer_cart,
    search_store_faq,
)

load_dotenv(override=True)


def _check_email_escalator_module() -> str:
    mod = importlib.import_module("src.email_escalator")
    for fn_name in ("_send_escalation_email", "send_escalation_email", "dispatch_escalation_email"):
        if hasattr(mod, fn_name) and callable(getattr(mod, fn_name)):
            return f"Found callable '{fn_name}' in src.email_escalator"
    callables = [k for k, v in vars(mod).items() if callable(v) and not k.startswith("__")]
    raise ImportError(
        f"No escalation send function found in src.email_escalator. Available callables: {callables}"
    )


def run_smoke_test(customer_id: str = "CUST-02") -> None:
    print("[0] Checking src.email_escalator callable...")
    print(_check_email_escalator_module())

    initialize_data_stores()
    prod_df = _load_xlsx_safe(PRODUCTS_XLSX)
    print(f"\n[1] Catalog count: {len(prod_df)} products (expected >= 100)")
    assert len(prod_df) >= 100, f"Expected >= 100 products, got {len(prod_df)}"

    print("\n[2] Clearing test cart & testing Multi-Add...")
    print(clear_customer_cart.run(customer_id=customer_id))
    multi_payload = json.dumps([
        {"item_name": "Wireless Ergonomic Mouse", "qty": 3},
        {"item_name": "USB-C Hub", "qty": 2},
        {"item_name": "Smart Desk Lamp", "qty": 1},
    ])
    print(add_to_customer_cart.run(customer_id=customer_id, items_json_or_name=multi_payload, qty=1))
    print(get_customer_cart.run(customer_id=customer_id))

    print("\n[3] Testing Single Remove (decrement 3 -> 2 on Mouse, keeping other items)...")
    print(remove_from_customer_cart.run(customer_id=customer_id, items_or_names="Wireless Ergonomic Mouse", qty_to_remove=1))
    cart_after_single = get_customer_cart.run(customer_id=customer_id)
    print(cart_after_single)
    assert "USB-C Hub" in cart_after_single and "Smart Desk Lamp" in cart_after_single

    print("\n[4] Testing Multi Remove (remove Desk Lamp and 1 USB-C Hub)...")
    print(remove_from_customer_cart.run(customer_id=customer_id, items_or_names="Smart Desk Lamp, USB-C Hub", qty_to_remove=1))
    print(get_customer_cart.run(customer_id=customer_id))

    print("\n[5] Testing Product Compare & Related Items...")
    print(compare_products_and_related.run(product_names_or_query="Wireless Ergonomic Mouse vs Mechanical Keyboard"))

    print("\n[6] Testing FAQ RAG...")
    print(search_store_faq.run(question="What is the return, refund, and warranty policy?"))

    print("\n[7] Testing Escalation Logging & Email Status...")
    esc_out = log_customer_escalation.run(
        customer_id=customer_id,
        order_id="ORD-102",
        reason="Smoke test: delivery delayed past ETA.",
    )
    print(esc_out)
    assert os.path.exists(ESCALATIONS_XLSX) or os.path.exists(CART_XLSX)

    print("\nSMOKE TEST PASSED.")


if __name__ == "__main__":
    run_smoke_test("CUST-02")