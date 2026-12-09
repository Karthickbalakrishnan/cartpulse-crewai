import os
from fastapi import FastAPI, HTTPException
from pydantic import BaseModel
from crew import run_customer_crew
from data_setup import CART_XLSX, ESCALATIONS_XLSX, ORDERS_XLSX, PRODUCTS_XLSX, initialize_data_stores
from tools import _load_xlsx_safe, get_customer_cart

app = FastAPI(title="CartPulse Multi-Agent API")


class ChatRequest(BaseModel):
    customer_id: str
    query: str
    history: list[dict] | None = None


@app.on_event("startup")
def on_startup() -> None:
    initialize_data_stores()


@app.get("/health")
def health() -> dict:
    return {"status": "ok"}


@app.get("/api/v1/state/{customer_id}")
def get_state(customer_id: str) -> dict:
    cid_u = customer_id.strip().upper()
    products_df = _load_xlsx_safe(PRODUCTS_XLSX)
    orders_df = _load_xlsx_safe(ORDERS_XLSX)
    cart_df = _load_xlsx_safe(CART_XLSX)
    esc_df = _load_xlsx_safe(ESCALATIONS_XLSX)

    cust_orders = (
        orders_df[orders_df["customer_id"].astype(str).str.strip().str.upper() == cid_u]
        if not orders_df.empty and "customer_id" in orders_df.columns
        else orders_df
    )
    cust_cart = (
        cart_df[cart_df["customer_id"].astype(str).str.strip().str.upper() == cid_u]
        if not cart_df.empty and "customer_id" in cart_df.columns
        else cart_df
    )
    cust_esc = (
        esc_df[esc_df["customer_id"].astype(str).str.strip().str.upper() == cid_u]
        if not esc_df.empty and "customer_id" in esc_df.columns
        else esc_df
    )

    return {
        "customer_id": cid_u,
        "products": products_df.fillna("").to_dict(orient="records") if not products_df.empty else [],
        "orders": cust_orders.fillna("").to_dict(orient="records") if not cust_orders.empty else [],
        "customer_cart": cust_cart.fillna("").to_dict(orient="records") if not cust_cart.empty else [],
        "escalations": cust_esc.fillna("").to_dict(orient="records") if not esc_esc.empty else [],
    }


@app.post("/chat")
def chat_endpoint(payload: ChatRequest) -> dict:
    if not payload.query or not payload.query.strip():
        raise HTTPException(status_code=400, detail="Query cannot be empty.")

    cid_u = payload.customer_id.strip().upper()
    cart_snapshot = get_customer_cart.run(customer_id=cid_u)

    recent_lines = []
    for turn in (payload.history or [])[-4:]:
        u_msg = str(turn.get("user", "")).strip()
        b_msg = str(turn.get("reply", "")).strip()
        if u_msg:
            recent_lines.append(f"Customer: {u_msg}")
        if b_msg:
            recent_lines.append(f"Assistant: {b_msg}")
    recent_history = "\n".join(recent_lines)

    try:
        reply = run_customer_crew(
            customer_id=cid_u,
            query=payload.query.strip(),
            cart_snapshot=str(cart_snapshot),
            recent_history=recent_history,
        )
        return {
            "status": "ok",
            "data": {
                "customer_id": cid_u,
                "final_response": reply,
            },
        }
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Crew execution failed: {exc}") from exc