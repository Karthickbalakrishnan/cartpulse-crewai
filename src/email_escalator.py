import os
import smtplib
from email.message import EmailMessage
from typing import Any

import pandas as pd

from src.data_setup import ORDERS_XLSX, initialize_data_stores


def _load_orders_df() -> pd.DataFrame:
    try:
        initialize_data_stores()
        if os.path.exists(ORDERS_XLSX):
            return pd.read_excel(ORDERS_XLSX, engine="openpyxl")
    except Exception:
        pass
    return pd.DataFrame()


def _get_order_context(customer_id: str, order_id: str) -> dict[str, str]:
    cid_u = (customer_id or "").strip().upper()
    oid_u = (order_id or "").strip().upper()
    df = _load_orders_df()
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


def _draft_escalation_email(record: dict[str, Any], order_ctx: dict[str, str]) -> tuple[str, str]:
    ticket_id = str(record.get("ticket_id", "ESC-UNKNOWN")).strip()
    customer_id = str(record.get("customer_id", "CUST-02")).strip().upper()
    resolved_oid = (order_ctx.get("order_id") or str(record.get("order_id", "GENERAL"))).strip().upper()
    status = str(record.get("status", "Escalated - Priority Support")).strip()
    created_at = str(record.get("created_at", "")).strip()
    reason = str(record.get("reason", "Customer requested priority escalation.")).strip()

    subject = (
        f"[PRIORITY ESCALATION | {ticket_id}] "
        f"Order {resolved_oid} (Customer: {customer_id})"
    )

    body = (
        f"Dear Customer Care & Logistics Escalation Team,\n\n"
        f"A priority support escalation ticket has been logged. Please review the details below "
        f"and follow up with the customer promptly.\n\n"
        f"============================================================\n"
        f"1. ESCALATION TICKET SUMMARY\n"
        f"============================================================\n"
        f"- Ticket ID        : {ticket_id}\n"
        f"- Priority Level   : HIGH\n"
        f"- Escalation Status: {status}\n"
        f"- Logged Timestamp : {created_at}\n"
        f"- Customer ID      : {customer_id}\n"
        f"- Order ID         : {resolved_oid}\n\n"
        f"============================================================\n"
        f"2. ORDER & SHIPMENT CONTEXT\n"
        f"============================================================\n"
        f"- Item(s) Ordered  : {order_ctx.get('item_name', 'Refer to Order Record')}\n"
        f"- Current Status   : {order_ctx.get('status', 'Pending / In Transit')}\n"
        f"- Logistics Carrier: {order_ctx.get('carrier', 'Assigned Courier')}\n"
        f"- Promised ETA     : {order_ctx.get('eta', 'Check Order Record')}\n\n"
        f"============================================================\n"
        f"3. CUSTOMER REASON / NOTES\n"
        f"============================================================\n"
        f"\"{reason}\"\n\n"
        f"Regards,\n"
        f"CartPulse Automated Retention & Support Engine\n"
    )
    return subject, body


def send_escalation_email(record: dict[str, Any]) -> tuple[bool, str]:
    """Send a priority escalation email via SMTP and return (sent, status_message)."""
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

    ticket_id = str(record.get("ticket_id", "ESC-UNKNOWN")).strip()
    order_ctx = _get_order_context(
        str(record.get("customer_id", "")),
        str(record.get("order_id", "")),
    )
    subject, body = _draft_escalation_email(record, order_ctx)

    if not smtp_user or not smtp_pass or not recipient:
        return (
            False,
            f"Logged {ticket_id} locally (set GMAIL_SENDER_EMAIL, GMAIL_APP_PASSWORD, and SUPPORT_ESCALATION_INBOX in .env to send email).",
        )

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = smtp_user
    msg["To"] = recipient
    msg.set_content(body)

    try:
        if smtp_port == 465:
            with smtplib.SMTP_SSL(smtp_host, smtp_port, timeout=15) as server:
                server.login(smtp_user, smtp_pass)
                server.send_message(msg)
        else:
            with smtplib.SMTP(smtp_host, smtp_port, timeout=15) as server:
                server.starttls()
                server.login(smtp_user, smtp_pass)
                server.send_message(msg)
        return True, f"Detailed escalation email sent to {recipient} (Subject: {subject})."
    except Exception as exc:
        return False, f"Logged {ticket_id}, but email send failed ({exc})."


_send_escalation_email = send_escalation_email

__all__ = ["send_escalation_email", "_send_escalation_email"]