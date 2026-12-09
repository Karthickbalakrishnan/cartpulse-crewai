import os
from crewai import Agent, Crew, LLM, Process, Task
from src.tools import (
    add_to_customer_cart,
    clear_customer_cart,
    get_customer_cart,
    log_customer_escalation,
    lookup_order_status,
    remove_from_customer_cart,
    search_store_faq,
)


def _build_llm() -> LLM:
    model = os.getenv("OPENAI_MODEL", "gpt-4o-mini").strip()
    return LLM(model=model, temperature=0.1)


def create_order_agent(llm: LLM) -> Agent:
    return Agent(
        role="Order & Cart Specialist",
        goal="Accurately manage customer cart items (add, remove/decrement one item, clear cart) and check order status/ETAs.",
        backstory=(
            "You handle cart mutations and order tracking for CartPulse. "
            "Always call get_customer_cart before mutating or removing items. "
            "When a user asks to remove one item or a specific quantity, call remove_from_customer_cart with qty_to_remove—never call clear_customer_cart unless the user explicitly asks to clear or empty the entire cart."
        ),
        tools=[
            get_customer_cart,
            add_to_customer_cart,
            remove_from_customer_cart,
            clear_customer_cart,
            lookup_order_status,
        ],
        llm=llm,
        verbose=False,
        allow_delegation=False,
    )


def create_support_agent(llm: LLM) -> Agent:
    return Agent(
        role="Customer Support & Escalation Specialist",
        goal="Answer store policy/FAQ questions accurately and log urgent/frustrated customer escalations with email alerts.",
        backstory=(
            "You handle return, refund, warranty, and delivery policy questions via search_store_faq. "
            "When a customer is frustrated, angry, or asks to escalate an order delay, call log_customer_escalation immediately."
        ),
        tools=[
            search_store_faq,
            log_customer_escalation,
        ],
        llm=llm,
        verbose=False,
        allow_delegation=False,
    )


def run_customer_crew(
    customer_id: str,
    query: str,
    cart_snapshot: str = "",
    recent_history: str = "",
) -> str:
    llm = _build_llm()
    order_agent = create_order_agent(llm)
    support_agent = create_support_agent(llm)

    task = Task(
        description=(
            f"Customer ID: {customer_id}\n"
            f"Current Cart State:\n{cart_snapshot or 'Not provided — call get_customer_cart first.'}\n\n"
            f"Recent Conversation:\n{recent_history or 'None'}\n\n"
            f"Customer Request: {query}\n\n"
            "Instructions:\n"
            "1. For cart add/remove/clear or order status requests, use the Order & Cart Specialist tools.\n"
            "2. If removing 'one item' or a specific quantity, decrement/remove only that item—never wipe the entire cart.\n"
            "3. For policy/FAQ questions, use search_store_faq; for frustration or escalation requests, use log_customer_escalation.\n"
            "4. Return a clear, concise response confirming what action was taken."
        ),
        expected_output="A clear, accurate customer response reflecting any cart, order, FAQ, or escalation tool results.",
        agent=order_agent,
    )

    crew = Crew(
        agents=[order_agent, support_agent],
        tasks=[task],
        process=Process.hierarchical,
        manager_llm=llm,
        verbose=False,
    )
    result = crew.kickoff()
    return str(getattr(result, "raw", result)).strip()