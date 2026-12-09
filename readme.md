# CartPulse — E-Commerce Operations & Retention Engine

CartPulse combines a Streamlit storefront UI (`app.py`), a FastAPI backend (`api.py`), and CrewAI multi-agent workflows (`src/`) to handle catalog discovery, cart management, product comparisons, policy FAQ lookup, order tracking, and priority delivery-delay escalations.

## Repository Structure

```text
.
├── .env.example
├── .gitignore
├── README.md
├── requirements.txt
├── app.py
├── api.py
├── src/
│   ├── __init__.py
│   ├── crew_engine.py
│   ├── data_setup.py
│   ├── email_escalator.py
│   └── tools.py
└── tests/
    └── smoke_test.py