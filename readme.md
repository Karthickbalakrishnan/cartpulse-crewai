# CartPulse — AI-Powered E-Commerce Operations Platform

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Streamlit](https://img.shields.io/badge/Streamlit-1.40%2B-FF4B4B?logo=streamlit&logoColor=white)](https://streamlit.io/)
[![FastAPI](https://img.shields.io/badge/FastAPI-0.115%2B-009688?logo=fastapi&logoColor=white)](https://fastapi.tiangolo.com/)
[![CrewAI](https://img.shields.io/badge/CrewAI-Multi--Agent-111827)](https://www.crewai.com/)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

CartPulse is a modern e-commerce demonstration platform that combines a responsive Streamlit storefront with a FastAPI backend and a CrewAI multi-agent assistant. It supports product discovery, cart management, order tracking, side-by-side comparisons, FAQ retrieval, and priority email escalation.

> **Repository:** [github.com/Karthickbalakrishnan/cartpulse-crewai](https://github.com/Karthickbalakrishnan/cartpulse-crewai)

---

## Table of Contents

- [Key Features](#key-features)
- [Architecture](#architecture)
- [Technology Stack](#technology-stack)
- [Repository Structure](#repository-structure)
- [Prerequisites](#prerequisites)
- [Installation](#installation)
- [Environment Configuration](#environment-configuration)
- [Running the Application](#running-the-application)
- [API Reference](#api-reference)
- [CrewAI Agents and Tools](#crewai-agents-and-tools)
- [Data and Storage](#data-and-storage)
- [Example Workflows](#example-workflows)
- [Testing](#testing)
- [Troubleshooting](#troubleshooting)
- [Security Considerations](#security-considerations)
- [Roadmap](#roadmap)
- [Contributing](#contributing)
- [License](#license)

---

## Key Features

- **Interactive storefront** with category browsing, search, filters, pagination, and availability indicators.
- **Cart operations** for adding, updating, decrementing, removing, and clearing items.
- **Product comparisons** across multiple brands or different product categories.
- **Order tracking** for customer-specific order status, carrier, and delivery ETA.
- **CrewAI assistant** that routes requests to specialized order and support agents.
- **FAQ and policy retrieval** for returns, refunds, warranties, and delivery policies.
- **Priority escalation logging** with ticket IDs and optional SMTP email delivery.
- **Automatic fallback mode** that continues using local Excel storage if the API or CrewAI is unavailable.
- **Automatic data initialization** for Excel stores and the local FAQ vector database.

---

## Architecture

```text
┌──────────────────────────────┐
│  Streamlit Frontend          │
│  app.py                      │
│                              │
│  • Catalog and cart UI       │
│  • Product comparison        │
│  • Local fallback operations │
└──────────────┬───────────────┘
               │ HTTP
               ▼
┌──────────────────────────────┐
│  FastAPI Backend             │
│  api.py                      │
│                              │
│  GET /health                 │
│  GET /api/v1/state/{id}      │
│  POST /chat                  │
└──────────────┬───────────────┘
               │
               ▼
┌──────────────────────────────┐
│  CrewAI Engine               │
│  src/crew_engine.py          │
│                              │
│  • Order & Cart Specialist   │
│  • Support & Escalation      │
│  • Hierarchical routing      │
└──────────────┬───────────────┘
               │
               ▼
┌──────────────────────────────┐
│  Tools and Local Storage     │
│  src/tools.py                │
│                              │
│  • Excel ledgers             │
│  • ChromaDB FAQ data         │
│  • SMTP email escalation     │
└──────────────────────────────┘
```

If FastAPI or CrewAI is unavailable, the Streamlit application can process many common requests locally and synchronize with the Excel-based state stores.

---

## Technology Stack

| Area | Technology |
|---|---|
| Frontend | Streamlit |
| API | FastAPI, Pydantic, Uvicorn |
| AI Orchestration | CrewAI |
| Language Model | OpenAI-compatible CrewAI LLM configuration |
| Data Processing | Pandas, OpenPyXL |
| Vector Storage | ChromaDB |
| Email | Python `smtplib`, `EmailMessage` |
| HTTP | Requests |
| Configuration | python-dotenv |
| Storage | Excel (`.xlsx`) and JSON |
| Language | Python |

---

## Repository Structure

```text
cartpulse-crewai/
├── app.py                 # Streamlit storefront and chat interface
├── api.py                 # FastAPI application and REST endpoints
├── requirements.txt       # Python dependencies
├── LICENSE
├── readme.md
├── src/
│   ├── crew_engine.py     # CrewAI agents and hierarchical crew
│   ├── data_setup.py      # Data initialization and seed records
│   ├── tools.py           # Catalog, cart, order, FAQ, and escalation tools
│   └── email_escalator.py # Standalone SMTP escalation helpers
└── tests/
    └── smoke_test.py      # End-to-end smoke test for core tools
```

The application creates a local `data/` directory at runtime containing Excel ledgers and FAQ vector-store files.

---

## Prerequisites

- Python **3.10 or newer**
- `pip` or another Python package manager
- OpenAI API credentials for live CrewAI responses
- SMTP credentials, only if email escalation is required
- Git

Optional:

- Virtual environment support (`venv` or `conda`)
- A modern browser for the Streamlit interface

---

## Installation

### 1. Clone the repository

```bash
git clone https://github.com/Karthickbalakrishnan/cartpulse-crewai.git
cd cartpulse-crewai
```

### 2. Create and activate a virtual environment

#### macOS/Linux

```bash
python3 -m venv .venv
source .venv/bin/activate
```

#### Windows

```powershell
python -m venv .venv
.venv\Scripts\activate
```

### 3. Install dependencies

```bash
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

### 4. Initialize configuration

Create a `.env` file in the repository root.

```bash
# macOS/Linux
cp .env.example .env
```

On Windows, copy `.env.example` to `.env` manually if the file is available in your checkout.

---

## Environment Configuration

The following variables are supported:

```dotenv
# Required for live CrewAI responses
OPENAI_API_KEY=your-openai-api-key
OPENAI_MODEL=gpt-4o-mini

# Optional SMTP configuration
SMTP_HOST=smtp.gmail.com
SMTP_PORT=587
GMAIL_SENDER_EMAIL=sender@example.com
GMAIL_APP_PASSWORD=your-app-password
SUPPORT_ESCALATION_INBOX=support@example.com
```

Alternative SMTP variable names accepted by the code include:

- `SMTP_USER`, `GMAIL_USER`, `GMAIL_ID`, or `EMAIL_USER`
- `SMTP_APP_PASSWORD`, `SMTP_PASSWORD`, `GMAIL_PASSWORD`, or `EMAIL_PASSWORD`
- `ESCALATION_TO`

### OpenAI

Set `OPENAI_API_KEY` to enable the CrewAI live backend. `OPENAI_MODEL` defaults to `gpt-4o-mini`.

### Gmail / SMTP

For Gmail:

1. Enable 2-factor authentication on the sender account.
2. Create a Google App Password.
3. Set the app password as `GMAIL_APP_PASSWORD`.
4. Set `SUPPORT_ESCALATION_INBOX` to the support team inbox.

If SMTP settings are missing or sending fails, CartPulse records the escalation locally instead of crashing.

> **Security:** Never commit `.env`, API keys, app passwords, or real customer data to Git.

---

## Running the Application

The full application uses two terminals.

### Terminal 1: Start the FastAPI backend

```bash
uvicorn api:app --reload --host 127.0.0.1 --port 8000
```

API documentation:

- Swagger UI: http://127.0.0.1:8000/docs
- ReDoc: http://127.0.0.1:8000/redoc
- Health check: http://127.0.0.1:8000/health

### Terminal 2: Start the Streamlit frontend

```bash
streamlit run app.py
```

Open the URL shown by Streamlit, normally:

- http://localhost:8501

The frontend automatically initializes data stores and enters local fallback mode if the API is unavailable.

---

## API Reference

### Health Check

```http
GET /health
```

Example response:

```json
{
  "status": "ok"
}
```

### Customer State

```http
GET /api/v1/state/{customer_id}
```

Example:

```bash
curl http://127.0.0.1:8000/api/v1/state/CUST-02
```

Returns customer-specific orders, cart items, escalations, and the full product catalog.

### Chat

```http
POST /chat
Content-Type: application/json
```

Request:

```json
{
  "customer_id": "CUST-02",
  "query": "Check order ORD-102 and explain the refund policy",
  "history": []
}
```

Example:

```bash
curl -X POST http://127.0.0.1:8000/chat \
  -H "Content-Type: application/json" \
  -d '{"customer_id":"CUST-02","query":"Add USB-C Hub to my cart","history":[]}'
```

Example response shape:

```json
{
  "status": "ok",
  "data": {
    "customer_id": "CUST-02",
    "final_response": "Added 1 x 'USB-C Hub' to the cart."
  }
}
```

---

## CrewAI Agents and Tools

### Order and Cart Specialist

Handles:

- Cart reads
- Single and multi-item additions
- Quantity decrements
- Specific-item removals
- Clearing the complete cart
- Order status and ETA lookup

### Customer Support and Escalation Specialist

Handles:

- Return and exchange questions
- Refund and warranty policies
- Delivery escalation requests
- Ticket creation and email alerts

### Available Crew Tools

| Tool | Purpose |
|---|---|
| Search Catalog Products | Search by product name, category, or keyword |
| Get Customer Cart | Read a customer's cart |
| Add Or Multi-Add Cart Items | Add one or several products |
| Single Or Multi Remove Cart Items | Remove or decrement products safely |
| Clear Entire Cart | Remove every item only on explicit request |
| Compare Products & Related Delivery | Compare price, stock, rating, ETA, and warranty |
| Lookup Order Status | Retrieve order, carrier, and ETA details |
| Search Store Policy FAQ | Retrieve relevant policy passages |
| Log Customer Escalation & Send Mail | Create an escalation ticket and send SMTP email |

---

## Data and Storage

CartPulse initializes the following files under `data/`:

| File or directory | Purpose |
|---|---|
| `orders.xlsx` | Seed and customer order records |
| `products.xlsx` | Product catalog with stock and fulfillment fields |
| `cart.xlsx` | Customer-specific cart quantities and prices |
| `escalations_log.xlsx` | Escalation audit records |
| `escalations_log.json` | JSON mirror of escalation records |
| `faq_chroma_db/` | Persistent ChromaDB FAQ vector storage |

The product catalog is expanded automatically toward 100+ entries where necessary. This project uses local files for convenience and is intended primarily for demonstrations and prototypes, not as a production database.

---

## Example Workflows

### Catalog Search

```text
Show me wireless mouses
```

### Add Multiple Items

```text
Add Wireless Ergonomic Mouse and USB-C Hub to my cart
```

### Remove One Item

```text
Remove only one item from my cart
```

### Compare Products

```text
Compare Wireless Ergonomic Mouse and Mechanical Keyboard
```

### Track an Order

```text
Check the status of order ORD-102
```

### Ask for Policy Information

```text
Explain the return, refund, and warranty policy
```

### Create an Escalation

```text
Order ORD-102 is delayed again. Please escalate this via email.
```

---

## Testing

Run the smoke test:

```bash
python tests/smoke_test.py
```

The test validates:

- Email escalation module availability
- Catalog initialization
- Multi-item cart additions
- Cart quantity decrementing
- Multi-item removal
- Product comparison
- FAQ retrieval
- Escalation logging

The test mutates local cart and escalation data. It is best to run it in a disposable development environment.

Optional direct test run:

```bash
python -m pytest tests -q
```

---

## Troubleshooting

### Streamlit cannot connect to the API

The UI will use local fallback behavior. To enable live responses:

- Confirm FastAPI is running on port `8000`.
- Open http://127.0.0.1:8000/health.
- Confirm `api.py` and the `src` package are in the project root.

### CrewAI responses fail

- Verify `OPENAI_API_KEY` is set.
- Confirm `OPENAI_MODEL` is valid for the configured provider.
- Check your API quota and network access.
- Review the FastAPI terminal output.

### Email escalation is not sent

- Set `GMAIL_SENDER_EMAIL` and `GMAIL_APP_PASSWORD`.
- Set `SUPPORT_ESCALATION_INBOX`.
- Use an SMTP app password rather than a normal account password.
- Verify host and port settings.
- Without valid SMTP settings, the escalation is saved locally.

### Excel or data initialization errors

- Ensure the repository directory is writable.
- Remove partially created files under `data/` and restart to regenerate seed records.
- Verify `openpyxl` is installed.

### Import errors

Run from the repository root and activate the virtual environment:

```bash
python -m pip install -r requirements.txt
python tests/smoke_test.py
```

---

## Security Considerations

- Keep API keys and SMTP app passwords outside source control.
- `.env` should be excluded using `.gitignore`.
- Restrict CORS and add authentication before internet deployment.
- Replace demo customer IDs and Excel ledgers with authenticated database-backed state for production.
- Avoid storing sensitive order or support information in plain Excel or JSON files.
- Use HTTPS and encrypted secrets for cloud deployments.
- Apply rate limiting and input validation to public API endpoints.

---

## Roadmap

Potential future improvements include:

- Persistent PostgreSQL or SQL-backed data storage
- Authentication and customer account sessions
- Checkout and payment integration
- Real-time inventory and order providers
- Structured logging and telemetry
- Docker and CI/CD support
- Role-based support dashboards
- Expanded automated tests
- Production-grade retrieval pipelines
- Multi-provider LLM configuration

---

## Contributing

Contributions are welcome.

1. Fork the repository.
2. Create a feature branch:

   ```bash
   git checkout -b feature/your-feature-name
   ```

3. Make your changes and run tests.
4. Commit with a clear message:
5. Push the branch and open a pull request.

Please keep credentials, personal data, generated `data/` files, and local virtual environments out of commits.

---

## License

This project is licensed under the [MIT License](LICENSE).

Copyright (c) 2026 Karthick B
