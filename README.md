# Automated B2B Procurement & RFQ System

An end-to-end Python automation system built to streamline B2B procurement workflows. The application monitors an incoming mailbox for 1C-generated JSON procurement requests, searches for potential suppliers online, extracts contact details, dispatches branded Request for Quotation (RFQ) emails with dynamically populated Excel forms, and automatically sorts incoming supplier proposals with real-time manager notifications.

> **Portfolio Note:** This repository contains sanitized code and configuration templates. All corporate credentials, personal emails, and client-specific documents have been removed and replaced with environment variables (`.env.example`).

---

## Key Features

* **Automated 1C Task Ingestion:** Continuously polls an IMAP mailbox (`mail_listener.py`) in the background using `asyncio` to detect and parse incoming JSON procurement requests from 1C ERP.
* **Web Search & Contact Scraping:** Uses Selenium (configured for both visible and headless execution) to find relevant suppliers for requested items and extract corporate email addresses from their websites.
* **Templated Branded Emails:** Generates corporate HTML emails with inline logos (`cid:`) and plain-text fallbacks based on client Word templates (`.docx`).
* **Dynamic Excel RFQ Attachments:** Automatically populates supplier quotation spreadsheets (`.xlsx`) from a template with item details, quantities, and request numbers before dispatching them via SMTP.
* **Intelligent Reply Sorting & Deduplication:** Parses incoming supplier responses, filters out quoted inline signatures/logos (e.g., corporate logo images), stores proposal attachments in structured folders (`reports/Входящие_КП/<request_title>/`), and tracks processed `Message-ID`s to prevent duplicate notifications.
* **Manager Notifications:** Sends instant email alerts to the responsible procurement manager whenever a new commercial proposal is received, including sender details, folder path, and attached files.
* **Safe Testing Modes:** Supports `DRY_RUN` (saves emails locally to `reports/test_emails/` instead of sending) and `TEST_MODE` (redirects all outgoing emails and notifications to a sandbox address with clear subject prefixes).

---

## Tech Stack

* **Language:** Python 3.11+
* **Automation & Scraping:** Selenium WebDriver
* **Email Protocols:** `imaplib`, `smtplib`, `email` (MIME multipart, HTML + inline images + attachments)
* **Concurrency:** `asyncio` (`asyncio.to_thread` for non-blocking IMAP/SMTP/Selenium operations)
* **Document Processing:** `openpyxl` (Excel `.xlsx`), `python-docx` (Word `.docx`)
* **Configuration & Security:** `python-dotenv` (`.env` environment management)

---

## Project Structure

```text
├── bot.py                        # Application entry point
├── mail_listener.py              # Background IMAP listener, JSON parser, and RFQ reply sorter
├── robot_logic.py                # Core workflow: supplier search, Excel/HTML generation, SMTP dispatch
├── templates/
│   ├── kp_attachment_template.xlsx   # Excel RFQ template for suppliers
│   ├── template_email.docx           # Corporate email template
│   └── logo.png                      # Inline corporate logo for HTML emails
├── reports/                      # Runtime output (gitignored)
│   ├── Входящие_КП/              # Sorted incoming supplier proposals
│   ├── test_emails/              # Saved local email previews (when DRY_RUN=True)
│   └── notified_kp_messages.json # Deduplication log of processed Message-IDs
├── .env.example                  # Template for required environment variables
├── .gitignore                    # Excludes secrets, virtual environments, and runtime data
└── requirements.txt              # Python dependencies
```

---

## Configuration

All sensitive credentials and runtime modes are managed via environment variables. Copy `.env.example` to `.env` and fill in your values:

```env
IMAP_SERVER=imap.mail.ru
SMTP_SERVER=smtp.mail.ru
SMTP_PORT=465

ROBOT_EMAIL=your_email@example.com
ROBOT_PASS=your_app_password

REPORT_EMAIL=manager@example.com
TEST_EMAIL=test_sandbox@example.com

TEST_MODE=True
DRY_RUN=False
HEADLESS_MODE=True
```

| Variable | Description |
| :--- | :--- |
| `TEST_MODE` | When `True`, redirects all outgoing emails and notifications to `TEST_EMAIL`. |
| `DRY_RUN` | When `True`, disables SMTP sending and saves emails locally as `.txt` files. |
| `HEADLESS_MODE` | Runs Selenium Chrome/Chromium without a GUI (recommended for Linux/Docker). |

---

## Getting Started

1. **Clone the repository:**
   ```bash
   git clone https://github.com/your-username/your-repo-name.git
   cd your-repo-name
   ```

2. **Create and activate a virtual environment:**
   ```bash
   python -m venv venv
   # Windows:
   venv\Scripts\activate
   # Linux / macOS:
   source venv/bin/activate
   ```

3. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

4. **Configure environment variables:**
   ```bash
   cp .env.example .env
   # Edit .env with your SMTP/IMAP credentials
   ```

5. **Run the application:**
   ```bash
   python bot.py
   ```

---

## Future Improvements

* Containerize the application using **Docker** and **Docker Compose** with headless Chromium for seamless Linux server deployment.
* Support attaching multiple incoming proposal files simultaneously in manager notification emails.
* Add automated parsing and price comparison tables across received `.xlsx` supplier quotes.