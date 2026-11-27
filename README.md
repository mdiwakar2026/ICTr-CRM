# ICTPI (Chennai Chapter) – Member CRM

A local-host CRM for the **Institute of Chartered Tax Practitioners India**. It uses an Excel workbook as its database.

## Start the app

New users should follow **START_HERE.txt**:

1. Run `install.bat` once. It creates a private Python environment, installs the packages and asks you to choose the admin password.
2. Run `run_crm.bat` every time you want to use the CRM. It opens **http://127.0.0.1:5000**.
3. If the password is forgotten, run `reset_password.bat`.

**For developers:** run `python app.py [port]`. To build the shareable ZIP files, run `python build_package.py`. The ZIPs are written to `dist/`.

## Features

| Area | What you get |
|---|---|
| **Dashboard** | Total, paid and pending members; amount collected; members by place; collection status by place; collections by month; members by position; data quality (mobile, email, Aadhaar, profile completeness); recent updates; activity log |
| **Search** | Global live search in the top bar (press `/`) by **name, member ID or mobile number** (any 3+ digits) |
| **Members** | Filter by payment status, place, position, gender or missing data; sort; pagination; export the current view to Excel |
| **Profile** | Contact, personal (gender, DOB, marital status), education, specialization, GSTP No, ITP No, Advocate/Others, organization, subscription and receipt details, notes, and communication history |
| **Aadhaar** | Upload PDF, JPG or PNG files up to 5 MB. Uploads are checked by file content, not just the extension. Each file is stored under a random name in `uploads/aadhaar/`, only signed-in staff can open it, and every view is logged |
| **WhatsApp & Email** | Compose with templates (payment reminder, receipt thanks, welcome, event) and placeholders, for one member, selected members or a whole filtered list. Messages then go through an **approval Outbox** |
| **Settings & Logs** | Integration status, safety limits, latest backups, full audit trail, and a download of the whole workbook |

## Data (Excel database)

* `ICTr_Database.xlsx` is your original file. It is **only read**, once, on the first run to import members. Rows without a Member ID (blank rows and totals) are skipped.
* **This repository does not include real member data.** `ICTr_Database.xlsx` is git-ignored. When it is missing, the CRM loads `sample_data/ICTr_Database_sample.xlsx` instead: the same columns with 8 made-up members, so you can try the app straight after cloning. To use real data, put your own `ICTr_Database.xlsx` in the CRM folder before the first run.
* `data/ICTr_CRM_Database.xlsx` is the live CRM workbook. It has three sheets: `Members`, `Communications` and `AuditLog`. You can open it in Excel, but **close it before saving changes in the CRM**. Otherwise the CRM shows a "file is open" warning.
* `data/backups/` holds a timestamped copy taken before every change. The last 50 copies are kept.
* Members are imported from the **Database_Old** sheet; Status, Category and Practicing are added from the **Database** sheet for the same Member IDs (set `SOURCE_SHEET` / `ENRICH_SHEET` in `.env` to change this). After editing that sheet, close Excel and use **Settings & Logs → Import from Excel**. Excel is the master for ID, name, place, state, status, category, practicing, chapter, email, phone and subscription. Details entered only in the CRM are kept, and members removed from the sheet are archived.
* Payment status is **Paid** when the subscription is more than ₹0, the same rule as the Excel sheet.

## Turning on automatic WhatsApp and email

Until these are set up, the Outbox gives you **click-to-chat** links (wa.me) and mail links. You send the message yourself, then press **Mark as sent**. To send automatically, edit `.env` and restart:

* **Email:** set `SMTP_HOST`, `SMTP_PORT`, `SMTP_USER`, `SMTP_PASSWORD` and `SMTP_FROM`. For Gmail, use `smtp.gmail.com`, port `587` and an App Password.
* **WhatsApp:** set `WHATSAPP_TOKEN` and `WHATSAPP_PHONE_NUMBER_ID` from Meta's WhatsApp Cloud API. Meta only allows free-text messages within 24 hours of the member's last message. Bulk reminders outside that window need a Meta-approved template.

## How the Managed Agents Playbook is applied

| Playbook principle | Implementation |
|---|---|
| Harness / Sandbox / Session | `app.py` is the harness that orchestrates the work. The data and upload folders hold all state, and processing is stateless per request. Signed-in staff get a Flask session with CSRF protection |
| **Checkpoints** | Every write first backs up the workbook, then saves through a temp file and an atomic replace (`crm/excel_store.py`) |
| **Human-in-the-loop** | Composing a message only *queues* it. Nothing is sent until an admin reviews it in the Outbox, ticks the confirmation box and approves. Archiving or removing data asks for confirmation, and members are archived, not deleted |
| **Dynamic credentials** | No secrets in the code. The admin password, SMTP and WhatsApp keys are read from `.env` at runtime. `.env` is git-ignored |
| **Per-run budgets** | Sending is capped with `MAX_SEND_PER_BATCH` (25) and `MAX_SEND_PER_DAY` (200) |
| Tight loops | Each approval sends one bounded batch and stops |

## Project layout

```
app.py                 routes and orchestration
config.py              settings loaded from .env
crm/excel_store.py     Excel repository (backups, atomic writes, audit)
crm/messaging.py       templates, SMTP, WhatsApp Cloud API, click-to-chat
templates/  static/    UI (navy and gold academic theme)
data/  uploads/        live workbook, backups, Aadhaar files (keep private)
```
