# Automated Multi-Currency FX & Invoice Tracker

An end-to-end business automation pipeline connecting **n8n**, **REST APIs (Frankfurter ECB FX)**, **Google Apps Script Webhooks**, **Google Sheets**, and **Zapier** to ingest multi-currency invoices, convert them to live USD equivalents, flag overdue accounts, and dispatch real-time email alerts.

## Architecture Overview

1. **n8n Workflow (`n8n_fx_invoice_workflow.json`):** Receives incoming multi-currency invoice payloads (`EUR`, `GBP`, `PLN`, `CAD`, `CHF`, `USD`), queries live ECB exchange rates via `GET https://api.frankfurter.dev/v1/latest?base=USD`, validates and computes USD equivalents in JavaScript, and POSTs normalized JSON to the Google Apps Script Web App endpoint.
2. **Google Apps Script (`Code.gs`) & Google Sheets:** Exposes a `doPost(e)` webhook handler, provides a custom menu for one-click FX rate sync and overdue flagging, applies conditional status badges (`Paid`, `Pending`, `Overdue`), and drives a formula-powered USD KPI & currency breakdown dashboard.
3. **Zapier Alert (`Google Sheets → Gmail`):** Triggers automatically on each newly logged spreadsheet row and emails an instant formatted invoice summary.

## Live Pipeline Screenshots

### 1. n8n 5-Node Automation Workflow
<img src="./n8n_workflow.png" width="760" alt="n8n Multi-Currency FX Workflow">

### 2. Google Sheets Automated Invoice Ledger
<img src="./sheets_invoices.png" width="760" alt="Google Sheets Invoices Ledger">

### 3. Live Multi-Currency USD Dashboard
<img src="./sheets_dashboard.png" width="760" alt="Google Sheets USD KPI Dashboard">

### 4. Zapier New-Row to Gmail Alert
<img src="./zapier_alert_zap.png" width="760" alt="Zapier Google Sheets to Gmail Alert">

## Quick Setup
1. Create a Google Sheet → **Extensions → Apps Script** → paste `Code.gs` → run `setupSheets()`.
2. Click **Deploy → New deployment → Web app** (`Execute as: Me`, `Who has access: Anyone`) and copy the Web App URL.
3. Import `n8n_fx_invoice_workflow.json` into n8n, paste your Web App URL into the final HTTP Request node, and click **Execute workflow**.
4. Connect **Google Sheets (New Spreadsheet Row)** → **Gmail (Send Email)** in Zapier.