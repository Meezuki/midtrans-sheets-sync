# Midtrans Sheets Sync

> **Zero-server, zero-API-key automation that syncs Midtrans daily revenue and payout fees from Gmail straight into a live Google Sheets P&L and Bank Reconciliation dashboard.**

[![Runtime: Apps Script V8](https://img.shields.io/badge/Google%20Apps%20Script-V8-4285F4?logo=google&logoColor=white)](https://developers.google.com/apps-script)
[![Tests: 14 Passing](https://img.shields.io/badge/Local%20Tests-14%20passing-brightgreen)](tests/run_tests.js)
[![Timezone: Asia/Jakarta](https://img.shields.io/badge/Timezone-Asia%2FJakarta-blue)](appsscript.json)
[![Zero Dependencies](https://img.shields.io/badge/Dependencies-0-success)](Code.gs)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

![Midtrans Sheets Sync Dashboard Preview](docs/preview.png)

*Live `Summary_PnL` dashboard populated with sample dummy data — monthly P&L, bank payout reconciliation, and daily channel breakdown (QRIS, GO-PAY, Other).*

---

## Table of Contents

- [Why This Exists](#why-this-exists)
- [How It Works](#how-it-works)
- [Key Features](#key-features)
- [Spreadsheet Architecture](#spreadsheet-architecture)
- [Quickstart (5 Minutes)](#quickstart-5-minutes)
- [Daily Usage](#daily-usage)
- [Configuration & Customization](#configuration--customization)
- [Local Testing](#local-testing)
- [Privacy & Minimal Permissions](#privacy--minimal-permissions)
- [License](#license)

---

## Why This Exists

Tracking revenue from Midtrans in Google Sheets usually forces you into two bad options:

1. **Manual exports:** Downloading Daily Reports before their 48-hour links expire, extracting password-protected `.7z` Payout archives every week, and copy-pasting CSVs by hand.
2. **Over-engineered backends:** Spinning up a server, storing Midtrans API keys, and maintaining webhooks just to populate a spreadsheet.

**Midtrans Sheets Sync** solves this natively inside your own Google account using **Google Apps Script + Gmail**:

- **No servers or hosting costs** — runs on Google's free daily trigger (`07:30 WIB`).
- **No Midtrans API keys** — reads the official `Midtrans Daily Report` and `Payout Request` emails you already receive.
- **No expired-link blind spots** — automatically downloads signed CSV links when fresh (<48h) and falls back to parsing the email's HTML summary tables for older historical emails.
- **No weekly `.7z` extraction** — extracts Gross, MDR, Transaction Fee, Transfer Fee, Refund, and Net Payout directly from `Payout Request` emails (which never expire).

---

## How It Works

```mermaid
flowchart LR
    subgraph Gmail["Gmail (Auto-Labeled)"]
        D["Midtrans Daily Report<br/>(label: Midtrans-Daily)"]
        P["Payout Request<br/>(label: Midtrans-Payout)"]
    end

    subgraph GAS["Google Apps Script (Daily 07:30 WIB)"]
        E["3-Tier Extractor<br/>1. CSV/ZIP Attachment<br/>2. Signed OSS CSV Link<br/>3. HTML Table Fallback"]
        U["Idempotent Batch Upsert<br/>+ Header Drift Protection"]
        PE["Payout Summary Parser<br/>(MDR & Fee Normalizer)"]
    end

    subgraph Sheets["Google Sheets"]
        RT["Raw_Transactions"]
        RP["Raw_Payouts"]
        ME["Manual_Expenses<br/>(Your own inputs)"]
        PNL["Summary_PnL<br/>Monthly & Daily P&L<br/>+ Bank Reconciliation"]
    end

    D --> E --> U --> RT
    P --> PE --> RP
    RT --> PNL
    RP --> PNL
    ME --> PNL
```

---

## Key Features

- **3-Tier Daily Report Ingestion:** Supports CSV/ZIP attachments, direct Aliyun OSS signed `.csv` links (auto-decoding HTML entities like `&amp;`), and nested-table HTML summary fallback when links have expired.
- **Anti-Double-Counting:** If full CSV rows later arrive for a date previously captured via HTML fallback, fallback rows for that date are automatically superseded.
- **Automatic Payout & MDR Tracking:** Parses `Payout Request` emails into `Raw_Payouts` (normalizing negative fee strings like `-Rp 500,00` into positive expense numbers) and deduplicates by `Payout ID`.
- **Idempotent Upserts:** Running sync twice produces identical row counts and totals; status transitions (`pending` → `settlement` → `refund`) update in place without duplicating rows.
- **Header-Drift Resilient:** Resolves columns by header name (`COLUMN_ALIASES`), never hardcoded column letters. Future Midtrans CSV columns are appended safely to the right end of row 1.
- **Pure Formula Dashboard:** `Summary_PnL` uses standard Google Sheets formulas (`SUMIFS`, `IFERROR`) with zero custom script calls in cells — fast, transparent, and error-free even on empty tabs.
- **Year-Rollover Ready:** Switch `Report Year` (`B2`) or `Daily Month` (`E2`) anytime without creating new sheets or files.

---

## Spreadsheet Architecture

Running **`Midtrans Sync > Setup / Repair Sheets`** creates and formats 5 tabs without overwriting existing data:

| Tab | Populated By | Purpose |
| --- | --- | --- |
| `Raw_Transactions` | Auto-sync (`Midtrans-Daily`) | Per-order revenue (or daily HTML fallback summary), normalized `Asia/Jakarta` dates, and internal tracking metadata (`_composite_key`, `_source_type`, `_last_updated_at`). |
| `Raw_Payouts` | Auto-sync (`Midtrans-Payout`) or manual paste | Per-payout Gross, `Total MDR`, `Total Transaction Fee`, `Bank Transfer Fee`, `Refund`, and `Payable (Nett)`. Includes `Deduplicate Raw_Payouts` helper. |
| `Manual_Expenses` | Manual entry | Track non-Midtrans costs (`COGS`, `Hosting/Domain`, `Ads`, `Tools`, `Operasional`, `Gaji`, `Lainnya`) with pre-built dropdowns. |
| `Summary_PnL` | Live Sheets formulas (open-ended ranges) | **Top Strip:** Data Freshness & Integrity Check (`Latest Txn Date`, `Latest Payout Date`, `Last Sync Run`, `Payouts Internal Check`, `Non-Processed Payouts`, `All-Time Gross Gap`).<br>**1.** Monthly P&L (Cash / Payout Basis from `Raw_Payouts` with `Status = "Processed"` — safe for profit split) + **Profit Split Helper** (reserve % & headcount split).<br>**2.** Separate **Bank Reconciliation** (`Expected Payable Nett` vs `Withdrawals` vs editable `Received in Bank` + live `Status`).<br>**3.** Daily Payouts / Cash Breakdown (`Raw_Payouts` by `Payout Date`).<br>**4.** Daily Sales Breakdown (`Raw_Transactions` by `_txn_date` — reference only, with QRIS/GO-PAY split, `_row_count` Order Count, and `Source Type`). |
| `Sync_Log` | Auto-sync audit trail | Logs timestamp, mode, messages processed, rows added/updated/skipped, fallback count, and warnings. |

---

## Quickstart (5 Minutes)

> For detailed Indonesian setup instructions with screenshots and edge-case notes, see **[SETUP.md](SETUP.md)**.

### 1. Create 2 Gmail Filters
In Gmail, click the **Search options** slider icon in the search bar and create two filters (check **"Also apply filter to matching conversations"** to sync historical emails too):

| Filter | From | Subject | Apply Label |
| --- | --- | --- | --- |
| Daily Reports | `noreply@midtrans.com` | `"Midtrans Daily Report"` | `Midtrans-Daily` |
| Payouts | `noreply@midtrans.com` | `"Payout Request"` | `Midtrans-Payout` |

*(The `Midtrans-Processed` label is created automatically by the script.)*

### 2. Install into Google Sheets

#### Option A — One-Click Template Copy *(Fastest)*
1. Open the **[Demo & Template Spreadsheet](https://docs.google.com/spreadsheets/d/1oWEOKON4-oQDe5N1kTyeEfu_3w6XFtsf4pt-MjYPfTA/edit)** (or click **[Make a Copy](https://docs.google.com/spreadsheets/d/1oWEOKON4-oQDe5N1kTyeEfu_3w6XFtsf4pt-MjYPfTA/copy)** directly) while signed into the **same Google account** that receives your Midtrans emails.
2. Delete the sample dummy rows (row 2 onward) in `Raw_Transactions`, `Raw_Payouts`, `Manual_Expenses`, and `Sync_Log`, and reset `Received in Bank` (yellow input cells in Section 2) to `0`.
3. Reload the copied sheet — the **`Midtrans Sync`** menu is already bundled with `Code.gs` and `appsscript.json`.

#### Option B — Manual Copy-Paste or `clasp`
1. Create a new Google Sheet inside the **same Google account** that receives your Midtrans emails.
   - *Multi-account Chrome tip:* If `Extensions > Apps Script` shows *"Sorry, unable to open the file at this time"*, open the sheet in an Incognito window or a dedicated Chrome Profile logged into only that Google account.
2. Open **Extensions > Apps Script**.
3. Go to **Project Settings** (gear icon) and enable **Show `appsscript.json` manifest file in editor**.
4. Copy the contents of [`appsscript.json`](appsscript.json) and [`Code.gs`](Code.gs) into the editor and save (`Ctrl+S`).
   - *CLI alternative:* Compatible with [`clasp`](https://github.com/google/clasp) (`clasp create --type sheets && clasp push`).
5. Reload your Google Sheet — the **`Midtrans Sync`** menu will appear in the toolbar.

### 3. Initialize, Dry Run, Sync & Schedule
From the **`Midtrans Sync`** menu, run in order:

1. **`Setup / Repair Sheets`** — Authorizes permissions and creates all 5 tabs.
2. **`Dry Run Latest Emails`** — Safely parses your newest Daily & Payout emails with zero edits to Sheets or Gmail labels (inspect output in **Apps Script > Executions**).
3. **`Sync All Now (Daily + Payouts)`** — Imports all historical and current emails into `Raw_Transactions` and `Raw_Payouts`.
4. **`Install Daily Trigger (07:30 WIB)`** — Automates syncing every morning around 07:30 WIB (well within Midtrans's 48-hour CSV link window).

---

## Daily Usage

- **Revenue & Midtrans Fees:** Hands-free — updates automatically every morning. Check `Sync_Log` anytime for run summaries or warnings.
- **Logging Manual Expenses (`Manual_Expenses`):**
  - Enter dates in **`YYYY-MM-DD`** format (e.g., `2026-12-25`) so Google Sheets always recognizes them as real dates regardless of locale.
  - Select a `Category` and `Payment Method`, and enter positive IDR numbers in `Amount (IDR)`. Totals immediately reduce **Net Profit** on `Summary_PnL`.
- **Bank Reconciliation (`Summary_PnL` → Section 2):**
  - `Expected Payable (Nett)` reflects the exact net amount Midtrans transferred to your bank after all fees.
  - Enter your actual bank deposits in the yellow **`Received in Bank`** cell to verify `Variance = 0`.
- **Manual Payout CSV Paste *(optional)*:** If you ever paste exported Dashboard Payout CSVs into `Raw_Payouts`, run **`Midtrans Sync > Deduplicate Raw_Payouts`** to normalize numbers/dates and remove duplicates.

---

## Configuration & Customization

All user-editable settings live in a single `CONFIG` object and `COLUMN_ALIASES` map at the top of [`Code.gs`](Code.gs):

| Key | Default | Description |
| --- | --- | --- |
| `DAILY_GMAIL_QUERY` | `label:Midtrans-Daily -label:Midtrans-Processed` | Gmail query for Daily Report emails |
| `PAYOUT_GMAIL_QUERY` | `label:Midtrans-Payout -label:Midtrans-Processed` | Gmail query for Payout Request emails |
| `TIMEZONE` | `Asia/Jakarta` | Spreadsheet & date normalization timezone |
| `TRIGGER_HOUR` / `TRIGGER_MINUTE` | `7` / `30` | Daily auto-sync schedule (`07:30 WIB`) |
| `ALLOW_HTML_FALLBACK` | `true` | Parse email HTML tables when CSV links expire |
| `EXPENSE_CATEGORIES` | `COGS`, `Hosting/Domain`, `Ads`, `Tools`, `Operasional`, `Gaji`, `Lainnya` | Dropdown options in `Manual_Expenses` |

---

## Local Testing

A zero-dependency Node.js test suite executes `Code.gs` inside a mocked Apps Script sandbox (covering IDR/date normalization, CSV parsing, header drift, 3-tier extraction, HTML fallback superseding, idempotency, payout deduplication, dry run, and trigger deduplication).

**Prerequisite:** Node.js >= 18

```bash
node tests/run_tests.js
```

---

## Privacy & Minimal Permissions

This script runs **100% inside your own Google account** — no data is sent to any third-party service. [`appsscript.json`](appsscript.json) requests only the 4 scopes required:

- `spreadsheets.currentonly` — Access only the bound Google Sheet (cannot read your other spreadsheets).
- `gmail.modify` — Read Midtrans emails and apply the `Midtrans-Processed` label.
- `script.scriptapp` — Install/deduplicate the daily time-driven trigger.
- `script.external_request` — Download Midtrans's signed CSV report links via `UrlFetchApp.fetch()`.

---

## Repository Structure

```text
midtrans-sheets-sync/
├── Code.gs               # Complete Google Apps Script implementation (V8)
├── appsscript.json       # Minimal-scope Apps Script manifest (Asia/Jakarta)
├── README.md             # Project overview & quickstart
├── SETUP.md              # Step-by-step setup guide (Bahasa Indonesia)
├── LICENSE               # MIT License
├── .claspignore          # Excludes docs & local tests when deploying via clasp
├── docs/
│   └── preview.png       # Sanitized Summary_PnL dashboard screenshot
└── tests/
    ├── run_tests.js      # Zero-dependency local Node.js test suite (14 tests)
    ├── sample_daily_report.csv
    ├── sample_daily_email.html
    └── sample_payout_email.html
```

---

## License

Distributed under the [MIT License](LICENSE). See `LICENSE` for more information.
