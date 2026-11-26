# Loyverse sales pipeline and dashboard

A Google Apps Script project that turns a retail business's point-of-sale data into a live sales dashboard. It pulls receipts from the [Loyverse](https://loyverse.com) POS API into a Google Sheet, keeps that sheet in sync every day, and serves a password-free, email-restricted web dashboard with sales KPIs, year-on-year trends and Google Analytics 4 website traffic.

Built for a retail client in Accra, Ghana. This repository contains the code only: no client data, credentials or branding.

## What it does

**Data pipeline** (`Code.gs`)

- **Historical backfill** (`backfillReceipts`). Loads every past receipt in pages of 250. Apps Script stops any run after 6 minutes, so the backfill saves its position (an API cursor) and can be re-run until it reports "Backfill complete".
- **Daily incremental sync** (`dailySync`). Fetches only receipts created since the last sync, on a daily trigger. A script lock stops two runs from overlapping and writing duplicate rows.
- **Data quality rules**:
  - cancelled receipts are skipped, matching Loyverse's own reports;
  - refunds come back from the API as positive amounts, so their quantity and value are written as negatives and totals net correctly;
  - receipts voided after they were synced are found (via `updated_at_min`) and removed (`reconcileCancelledReceipts_`);
  - receipt numbers that Google Sheets has turned into dates (for example "1-5831" read as January 5831) are converted back before matching;
  - a one-off de-duplication routine rewrites the sheet in one batch, which avoids the timeouts that row-by-row deletion causes on large sheets.
- **Enrichment**. Item, category, employee and customer IDs are looked up and written as readable names.

**Dashboard** (`Code.gs` web app functions and `Index.html`)

- **Sales page**: revenue, units sold, transactions and average transaction value, each compared with the same period last year; monthly year-on-year revenue and quantity trends; revenue and units by category. Filters for date range and category.
- **Website traffic page**: Google Analytics 4 users, sessions, page views, engagement rate and session duration compared with the previous period, plus daily trend, channels, sources, devices, countries, cities and top pages.
- **Access control**: only email addresses listed in a script property can open the dashboard.

## Setup

1. Create a Google Sheet, open **Extensions > Apps Script**, and add `Code.gs` and `Index.html` (name the HTML file `Index`).
2. In **Project Settings > Script Properties**, add:

   | Property | Value |
   |---|---|
   | `LOYVERSE_TOKEN` | Loyverse API access token (Loyverse Back Office > Access tokens) |
   | `STORE_ID` | Loyverse store ID |
   | `GA4_PROPERTY_ID` | numeric GA4 property ID (Analytics > Admin > Property details) |
   | `ALLOWED_VIEWERS` | comma-separated emails allowed to view the dashboard |

3. Under **Services**, add the **Google Analytics Data API** with the identifier `AnalyticsData`.
4. Run `backfillReceipts` until the log says "Backfill complete", then run `createDailyTrigger` once.
5. Run `testTrafficAccess` once to authorise Analytics access.
6. **Deploy > New deployment > Web app** to publish the dashboard.

## Data written to the sheet

One row per receipt line item in a sheet called `Raw Sales Data`: receipt number, date and type, item name, SKU, category, quantity, unit price, line total, line discount, payment type, employee, customer ID and customer name.

Because this includes customer names, the sheet and dashboard should only be shared with people the business authorises.

## Tech

Google Apps Script (JavaScript), Loyverse REST API, Google Analytics Data API, Google Sheets, Google Charts, Flatpickr.

## Author

Kwame Opoku, data analyst, Accra, Ghana.
