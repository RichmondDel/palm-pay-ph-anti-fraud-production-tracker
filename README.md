# Unanswered Joenelleanne Dashboard — "Anti-Fraud Production Tracker"

**Google Apps Script web-app dashboard** ("Anti-Fraud Production Tracker") for the
PalmPay PH anti-fraud team, based on the `Unanswered Joenelleanne` sheet.

## What it does

- KPIs: total processed applications (count of Order No), top fraud agent, top
  investigation status, top fraud type.
- Date picker on the investigation date ("date of data").
- 13 count-based report cards:
  - Investigator (how many each handled)
  - Client Connection Status — 1st / 2nd / 3rd attempt
  - Personal Reference & Work Reference Connection Status
  - Client's / Personal Reference / Work Reference E-wallet Check
  - Pay State (Paid FPD, Fully Paid, Not yet due, Still Overdue)
  - Fraud Type, Investigation Status, Welcome Call Status

No account-detail fields are exposed.

## Contents

| File | Purpose |
|---|---|
| `Index.html` | Front-end (React 18 + Tailwind via CDN; dual-mode loader: `google.script.run` or preview payloads) |
| `UnansweredJoenelleanneBackend.gs` | Back-end: reads sheet `Unanswered Joenelleanne`, normalizes values, builds KPIs + reports |
| `_render_test.html` | Local preview with embedded real data (exclude from Git via `.gitignore`) |

## Tech stack

- Google Apps Script (backend)
- HTML / JavaScript (React 18 UMD + Tailwind CDN)
- Google Sheets as the data source

## How to deploy

1. Create a Google Apps Script project bound to the workbook with the
   `Unanswered Joenelleanne` sheet.
2. Paste `UnansweredJoenelleanneBackend.gs` as `Code.gs`.
3. Add `Index.html` as an HTML file.
4. Deploy → New deployment → Web app → access "Anyone with the link".
5. Do **not** commit `_render_test.html` (it's a local preview only).

## GitHub repo

Suggested name: `palm-pay-ph-anti-fraud-production-tracker`

Publish steps: see the parent `Github Publish reports/README.md` (sections 3–4).
