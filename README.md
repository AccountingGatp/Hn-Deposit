# Loyale Deposit Import & JE Builder

**Live app:** https://loyale-deposit-import.vercel.app

A self-service web app that turns **Loyale bank deposits + per-deposit detail
files** into a **QuickBooks-ready import workbook** (with reconciliation) and a
set of balanced **Journal Entries** matched against the payments file.

**Everything runs in the browser** — no server, and no financial data ever
leaves the user's machine. Built as a static site, deployed on Vercel.

---

## How to use

1. Open the site (see **Deploy** below) or `index.html` locally.
2. **Step 1 — Upload files**
   - **Bank deposit file** (`.csv`/`.xlsx`) — columns `DATE`, `DESCRIPTION`, `AMOUNT`, `Payee`.
   - **Deposit detail files** (`.csv`/`.xlsx`, select several) — one file per deposit,
     each with `Transaction Id` and `Amount` line-item columns.
   - **Payments file** (`.csv`/`.xlsx`, optional) — needed only for the Journal-Entry step.
3. **Step 2 — Import-sheet values** and **Step 3 — Journal-Entry values** are
   pre-filled with the standard Loyale defaults; adjust if needed.
4. **Step 4 — Review & download**
   - Check the deposit ↔ detail-file matching and the reconciliation.
   - Download **`Loyale_Deposit_Import_[YYYYMMDD].xlsx`** and, if a payments file
     was provided, **`Loyale_Journal_Entries_[YYYYMMDD].xlsx`**.

## What the tool does

**Matching & import sheet**
- Matches each **detail file** to a **bank deposit by AMOUNT** (cent-exact).
- Sorts matched deposits chronologically and assigns refs `LOYALE_1`, `LOYALE_2`, …
  Every line item of a deposit shares the same ref.
- Builds the import sheet with exactly these 9 columns:
  `Ref`, `Date` (MM/DD/YYYY), `Account`, `Received from`, `Account (Category)`,
  `Description` (= Transaction ID), `Amount`, `Class`, `Reference`.
- **Validation:** the sum of a ref group's line items must equal its bank deposit
  amount — any mismatch is flagged. Deposits without a detail file, and detail
  files without a matching deposit, are surfaced instead of dropped.
- Formatting: bold dark-blue header, alternating row shading, `$#,##0.00`
  amounts, a subtotal row per ref group, a grand-total row, and a frozen header.

**Journal Entries** (when a payments file is uploaded)
- Each deposit's line-item Transaction IDs are matched against the payments file's
  reference column (auto-detected, user-selectable).
- Deposits **with** a payment match → JE moving the amount to
  *Undeposited Funds-Allscript EOB* through the *Loyale Deposit Clearing Account*.
- Deposits **without** a match → JE moving the amount to
  *Unapplied Allscript Deposits* through the *Loyale Deposit Clearing Account*.
- Each JE is a balanced two-line entry (debit target / credit clearing) in the
  `Journal No, Journal Date, Memo, Account, Amount, Description, Name, Location,
  Class, Book` layout.

## Project layout

```
index.html          Loyale Deposit Import & JE Builder (main app)
qbo-deposit.html    Earlier tool: generic Bank → QBO import
assets/loyale.css   Styles for the Loyale app
assets/loyale.js    All parsing / matching / xlsx-generation logic
vendor/             SheetJS (read) + ExcelJS (write) — vendored, no CDN
vercel.json         Static-site config (cache headers, clean URLs)
```

## Deploy

The site is static — no build step. It is deployed on Vercel at
**https://loyale-deposit-import.vercel.app** (production, public). To redeploy,
import the repo on Vercel and deploy; the root `index.html` is served directly.
Locally, serve the folder with any static server (e.g. `python3 -m http.server`).

`build/index.html` is the exact single-file bundle that was deployed to Vercel
(CSS + JS inlined; the two libraries load from a CDN with the vendored copies as
a same-origin fallback). Regenerate it after editing the source files.
