# HN Bank Expense Categorization → QBO Import

Two self-service web pages that turn a Healthnomics LLC (HN) bank/credit card
statement into a **categorized QuickBooks Online expense import workbook**,
using the MSO (Sagebrush) QuickBooks bank register as the categorization
reference — following the *"HN Bank Expense Categorization & QBO Import
Sheet"* prompt. **Everything runs in the browser** — no server, and no
financial data ever leaves the user's machine.

| Page | What it's for |
|---|---|
| [`index.html`](index.html) | The wizard: select a bank/CC account, upload its register + bank transactions → categorized QBO import workbook. |
| [`dashboard.html`](dashboard.html) | Spend-by-category/class/vendor dashboard for the last categorization run, read from local storage. |

The page is a checkpoint-driven wizard: nothing downloads until you've
cleared both checkpoints, and anything the app can't confidently categorize
is set aside on its own **Needs Review** tab instead of being guessed at or
silently dropped.

## How to use

1. Open `index.html`.
2. **Step 1 — Select the Bank / Credit Card account.** One bank account per
   run (QBO imports per bank account). Pick from the dropdown or **+ Add
   account** to add one from your Chart of Accounts — additions are
   remembered in your browser for next time.
3. **Step 2 — Upload that account's files.**
   - **Bank / CC transactions** (`.csv`, `.xls`, or `.xlsx`) — `Date`,
     `Description`, `Amount`.
   - **MSO (Sagebrush) bank register** export for the same account & period —
     `Date`, `Payee`, `Memo`, `Class`, `Payment`/`Deposit` (or a combined
     `Charge/Payment`/`Amount` column), `Account`.
   - Optional: a fresher **HN vs MSO master lists** workbook (tabs: *Master
     COA list*, *Master class list*, *Master Vendor list*) and/or an updated
     **QBO import template** to override the built-in defaults for this run.
4. **Step 3 — Review & confirm (the checkpoints).**
   - **Checkpoint 1 — Reconciliation:** Bank file total = QBO Import total +
     Needs Review total, shown live as OK/MISMATCH.
   - **QBO Import tab** — every row the app could categorize, with editable
     Payee/Account/Class dropdowns for quick correction; tie-broken and
     forced-Corporate rows are flagged.
   - **Needs Review tab** — everything else, each with a plain-language
     reason. Assign Payee/Account/Class and click **Include** to move a row
     into the Import tab, or leave it — it exports to the workbook's
     *Excluded - Needs Review* tab (credit card bill payments/transfers are
     expected here by design, not an error).
   - **Checkpoint 2 — Confirm:** the download button stays disabled until you
     tick "I've reviewed the exceptions."
5. Download the `.xlsx`.
6. Open `dashboard.html` to see spend-by-category/class/vendor charts for the
   run you just downloaded.

## Categorization rules

- **Match** each bank transaction to its MSO register line by **Date +
  Amount** (charges = negative/debit, payments/credits = positive). A
  date+amount pair with more than one register line is tie-broken by the
  closest vendor/description text match, and flagged for a quick visual check.
- **Category** = the register's `Account`, last segment after any `:` path,
  leading MSO account number stripped, looked up in **Master COA list** →
  HN account number + name.
- **Class** = the register's `Class`, same colon-path handling, looked up in
  **Master class list** → HN Class. Any HN account that's an intercompany
  *"Due (to)/from Related Party"* account (Battleborn, Sagebrush, etc.) always
  forces Class = **Corporate**, regardless of the register's own Class.
- **Vendor** = the register's `Payee`, looked up in **Master Vendor list** →
  HN Vendor.
- **Amount/Description** = carried exactly from the bank file; **Memo** = the
  matched register memo, for audit trail.
- Anything without a clean match — no register line, or a missing COA/class/
  vendor mapping — is **flagged, never force-mapped or dropped**.

## Output workbook

- **QBO Import** — built as an Excel Table (filter dropdowns on every column)
  in the QBO template's column order (default `Date | Payee | Account |
  Description | Amount | Memo | Class`); Payee/Account/Class cells also carry
  a data-entry dropdown for manual correction in Excel.
- **Excluded - Needs Review** — `Date | Bank | Bank Description | Amount |
  MSO Register Payee | MSO Register Memo | MSO Register Account | Reason
  Excluded`.
- **Lists** (hidden) — the dropdown source lists.
- **Read Me** — how the sheet was built, one line per tab, and the
  reconciliation totals.

GATP house style: navy `#1F3864` header, white bold Arial, alternating
`#D9E1F2` fills, thin borders, frozen header row, gridlines off, Arial 10
body, `#,##0.00` amounts.

## Deploy

Static pages — host the folder anywhere:

- **Vercel / any static host / intranet:** deploy this folder as the project
  root — no build step, no environment variables.
- **Local:** open `index.html` directly, or run `python3 -m http.server` in
  the folder.

No build step. Libraries ([SheetJS](https://sheetjs.com) for reading,
[ExcelJS](https://github.com/exceljs/exceljs) for writing) are vendored in
`vendor/` so both pages work fully offline.

## Project layout

```
index.html               # Wizard: select account → upload → categorize → checkpoints → download
dashboard.html            # Spend-by-category/class/vendor dashboard (reads local storage)
assets/styles.css         # shared GATP styling
assets/exp-data.js        # default embedded master lists / bank accounts / QBO columns
assets/exp-core.js        # matching, categorization, reconciliation logic — DOM-free
assets/exp-xlsx-build.js  # workbook builder (ExcelJS)
assets/exp-app.js         # wizard UI controller (checkpoints, review tabs)
assets/exp-dashboard.js   # dashboard UI controller
assets/vendor-loader.js   # local-first vendor script loader with CDN fallback
vendor/xlsx.full.min.js   # SheetJS (reads .csv/.xls/.xlsx)
vendor/exceljs.min.js     # ExcelJS (writes styled .xlsx with formulas, tables & validations)
```
