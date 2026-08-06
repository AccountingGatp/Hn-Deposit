# GATP Bank Import Tools

Two self-service web pages that turn bank exports into QuickBooks Online–ready
import workbooks. **Everything runs in the browser** — no server, and no
financial data ever leaves the user's machine.

| Tool | Page | What it's for |
|---|---|---|
| Bank Deposit → QBO Import | [`index.html`](index.html) | Bank *deposits* export + Customers list → deposit import sheet with TRN-based customer matching. |
| Bank Expense Categorization → QBO Import | [`expense-categorization.html`](expense-categorization.html) | Bank/CC *expenses* export + MSO register + HN vs MSO master lists → categorized expense import sheet. |

Both pages link to each other in the header nav.

---

# Tool 1 — Bank Deposit → QBO Import Sheet

Turns a **bank deposits export** into a **QuickBooks Online–ready import
workbook** with a built-in reconciliation — following the GATP SOP
*"Bank Deposit to QBO Import Sheet (with Reconciliation)."*

Drop in two files, set three values, download a formatted `.xlsx`.

---

## How to use

1. Open `index.html` (locally or from wherever you host it — see **Deploy** below).
2. **Step 1 — Upload two files**
   - **Bank transactions** (`.csv`, `.xls`, or `.xlsx`) with columns
     `Posted Date`, `Full description`, `Amount`.
   - **Customers list** (`.xls`/`.xlsx` exported from QuickBooks) — the `Name`
     column is the master customer list.
3. **Step 2 — Set parameters**
   - **Starting SNo.** — first serial number (increments by 1 per row).
   - **Accounts** — e.g. `Undeposited Funds` (same for every row).
   - **Class** — e.g. `Corporate` (leave blank if unused).
   - **Client** — used in the output file name.
4. **Step 3 — Review & download**
   - See the reconciliation (Processed + Left = Bank total → **OK/MISMATCH**).
   - Assign a customer to any row flagged **⚠ SELECT CUSTOMER**.
   - Download `‹Client›_QBO_Deposit_Import_‹range›.xlsx`.

## What the tool does (SOP rules)

- **Processes only** positive amounts whose memo contains a TRN in the pattern
  `TRN*1*<number>*`. Everything else (debits/transfers out, deposits with no TRN)
  goes to the **Not Processed** sheet with a plain-language reason — never dropped.
- **Customer name** is chosen **only** from your Customers list. Built-in mappings
  for this client:
  | Bank memo contains | Customer |
  |---|---|
  | CAREFIRST GHMSI / OF MD / BLUECH / ADVANT / MEDGAP, or plain GHMSI | **BCBS** |
  | CFMI / CFBC **FEP Non-Pos** | **FEDERAL EMPLOYEE** |
  | CFMI **FEP Postal** | **Fep Postal** |
  | **Wellpoint** MD5C | **Wellpoint** |
  | **36 TREAS** | **36 TREAS** |

  Unrecognised payers are matched by name where possible, otherwise flagged for a
  manual pick (the tool never invents a name that isn't on your list).
- **Description** and **Memo** = the TRN number, stored as **text** so leading
  digits are preserved.

## Output workbook (3 sheets, GATP house style)

- **QBO Import** — `SNo. | Date | Customer name | Accounts | Description | Amount |
  Memo | Class`, with a `=SUM` total row.
- **Not Processed** — `Date | Bank Description | Amount | Reason` (reason also as a
  cell comment).
- **Reconciliation** — all-formula cross-checks pulling from the other two sheets,
  ending in an `OK / MISMATCH` check cell.

Formatting: navy `#1F3864` header, white bold Arial, alternating `#D9E1F2` fills,
thin borders, frozen header row, gridlines off, Arial 10 body, `#,##0.00` amounts.

---

# Tool 2 — Bank Expense Categorization → QBO Import Sheet

Turns a **Healthnomics LLC (HN) bank or credit card statement** into a
**categorized QuickBooks Online expense import workbook**, using the MSO
(Sagebrush) QuickBooks bank register as the categorization reference —
following the *"HN Bank Expense Categorization & QBO Import Sheet"* prompt.

The page is a checkpoint-driven wizard: nothing downloads until you've
cleared both checkpoints, and anything the app can't confidently categorize
is set aside on its own **Needs Review** tab instead of being guessed at or
silently dropped.

## How to use

1. Open `expense-categorization.html`.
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

Same GATP house style as Tool 1 (navy header, alternating fills, frozen
header row, Arial 10 body).

---

## Deploy

Both tools are static pages — host the folder anywhere:

- **GitHub Pages:** repo → Settings → Pages → deploy from this branch, root.
- **Vercel / any static host / intranet:** copy the folder and serve it — no
  build step, no environment variables.
- **Local:** open `index.html` / `expense-categorization.html` directly, or
  run `python3 -m http.server` in the folder.

No build step. Libraries ([SheetJS](https://sheetjs.com) for reading,
[ExcelJS](https://github.com/exceljs/exceljs) for writing) are vendored in
`vendor/` so both pages work fully offline.

## Project layout

```
index.html                    # Tool 1 — Bank Deposit → QBO Import
expense-categorization.html   # Tool 2 — Bank Expense Categorization → QBO Import
assets/styles.css             # shared GATP styling (both tools)
assets/core.js                # Tool 1 logic (parsing, TRN, customer mapping) — DOM-free
assets/xlsx-build.js          # Tool 1 workbook builder (ExcelJS)
assets/app.js                 # Tool 1 UI controller
assets/exp-data.js            # Tool 2 default embedded master lists / bank accounts / QBO columns
assets/exp-core.js            # Tool 2 logic (matching, categorization, reconciliation) — DOM-free
assets/exp-xlsx-build.js      # Tool 2 workbook builder (ExcelJS)
assets/exp-app.js             # Tool 2 UI controller (wizard, checkpoints, review tabs)
vendor/xlsx.full.min.js       # SheetJS (reads .csv/.xls/.xlsx)
vendor/exceljs.min.js         # ExcelJS (writes styled .xlsx with formulas, tables & validations)
```
