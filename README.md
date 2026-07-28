# GATP → QBO Import Tools

Two self-service web pages that turn source documents into **QuickBooks
Online–ready import workbooks**. **Everything runs in the browser** — no server,
and no financial data ever leaves the user's machine.

| Page | Turns… | Into… |
|---|---|---|
| [`index.html`](index.html) | a bank deposits export + Customers list | a QBO deposit-import workbook w/ reconciliation |
| [`mckesson.html`](mckesson.html) | McKesson invoice **PDFs** + a General Ledger | a QBO **bill**-import workbook |

---

# McKesson Bills → QBO Import Sheet

Drop in one or many **McKesson invoice PDFs** plus the **General Ledger**, and
get a QuickBooks-ready bill-import `.xlsx` — following the GATP SOP *"Recording
McKesson Bills."*

## How it works

1. Open [`mckesson.html`](mckesson.html).
2. **Step 1 — Upload:** select the McKesson invoice PDFs (multiple allowed) and
   the General Ledger workbook (`.xls`/`.xlsx`).
3. **Step 2 — Defaults:** vendor name, a fallback class, and a file-name prefix.
4. **Step 3 — Review & download:** check the preview, then download
   `‹Client›_McKesson_Bills_QBO_Import.xlsx`.

## What the tool does (SOP rules)

- **From each invoice PDF** (parsed in-browser with PDF.js) it reads:
  **Billing No.**, **Billing Date**, **Due date** (the *NET PAYABLE BY STATEMENT
  DATE*), **Amount** (net payable), and the **Customer Number** (the account # in
  the invoice header box, e.g. `331106 LV0 095 1 of 2`).
- **It looks the Customer Number up in the General Ledger** — the McKesson rows
  whose Memo/Description begins with that account number — to pull the booked
  **Class**, expense **Category** (the non-A/P line account, e.g. *60007 COGS –
  Drug cost…*), store **Name**, **Mailing Address**, and **Vendor Name**.
- **One row per invoice**, in the exact template column order. Any value that
  can't be resolved is written as **`[REVIEW NEEDED]`** (never dropped) and
  highlighted, so nothing silently goes wrong.

## Output workbook (2 sheets, GATP house style)

- **Import** — the template columns exactly: `vendor name | mailing address |
  bill date | due date | bill no | category | description | amount | class |
  memo`, with a `=SUM` total row.
- **Summary** — `Invoice # | Bill Date | Amount | Customer | Cust # | Class |
  Category | Status`, flagging any unmatched customer numbers.

## Offline single-file version

`McKesson_Bills_QBO_Import_OFFLINE.html` is a **fully self-contained** build — PDF.js
(and its worker), SheetJS and ExcelJS are all embedded, so it works with **no
internet, no server and no install**. Save it anywhere and double-click to open in
any modern browser; files never leave the machine. Rebuild it after changing the
app with `node scripts/build_offline.mjs` (or the copy in the repo history).

## Project layout (McKesson)

```
mckesson.html               # the page
assets/mck-core.js          # SOP logic (PDF field extraction, GL lookup, mapping) — DOM-free
assets/mck-xlsx.js          # builds the styled 2-sheet workbook (ExcelJS)
assets/mck-app.js           # UI controller (PDF.js + SheetJS reading, review, download)
vendor/pdf.min.js           # PDF.js (reads invoice PDFs)
vendor/pdf.worker.min.js    # PDF.js worker
```

---

# Bank Deposit → QBO Import Sheet

A self-service web page that turns a **bank deposits export** into a
**QuickBooks Online–ready import workbook** with a built-in reconciliation —
following the GATP SOP *"Bank Deposit to QBO Import Sheet (with Reconciliation)."*

Anyone on the team can open the page, drop in two files, set three values, and
download a formatted `.xlsx`.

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

## Deploy

It's a static site — host the folder anywhere:

- **GitHub Pages:** repo → Settings → Pages → deploy from this branch, root.
- **Any static host / intranet:** copy the folder and serve it.
- **Local:** just open `index.html`, or run `python3 -m http.server` in the folder.

No build step. Libraries ([SheetJS](https://sheetjs.com) for reading,
[ExcelJS](https://github.com/exceljs/exceljs) for writing) are vendored in
`vendor/` so the page works fully offline.

## Project layout

```
index.html              # the page
assets/styles.css       # GATP styling
assets/core.js          # SOP logic (parsing, TRN, customer mapping) — DOM-free, unit-testable
assets/xlsx-build.js    # builds the styled 3-sheet workbook (ExcelJS)
assets/app.js           # UI controller (file reading, review table, download)
vendor/xlsx.full.min.js # SheetJS (reads .csv/.xls/.xlsx)
vendor/exceljs.min.js   # ExcelJS (writes styled .xlsx with formulas & comments)
```
