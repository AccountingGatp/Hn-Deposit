# GATP → QBO Import Tools

Two self-service, browser-only web pages that turn source documents into
**QuickBooks Online–ready import workbooks**. **Everything runs in the browser** —
no server, and no financial data ever leaves the user's machine.

- **[`index.html`](index.html) — Bank Deposit → QBO Import Sheet** (with reconciliation)
- **[`curascript.html`](curascript.html) — Curascript Bills → QBO Bill Import**

---

# Curascript Bills → QBO Import

Turns one or more **Curascript vendor invoice PDFs** into a QuickBooks Online
**bill** import workbook. Each invoice's *ship-to number* is mapped to the correct
**Account (category)**, **Class** and **Memo** the way prior Curascript bills were
booked — learned automatically from your **General Ledger**.

### How to use

1. Open `curascript.html` (locally or hosted — see **Deploy**).
2. **Step 1 — Upload files**
   - **Curascript invoices** (`.pdf`, one or many) — parsed in the browser.
   - **General Ledger** (`.xls`/`.xlsx` QuickBooks export) — *optional*. The tool
     scans prior Curascript **Bill** rows and learns, per ship-to number, the
     Account, Class and Memo/address block. Without a GL it falls back to a
     **built-in mapping** for known ship-tos.
3. **Step 2 — Confirm the vendor** name (must match your QuickBooks vendor record).
4. **Step 3 — Review & download**
   - Every invoice becomes one bill row. Check the mapping; any ship-to the GL
     doesn't cover is flagged **⚠ [REVIEW NEEDED]** with editable **Account** and
     **Class** dropdowns. Fix those, then download the workbook.

### What it extracts (per invoice)

| Field | Source on the invoice |
|---|---|
| **Bill No** | `INVOICE NO.:` |
| **Bill Date** | `INVOICE DATE.:` |
| **Due Date** | `NET DUE DATE:` (or *Total Due By* / *Due Date*) |
| **Line Amount** | Invoice Total / `TOTAL:` |
| **Ship-To #** | `Customer #` in the ship-to block |

Account, Class, Memo and Vendor are **looked up** from the ship-to number (GL or
built-in). Nothing is invented — unmatched ship-tos are flagged, never guessed.

### Output workbook (2 sheets, GATP house style)

- **QBO Import** — `Bill No | Vendor | Bill Date | Due Date | Terms | Account |
  Line Amount | Memo | Class`, one row per invoice, with a `=SUM` total.
  SaaSant / Transaction Pro compatible for a direct QBO bill import.
- **Summary** — `Invoice # | Invoice Date | Due Date | Amount | Customer (Ship-To) |
  Ship-To # | Class | Category | Status`, with `[REVIEW NEEDED]` flags in red.

Output file: `Curascript_QBO_Bill_Import_<range>.xlsx`.

---

# Bank Deposit → QBO Import Sheet

A self-service web page that turns a **bank deposits export** into a
**QuickBooks Online–ready import workbook** with a built-in reconciliation —
following the GATP SOP *"Bank Deposit to QBO Import Sheet (with Reconciliation)."*

Anyone on the team can open the page, drop in two files, set three values, and
download a formatted `.xlsx`. **Everything runs in the browser** — no server, and
no financial data ever leaves the user's machine.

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

No build step. Libraries ([SheetJS](https://sheetjs.com) for reading spreadsheets,
[PDF.js](https://mozilla.github.io/pdf.js/) for reading invoice PDFs, and
[ExcelJS](https://github.com/exceljs/exceljs) for writing) are vendored in
`vendor/` so the pages work fully offline.

## Project layout

```
index.html              # Bank Deposit tool
curascript.html         # Curascript Bills tool
assets/styles.css       # GATP styling (shared)

# Bank Deposit tool
assets/core.js          # SOP logic (parsing, TRN, customer mapping) — DOM-free, unit-testable
assets/xlsx-build.js    # builds the styled 3-sheet deposit workbook (ExcelJS)
assets/app.js           # UI controller (file reading, review table, download)

# Curascript Bills tool
assets/cura-core.js     # invoice field extraction + GL ship-to mapping — DOM-free, testable
assets/cura-xlsx.js     # builds the styled 2-sheet bill-import workbook (ExcelJS)
assets/cura-app.js      # UI controller (PDF parsing, GL learning, review, download)

# Vendored libraries (no CDN)
vendor/xlsx.full.min.js # SheetJS (reads .csv/.xls/.xlsx)
vendor/exceljs.min.js   # ExcelJS (writes styled .xlsx with formulas & comments)
vendor/pdf.min.js       # PDF.js (reads Curascript invoice PDFs in the browser)
vendor/pdf.worker.min.js# PDF.js worker
```
