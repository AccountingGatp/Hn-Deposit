# GATP → QBO Import Tools

A small, self-hosted static site with two self-service tools that turn source
documents into **QuickBooks Online–ready import files**. **Everything runs in the
browser** — no server, and no financial data ever leaves the user's machine.

| Page | Turns… | …into |
|---|---|---|
| [`index.html`](index.html) | a **bank deposits export** + Customers list | a QBO **deposit** import workbook (with reconciliation) |
| [`amerisource.html`](amerisource.html) | **Amerisource/Cencora invoice PDFs** + a QuickBooks **General Ledger** | a QBO **Bill** import workbook (with review sheet) |

The two pages share the same styling and vendored libraries; the header of each
links to the other.

---

# 1 · Amerisource Bills → QBO Bill Import

`amerisource.html` — records Amerisource/Cencora vendor bills, following the GATP
SOP for processing Amerisource invoices.

## How to use

1. Open `amerisource.html`.
2. **Step 1 — Upload**
   - **Amerisource invoices** — drop one or more invoice **PDFs**, or a **`.zip`**
     of them (Mac `__MACOSX`/dot-files and non-PDFs are ignored automatically).
   - **General Ledger** — the client's QuickBooks **GL detail export**
     (`.xls`/`.xlsx`). This is the reference that tells the tool, for each ship-to
     program, which **Class**, **Category** (expense/COGS account), **memo** and
     **mailing address** the client already uses.
3. **Step 2 — Prepare** — set the client name (used only in the file name) and
   click **Prepare Bill import**.
4. **Step 3 — Review & download** — check the preview and the flagged rows, then
   download the `.xlsx` (or a plain import `.csv`).

## What the tool does (SOP rules)

- **Extracts from each invoice PDF:** Invoice #, Invoice Date, Due Date, Total
  Amount, and the **Customer (ship-to) Number** (e.g. `100564146 / 100564146`).
  Due date falls back to invoice date + 30 days if the field can't be read.
- **Looks the Customer Number up in the General Ledger.** For every Amerisource
  `Bill`/`Vendor Credit` line whose memo begins with that number, it learns the
  **Vendor**, the **Class** (most common wins; conflicts are flagged), the
  **Category** (the expense/COGS account), and the **memo / mailing-address**
  block — then reuses exactly what the client already uses.
- **One row per invoice**, in the exact template column order:
  `vendor name · mailing address · bill date · due date · bill no · category ·
  description · amount · class · memo`.
- **Never guesses silently.** Missing invoice fields, a customer number that
  isn't in the GL, or an ambiguous Class are all flagged **`[REVIEW NEEDED]`**
  (highlighted in the sheet and listed in the review panel).

## Output workbook (2 sheets)

- **Bill Import** — the exact 10 template columns, one row per invoice, ready to
  drop into QBO (Saasant / Transaction Pro). Amounts are real numbers; any
  `[REVIEW NEEDED]` cell is highlighted.
- **Summary & Review** — per-invoice audit (Bill #, dates, amount, customer #,
  program, class, category, matched?, flags) with a grand total and per-class
  subtotals.

A plain **`.csv`** of the Bill Import sheet is also downloadable.

## Offline single-file build (use anywhere)

`offline/Amerisource_QBO_Import_offline.html` is a **fully self-contained** copy of
the tool — the stylesheet, app modules and every library (SheetJS, ExcelJS, JSZip,
pdf.js incl. its worker) are inlined into one HTML file. **No server and no
internet required:** copy it to any machine (or a USB stick), double-click to open
it in a browser, and it works — invoices and GL never leave the computer.

Rebuild it after changing `assets/` or `vendor/`:

```
python3 tools/build-offline.py   # -> offline/Amerisource_QBO_Import_offline.html
```

---

# 2 · Bank Deposit → QBO Import Sheet

`index.html` — a self-service web page that turns a **bank deposits export** into
a **QuickBooks Online–ready import workbook** with a built-in reconciliation —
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

No build step. All libraries are vendored in `vendor/` so both pages work fully
offline: [SheetJS](https://sheetjs.com) (reads `.csv/.xls/.xlsx`),
[ExcelJS](https://github.com/exceljs/exceljs) (writes styled `.xlsx`),
[pdf.js](https://mozilla.github.io/pdf.js/) (reads invoice PDFs) and
[JSZip](https://stuk.github.io/jszip/) (reads a `.zip` of invoices).

## Project layout

```
index.html              # Bank Deposit → QBO page
amerisource.html        # Amerisource Bills → QBO page
assets/styles.css       # shared GATP styling

assets/core.js          # Bank-deposit SOP logic (DOM-free, unit-testable)
assets/xlsx-build.js    # Bank-deposit workbook builder (ExcelJS)
assets/app.js           # Bank-deposit UI controller

assets/ameri-core.js    # Amerisource logic: PDF-text & GL parsing, join, flags — DOM-free, testable
assets/ameri-xlsx.js    # Amerisource workbook builder (Bill Import + Summary & Review)
assets/ameri-app.js     # Amerisource UI controller (pdf.js / SheetJS / JSZip intake)

vendor/xlsx.full.min.js # SheetJS  (reads .csv/.xls/.xlsx)
vendor/exceljs.min.js   # ExcelJS  (writes styled .xlsx)
vendor/pdf.min.js       # pdf.js   (reads invoice PDFs)  + pdf.worker.min.js
vendor/jszip.min.js     # JSZip    (reads a .zip of invoices)
```
