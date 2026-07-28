# Cardinal Bills → QBO Import

A self-service web page that turns **Cardinal Health invoice PDFs** into a
**QuickBooks Online–ready bill-import file**, looking up each invoice's
accounting **Class** and **Category** from your **General Ledger** — following
the GATP SOP for recording Cardinal bills.

Anyone on the team can open the page, drop in the invoices + the GL, and
download a formatted `.xlsx` (or `.csv`). **Everything runs in the browser** —
no server, and no financial data ever leaves the user's machine.

> This repo also hosts the earlier **Bank Deposit → QBO Import** tool at
> [`deposit.html`](deposit.html) (there's a link in each page's header).

---

## How to use

1. Open `index.html` (locally or from wherever you host it — see **Deploy**).
2. **Step 1 — Upload your files**
   - **Cardinal invoices** — one or more `.pdf` files. Read straight from the
     PDF text layer; nothing is typed by hand.
   - **General Ledger** — the QuickBooks GL export (`.xlsx`/`.xls`/`.csv`). It
     supplies each ship-to's **Class** and **Category** (and confirms the vendor).
3. **Step 2 — Set parameters**
   - **Vendor name** — default `CARDINAL HEALTH` (used when the GL doesn't name
     the vendor; must match your QBO vendor).
   - **Client** — used in the output file name.
4. **Step 3 — Review & download**
   - Each bill shows its ship-to, resolved Class/Category, and amount.
   - Fix any cell flagged **[REVIEW NEEDED]** inline (Category / Class are editable).
   - Download the workbook (`.xlsx`) or a plain `.csv`.

## What the tool does (SOP rules)

**From each Cardinal invoice it extracts:**

| Field | Source on the invoice |
|---|---|
| Bill no | the `INVOICE` field |
| Bill date | `INVOICE DATE` |
| Due date | `TOTAL DUE BY` (falls back to `DUE DATE`) |
| Amount | `GRAND TOTAL` |
| Ship-To # | the `SHIP TO` number, read column-aware so it stays clean |
| Description / mailing address | the ship-to store name + address block |

**Then it looks the Ship-To number up in the General Ledger** to pull the
values the invoice can't give you:

- **Category** — the expense/COGS account that ship-to is booked to (e.g.
  `60007 COGS - Drug cost:Medical Supplies (Prescription 340B …)`).
- **Class** — the class on the recorded bill (e.g. `Wallgreens`, `Trinity`,
  `CVS (Wellpartner)`).
- **Vendor name** — confirmed against `CARDINAL HEALTH`.

**Anything it can't resolve is flagged `[REVIEW NEEDED]`, never guessed.** A
ship-to that isn't in the GL, or a field that didn't parse, is surfaced in the
review column (and highlighted red in the workbook) so nothing wrong is imported
silently.

## Output (the import template + a report)

The **Import** sheet matches the GATP template header exactly, one row per
invoice, ready to drop into a QBO bill importer (SaasAnt / Transaction Pro /
Business Importer):

```
vendor name | mailing address | bill date | due date | bill no |
category | description | amount | class | memo
```

Bill number and dates are stored as **text** so QBO reads them verbatim;
amounts are numeric. The **Summary** sheet is the SOP's review table —
`Invoice # · Invoice Date · Amount · Ship-To # · Class · Category · Review` —
with a `=SUM` total. A `.csv` of the same 10 columns is also available.

Formatting follows GATP house style: navy `#1F3864` header, white bold Arial,
alternating `#D9E1F2` fills, thin borders, frozen header row, gridlines off.

## Project layout

```
index.html                  # Cardinal Bills → QBO Import (this tool)
deposit.html                # Bank Deposit → QBO Import (earlier tool)
assets/
  cardinal-core.js          # invoice parsing + GL lookup (DOM-free, unit-tested)
  cardinal-xlsx.js          # builds the styled Import + Summary workbook (ExcelJS)
  cardinal-app.js           # UI controller (PDF read via pdf.js, GL via SheetJS)
  core.js / xlsx-build.js / app.js   # the deposit tool's logic
  styles.css                # shared GATP styling
vendor/
  pdf.min.js, pdf.worker.min.js  # pdf.js — reads the invoice PDF text layer
  xlsx.full.min.js               # SheetJS — reads the GL (.csv/.xls/.xlsx)
  exceljs.min.js                 # ExcelJS — writes the styled workbook
test/
  cardinal-core.test.js     # parsing + GL lookup, checked against the 7 samples
  cardinal-xlsx.test.js     # workbook + CSV shape
  cardinal-e2e.js           # optional full browser run (Playwright)
```

## Tests

```bash
npm test          # Node unit tests (parsing, GL lookup, workbook, CSV)
```

The unit tests validate the logic against the seven sample invoices and the
Sagebrush General Ledger fixtures in `test/fixtures/`.

Optional end-to-end browser check (needs Chromium + `playwright-core`):

```bash
CARDINAL_SAMPLES=/path/to/samples CHROME_PATH=/path/to/chrome \
  node test/cardinal-e2e.js
```

## Offline single-file build (use anywhere)

`Cardinal-Bills-QBO-Import-OFFLINE.html` is a **single self-contained file** — all
libraries (pdf.js + its worker, SheetJS, ExcelJS) and the app are embedded, so it
runs with **no internet, no server, and no install**. Save it anywhere (laptop,
USB stick, network drive) and double-click to open it in any modern browser. Files
are processed entirely on the machine; nothing is uploaded. Rebuild it after
changing the app with:

```bash
node scripts/build-offline.js   # → Cardinal-Bills-QBO-Import-OFFLINE.html
```

## Deploy

It's a static site — host the folder anywhere:

- **GitHub Pages:** repo → Settings → Pages → deploy from this branch, root.
- **Any static host / intranet:** copy the folder and serve it.
- **Local:** run `python3 -m http.server` in the folder and open the page.
  (pdf.js uses a web worker, so serve over `http://` rather than opening the
  file directly.)

No build step. All libraries are vendored in `vendor/` so the page works fully
offline.
