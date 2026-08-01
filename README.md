# GATP Accounting Tools

Browser-based bookkeeping utilities by **GATP Solutions**. Every tool runs
**entirely in the browser** — no server, and no financial data ever leaves the
user's machine. `index.html` is a small hub linking to each tool.

| Tool | Page | What it does |
|---|---|---|
| **Payroll Journal Entry → QBO** | `payroll-je.html` | Build a balanced payroll JE in RightTool import format for QuickBooks Online. |
| **Bank Deposit → QBO Import Sheet** | `bank-deposit.html` | Convert a bank deposits export into a QBO import workbook with reconciliation. |

---

## Payroll Journal Entry → QBO (RightTool import)

Implements the GATP *"Payroll Journal Entry for QBO (RightTool import)"* SOP.
You **upload the provider's payroll report and (optionally) your JE template**,
and the tool extracts the data and produces one combined, self-balancing journal
entry as a line table in your template's format (default RightTool):

```
ACCOUNT | DEBITS | CREDITS | DESCRIPTION | NAME | LOCATION | CLASS
```

### How to use

1. Open `payroll-je.html`.
2. **Upload the Paychex payroll report** — the **Payroll Details** report as a
   **PDF** (recommended), or a CSV/Excel export. The app reads each employee's
   wages, taxes and net pay, the 1099 contractor compensation, the state, and
   the company-total employer taxes, and fills the grids below.
3. **Upload the JE template** (optional) — the file whose columns you want the
   JE in (e.g. your RightTool import sheet). The app reads its column order and
   your default **Class**/**Location**. Skip it to use the standard RightTool
   format.
4. **Review the extracted rows** — confirm each **NAME matches your QBO name
   list** (the report's "Last, First" order may differ) and the amounts are
   right. The **Check** column flags any employee row where gross ≠ taxes + net.
   Add/remove/paste rows as needed.
5. **Build & validate JE** — review the reconciliation tiles (debits = credits,
   Payroll Payable total) and the line table, then **Download JE** (in the
   template's format) or **Copy table (TSV)**.

> The PDF/Excel reader libraries (pdf.js, SheetJS) load from a CDN, but your
> payroll data is parsed entirely in your browser and is never uploaded.

### The rules it applies (from the SOP)

- **W-2 employees:** debit `Payroll Expenses:Payroll wages` (Regular); credit
  `Payroll Payable:FED FIT` / `FED SOCSEC` / `FED MEDCARE` for each tax actually
  withheld; credit `Payroll Payable` for net pay. Only withheld taxes get a line.
- **1099 contractors:** debit `Payroll Expenses:1099 Compensation`, credit
  `Payroll Payable`.
- **Employer taxes (once, company level, blank NAME):**
  - `Payroll Expenses:Payroll Taxes:FED SOCSEC` / `Payroll Payable:FED SOCSEC-ER`
  - `Payroll Expenses:Payroll Taxes:FED MEDCARE` / `Payroll Payable:FED MEDCARE-ER`
  - `Payroll Expenses:Payroll Taxes:<ST> SUI-ER` / `Payroll Payable:<ST> SUI-ER`
  - `Payroll Expenses:Payroll Taxes:FED FUTA` / `Payroll Payable:FED FUTA-ER` (if present)
- **Validation:** every employee block self-balances; total debits = total
  credits; anything that doesn't reconcile is **flagged, never forced**.
- LOCATION is blank and CLASS is `Consolidated:Non 340B` on every line unless
  changed in settings. Amounts keep the `$#,##0.00` format.

Output file: `‹Client›_Payroll_JE_‹date›.csv`.

---

## Bank Deposit → QBO Import Sheet

See **[bank-deposit.html](bank-deposit.html)** — turns a bank deposits export
into a formatted 3-sheet QBO import workbook (`.xlsx`) with a reconciliation.
(SheetJS + ExcelJS are vendored in `vendor/` so it works offline.)

---

## Deploy

Static site — host the folder anywhere. No build step.

- **Vercel:** import the repo (or run `vercel`); `vercel.json` enables clean URLs.
- **GitHub Pages / any static host:** serve the folder as-is.
- **Local:** open `index.html`, or run `python3 -m http.server` in the folder.

## Project layout

```
index.html                # tool hub (landing page)
payroll-je.html           # Payroll JE → QBO tool
bank-deposit.html         # Bank Deposit → QBO tool
assets/payroll-core.js    # Payroll JE SOP logic (DOM-free, unit-testable)
assets/payroll-app.js     # Payroll JE UI controller
assets/payroll.css        # Payroll JE / hub styling
assets/styles.css         # shared GATP styling
assets/core.js            # Bank tool logic
assets/app.js             # Bank tool UI
assets/xlsx-build.js      # Bank tool workbook builder (ExcelJS)
vendor/                   # SheetJS + ExcelJS (bank tool, vendored — no CDN)
vercel.json               # static hosting config
```
