# AP Review — Phase 1 (Vendor Categorisation & COGS Reconciliation)

A self-service web page for two Accounts-Payable review checks. Drop in a
QuickBooks export, review the findings on screen, and download a **GATP-format
Excel workbook**. **All processing runs in the browser** — the uploaded file
never leaves the user's machine (only the spreadsheet libraries load from a CDN).

**Live app:** https://gatp-ap-review-phase1-gatp.vercel.app/ (deployed on Vercel).
Source lives under `ap-review/`.

---

## Tool 1 — Vendor Categorisation

Finds every vendor that has been booked under **more than one COA** (Chart of
Accounts category).

- **Input:** a *Transaction List by Vendor* report from QuickBooks (this year to
  date, or the current month plus the last 3 months) as `.xlsx`, `.xls` or `.csv`.
- **Rules:**
  - The **Split** column is treated as the COA. The **Account** column (source
    bank/card) is ignored.
  - Rows whose Split shows **`-Split-`** are skipped (the real COA isn't visible).
  - Handles both the flat layout (a Vendor/Name column on each row) and the
    grouped QuickBooks layout (vendor header rows with transactions beneath).
- **Output table:** Vendor Name (shown once per group) · COA's (one per row) ·
  Month(s) Used (chronological, comma-separated). Sorted by the most-categorised
  vendors first, then alphabetical.

## Tool 2 — COGS Reconciliation

Enforces that every bill sharing the same **account number** carries exactly
**one Category** and **one Class**.

- **Input:** an Expenses/Bills register (`.xlsx`, `.xls` or `.csv`) with columns
  like `Date, Type, No., Payee, Class, Category, Memo, Total`.
- **How the account number is identified (from the Memo):**
  1. A leading run of **4+ digits** is the account number (leading zeros
     preserved — treated as text).
  2. Otherwise, the ship-to **name** up to and including `340B` (or up to the
     first street number) — labelled a name-based key.
  3. Blank / unidentifiable memos are listed separately (unverifiable).
- **Exclusions:** bills categorised as **`Pharmacy Expense`** are dropped before
  grouping.
- **Analysis:** groups by account key; counts distinct Categories and Classes;
  status = `OK` / `CATEGORY MISMATCH` / `CLASS MISMATCH` / `CATEGORY+CLASS
  MISMATCH`. Likely data-entry typos (a key that is a truncated/variant form of
  another with the same payee, e.g. `057234776` vs `2057234776`) are **noted**
  but kept as distinct keys. Every distinct value is shown with its bill count;
  any majority is flagged as a *review suggestion only* — the tool never asserts
  which value is correct.
- **Output — a 4-sheet GATP workbook:**
  1. **Summary** — counts + accounts requiring correction + typo notes.
  2. **Account Reconciliation** — one row per account (key type, key, # bills,
     total $, # categories/classes with counts, status); mismatches on top; TOTAL.
  3. **Exceptions (Detail)** — every bill on a flagged account, with minority
     Category/Class values highlighted for line-by-line correction.
  4. **No Account # (Unverifiable)** — bills with no identifiable account.

---

## Project layout

```
ap-review/
  index.html            # the page (two tabs)
  assets/styles.css     # GATP styling + tab styling
  assets/core-ap.js     # analysis engines (DOM-free, unit-testable)
  assets/xlsx-ap.js     # GATP-styled workbook builders (ExcelJS)
  assets/app-ap.js      # UI controller (file reading, tables, download)
```

House style: navy `#1F3864` headers, white bold Arial, alternating `#D9E1F2`
fills, thin borders, frozen header row, gridlines off, Arial 10 body,
`#,##0.00` amounts, formula-driven totals.

## Libraries

- [SheetJS](https://sheetjs.com) — reads `.csv` / `.xls` / `.xlsx`.
- [ExcelJS](https://github.com/exceljs/exceljs) — writes the styled workbook.

Both load from CDN. Uploaded data is parsed and written entirely client-side.

## Deploy

Static site — no build step.

- **Live:** https://gatp-ap-review-phase1-gatp.vercel.app/ (Vercel project
  `gatp-ap-review-phase1`, team `gatp`). Vercel Authentication is disabled so the
  page is publicly reachable.
- **Self-contained build:** `dist/index.html` is a single-file version (CSS + JS
  inlined; SheetJS/ExcelJS from CDN). Host it anywhere or open it directly.
- **Locally from source:** `python3 -m http.server` from the repo root, then open
  `/ap-review/`.
