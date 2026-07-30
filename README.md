# Phreesia JE Creator

A self-service web page that matches **Phreesia deposits** against a **Payments
export** by reference number and produces a **QuickBooks-ready Journal Entry
import workbook** with a built-in reconciliation — following the GATP SOP
*"Phreesia JE creation."*

Drop in two files, confirm the accounts, and download a formatted `.xlsx`.
**Everything runs in the browser** — no server, and no financial data ever
leaves the user's machine.

> The earlier **Bank Deposit → QBO Import** tool still lives at
> [`bank-deposit.html`](bank-deposit.html).

---

## The rule it implements

Each Phreesia deposit is matched to the Payments export on
**Phreesia `Number` = Payments `Reference No`**:

- **Matched** deposit → move **11001 Undeposited Funds-Allscript EOB**
  *through* **11003 Phreesia Clearing**.
- **Unmatched** deposit → move **11007 Unapplied Allscript Deposits**
  *through* **11003 Phreesia Clearing**.

Every deposit becomes one balanced Journal Entry (two lines sharing one Journal
No = the deposit number):

| Line | Account | Amount |
|---|---|---|
| 1 | `Clearing Accounts:Phreesia Clearing` (11003) | `+ amount` |
| 2 | target account (11001 matched / 11007 unmatched) | `- amount` |

Each entry nets to `0.00`, and the workbook's grand total does too.

## How to use

1. Open `index.html` (locally or from wherever you host it — see **Deploy**).
2. **Step 1 — Upload two files**
   - **Phreesia input** (`.csv`/`.xls`/`.xlsx`) with columns `Date`, `Number`,
     `Amount`.
   - **Payments export** (`.csv`/`.xls`/`.xlsx`) with a `Reference No` column
     (large multi-thousand-row files are fine — parsing runs in the browser).
3. **Step 2 — Set parameters** (defaults follow the SOP and the JE sample)
   - The three account names (11003 conduit, 11001 matched, 11007 unmatched).
   - **Class** (default `Corporate`).
   - **Journal date** — each deposit's own date, or one date for all.
   - **Flip sign** — book the clearing line as a credit instead of a debit.
   - **Include $0 deposits** — off by default (a $0 journal has no effect).
4. **Step 3 — Review & download**
   - Check the match counts and that the **JE nets to zero**.
   - Download `Phreesia_JE_Import_<date>.xlsx`.

## Output workbook (4 sheets, GATP house style)

- **JE Import** — every journal line (matched **and** unmatched) for a single
  import: `Journal No | Journal Date | Memo | Account | Amount | Description |
  Name | Location | Class | Book`, two lines per deposit, with a `=SUM` total
  that must read `0.00`.
- **Matched JE (11001)** — only the matched deposits' journals (→ Undeposited
  Funds-Allscript EOB).
- **Unmatched JE (11007)** — only the unmatched deposits' journals. Journal
  entries **are** created for these too, moving Unapplied Allscript Deposits
  through Phreesia Clearing.
- **Reconciliation** — count/amount cross-checks (including matched vs unmatched
  journal counts) ending in `OK / MISMATCH`.

Numbers (Journal No / Memo / Description) are written as **text** so leading
digits are preserved.

## Live deployment

**https://phreesia-je-creator.vercel.app** (production, on Vercel).

How that hosted page is wired: it's a thin `index.html` that pulls the CSS and
the three `assets/phreesia-*.js` modules straight from this **public** repo via
jsDelivr's GitHub CDN, pinned to an immutable commit SHA — so the deployed app
logic is byte-identical to the tested files here. The `xlsx` / `exceljs`
libraries come from jsDelivr's npm CDN. Your uploaded spreadsheets are still
parsed and written entirely in your browser; nothing is sent anywhere.

- Because the hosted page loads its code from this repo, **the repo must stay
  public** for that URL to keep working.
- **Fully self-hosted alternative (recommended long-term):** connect this repo
  to Vercel's Git integration (framework preset **Other**). Vercel then serves
  the repo's own `index.html` + `assets/` + `vendor/` directly, with no external
  code dependency at all. The repo is already Vercel-ready (`vercel.json`).

## Deploy it yourself

It's a static site — no build step.

- **Vercel (Git):** import the repo (framework preset **Other**); `vercel.json`
  is included.
- **Any static host / intranet:** copy the folder and serve it.
- **Local:** open `index.html`, or run `python3 -m http.server` in the folder.

Libraries ([SheetJS](https://sheetjs.com) for reading, [ExcelJS](https://github.com/exceljs/exceljs)
for writing) load from a CDN with a **local vendored fallback** in `vendor/` —
so a hosted deploy stays lightweight while a local copy still works offline.
Either way the libraries are just code: your uploaded data is never sent
anywhere, it's parsed and written entirely in the browser.

## Project layout

```
index.html                 # Phreesia JE Creator (the page)
bank-deposit.html          # earlier Bank Deposit → QBO Import tool
assets/phreesia-core.js    # matching + JE logic (DOM-free, unit-testable)
assets/phreesia-xlsx.js    # builds the styled 3-sheet workbook (ExcelJS)
assets/phreesia-app.js     # UI controller (file reading, review, download)
assets/styles.css          # GATP styling (shared by both tools)
assets/core.js             # bank-deposit SOP logic
assets/xlsx-build.js       # bank-deposit workbook builder
assets/app.js              # bank-deposit UI controller
vendor/xlsx.full.min.js    # SheetJS (reads .csv/.xls/.xlsx)
vendor/exceljs.min.js      # ExcelJS (writes styled .xlsx with formulas)
vercel.json                # static-host headers / clean URLs
```
