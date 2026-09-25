# Intercompany Ledger Reconciliation (SOP IC-01)

A browser app that runs **SOP IC-01: Intercompany Ledger Reconciliation (Multi-Entity)**.
Drop in every intercompany ledger export. It reconciles each entity pair, finds every
entry recorded in one book and missing from the other, sorts the variances into
Genuine, Timing or Misposted, drafts balanced journal entries, and gives you the
reviewer workbook.

**Everything runs in the browser.** There is no server, and no ledger data leaves
your machine.

## Two ways to use it

| | |
|---|---|
| **Hosted (Vercel)** | Deploy this folder as a static site (see **Deploy to Vercel**) and share the URL. |
| **Local / offline** | Open `Intercompany-Reconciliation-Offline.html`. It is one file with everything inlined, and it runs by double-click with no internet. You can email it to a colleague. |

## How to use

1. **Upload the ledgers.** You need one QBO *Transaction Report* or *Transaction
   Detail by Account* per entity per intercompany account, for the same period on
   an accrual basis, as `.xlsx`, `.xls` or `.csv`. Row 1 holds the entity's legal
   name. Below it come the header, the account title row, `Beginning Balance`, the
   detail rows, and `Total for …`. Column order and labels are read from each
   file's own header, so either `Amount` or `Increase/Decrease` or `Debit/Credit`
   works.
2. **Set the parameters.** These are the client, the **period end** (its month is
   the open month), the date tolerance (±7 days by default; try 15 for month-end
   recharges), entity aliases (`CODE=Full Legal Name`, one per line), and the
   "prepared by" name.
3. **Review.**
   - **Stop and ask** (SOP §9). This lists any unparseable file, a rebuilt balance
     that doesn't equal the stated one, an unmapped account title, an opening
     balance difference, an unreconciled difference, and any entry that is
     ≥ $10,000 or a reclass.
   - **Intake & mapping.** Check that the rebuilt balance equals the stated balance
     for every file. Confirm any mapping marked *inferred by elimination* or *from
     file name*. You can override the counterparty, entity code, classification
     (receivable/payable) or debit sign here.
   - **Missing transactions.** You can override the category and give a reason
     (SOP 5.3).
   - Every change re-runs the reconciliation instantly.
4. **Download** the workbook `Intercompany_Reconciliation_<Client>_<MonYYYY>.xlsx`
   and `run_log.json`, and copy the SOP §8 chat summary.

## What the engine does (SOP §4)

| SOP step | Implementation |
|---|---|
| 2 Intake | Rebuilds each ledger as opening + activity and checks it against the stated running balance. It flips the Increase/Decrease or Debit/Credit sign if the balance proves that is needed, and reports the first row where the balance breaks. A zero-activity ledger is valid and is treated as dormant. |
| 3 Mapping | Maps each account title to a counterparty using aliases, fuzzy name match (which handles misspellings such as *Eldersberg*), ALL-CAPS abbreviations, and the file name. It falls back to **elimination** and always warns when it does. A one-sided ledger is reported as *not reconciled – counterparty ledger not provided*. |
| 4 Sign factor | Opening A = B gives +1. A = −B gives −1. If neither holds, it uses the factor with the best match count and warns. The factor sits in cell **E7** on each pair tab. |
| 5.1 Matching | Matches equal amounts after the factor (±$0.005) with dates within ±max-days. Pairing is greedy, closest date first, and each line is used once. Memo text is ignored. A date difference is flagged, and flagged **CROSSES MONTH-END** where the dates fall in different months. |
| 5.2 Rule-outs | Checks for cross-pair **mispostings** (A → B → C), with the reclass drafted in the entity that posted the item. Excludes class/reallocation entries that net to $0 inside one book. Tests **combined postings** (one line equal to 2–3 lines in the same month). |
| 5.3 Classification | **Genuine**: a closed month, or the missing book has already recorded a later item from the same payer in the same direction. **Timing**: open month with no later item yet. **Misposted**: found in the wrong IC account. |
| 5.4 Dr/Cr | Takes each ledger's debit sign from its classification, or from the cash payments and receipts on the ledger. The offset account copies how that entity booked earlier items from the same payee; otherwise it is Bank for transfers and payments, or Expense for recharges. Every JE balances. |
| 6 Conclusions | Drafts the per-pair finding (column M), the key findings, the agreed balance in words (e.g. *Eldersburg owes NEC $397,896.74*), and the observations: duplicates, date differences, transfer coding, dormant pairs, contrary balances, large or round JEs, and process gaps. Each observation has a High, Medium or Low priority. |
| 7 QC | The Summary tab carries formula-driven PASS/FAIL checks: rebuilt − stated = 0, opening difference = 0, unreconciled = 0, missing total = Σ\|variance\|, and JEs balance. It also lists the reviewer's manual checks. |

## Workbook (SOP §5)

The workbook has these tabs: `Summary` · `<A>-<B> Recon` (one per pair) ·
`Missing Transactions` · `Proposed JEs` · `Observations` · `Intake`.

- Arial throughout.
- Blue font marks values keyed from the source files, green marks cross-tab links,
  and black marks formulas.
- Fills: green for matched, yellow for timing, red for genuine or misposted.
- Totals are formulas, never hard-coded values. Freeze panes are set on the
  header rows.
- The file recalculates on open, and every formula also stores its computed value.

**Controls (SOP §7):** the tool never posts to QuickBooks, and all JEs are
proposals. The CPA reviewer initials the Summary. Keep the source files,
`run_log.json` and the workbook together in the client folder.

## Regression test (SOP Appendix A)

`samples/` contains synthetic ledgers that reproduce the Appendix A figures for NEC,
ELD and SER from Jan to Sep 2026.

```
node tools/make-samples.js        # regenerate samples/*.xlsx
node tools/regression-test.js     # 36 checks: factors, balances, variances, 76/72 matches,
                                  # missing $4,735.91 = $3,009.27 genuine + $1,726.64 timing,
                                  # observations, elimination mapping, agreed balance, JEs balance
node tools/regression-test.js path/to/ledgers --xlsx out.xlsx   # run on real files
```

If a change to `assets/ic-core.js` breaks these numbers, fix the change before
using the tool on client files. Run the test against the real September 2026
ledgers as well, as the SOP requires.

## Deploy to Vercel

This is a static site with no build step and no `package.json`.

1. In Vercel, choose **Add New… → Project** and import the `Hn-Deposit` repository.
2. Set **Root Directory** to `ic-recon`, **Framework Preset** to *Other*, and leave
   the build command empty.
3. Deploy. `vercel.json` adds security headers, including a strict CSP.

Alternatively, run `npx vercel --prod` from inside `ic-recon/`.

## Rebuilding the offline file

After changing anything in `assets/`, run:

```
node tools/build-standalone.js    # rewrites Intercompany-Reconciliation-Offline.html
```

## Layout

```
index.html                              the app
Intercompany-Reconciliation-Offline.html  single-file offline build (generated)
assets/ic-core.js      reconciliation engine (DOM-free, used by the browser and Node tests)
assets/ic-xlsx.js      builds the SOP workbook with ExcelJS
assets/ic-app.js       UI controller
assets/styles.css      GATP styling
vendor/                SheetJS (read .xls/.xlsx/.csv) and ExcelJS (write .xlsx), vendored for offline use
samples/               Appendix A sample ledgers + download page
tools/                 sample generator, regression test, offline builder
vercel.json            Vercel static config + headers
```
