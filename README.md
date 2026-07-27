# Healthnomics Group — Deposit Allocation & Intercompany JE Builder

A self-service web app that turns **bank deposit registers** + **QBO "Receive
Payment" exports** into a **monthly deposit allocation sheet** and a set of
**intercompany journal-entry import sheets** for the Healthnomics group —
following the GATP SOP that replaces the Access *"Database.mdb" DashBoard*
deposit macro.

**Everything runs in the browser.** No server, no build step, and no financial
data ever leaves the user's machine.

---

## How to use

1. Open the app (see **Deploy** below) or `index.html` locally.
2. **Step 1 — Bank deposit register(s).** Add one or more bank exports and set
   each file's **book** (which bank account received the deposits:
   Healthnomics, Sagebrush, Hyson, SC-Old). A file with a `Cname`/`Book`
   column is honoured per-row automatically. Required columns: `Date`,
   `Description`, and a deposit amount (`Credit Amount` / `Received`).
3. **Step 2 — Payment exports.** Add one QBO "Receive Payment" export per
   entity. The entity is guessed from the file name — correct it if needed.
   Required columns: `Memo` (the remittance reference), `Deposit To Account
   Name`, `Amount`. **Roseff** is matched for reference only (no allocation,
   no JE).
4. **Step 3 — Build**, then **Step 4 — Review & download** the workbook.

## What the tool does (SOP rules)

- **Step 1 — Reference number.** From each bank description: text after
  `TRN*1*` up to the next `*`; otherwise a plain numeric/EFT trace as-is;
  otherwise blank → the **No Ref — Manual Review** tab (never dropped).
- **Step 2 — Deposit register.** One row per deposit with Date, Book Name,
  Reference Number, Deposit Amount and a sequential **JN**.
- **Step 3 — Match** each entity's payments where `Memo = Reference Number`
  (exact). Only matched payments participate; Roseff is reference-only.
- **Step 4 — Aggregate** matched payments per entity by Reference Number +
  Deposit-To account.
- **Step 5 — Dataformat.** Eight allocation columns
  (`Hn/Sagebrush/Hyson/SC old` × `Undeposited/Copay`) plus **Difference** =
  Deposit − sum of the eight. *Undeposited* = `Undeposited Funds-Allscript
  EOB` / `Undeposited Funds`; *Copay* = `Copay Clearing Account`. Payments to
  any other deposit-to account are ignored (and surfaced on the Summary).
- **Step 6 — Intercompany JEs.** For each entity **X**, deposits where the
  receiving book ≠ X but X's columns are non-zero produce up to 3 balanced
  lines: **debit** the receiving book's loan account (`X-Undeposited +
  X-Copay`), **credit** X's undeposited account (`−X-Undeposited`; SC-Old
  credits plain `Undeposited Funds`), **credit** `Copay Clearing Account`
  (`−X-Copay`). Zero lines skipped; own-bank deposits get no JE. Sorted by
  Memo, then Amount descending.
- **Step 7 — Output & checks** (below).

## Output workbook (GATP house style)

Tabs: **Dataformat**, **JE_Healthnomics**, **JE_Sagebrush**, **JE_Hyson**,
**JE_SCOld**, **No Ref — Manual Review**, **Summary**.

The **Summary** validates and reports:

- Every Journal No on every JE sheet nets to exactly `0.00`.
- Sum of the 8 allocation columns + total Difference = total bank deposits.
- Every deposit with Difference ≠ 0 (unmatched / partially matched).
- Reference numbers matched in more than one entity's export (shared EOB
  deposits — expected, listed for visibility).

Formatting: navy `#1F3864` headers, white bold Arial, alternating `#D9E1F2`
fills, frozen header row, gridlines off, `#,##0.00` amounts. Reference numbers
are stored as text so leading digits are preserved.

## Deploy

Static site — host the folder anywhere.

- **Vercel:** `vercel` (or the Vercel dashboard → import the repo). `vercel.json`
  is included; there is no build step (`outputDirectory` = repo root).
- **Any static host / intranet:** copy the folder and serve it.
- **Local:** open `index.html`, or run `python3 -m http.server` in the folder.

Libraries ([SheetJS](https://sheetjs.com) for reading,
[ExcelJS](https://github.com/exceljs/exceljs) for writing) are vendored in
`vendor/` so the page works fully offline.

## Project layout

```
index.html              # the page
assets/styles.css       # GATP styling
assets/core.js          # SOP logic (ref extraction, matching, allocation, JE) — DOM-free, testable
assets/xlsx-build.js    # builds the styled 7-tab workbook (ExcelJS)
assets/app.js           # UI controller (multi-file upload, book/entity assignment, review, download)
vendor/xlsx.full.min.js # SheetJS (reads .csv/.xls/.xlsx)
vendor/exceljs.min.js   # ExcelJS (writes styled .xlsx with formulas)
vercel.json             # static deploy config
```
