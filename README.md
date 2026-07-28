# Healthnomics Deposits → Allocation &amp; Intercompany JE

A self-service web page that turns **Phreesia / Remote / Loyale bank deposit
registers** plus the **QBO Receive-Payment exports** for each Healthnomics-group
book into a single **allocation workbook** with **intercompany journal-entry
import sheets** and built-in validations.

It replaces the Access *"Database.mdb" DashBoard* deposit macro and follows the
GATP *PhreesiaLoyaleremote* SOP exactly. **Everything runs in the browser** — no
server, and no financial data ever leaves the user's machine.

**Live:** https://hn-deposit.vercel.app

---

## How to use

1. Open `index.html` (locally or from wherever you host it — see **Deploy**).
2. **Step 1 — Bank register**
   - Drop the bank deposit register (`.csv`, `.xls`, `.xlsx`) — one row per
     deposit with **Date**, a reference column (**Number** for Phreesia, or a
     **Description** for Remote/Loyale) and the deposit **Amount**.
   - Pick the **Deposit channel** (Phreesia / Remote / Loyale — controls how the
     reference is read), the **Book** whose bank received these deposits, the
     **Starting JN**, and an output name prefix.
3. **Step 2 — Entity payment exports**
   - Drop each entity's QBO "Receive Payment" list: **Healthnomics, Sagebrush,
     Hyson, SC-Old** (required) and **Roseff** (optional, reference-only).
   - Key columns: `Payment Date`, `Customer`, `Deposit To Account Name`,
     `Amount`, `Memo` (the remittance reference).
4. **Step 3 — Process &amp; allocate.**
5. **Step 4 — Review &amp; download** — check the validations and preview tabs,
   then download `‹Prefix›_Deposit_Allocation_‹range›.xlsx`.

## What the tool does (the 7 SOP steps)

1. **Reference number** — read from the register per channel. Rows with no
   derivable reference go to the **No Ref — Manual Review** tab (never dropped).
2. **Deposit register** — one row per deposit with a sequential **JN**.
3. **Match** each entity's payment `Memo` to a deposit `Reference Number` (exact
   match) and tag it with the receiving **Book Name**. Roseff is matched for
   reference only — no allocation, no JE.
4. **Aggregate** matched payments per Reference Number + Deposit-To account.
5. **Dataformat** — one row per deposit with 8 allocation columns +
   **Difference**:
   - *Undeposited* bucket = `Undeposited Funds-Allscript EOB` or
     `Undeposited Funds`.
   - *Copay* bucket = `Copay Clearing Account`.
   - Payments booked to any other account (Billpay, 340b, Pipeline, …) are
     ignored. `Difference = Deposit Amount − sum of the 8 columns`.
6. **Intercompany JEs** — one `JE_*` sheet per entity `X`. For deposits that
   landed in another book's bank (`Book ≠ X`) with non-zero `X` allocation:
   - **Debit** the receiving book's loan account (`X-Undeposited + X-Copay`).
   - **Credit** Undeposited (`−X-Undeposited`) — SC-Old credits plain
     `Undeposited Funds`.
   - **Credit** Copay Clearing (`−X-Copay`). Zero lines are skipped. SaasAnt
     journal-import layout; sorted by Memo then Amount descending.
7. **Output &amp; checks** — see below.

## Output workbook (GATP house style)

Tabs: **Dataformat**, **JE_Healthnomics**, **JE_Sagebrush**, **JE_Hyson**,
**JE_SCOld**, **No Ref — Manual Review**, **Summary**.

The **Summary** reports four validations:

1. Every Journal No on every JE sheet nets to exactly `0.00`.
2. Total of the 8 allocation columns + total Difference = total bank deposits.
3. Every deposit with `Difference ≠ 0` (unmatched / partial) is flagged.
4. Reference numbers matched in more than one entity's export are listed
   (shared refs are expected — one EOB deposit can carry several entities'
   payments).

Formatting: navy `#1F3864` headers, white bold Arial, alternating `#D9E1F2`
fills, frozen panes, gridlines off, `#,##0.00` amounts.

## Loan-account mapping (receiving book → debit account)

| Receiving book | Loan (debit) account | Undeposited credit |
|---|---|---|
| Healthnomics | `Loan_Healthnomic Partners LLC` | `Undeposited Funds-Allscript EOB` |
| Sagebrush | `Loan_Sagebrush` | `Undeposited Funds-Allscript EOB` |
| Hyson | `Loan to/from Hyson` | `Undeposited Funds-Allscript EOB` |
| SC-Old | `Loan_SC Old` | `Undeposited Funds` (exception) |

## Deploy

Static site — host the folder anywhere. This repo ships a `vercel.json`, so:

- **Vercel:** import the repo (or `vercel --prod`) — no build step, served static.
- **Any static host / intranet:** copy the folder and serve it.
- **Local:** open `index.html`, or run `python3 -m http.server` in the folder.

Libraries ([SheetJS](https://sheetjs.com) for reading,
[ExcelJS](https://github.com/exceljs/exceljs) for writing) are vendored in
`vendor/` so the page works fully offline.

## Project layout

```
index.html              # the page
assets/styles.css       # GATP styling
assets/core.js          # SOP engine (reference, matching, allocation, JEs) — DOM-free, testable
assets/xlsx-build.js    # builds the styled multi-tab workbook (ExcelJS)
assets/app.js           # UI controller (file reading, review tabs, download)
vendor/xlsx.full.min.js # SheetJS (reads .csv/.xls/.xlsx)
vendor/exceljs.min.js   # ExcelJS (writes styled .xlsx with formulas & comments)
vercel.json             # static hosting config
```
