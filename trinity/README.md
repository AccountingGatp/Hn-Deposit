# Trinity Pharmacy — Monthly Payment/Sales Import

Browser app that implements the SOP *"Trinity Pharmacy Monthly Payment/Sales Import (AI Runbook)"*.
It replaces `PaymentSales_Trinity.accdb` (DashBoard → Import → Run) **and** the reviewer's manual Excel
clean-up. Everything runs in the browser and nothing is posted to the books.

**Open:** `/trinity/` on the deployed site, or double-click `../Trinity-Payment-Import.html` (offline single file).

## Inputs (first sheet, header in row 1)
| Input | Required columns |
|---|---|
| `<Mon>_Provider_Pay.xlsx` | Rx number, Dispense date, Patient name, Remit amt, Remit date, Check/ACH number, Check/ACH date |
| `Trinity_Pharmacy_LLC_A_R_Aging_Detail_Report.xlsx` (as of month end) | Date, Transaction Type, Num, Customer, Open Balance |

A missing column is a **Stop** — the app names the column and file.

## Outputs
1. `Import_Trinity_<Mon>.xlsx` — `Sheet1`, 8 fixed columns (Ref No, Remit date, Customer, Payment method=Check,
   Deposit to account name=Undeposited Funds, Invoice number *as text*, Remit amt, Reference No).
2. `Working_Trinity_<Mon>.xlsx` — RecordGr0, RecordGr0_1, Record Rest, ArReport, Pivot (+SUM), Advance (+SUM), Diff29,
   ImportSheet (+ legacy tie-out formula block), TieOut (+ the 9 SOP checks and alerts), Review_Log.
3. Reviewer note — tie-out, Advance count, every judgment call, checks and alerts (copy or download `.txt`).

## Logic
Steps A–H of the SOP, ported line-for-line from the SOP's reference Python script
(`reference/trinity_payment_import.py`), including the three fixes over the legacy tool:
one row per invoice (latest remit date), netting reversal/rebill pairs in Advance, and re-pointing Inv_Rest rows
to the Rx's open invoices without ever exceeding the open balance (excess → Advance).
Stops/alerts per SOP §7: tie-out ≠ $0.00, Advance > 10% of source, blank customer / non-positive rows,
overpayments, RecordGr0_1 rows, duplicate A/R Nums with different customers.

## Files
```
index.html               page (uses ../assets/styles.css and ../vendor/ libraries)
assets/trinity-core.js   SOP logic — DOM-free, runs in Node for tests
assets/trinity-xlsx.js   builds the Import and Working workbooks (ExcelJS)
assets/trinity-app.js    UI controller
assets/trinity.css       page styles
build-standalone.js      regenerates ../Trinity-Payment-Import.html (run: node trinity/build-standalone.js)
reference/               SOP reference Python implementation (test oracle)
test/make_fixture.py     synthetic Provider Pay + A/R pair hitting every SOP branch
test/parity.js           compares the JS output with the Python reference output
```

## Parity test
```bash
python3 trinity/test/make_fixture.py /tmp/fx 1
python3 trinity/reference/trinity_payment_import.py /tmp/fx/Sep_Provider_Pay.xlsx /tmp/fx/Trinity_Pharmacy_LLC_A_R_Aging_Detail_Report.xlsx Sep /tmp/fx/py
npm i --no-save xlsx@0.18.5 && node trinity/test/parity.js /tmp/fx/Sep_Provider_Pay.xlsx /tmp/fx/Trinity_Pharmacy_LLC_A_R_Aging_Detail_Report.xlsx /tmp/fx/py/Import_Trinity_Sep.xlsx /tmp/fx/py/Working_Trinity_Sep.xlsx
```
Before relying on it, run once on the real September 2026 files and confirm: 1,142 import rows,
Import $900,460.82, Advance −$32,818.79, source $867,642.03, difference $0.00, 27 log lines.
