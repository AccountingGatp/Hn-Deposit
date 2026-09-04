# Remote Deposit Check Extractor

A standalone Next.js app that reads a scanned **remote-deposit PDF batch** (one
PDF per bank deposit, containing images of every check/money order in it) and
produces an Excel workbook with one row per item: `Date | Description | Received`.

This is a **new, separate app** — it does not touch or share code with the
`Bank-Deposit-QBO-Import` tool elsewhere in this repo. It lives entirely in
this `remote-deposit-check-extractor/` folder with its own `package.json`.

## Why a rebuild, not a patch

The previous version (deployed at the `remote-deposit-check-extractor.vercel.app`
URL) was compared against a manually-verified answer key for a 10-file batch.
It got it wrong in a consistent, diagnosable way:

| Symptom in the old output | Root cause |
|---|---|
| Same check listed twice (e.g. `70004159` and `S2 70004158`, both $81.10) | It treated the **front and back** scan of one physical check as two separate items |
| Nonsense amounts (e.g. `$16,326.25`) and swapped digits (`0060596496` vs `0060586496`) | Nothing verified the reading — a misread MICR/amount digit just went straight to output |
| Wrong or missing dates (`06/17/2021`, blank) | It tried to read a date off the check image itself instead of using the deposit date, which is already known |
| Whole checks missing (only 12 of 28 real line items came out of 10 files) | No check that everything in a file was actually captured |
| `"RED FLAG - CHECK NUMBER UNCLEAR"` on things that were actually clear | Confusing the MICR routing/account number with the check number |

Every one of those has the same fix: **stop trusting a single, unverified
read.** Each source PDF's file name already encodes the deposit date and the
correct total for that batch (e.g.
`2026.07.30 Remote Dep HNMC ins checks into 9089 $4734.14.pdf` — set by
whoever scanned it, not OCR'd), and that reliable number is a self-check
lying right there for free.

So this version:

1. **Never reads a date off a check.** The deposit date for every item in a
   file comes from the file name (`lib/parseFilename.js`), which is 100%
   deterministic — no OCR involved.
2. **Explicitly instructs the model to treat front/back page pairs as one
   item**, using only the front (courtesy amount box) for the amount, and
   distinguishes the check number from the MICR routing/account numbers
   (see the prompt in `lib/extractItems.js`).
3. **Reconciles every file's extracted total against the total already in
   its file name.** If they don't match, the model gets one corrective
   retry with the mismatch called out explicitly. If it still doesn't
   reconcile, the file is flagged (not silently trusted) in both the on-screen
   review table and the output workbook.
4. **Forces structured output** (a tool call with a JSON schema) instead of
   parsing free text, so nothing gets lost to formatting.

On the 10-file / 28-item sample batch used to diagnose this, the file-name
totals and the manually-verified answer key agree exactly, which is what the
reconciliation check above is built to lean on.

## How it works

- `app/page.js` — upload UI (drop PDFs or a `.zip` of them), review table,
  Excel download.
- `app/api/extract/route.js` — unzips if needed, and for each PDF calls
  Claude with the PDF as a document, forcing a structured list of line items.
- `lib/parseFilename.js` — pulls the deposit date and expected total out of
  the file name.
- `lib/extractItems.js` — the extraction prompt, the reconciliation check,
  and the one-shot corrective retry.
- `app/api/export/route.js` + `lib/buildWorkbook.js` — builds the `.xlsx`
  (a `Remote Deposit` sheet matching the `Date | Description | Received`
  format, plus `Review` and `File Summary` sheets for audit).

Nothing about a check image ever gets written to disk — files are held in
memory for the duration of the request only. They **are** sent to
Anthropic's API for OCR, which is unavoidable for reading handwritten check
amounts; there is no way to extract this information without a vision model
seeing the images.

## Setup

```bash
cd remote-deposit-check-extractor
npm install
cp .env.example .env.local   # then fill in ANTHROPIC_API_KEY
npm run dev
```

Open http://localhost:3000, upload the deposit PDFs (or the attachments
`.zip`), click **Extract checks**, review the flagged rows, then **Download
Excel**.

## Deploying

Deploy this folder as its own Vercel project (Vercel → New Project → this
repo → set **Root Directory** to `remote-deposit-check-extractor`), and add
`ANTHROPIC_API_KEY` under Project Settings → Environment Variables. No other
configuration is needed.

## Known limits

- `app/api/extract/route.js` sets `maxDuration = 300` (5 minutes) since a batch
  with several PDFs, each needing up to two model calls, can take a while.
  Functions longer than 60s require a Vercel plan that supports it (Hobby is
  capped lower) — lower this value, or upgrade the plan, if deploys reject it.
- Very large batches (dozens of MB of scanned PDFs) may hit the request body
  size limit of your hosting platform's serverless functions (e.g. Vercel's
  default is a few MB per request on some plans) — split large `.zip`s into
  smaller uploads if you hit this.
- The reconciliation check only works when a file name follows the existing
  `YYYY.MM.DD Remote Dep[osit] <label> $<total>.pdf` naming convention; files
  that don't match it are still processed, just without the self-check (and
  the date defaults to blank — pick it manually before importing).
- A file that still doesn't reconcile after the retry is not auto-corrected
  further — it's surfaced clearly (in the app and in the `Review` /
  `File Summary` sheets) so a human makes the final call, rather than the
  app guessing again.
