/*
 * Builds McKesson_Bills_QBO_Import_OFFLINE.html — a single, fully self-contained
 * file with PDF.js (+worker), SheetJS, ExcelJS and all app logic inlined, so the
 * McKesson tool runs with no internet, no server and no install.
 *
 * Usage:  node scripts/build_offline.mjs      (run from the repo root)
 */
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const rd = (p) => fs.readFileSync(path.join(ROOT, p), 'utf8');

const css     = rd('assets/styles.css');
const core    = rd('assets/mck-core.js');
const xlsxApp = rd('assets/mck-xlsx.js');
const app     = rd('assets/mck-app.js');
const pdfLib  = rd('vendor/pdf.min.js');
const sheet   = rd('vendor/xlsx.full.min.js');
const exceljs = rd('vendor/exceljs.min.js');
const workerB64 = fs.readFileSync(path.join(ROOT, 'vendor/pdf.worker.min.js')).toString('base64');

let body = rd('mckesson.html').match(/<body>([\s\S]*?)<\/body>/)[1]
  .replace(/\s*<!-- Vendored libraries[\s\S]*$/, '')
  .replace(/ ·\s*\n\s*Also available: <a href="index\.html">Bank Deposit → QBO Import<\/a> ·/, ' ·')
  .replace('Runs offline in your browser', 'Runs 100% offline — single file, no internet needed');

const S = '<' + 'script>';
const E = '</' + 'script>';

const html =
`<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>McKesson Bills → QBO Import (Offline) | GATP</title>
  <link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='7' fill='%231F3864'/%3E%3Ctext x='16' y='22' font-family='Arial' font-size='15' font-weight='bold' fill='white' text-anchor='middle'%3EM%3C/text%3E%3C/svg%3E" />
  <meta name="description" content="Offline McKesson invoices → QuickBooks Online bill-import workbook. Single self-contained file." />
  <style>
${css}
  </style>
</head>
<body>
${body}
  ${S}
/* ---- vendored PDF.js ---- */
${pdfLib}
  ${E}
  ${S}
/* ---- vendored SheetJS ---- */
${sheet}
  ${E}
  ${S}
/* ---- vendored ExcelJS ---- */
${exceljs}
  ${E}
  ${S}
/* ---- PDF.js worker, embedded as a Blob URL so the whole app is one offline file ---- */
(function () {
  try {
    var b64 = ${JSON.stringify(workerB64)};
    var bin = atob(b64);
    var bytes = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    var blob = new Blob([bytes], { type: 'application/javascript' });
    window.MCK_PDF_WORKER = URL.createObjectURL(blob);
  } catch (e) {
    window.MCK_PDF_WORKER = '';
    console.warn('PDF worker blob unavailable, using main thread:', e && e.message);
  }
})();
  ${E}
  ${S}
/* ---- app logic ---- */
${core}
  ${E}
  ${S}
${xlsxApp}
  ${E}
  ${S}
${app}
  ${E}
</body>
</html>
`;

fs.writeFileSync(path.join(ROOT, 'McKesson_Bills_QBO_Import_OFFLINE.html'), html);
console.log('Wrote McKesson_Bills_QBO_Import_OFFLINE.html', (html.length / 1024 / 1024).toFixed(2), 'MB');
