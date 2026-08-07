/*
 * Node test for cardinal-core.js — validates parsing + GL lookup against the
 * seven sample Cardinal invoices and the Sagebrush General Ledger.
 *
 * Run:  node test/cardinal-core.test.js
 *
 * The invoice fixtures live in test/fixtures/*.txt (the extracted text layer
 * of each sample PDF — the same text pdf.js produces in the browser). The GL
 * is read with the vendored SheetJS build so we exercise the real path.
 */
'use strict';
var fs = require('fs');
var path = require('path');
var Core = require('../assets/cardinal-core.js');
var XLSX = require('../vendor/xlsx.full.min.js');

var FX = path.join(__dirname, 'fixtures');
var pass = 0, fail = 0;
function eq(label, got, want) {
  var ok = String(got) === String(want);
  console.log((ok ? '  ✓ ' : '  ✗ ') + label + (ok ? '' : '  got=' + JSON.stringify(got) + ' want=' + JSON.stringify(want)));
  ok ? pass++ : fail++;
}
function ok(label, cond) {
  console.log((cond ? '  ✓ ' : '  ✗ ') + label);
  cond ? pass++ : fail++;
}

// ---- Expected values, read straight off the sample invoices ----
var EXPECT = {
  invoiceReprint1: { no: '7478277721', date: '06/15/2026', due: '07/15/2026', amt: 142.46, ship: '2150426242', klass: 'Wallgreens' },
  invoiceReprint2: { no: '7478277722', date: '06/15/2026', due: '07/15/2026', amt: 146.46, ship: '2150450490', klass: 'Wallgreens' },
  invoiceReprint3: { no: '7478097135', date: '06/16/2026', due: '07/15/2026', amt: 12172.62, ship: '2150450490', klass: 'Wallgreens' },
  invoiceReprint4: { no: '7478669091', date: '06/17/2026', due: '07/15/2026', amt: 4073.69, ship: '2150438345', klass: 'Trinity' },
  invoiceReprint5: { no: '7478715191', date: '06/17/2026', due: '07/15/2026', amt: 0.00, ship: '2150415382', klass: 'CVS (Wellpartner)' },
  invoiceReprint6: { no: '7478715744', date: '06/17/2026', due: '07/15/2026', amt: 0.00, ship: '2150415415', klass: 'CVS (Wellpartner)' },
  invoiceReprint7: { no: '7478715921', date: '06/17/2026', due: '07/15/2026', amt: 0.00, ship: '2150415418', klass: 'CVS (Wellpartner)' },
};

console.log('\n== Parse invoices ==');
var invoices = [];
Object.keys(EXPECT).forEach(function (key) {
  var text = fs.readFileSync(path.join(FX, key + '.txt'), 'utf8');
  var inv = Core.parseInvoiceText(text, key + '.pdf');
  invoices.push(inv);
  var e = EXPECT[key];
  console.log(' ' + key + ':');
  eq('invoiceNo', inv.invoiceNo, e.no);
  eq('invoiceDate', inv.invoiceDate, e.date);
  eq('dueDate', inv.dueDate, e.due);
  eq('amount', inv.amount, e.amt);
  eq('shipTo', inv.shipTo, e.ship);
  ok('shipToName non-empty', !!inv.shipToName);
});

console.log('\n== Build GL index ==');
var wb = XLSX.read(fs.readFileSync(path.join(FX, 'Sagebrush_General_Ledger.xlsx')), { type: 'buffer' });
var ws = wb.Sheets[wb.SheetNames[0]];
var matrix = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' });
var glIndex = Core.buildGLIndex(matrix);
ok('GL index has entries', Object.keys(glIndex).length > 0);
console.log('  ship-tos indexed: ' + Object.keys(glIndex).length);

console.log('\n== Assemble import rows ==');
var res = Core.assembleRows(invoices, glIndex, { vendorName: 'CARDINAL HEALTH' });
res.rows.forEach(function (row, i) {
  var key = Object.keys(EXPECT)[i];
  var e = EXPECT[key];
  console.log(' ' + key + ' → class=' + JSON.stringify(row.klass) + ' cat=' + (row.category || '').slice(0, 40));
  eq('class matches GL', row.klass, e.klass);
  ok('category resolved (not review)', row.category.indexOf('COGS') !== -1);
  eq('vendor', row.vendorName, 'CARDINAL HEALTH');
  eq('billNo', row.billNo, e.no);
  eq('amount', row.amount, e.amt);
  ok('no review flags', row.review.length === 0);
  // mailing address = vendor remit-to from the bill's REMITTANCE block
  ok('mailing has PO Box', /PO Box \d+/.test(row.mailingAddress));
  ok('mailing city matches bill', row.mailingAddress.indexOf(key === 'invoiceReprint4' ? 'Atlanta GA 30384-2605' : 'Los Angeles CA 90074-6412') !== -1);
});

console.log('\n== Summary ==');
console.log('  ' + JSON.stringify(res.summary));
ok('all 7 rows matched', res.summary.matched === 7);
ok('total amount', Math.abs(res.summary.amount - (142.46 + 146.46 + 12172.62 + 4073.69)) < 0.01);

console.log('\n== Edge cases ==');
// Unknown ship-to → flagged for review, vendor still defaults.
var unknown = Core.assembleRows(
  [{ fileName: 'x.pdf', invoiceNo: '999', invoiceDate: '06/20/2026', dueDate: '07/20/2026',
     amount: 50, shipTo: '9999999999', shipToName: 'MYSTERY PHARM', shipToAddress: '1 A ST', warnings: [] }],
  glIndex, { vendorName: 'CARDINAL HEALTH' });
eq('unknown ship-to → category REVIEW', unknown.rows[0].category, Core.REVIEW);
eq('unknown ship-to → class REVIEW', unknown.rows[0].klass, Core.REVIEW);
ok('unknown ship-to flagged', unknown.rows[0].review.indexOf('Ship-To not found in GL') !== -1);
eq('unknown vendor defaults', unknown.rows[0].vendorName, 'CARDINAL HEALTH');

// Missing invoice fields surface as warnings, never silently dropped.
var bad = Core.parseInvoiceText('CARDINAL HEALTH 110, LLC\nsome text with no fields', 'bad.pdf');
ok('missing fields produce warnings', bad.warnings.length >= 4);

console.log('\n' + (fail === 0 ? 'ALL PASS' : fail + ' FAILURES') + ' (' + pass + ' checks passed)\n');
process.exit(fail === 0 ? 0 : 1);
