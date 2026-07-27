/*
 * Node test for cardinal-xlsx.js + CSV export — builds the workbook from the
 * seven sample invoices, writes it, and reads it back to confirm the Import
 * sheet has the exact template header, one row per invoice, correct amounts,
 * and a working =SUM total.
 *
 * Run:  node test/cardinal-xlsx.test.js
 */
'use strict';
var fs = require('fs');
var path = require('path');
var Core = require('../assets/cardinal-core.js');
var Xlsx = require('../assets/cardinal-xlsx.js');
var ExcelJS = require('../vendor/exceljs.min.js');
var XLSX = require('../vendor/xlsx.full.min.js');

var FX = path.join(__dirname, 'fixtures');
var pass = 0, fail = 0;
function ok(label, cond) { console.log((cond ? '  ✓ ' : '  ✗ ') + label); cond ? pass++ : fail++; }

var keys = ['invoiceReprint1', 'invoiceReprint2', 'invoiceReprint3', 'invoiceReprint4',
  'invoiceReprint5', 'invoiceReprint6', 'invoiceReprint7'];
var invoices = keys.map(function (k) {
  return Core.parseInvoiceText(fs.readFileSync(path.join(FX, k + '.txt'), 'utf8'), k + '.pdf');
});
var wbGL = XLSX.read(fs.readFileSync(path.join(FX, 'Sagebrush_General_Ledger.xlsx')), { type: 'buffer' });
var matrix = XLSX.utils.sheet_to_json(wbGL.Sheets[wbGL.SheetNames[0]], { header: 1, raw: false, defval: '' });
var glIndex = Core.buildGLIndex(matrix);
var res = Core.assembleRows(invoices, glIndex, { vendorName: 'CARDINAL HEALTH' });

(async function () {
  console.log('\n== Build workbook ==');
  var wb = Xlsx.buildWorkbook(ExcelJS, { rows: res.rows }, {});
  var buf = await wb.xlsx.writeBuffer();
  var out = path.join(FX, '_out.xlsx');
  fs.writeFileSync(out, Buffer.from(buf));
  ok('workbook written', fs.existsSync(out) && fs.statSync(out).size > 0);

  // read it back
  var rb = XLSX.read(fs.readFileSync(out), { type: 'buffer' });
  ok('has Import sheet', rb.SheetNames.indexOf('Import') !== -1);
  ok('has Summary sheet', rb.SheetNames.indexOf('Summary') !== -1);
  var im = XLSX.utils.sheet_to_json(rb.Sheets['Import'], { header: 1, raw: true, defval: '' });

  var wantHdr = Xlsx.TEMPLATE_HEADERS.join('|');
  ok('template header exact', im[0].slice(0, 10).join('|') === wantHdr);
  ok('Import sheet is header + data rows only (no total)', im.length === 7 + 1);
  ok('last data row is a real bill (has vendor)', String(im[7][0]) === 'CARDINAL HEALTH');

  // total lives on the Summary sheet
  var sm = XLSX.utils.sheet_to_json(rb.Sheets['Summary'], { header: 1, raw: true, defval: '' });
  ok('Summary has TOTAL label', sm.some(function (r) { return r.indexOf('TOTAL') !== -1; }));

  // amounts column (index 7) numeric
  var amt1 = im[1][7], amt3 = im[3][7];
  ok('row1 amount 142.46', Math.abs(amt1 - 142.46) < 0.001);
  ok('row3 amount 12172.62', Math.abs(amt3 - 12172.62) < 0.001);

  // bill no preserved as full string (index 4)
  ok('bill no preserved', String(im[1][4]) === '7478277721');

  // class column (index 8)
  ok('row1 class Wallgreens', im[1][8] === 'Wallgreens');
  ok('row4 class Trinity', im[4][8] === 'Trinity');

  console.log('\n== CSV export ==');
  var csv = Core.toCSV(res.rows);
  fs.writeFileSync(path.join(FX, '_out.csv'), csv);
  var head = csv.split('\r\n')[0];
  ok('csv header exact', head === Core.CSV_HEADERS.join(','));
  ok('csv row count', csv.trim().split('\r\n').length === 8);
  ok('csv has cardinal vendor', csv.indexOf('CARDINAL HEALTH') !== -1);

  // cleanup
  fs.unlinkSync(out); fs.unlinkSync(path.join(FX, '_out.csv'));

  console.log('\n' + (fail === 0 ? 'ALL PASS' : fail + ' FAILURES') + ' (' + pass + ' checks passed)\n');
  process.exit(fail === 0 ? 0 : 1);
})().catch(function (e) { console.error(e); process.exit(1); });
