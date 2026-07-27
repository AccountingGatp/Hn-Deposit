/*
 * ameri-xlsx.js — builds the Amerisource → QBO Bill Import workbook (ExcelJS).
 *
 * DOM-free.  Takes the ExcelJS constructor as an argument so the same code runs
 * in the browser (vendored ExcelJS) and under Node (npm exceljs) for tests.
 *
 * Sheet 1 "Bill Import"     — the exact 10 template columns, one row per invoice,
 *                             ready to drop into QBO (Saasant / Transaction Pro).
 * Sheet 2 "Summary & Review"— per-invoice audit: #, dates, amount, customer,
 *                             program, class, category, match status and flags,
 *                             with a grand total and per-class subtotals.
 */
(function (root) {
  'use strict';

  var NAVY = 'FF1F3864';
  var ALT = 'FFD9E1F2';
  var WHITE = 'FFFFFFFF';
  var WARN_FILL = 'FFFDECEA';
  var WARN_INK = 'FFC0392B';

  function thin() {
    return {
      top: { style: 'thin', color: { argb: 'FFBFBFBF' } },
      left: { style: 'thin', color: { argb: 'FFBFBFBF' } },
      bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } },
      right: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    };
  }

  function styleHeader(ws, rowNum, ncols) {
    var row = ws.getRow(rowNum);
    for (var col = 1; col <= ncols; col++) {
      var cell = row.getCell(col);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
      cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: WHITE } };
      cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
      cell.border = thin();
    }
    row.height = 20;
  }

  var REVIEW = '[REVIEW NEEDED]';
  function isReview(v) { return v === REVIEW; }

  function buildWorkbook(ExcelJS, data, opts) {
    opts = opts || {};
    var wb = new ExcelJS.Workbook();
    wb.creator = 'GATP Amerisource → QBO Bill Import';
    wb.created = new Date(2026, 0, 1); // fixed for reproducibility

    var columns = data.columns;            // template header strings
    var results = data.results;            // [{row, flags, matched, invoice, ref}]
    var N = results.length;

    // ------------------------------------------------------------------ Sheet 1
    var s1 = wb.addWorksheet('Bill Import', {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    s1.columns = columns.map(function (c) {
      var w = 16;
      if (c === 'mailing address' || c === 'memo') w = 40;
      else if (c === 'category') w = 34;
      else if (c === 'description') w = 26;
      else if (c === 'vendor name' || c === 'class') w = 24;
      return { header: c, key: c, width: w };
    });
    styleHeader(s1, 1, columns.length);

    for (var i = 0; i < N; i++) {
      var res = results[i];
      var rowObj = {};
      columns.forEach(function (c) { rowObj[c] = res.row[c]; });
      var xr = s1.addRow(rowObj);
      xr.eachCell({ includeEmpty: true }, function (cell, colNumber) {
        cell.font = { name: 'Arial', size: 10 };
        cell.border = thin();
        cell.alignment = { vertical: 'top' };
        if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ALT } };
      });
      // number format for amount
      var amtIdx = columns.indexOf('amount') + 1;
      var amtCell = xr.getCell(amtIdx);
      if (typeof amtCell.value === 'number') amtCell.numFmt = '#,##0.00';
      amtCell.alignment = { vertical: 'top', horizontal: 'right' };
      // wrap the long text columns
      ['mailing address', 'memo'].forEach(function (c) {
        var idx = columns.indexOf(c) + 1;
        if (idx > 0) xr.getCell(idx).alignment = { vertical: 'top', wrapText: true };
      });
      // highlight any [REVIEW NEEDED] cells
      columns.forEach(function (c, ci) {
        if (isReview(res.row[c])) {
          var cell = xr.getCell(ci + 1);
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: WARN_FILL } };
          cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: WARN_INK } };
        }
      });
    }

    // ------------------------------------------------------------------ Sheet 2
    var s2 = wb.addWorksheet('Summary & Review', {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    var sumCols = ['Bill No', 'Bill Date', 'Due Date', 'Customer #', 'Program (Ship-To)',
      'Class', 'Category', 'Amount', 'Matched?', 'Flags / Notes'];
    s2.columns = sumCols.map(function (c) {
      var w = 15;
      if (c === 'Category') w = 34;
      else if (c === 'Program (Ship-To)') w = 26;
      else if (c === 'Flags / Notes') w = 52;
      else if (c === 'Class') w = 22;
      return { header: c, key: c, width: w };
    });
    styleHeader(s2, 1, sumCols.length);

    for (var j = 0; j < N; j++) {
      var r = results[j];
      var inv = r.invoice;
      var vals = [
        inv.invoiceNo || REVIEW,
        inv.invoiceDate || REVIEW,
        inv.dueDate || REVIEW,
        inv.customerNo || REVIEW,
        (r.ref && r.ref.program) || inv.shipToProgram || '',
        r.row['class'] || '',
        r.row['category'],
        (typeof r.row['amount'] === 'number') ? r.row['amount'] : REVIEW,
        r.matched ? 'Yes' : 'NO',
        r.flags.join('\n'),
      ];
      var xr2 = s2.addRow(vals);
      xr2.eachCell({ includeEmpty: true }, function (cell, colNumber) {
        cell.font = { name: 'Arial', size: 10 };
        cell.border = thin();
        cell.alignment = { vertical: 'top' };
        if (j % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ALT } };
      });
      var aCell = xr2.getCell(8);
      if (typeof aCell.value === 'number') aCell.numFmt = '#,##0.00';
      aCell.alignment = { vertical: 'top', horizontal: 'right' };
      xr2.getCell(10).alignment = { vertical: 'top', wrapText: true };
      xr2.getCell(7).alignment = { vertical: 'top', wrapText: true };
      if (r.needsReview) {
        // tint the whole row and bold the match/flags cells
        xr2.eachCell({ includeEmpty: true }, function (cell) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: WARN_FILL } };
        });
        xr2.getCell(9).font = { name: 'Arial', size: 10, bold: true, color: { argb: WARN_INK } };
      }
    }

    // Grand total row
    var amtColLetter = 'H';
    var totalRow = s2.addRow(['', '', '', '', '', '', 'TOTAL',
      { formula: 'SUM(' + amtColLetter + '2:' + amtColLetter + (N + 1) + ')' }, '', '']);
    totalRow.eachCell({ includeEmpty: true }, function (cell) {
      cell.font = { name: 'Arial', size: 10, bold: true };
      cell.border = thin();
    });
    totalRow.getCell(8).numFmt = '#,##0.00';
    totalRow.getCell(8).alignment = { horizontal: 'right' };
    totalRow.getCell(7).alignment = { horizontal: 'right' };

    // Per-class subtotal block
    s2.addRow([]);
    var hdr2Row = s2.addRow(['By Class', '', '', '', '', '', '', 'Amount', 'Count', '']);
    hdr2Row.getCell(1).font = { name: 'Arial', size: 10, bold: true, color: { argb: WHITE } };
    hdr2Row.getCell(8).font = { name: 'Arial', size: 10, bold: true, color: { argb: WHITE } };
    hdr2Row.getCell(9).font = { name: 'Arial', size: 10, bold: true, color: { argb: WHITE } };
    [1, 8, 9].forEach(function (ci) {
      hdr2Row.getCell(ci).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
      hdr2Row.getCell(ci).border = thin();
    });
    var byClass = {};
    results.forEach(function (rr) {
      var k = rr.row['class'] || '(blank)';
      if (!byClass[k]) byClass[k] = { amt: 0, n: 0 };
      byClass[k].amt += (typeof rr.row['amount'] === 'number') ? rr.row['amount'] : 0;
      byClass[k].n += 1;
    });
    Object.keys(byClass).sort().forEach(function (k) {
      var rr = s2.addRow([k, '', '', '', '', '', '', byClass[k].amt, byClass[k].n, '']);
      rr.getCell(1).font = { name: 'Arial', size: 10 };
      rr.getCell(8).numFmt = '#,##0.00';
      rr.getCell(8).alignment = { horizontal: 'right' };
      [1, 8, 9].forEach(function (ci) { rr.getCell(ci).border = thin(); });
    });

    return wb;
  }

  var api = { buildWorkbook: buildWorkbook };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.AmeriXlsx = api;
})(typeof self !== 'undefined' ? self : this);
