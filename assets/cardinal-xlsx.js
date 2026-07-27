/*
 * cardinal-xlsx.js — builds the Cardinal bills QBO Import workbook with ExcelJS.
 *
 * DOM-free. Takes the ExcelJS constructor as an argument so the same code runs
 * in the browser (vendored ExcelJS) and under Node (npm exceljs) for tests.
 *
 * Sheet 1 "Import" — the exact 10-column template, one row per invoice, ready to
 *                    import into QBO (via SaasAnt / Transaction Pro / Business
 *                    Importer). Amounts numeric; bill no / dates as text so QBO
 *                    reads them verbatim. A =SUM total row closes the amounts.
 * Sheet 2 "Summary" — Invoice # · Invoice Date · Amount · Ship-To # · Class ·
 *                    Category · Review, per the SOP's required summary table.
 */
(function (root) {
  'use strict';

  var NAVY = 'FF1F3864';
  var ALT = 'FFD9E1F2';
  var WHITE = 'FFFFFFFF';
  var WARN = 'FFC00000';

  // The template header, verbatim from "bills prompt.xlsx".
  var TEMPLATE_HEADERS = [
    'vendor name', 'mailing address', 'bill date', 'due date', 'bill no',
    'category', 'description', 'amount', 'class', 'memo',
  ];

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
    for (var c = 1; c <= ncols; c++) {
      var cell = row.getCell(c);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
      cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: WHITE } };
      cell.alignment = { vertical: 'middle', horizontal: 'left' };
      cell.border = thin();
    }
    row.height = 20;
  }

  function styleBody(ws, firstDataRow, lastDataRow, ncols) {
    for (var r = firstDataRow; r <= lastDataRow; r++) {
      var row = ws.getRow(r);
      var alt = (r - firstDataRow) % 2 === 1;
      for (var c = 1; c <= ncols; c++) {
        var cell = row.getCell(c);
        if (!cell.font) cell.font = { name: 'Arial', size: 10 };
        cell.border = thin();
        if (alt && !cell.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ALT } };
        cell.alignment = Object.assign({ vertical: 'middle', wrapText: false }, cell.alignment);
      }
    }
  }

  function buildWorkbook(ExcelJS, data, opts) {
    opts = opts || {};
    var rows = data.rows || [];
    var N = rows.length;

    var wb = new ExcelJS.Workbook();
    wb.creator = 'GATP Cardinal Bills → QBO Import';
    wb.created = new Date(2026, 0, 1); // fixed for reproducible files

    // ------------------- Sheet 1: Import (the template) -------------------
    var s1 = wb.addWorksheet('Import', {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    s1.addRow(TEMPLATE_HEADERS);
    s1.columns = [
      { width: 20 }, // vendor name
      { width: 34 }, // mailing address
      { width: 12 }, // bill date
      { width: 12 }, // due date
      { width: 14 }, // bill no
      { width: 48 }, // category
      { width: 26 }, // description
      { width: 12 }, // amount
      { width: 18 }, // class
      { width: 30 }, // memo
    ];

    rows.forEach(function (rw) {
      var row = s1.addRow([
        rw.vendorName, rw.mailingAddress, rw.billDate, rw.dueDate, rw.billNo,
        rw.category, rw.description, (typeof rw.amount === 'number' ? rw.amount : rw.amount),
        rw.klass, rw.memo,
      ]);
      // bill no + dates as TEXT so QBO does not reformat them
      row.getCell(3).numFmt = '@';
      row.getCell(4).numFmt = '@';
      row.getCell(5).numFmt = '@';
      row.getCell(5).value = String(rw.billNo);
      // amount numeric
      row.getCell(8).numFmt = '#,##0.00';
      // flag review cells in red so nothing missing gets imported silently
      if (rw.category === '[REVIEW NEEDED]') paintReview(row.getCell(6));
      if (rw.klass === '[REVIEW NEEDED]') paintReview(row.getCell(9));
      if (rw.review && rw.review.length) {
        row.getCell(1).note = { texts: [{ text: 'Review: ' + rw.review.join('; ') }] };
      }
    });

    // NOTE: the Import sheet is kept as header + data rows ONLY (no total
    // row), so it drops straight into a QBO bill importer without a stray
    // row. The total lives on the Summary sheet below.
    styleHeader(s1, 1, TEMPLATE_HEADERS.length);
    if (N >= 1) styleBody(s1, 2, N + 1, TEMPLATE_HEADERS.length);

    // ------------------- Sheet 2: Summary -------------------
    var s2 = wb.addWorksheet('Summary', {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    var h2 = ['Invoice #', 'Invoice Date', 'Amount', 'Ship-To #', 'Class', 'Category', 'Review'];
    s2.addRow(h2);
    s2.columns = [
      { width: 14 }, { width: 12 }, { width: 12 }, { width: 12 },
      { width: 18 }, { width: 48 }, { width: 34 },
    ];
    rows.forEach(function (rw) {
      var flag = rw.review && rw.review.length ? '⚠ ' + rw.review.join('; ') : 'OK';
      var row = s2.addRow([
        rw.billNo, rw.billDate, (typeof rw.amount === 'number' ? rw.amount : rw.amount),
        rw.shipTo, rw.klass, rw.category, flag,
      ]);
      row.getCell(1).numFmt = '@';
      row.getCell(1).value = String(rw.billNo);
      row.getCell(3).numFmt = '#,##0.00';
      row.getCell(7).alignment = { wrapText: true, vertical: 'top' };
      if (rw.review && rw.review.length) {
        row.getCell(7).font = { name: 'Arial', size: 10, color: { argb: WARN } };
      }
    });
    styleHeader(s2, 1, h2.length);
    if (N >= 1) styleBody(s2, 2, N + 1, h2.length);

    // Total row on the Summary (report) sheet — formula, never hardcoded.
    var tRow = s2.getRow(N + 2);
    tRow.getCell(2).value = 'TOTAL';
    tRow.getCell(2).font = { name: 'Arial', size: 10, bold: true };
    tRow.getCell(2).alignment = { horizontal: 'right' };
    tRow.getCell(3).value = N >= 1 ? { formula: 'SUM(C2:C' + (N + 1) + ')' } : 0;
    tRow.getCell(3).numFmt = '#,##0.00';
    tRow.getCell(3).font = { name: 'Arial', size: 10, bold: true };
    tRow.getCell(3).border = { top: { style: 'double' }, bottom: { style: 'double' } };

    return wb;
  }

  function paintReview(cell) {
    cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: WARN } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF3F3' } };
  }

  var api = { buildWorkbook: buildWorkbook, TEMPLATE_HEADERS: TEMPLATE_HEADERS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.CardinalXlsx = api;
})(typeof self !== 'undefined' ? self : this);
