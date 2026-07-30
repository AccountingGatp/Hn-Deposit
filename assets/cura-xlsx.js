/*
 * cura-xlsx.js — builds the styled Curascript → QBO bill-import workbook (ExcelJS).
 * DOM-free. Takes the ExcelJS constructor as an argument so the same code runs
 * in the browser (vendored ExcelJS) and under Node (npm exceljs) for tests.
 *
 * Sheet 1 "QBO Import" — SaaSant / Transaction Pro compatible bill columns,
 *                        one row per invoice, with a =SUM total.
 * Sheet 2 "Summary"    — Invoice #, dates, amount, customer, class, category,
 *                        and a Status column flagging [REVIEW NEEDED] rows.
 */
(function (root) {
  'use strict';

  var NAVY = 'FF1F3864';
  var ALT = 'FFD9E1F2';
  var WHITE = 'FFFFFFFF';
  var RED = 'FFC00000';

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
        cell.font = { name: 'Arial', size: 10 };
        cell.border = thin();
        if (alt) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ALT } };
        cell.alignment = Object.assign({ vertical: 'middle' }, cell.alignment);
      }
    }
  }

  function buildWorkbook(ExcelJS, data, opts) {
    opts = opts || {};
    var rows = data.rows || [];
    var N = rows.length;
    var wb = new ExcelJS.Workbook();
    wb.creator = 'GATP Curascript → QBO Bill Import';
    wb.created = new Date(2026, 0, 1);

    // ---------------- Sheet 1: QBO Import ----------------
    var s1 = wb.addWorksheet('QBO Import', {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    var h1 = ['Bill No', 'Vendor', 'Bill Date', 'Due Date', 'Terms', 'Account', 'Line Amount', 'Memo', 'Class'];
    s1.addRow(h1);
    s1.columns = [
      { width: 12 }, { width: 26 }, { width: 12 }, { width: 12 }, { width: 12 },
      { width: 46 }, { width: 14 }, { width: 40 }, { width: 26 },
    ];

    rows.forEach(function (p) {
      var row = s1.addRow([
        String(p.billNo), p.vendor, p.billDate, p.dueDate, p.terms,
        p.account, (p.amount == null ? '' : p.amount), p.memo, p.klass,
      ]);
      row.getCell(1).numFmt = '@';           // Bill No as TEXT (preserve leading digits)
      row.getCell(1).value = String(p.billNo);
      row.getCell(7).numFmt = '#,##0.00';    // Line Amount
      row.getCell(8).numFmt = '@';           // Memo as TEXT
      row.getCell(8).value = String(p.memo);
      row.getCell(8).alignment = { wrapText: true, vertical: 'top' };
      // Highlight any [REVIEW NEEDED] cell in red.
      [1, 3, 4, 6, 9].forEach(function (ci) {
        if (String(row.getCell(ci).value).indexOf('[REVIEW NEEDED]') !== -1) {
          row.getCell(ci).font = { name: 'Arial', size: 10, bold: true, color: { argb: RED } };
        }
      });
      if (!p.matched && p.review && p.review.length) {
        row.getCell(1).note = { texts: [{ text: 'Review: ' + p.review.join('; ') }] };
      }
    });

    var totalRowNum = N + 2;
    var tRow = s1.getRow(totalRowNum);
    tRow.getCell(6).value = 'TOTAL';
    tRow.getCell(6).font = { name: 'Arial', size: 10, bold: true };
    tRow.getCell(6).alignment = { horizontal: 'right' };
    tRow.getCell(7).value = N >= 1 ? { formula: 'SUM(G2:G' + (N + 1) + ')' } : 0;
    tRow.getCell(7).numFmt = '#,##0.00';
    tRow.getCell(7).font = { name: 'Arial', size: 10, bold: true };
    tRow.getCell(7).border = { top: { style: 'double' }, bottom: { style: 'double' } };

    styleHeader(s1, 1, 9);
    if (N >= 1) styleBody(s1, 2, N + 1, 9);

    // ---------------- Sheet 2: Summary ----------------
    var s2 = wb.addWorksheet('Summary', {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    var h2 = ['Invoice #', 'Invoice Date', 'Due Date', 'Amount', 'Customer (Ship-To)', 'Ship-To #', 'Class', 'Category', 'Status'];
    s2.addRow(h2);
    s2.columns = [
      { width: 12 }, { width: 12 }, { width: 12 }, { width: 14 }, { width: 30 },
      { width: 12 }, { width: 26 }, { width: 46 }, { width: 34 },
    ];
    rows.forEach(function (p) {
      var status = p.matched ? 'OK' : ('[REVIEW NEEDED]' + (p.review && p.review.length ? ': ' + p.review.join('; ') : ''));
      var row = s2.addRow([
        String(p.billNo), p.billDate, p.dueDate, (p.amount == null ? '' : p.amount),
        p.customer, String(p.shipTo), p.klass, p.account, status,
      ]);
      row.getCell(1).numFmt = '@';
      row.getCell(1).value = String(p.billNo);
      row.getCell(4).numFmt = '#,##0.00';
      row.getCell(6).numFmt = '@';
      row.getCell(6).value = String(p.shipTo);
      if (!p.matched) {
        row.getCell(9).font = { name: 'Arial', size: 10, bold: true, color: { argb: RED } };
      }
    });
    var t2 = s2.getRow(N + 2);
    t2.getCell(3).value = 'TOTAL';
    t2.getCell(3).font = { name: 'Arial', size: 10, bold: true };
    t2.getCell(3).alignment = { horizontal: 'right' };
    t2.getCell(4).value = N >= 1 ? { formula: 'SUM(D2:D' + (N + 1) + ')' } : 0;
    t2.getCell(4).numFmt = '#,##0.00';
    t2.getCell(4).font = { name: 'Arial', size: 10, bold: true };
    t2.getCell(4).border = { top: { style: 'double' }, bottom: { style: 'double' } };

    styleHeader(s2, 1, 9);
    if (N >= 1) styleBody(s2, 2, N + 1, 9);

    return wb;
  }

  var api = { buildWorkbook: buildWorkbook };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.CuraXlsx = api;
})(typeof self !== 'undefined' ? self : this);
