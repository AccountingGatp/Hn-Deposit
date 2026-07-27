/*
 * mck-xlsx.js — builds the styled McKesson → QBO Import workbook with ExcelJS.
 * DOM-free. Takes the ExcelJS constructor as an argument so the same code runs
 * in the browser (vendored ExcelJS) and under Node (npm exceljs) for tests.
 *
 * Sheet 1 "Import"  — the exact template columns, one row per invoice, ready to
 *                     drop into QBO / Saasant. Amount column carries a SUM total.
 * Sheet 2 "Summary" — Invoice #, Date, Amount, Customer, Class, Category + flags.
 */
(function (root) {
  'use strict';

  const NAVY = 'FF1F3864';
  const ALT = 'FFD9E1F2';
  const WHITE = 'FFFFFFFF';
  const RED = 'FFC00000';

  function thin() {
    const c = { style: 'thin', color: { argb: 'FFBFBFBF' } };
    return { top: c, left: c, bottom: c, right: c };
  }
  function styleHeader(ws, rowNum, ncols) {
    const row = ws.getRow(rowNum);
    for (let c = 1; c <= ncols; c++) {
      const cell = row.getCell(c);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
      cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: WHITE } };
      cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
      cell.border = thin();
    }
    row.height = 22;
  }
  function styleBody(ws, first, last, ncols) {
    for (let r = first; r <= last; r++) {
      const row = ws.getRow(r);
      const alt = (r - first) % 2 === 1;
      for (let c = 1; c <= ncols; c++) {
        const cell = row.getCell(c);
        cell.font = { name: 'Arial', size: 10 };
        cell.border = thin();
        if (alt) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ALT } };
        cell.alignment = Object.assign({ vertical: 'middle' }, cell.alignment);
      }
    }
  }

  function buildWorkbook(ExcelJS, results, opts) {
    opts = opts || {};
    const Core = root.MckCore || (typeof globalThis !== 'undefined' && globalThis.MckCore);
    const COLS = Core.TEMPLATE_COLUMNS;
    const REVIEW = Core.REVIEW;
    const wb = new ExcelJS.Workbook();
    wb.creator = 'GATP McKesson → QBO Import';
    wb.created = new Date(2026, 0, 1);

    // ---------------- Sheet 1: Import (template layout) ----------------
    const s1 = wb.addWorksheet('Import', {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    s1.addRow(COLS.slice());
    s1.columns = [
      { width: 24 }, { width: 42 }, { width: 12 }, { width: 12 }, { width: 14 },
      { width: 40 }, { width: 26 }, { width: 14 }, { width: 22 }, { width: 26 },
    ];
    const amtCol = COLS.indexOf('amount') + 1; // 1-based

    results.forEach((res) => {
      const r = res.row;
      const values = COLS.map((c) => r[c]);
      const row = s1.addRow(values);
      // Text columns kept as text so leading zeros / long ids survive.
      textCell(row, COLS.indexOf('bill no') + 1, r['bill no']);
      textCell(row, COLS.indexOf('bill date') + 1, r['bill date']);
      textCell(row, COLS.indexOf('due date') + 1, r['due date']);
      const a = row.getCell(amtCol);
      if (typeof r.amount === 'number') { a.value = r.amount; a.numFmt = '#,##0.00'; }
      // Highlight any [REVIEW NEEDED] cells in red.
      COLS.forEach((c, idx) => {
        if (r[c] === REVIEW) {
          row.getCell(idx + 1).font = { name: 'Arial', size: 10, bold: true, color: { argb: RED } };
        }
      });
      if (res.flags && res.flags.length) {
        row.getCell(1).note = { texts: [{ text: res.flags.join('\n') }] };
      }
    });

    const N = results.length;
    const totalRowNum = N + 2;
    const tRow = s1.getRow(totalRowNum);
    tRow.getCell(amtCol - 1).value = 'TOTAL';
    tRow.getCell(amtCol - 1).font = { name: 'Arial', size: 10, bold: true };
    const colL = colLetter(amtCol);
    tRow.getCell(amtCol).value = N >= 1 ? { formula: `SUM(${colL}2:${colL}${N + 1})` } : 0;
    tRow.getCell(amtCol).numFmt = '#,##0.00';
    tRow.getCell(amtCol).font = { name: 'Arial', size: 10, bold: true };
    tRow.getCell(amtCol).border = { top: { style: 'double' }, bottom: { style: 'double' } };

    styleHeader(s1, 1, COLS.length);
    if (N >= 1) styleBody(s1, 2, N + 1, COLS.length);

    // ---------------- Sheet 2: Summary ----------------
    const s2 = wb.addWorksheet('Summary', {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    const h2 = ['Invoice #', 'Bill Date', 'Amount', 'Customer', 'Cust #', 'Class', 'Category', 'Status'];
    s2.addRow(h2);
    s2.columns = [
      { width: 16 }, { width: 12 }, { width: 14 }, { width: 26 }, { width: 10 },
      { width: 22 }, { width: 40 }, { width: 30 },
    ];
    results.forEach((res) => {
      const r = res.row;
      const status = res.needsReview
        ? (res.matched ? 'REVIEW: ' + (res.flags[0] || 'check fields') : 'UNMATCHED customer')
        : 'OK';
      const row = s2.addRow([
        r['bill no'], r['bill date'],
        (typeof r.amount === 'number') ? r.amount : r.amount,
        r['description'], res.custNo || '', r['class'], r['category'], status,
      ]);
      textCell(row, 1, r['bill no']);
      if (typeof r.amount === 'number') row.getCell(3).numFmt = '#,##0.00';
      if (res.needsReview) {
        row.getCell(8).font = { name: 'Arial', size: 10, bold: true, color: { argb: RED } };
        if (res.flags && res.flags.length) row.getCell(8).note = { texts: [{ text: res.flags.join('\n') }] };
      }
    });
    // Total row
    const tr2 = s2.getRow(N + 2);
    tr2.getCell(2).value = 'TOTAL';
    tr2.getCell(2).font = { name: 'Arial', size: 10, bold: true };
    tr2.getCell(3).value = N >= 1 ? { formula: `SUM(C2:C${N + 1})` } : 0;
    tr2.getCell(3).numFmt = '#,##0.00';
    tr2.getCell(3).font = { name: 'Arial', size: 10, bold: true };
    tr2.getCell(3).border = { top: { style: 'double' }, bottom: { style: 'double' } };
    styleHeader(s2, 1, h2.length);
    if (N >= 1) styleBody(s2, 2, N + 1, h2.length);

    return wb;
  }

  function textCell(row, colIdx, val) {
    const c = row.getCell(colIdx);
    c.numFmt = '@';
    if (val != null) c.value = String(val);
  }
  function colLetter(n) {
    let s = '';
    while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; }
    return s;
  }

  const api = { buildWorkbook };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.MckXlsx = api;
})(typeof self !== 'undefined' ? self : this);
