/*
 * phreesia-xlsx.js — builds the styled Phreesia JE workbook with ExcelJS.
 * DOM-free; takes the ExcelJS constructor so the same code runs in the browser
 * and under Node for tests.
 *
 * Sheets:
 *   1. JE Import          — every journal line (matched + unmatched), for one
 *                           import. Two lines per deposit, sample column order.
 *   2. Matched JE (11001) — only the matched deposits' journals
 *                           (→ Undeposited Funds-Allscript EOB).
 *   3. Unmatched JE (11007)— only the unmatched deposits' journals
 *                           (→ Unapplied Allscript Deposits).
 *   4. Reconciliation     — count/amount cross-checks with OK/MISMATCH cells.
 */
(function (root) {
  'use strict';

  const NAVY = 'FF1F3864';
  const ALT = 'FFD9E1F2';
  const WHITE = 'FFFFFFFF';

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
      cell.alignment = { vertical: 'middle', horizontal: 'left' };
      cell.border = thin();
    }
    row.height = 20;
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
  function asDate(v) {
    if (v instanceof Date) return v;
    if (v == null || v === '') return null;
    const d = new Date(v);
    return isNaN(d.getTime()) ? null : d;
  }

  const JE_HEADERS = ['Journal No', 'Journal Date', 'Memo', 'Account', 'Amount',
    'Description', 'Name', 'Location', 'Class', 'Book'];

  // Write a JE sheet (header + lines + zero-check total) from a list of lines.
  function addJeSheet(wb, title, lines, noteText) {
    const ws = wb.addWorksheet(title, {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    ws.addRow(JE_HEADERS);
    ws.columns = [
      { width: 14 }, { width: 13 }, { width: 14 }, { width: 30 }, { width: 12 },
      { width: 14 }, { width: 12 }, { width: 12 }, { width: 12 }, { width: 12 },
    ];
    lines.forEach((ln) => {
      const row = ws.addRow([
        String(ln.journalNo), asDate(ln.journalDate), String(ln.memo), ln.account,
        ln.amount, String(ln.description), ln.name || '', ln.location || '',
        ln.klass || '', ln.book || '',
      ]);
      row.getCell(1).numFmt = '@';
      row.getCell(2).numFmt = 'm/d/yyyy';
      row.getCell(3).numFmt = '@';
      row.getCell(5).numFmt = '#,##0.00;(#,##0.00)';
      row.getCell(6).numFmt = '@';
    });
    const N = lines.length;
    const totalRow = N + 2;
    const tr = ws.getRow(totalRow);
    tr.getCell(4).value = 'TOTAL (must be 0.00)';
    tr.getCell(4).font = { name: 'Arial', size: 10, bold: true };
    tr.getCell(5).value = N >= 1 ? { formula: `SUM(E2:E${N + 1})` } : 0;
    tr.getCell(5).numFmt = '#,##0.00;(#,##0.00)';
    tr.getCell(5).font = { name: 'Arial', size: 10, bold: true };
    tr.getCell(5).border = { top: { style: 'double' }, bottom: { style: 'double' } };
    styleHeader(ws, 1, JE_HEADERS.length);
    if (N >= 1) styleBody(ws, 2, N + 1, JE_HEADERS.length);
    if (noteText) ws.getCell('D1').note = { texts: [{ text: noteText }], margins: { insetmode: 'auto' } };
    return ws;
  }

  function buildWorkbook(ExcelJS, result, opts) {
    opts = opts || {};
    const wb = new ExcelJS.Workbook();
    wb.creator = 'GATP Phreesia JE Creator';
    wb.created = new Date(2026, 0, 1);

    const o = result.options;
    const lines = result.lines;
    const matchedLines = lines.filter((l) => l.matched);
    const unmatchedLines = lines.filter((l) => !l.matched);
    const s = result.summary;

    // 1) Combined import — every journal line.
    addJeSheet(wb, 'JE Import', lines,
      'Every journal line (matched + unmatched). Two lines per deposit share one\n' +
      'Journal No. Matched → ' + o.matchedAccount + '. Unmatched → ' + o.unmatchedAccount + '.\n' +
      'Conduit → ' + o.clearingAccount + '. Each entry nets to 0.00.');

    // 2) Matched only → 11001.
    addJeSheet(wb, 'Matched JE (11001)', matchedLines,
      'Matched deposits only — reference number found in Payments.\n' +
      'Moves ' + o.matchedAccount + ' through ' + o.clearingAccount + '.');

    // 3) Unmatched only → 11007. (Journals ARE created for these too.)
    addJeSheet(wb, 'Unmatched JE (11007)', unmatchedLines,
      'Unmatched deposits only — no reference-number match in Payments.\n' +
      'Journal entries ARE created for these, moving ' + o.unmatchedAccount + '\n' +
      'through ' + o.clearingAccount + '.');

    // 4) Reconciliation.
    const s3 = wb.addWorksheet('Reconciliation', {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    s3.addRow(['Particulars', 'Count', 'Amount']);
    s3.columns = [{ width: 56 }, { width: 12 }, { width: 16 }];
    const rows = [
      ['Total Phreesia deposits in input', s.totalDeposits, s.totalAmount],
      ['Matched → ' + o.matchedAccount, s.matchedCount, s.matchedAmount],
      ['Unmatched → ' + o.unmatchedAccount, s.unmatchedCount, s.unmatchedAmount],
      ['Zero-amount deposits (excluded from JE)', s.zeroCount, 0],
      ['Journals created (matched + unmatched)', s.journalCount, ''],
      ['  of which matched journals', matchedLines.length / 2, ''],
      ['  of which unmatched journals', unmatchedLines.length / 2, ''],
      ['JE lines written (2 per journal)', s.lineCount, ''],
      ['Matched with amount discrepancy (review)', s.amountMismatchCount, ''],
      ['Check: Matched + Unmatched = Total deposits',
        { formula: 'IF(B3+B4=B2,"OK","MISMATCH")' }, ''],
      ['Check: Matched$ + Unmatched$ = Total$',
        '', { formula: 'IF(ROUND(C3+C4-C2,2)=0,"OK","MISMATCH")' }],
    ];
    rows.forEach((r) => {
      const row = s3.addRow(r);
      if (typeof r[2] === 'number') row.getCell(3).numFmt = '#,##0.00';
    });
    styleHeader(s3, 1, 3);
    styleBody(s3, 2, 1 + rows.length, 3);
    [1 + rows.length, rows.length].forEach((rn) => {
      const rr = s3.getRow(rn);
      [1, 2, 3].forEach((c) => { rr.getCell(c).font = { name: 'Arial', size: 10, bold: true }; });
    });

    return wb;
  }

  const api = { buildWorkbook };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.PhreesiaXlsx = api;
})(typeof self !== 'undefined' ? self : this);
