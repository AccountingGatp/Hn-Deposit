/*
 * phreesia-xlsx.js — builds the styled Phreesia JE workbook with ExcelJS.
 * DOM-free; takes the ExcelJS constructor so the same code runs in the browser
 * and under Node for tests.
 *
 * Sheets:
 *   1. JE Import      — the two-line-per-deposit journal, sample column order.
 *   2. Unmatched      — deposits with no payment match (→ Unapplied Deposits).
 *   3. Reconciliation — count/amount cross-checks with an OK/MISMATCH cell.
 */
(function (root) {
  'use strict';

  const NAVY = 'FF1F3864';
  const ALT = 'FFD9E1F2';
  const WHITE = 'FFFFFFFF';
  const AMBER = 'FFFFF2CC';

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

  function buildWorkbook(ExcelJS, result, opts) {
    opts = opts || {};
    const wb = new ExcelJS.Workbook();
    wb.creator = 'GATP Phreesia JE Creator';
    wb.created = new Date(2026, 0, 1);

    const lines = result.lines;
    const unmatched = result.unmatched;
    const s = result.summary;

    /* ---------------- Sheet 1: JE Import ---------------- */
    const s1 = wb.addWorksheet('JE Import', {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    const H1 = ['Journal No', 'Journal Date', 'Memo', 'Account', 'Amount',
      'Description', 'Name', 'Location', 'Class', 'Book'];
    s1.addRow(H1);
    s1.columns = [
      { width: 14 }, { width: 13 }, { width: 14 }, { width: 30 }, { width: 12 },
      { width: 14 }, { width: 12 }, { width: 12 }, { width: 12 }, { width: 12 },
    ];
    lines.forEach((ln) => {
      const row = s1.addRow([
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
    const tr = s1.getRow(totalRow);
    tr.getCell(4).value = 'TOTAL (must be 0.00)';
    tr.getCell(4).font = { name: 'Arial', size: 10, bold: true };
    tr.getCell(5).value = N >= 1 ? { formula: `SUM(E2:E${N + 1})` } : 0;
    tr.getCell(5).numFmt = '#,##0.00;(#,##0.00)';
    tr.getCell(5).font = { name: 'Arial', size: 10, bold: true };
    tr.getCell(5).border = { top: { style: 'double' }, bottom: { style: 'double' } };
    styleHeader(s1, 1, H1.length);
    if (N >= 1) styleBody(s1, 2, N + 1, H1.length);
    // shade the two lines of each unmatched journal so they're easy to spot
    if (N >= 1) {
      for (let i = 0; i < lines.length; i++) {
        if (!lines[i]._matched && lines[i].account === (result.options.unmatchedAccount)) { /* noop */ }
      }
    }
    s1.getCell('D1').note = {
      texts: [{ text:
        'Two lines per deposit share one Journal No.\n' +
        'Matched deposits  → ' + result.options.matchedAccount + '\n' +
        'Unmatched deposits → ' + result.options.unmatchedAccount + '\n' +
        'Conduit account   → ' + result.options.clearingAccount + '\n' +
        'Each entry nets to 0.00; the grand TOTAL must also be 0.00.' }],
      margins: { insetmode: 'auto' },
    };

    /* ---------------- Sheet 2: Unmatched ---------------- */
    const s2 = wb.addWorksheet('Unmatched Deposits', {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    s2.addRow(['Date', 'Deposit Number (Ref)', 'Amount', 'Target Account', 'Reason']);
    s2.columns = [{ width: 13 }, { width: 22 }, { width: 13 }, { width: 30 }, { width: 40 }];
    unmatched.forEach((u) => {
      const row = s2.addRow([
        asDate(u.date), String(u.number), u.amount, result.options.unmatchedAccount,
        'No matching Reference No in Payments export',
      ]);
      row.getCell(1).numFmt = 'm/d/yyyy';
      row.getCell(2).numFmt = '@';
      row.getCell(3).numFmt = '#,##0.00';
    });
    styleHeader(s2, 1, 5);
    if (unmatched.length >= 1) styleBody(s2, 2, unmatched.length + 1, 5);

    /* ---------------- Sheet 3: Reconciliation ---------------- */
    const s3 = wb.addWorksheet('Reconciliation', {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    s3.addRow(['Particulars', 'Count', 'Amount']);
    s3.columns = [{ width: 56 }, { width: 12 }, { width: 16 }];
    const rows = [
      ['Total Phreesia deposits in input', s.totalDeposits, s.totalAmount],
      ['Matched → ' + result.options.matchedAccount, s.matchedCount, s.matchedAmount],
      ['Unmatched → ' + result.options.unmatchedAccount, s.unmatchedCount, s.unmatchedAmount],
      ['Zero-amount deposits (excluded from JE)', s.zeroCount, 0],
      ['Journals created', s.journalCount, ''],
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
