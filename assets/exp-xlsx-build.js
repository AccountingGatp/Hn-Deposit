/*
 * exp-xlsx-build.js — builds the HN Bank Expense Categorization QBO import workbook with ExcelJS.
 * DOM-free. Takes the ExcelJS constructor as an argument so the same code runs in the
 * browser (vendored ExcelJS) and under Node (npm exceljs) for tests.
 *
 * Workbook layout:
 *   QBO Import               — Excel Table (filter dropdowns) in the template's column
 *                               order; Payee/Account/Class cells carry a data-entry
 *                               dropdown sourced from the Lists tab.
 *   Excluded - Needs Review   — flagged/unmatched transactions with a reason.
 *   Lists (hidden)            — dropdown source lists for the two tabs above.
 *   Read Me                   — how the sheet was built + reconciliation totals.
 */
(function (root) {
  'use strict';

  const NAVY = 'FF1F3864';
  const ALT = 'FFD9E1F2';
  const WHITE = 'FFFFFFFF';
  const WARN = 'FFC00000';

  function thin() {
    return {
      top: { style: 'thin', color: { argb: 'FFBFBFBF' } },
      left: { style: 'thin', color: { argb: 'FFBFBFBF' } },
      bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } },
      right: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    };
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

  function styleBody(ws, firstDataRow, lastDataRow, ncols) {
    for (let r = firstDataRow; r <= lastDataRow; r++) {
      const row = ws.getRow(r);
      const alt = (r - firstDataRow) % 2 === 1;
      for (let c = 1; c <= ncols; c++) {
        const cell = row.getCell(c);
        cell.font = { name: 'Arial', size: 10 };
        cell.border = thin();
        if (alt) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ALT } };
        cell.alignment = Object.assign({ vertical: 'middle' }, cell.alignment);
      }
    }
  }

  function uniqSorted(arr) {
    return Array.from(new Set(arr.filter((v) => v != null && v !== ''))).sort((a, b) => String(a).localeCompare(String(b)));
  }

  // FIELD_KEY: maps a lowercased template header -> the field on an `imported` row.
  const FIELD_KEY = {
    date: 'date', payee: 'payee', account: 'account', description: 'description',
    amount: 'amount', memo: 'memo', class: 'klass',
  };

  function buildWorkbook(ExcelJS, data, opts) {
    opts = opts || {};
    const wb = new ExcelJS.Workbook();
    wb.creator = 'GATP HN Bank Expense Categorization';
    wb.created = new Date();

    const imported = data.imported;
    const excluded = data.excluded;
    const N = imported.length;
    const M = excluded.length;
    const qboColumns = (opts.qboColumns && opts.qboColumns.length) ? opts.qboColumns : ['Date', 'Payee', 'Account', 'Description', 'Amount', 'Memo', 'Class'];
    const fieldOrder = qboColumns.map((h) => FIELD_KEY[String(h).trim().toLowerCase()] || null);

    // ---------------- Lists (hidden) ----------------
    const payees = uniqSorted((opts.masterLists.vendor || []).map((v) => v.hnVendor));
    const accounts = uniqSorted((opts.masterLists.coa || []).map((c) => (c.hnAcct ? c.hnAcct + ' ' + c.hnAccount : c.hnAccount)));
    const classes = uniqSorted((opts.masterLists.class || []).map((c) => c.hnClass));

    const sList = wb.addWorksheet('Lists', { state: 'veryHidden' });
    sList.getCell('A1').value = 'HN Payee';
    sList.getCell('B1').value = 'HN Account';
    sList.getCell('C1').value = 'HN Class';
    payees.forEach((v, i) => { sList.getCell(i + 2, 1).value = v; });
    accounts.forEach((v, i) => { sList.getCell(i + 2, 2).value = v; });
    classes.forEach((v, i) => { sList.getCell(i + 2, 3).value = v; });
    const payeeRef = `Lists!$A$2:$A$${Math.max(payees.length + 1, 2)}`;
    const acctRef = `Lists!$B$2:$B$${Math.max(accounts.length + 1, 2)}`;
    const classRef = `Lists!$C$2:$C$${Math.max(classes.length + 1, 2)}`;

    // ---------------- QBO Import ----------------
    const s1 = wb.addWorksheet('QBO Import', { views: [{ state: 'frozen', ySplit: 1, showGridLines: false }] });
    s1.columns = qboColumns.map((h) => {
      const key = String(h).trim().toLowerCase();
      const w = key === 'description' ? 30 : key === 'memo' ? 28 : key === 'account' ? 26 : key === 'payee' ? 24 : key === 'class' ? 20 : 14;
      return { width: w };
    });

    const rows = imported.map((p) => fieldOrder.map((f) => (f ? p[f] : '')));
    s1.addTable({
      name: 'QBOImport',
      ref: 'A1',
      headerRow: true,
      totalsRow: false,
      style: { theme: 'TableStyleMedium2', showRowStripes: true },
      columns: qboColumns.map((h) => ({ name: h })),
      rows: rows.length ? rows : [qboColumns.map(() => '')],
    });
    if (!rows.length) s1.spliceRows(2, 1); // remove the placeholder blank row when there's nothing to import

    // formats + validations by column position
    qboColumns.forEach((h, ci) => {
      const key = String(h).trim().toLowerCase();
      const col = ci + 1;
      for (let r = 2; r <= N + 1; r++) {
        const cell = s1.getRow(r).getCell(col);
        if (key === 'amount') cell.numFmt = '#,##0.00';
        if (key === 'description' || key === 'memo') { cell.numFmt = '@'; cell.value = String(cell.value == null ? '' : cell.value); }
        if (key === 'payee') cell.dataValidation = { type: 'list', allowBlank: true, formulae: [payeeRef] };
        if (key === 'account') cell.dataValidation = { type: 'list', allowBlank: true, formulae: [acctRef] };
        if (key === 'class') cell.dataValidation = { type: 'list', allowBlank: true, formulae: [classRef] };
      }
    });

    // total row (formula) below the table
    const amtCol = qboColumns.findIndex((h) => String(h).trim().toLowerCase() === 'amount') + 1;
    if (N >= 1 && amtCol) {
      const totalRow = s1.getRow(N + 3);
      totalRow.getCell(Math.max(amtCol - 1, 1)).value = 'TOTAL';
      totalRow.getCell(Math.max(amtCol - 1, 1)).font = { name: 'Arial', size: 10, bold: true };
      const colLetter = s1.getColumn(amtCol).letter;
      totalRow.getCell(amtCol).value = { formula: `SUM(${colLetter}2:${colLetter}${N + 1})` };
      totalRow.getCell(amtCol).numFmt = '#,##0.00';
      totalRow.getCell(amtCol).font = { name: 'Arial', size: 10, bold: true };
      totalRow.getCell(amtCol).border = { top: { style: 'double' }, bottom: { style: 'double' } };
    }

    styleHeader(s1, 1, qboColumns.length);
    if (N >= 1) styleBody(s1, 2, N + 1, qboColumns.length);

    const tieBreakCount = imported.filter((p) => p.tieBreak).length;
    const forcedCount = imported.filter((p) => p.forcedCorporate).length;
    if (tieBreakCount || forcedCount) {
      const note = [
        tieBreakCount ? `${tieBreakCount} row(s) matched a bank transaction to one of several MSO register lines sharing the same date & amount (matched by closest vendor/description text — verify).` : null,
        forcedCount ? `${forcedCount} row(s) are Intercompany Due (to)/from Related Party accounts (Battleborn, Sagebrush, etc.) — Class forced to "Corporate" regardless of the MSO register's own Class.` : null,
      ].filter(Boolean).join('\n');
      s1.getCell('A1').note = { texts: [{ text: note }], margins: { insetmode: 'auto' } };
    }

    // ---------------- Excluded - Needs Review ----------------
    const s2 = wb.addWorksheet('Excluded - Needs Review', { views: [{ state: 'frozen', ySplit: 1, showGridLines: false }] });
    const h2 = ['Date', 'Bank', 'Bank Description', 'Amount', 'MSO Register Payee', 'MSO Register Memo', 'MSO Register Account', 'Reason Excluded'];
    s2.addRow(h2);
    s2.columns = [{ width: 12 }, { width: 26 }, { width: 42 }, { width: 14 }, { width: 22 }, { width: 34 }, { width: 26 }, { width: 60 }];
    excluded.forEach((e) => {
      const row = s2.addRow([e.date, e.bank, e.bankDescription, e.amount, e.registerPayee, e.registerMemo, e.registerAccount, e.reason]);
      row.getCell(4).numFmt = '#,##0.00';
      row.getCell(8).alignment = { wrapText: true, vertical: 'top' };
    });
    styleHeader(s2, 1, h2.length);
    if (M >= 1) styleBody(s2, 2, M + 1, h2.length);

    // ---------------- Read Me ----------------
    const s3 = wb.addWorksheet('Read Me', { views: [{ showGridLines: false }] });
    s3.columns = [{ width: 100 }];
    const rec = opts.reconciliation || {};
    const lines = [
      'HN Bank Expense Categorization & QBO Import Sheet',
      '',
      'Bank / Credit Card account: ' + (opts.bankAccountLabel || '(not set)'),
      'Period covered: ' + (opts.dateLabel || '(n/a)'),
      'Built: ' + new Date().toLocaleString('en-US'),
      '',
      'How this workbook was built (one line per tab):',
      '  QBO Import — bank transactions matched to the MSO (Sagebrush) register on Date + Amount, then',
      '    categorized via the Master COA / Class / Vendor lists. Excel Table with filter dropdowns; Payee,',
      '    Account and Class cells carry a data-entry dropdown for quick manual correction.',
      '  Excluded - Needs Review — bank transactions with no register match, or a category/class/vendor not',
      '    yet in the master lists. Nothing is force-mapped or dropped — add missing mappings to the',
      '    standing HN vs MSO workbook and re-run.',
      '  Lists (hidden) — the HN Payee / Account / Class dropdown source lists.',
      '',
      'Reconciliation (must tie out):',
      '  Bank file total:            ' + fmt2(rec.bankTotal),
      '  QBO Import total:           ' + fmt2(rec.impTotal),
      '  Excluded total:             ' + fmt2(rec.excTotal),
      '  Import + Excluded == Bank:  ' + (rec.ok ? 'OK' : 'MISMATCH'),
      '',
      'Notes:',
      '  - Credit card bill payments / bank-to-CC transfers will not have a vendor or GL mapping by design —',
      '    they are Excluded as expected, not an error; they post in QBO as a transfer / CC payment.',
      '  - Intercompany Due (to)/from Related Party lines (Battleborn, Sagebrush, etc.) are always classed',
      '    "Corporate" regardless of the MSO register\'s own Class.',
      '  - One bank account per file — QBO imports per bank account. Add a Bank column back in if you ever',
      '    need to combine multiple banks in one working file before splitting for import.',
    ];
    lines.forEach((t, i) => { s3.getCell(i + 1, 1).value = t; s3.getCell(i + 1, 1).font = { name: 'Arial', size: 10 }; });
    s3.getCell(1, 1).font = { name: 'Arial', size: 13, bold: true, color: { argb: NAVY } };

    return wb;
  }

  function fmt2(n) { return isNaN(n) ? '' : Number(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }

  const api = { buildWorkbook };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.ExpXlsx = api;
})(typeof self !== 'undefined' ? self : this);
