/*
 * xlsx-ap.js — GATP-styled workbook builders for the AP Review Phase 1 tools.
 * DOM-free. Takes the ExcelJS constructor as an argument so the same code runs in
 * the browser (vendored ExcelJS) and under Node (npm exceljs) for tests.
 *
 * House style: Arial 10, navy #1F3864 headers (white bold), alternating #D9E1F2
 * fills, thin borders, frozen header row, gridlines off, formula-driven totals.
 */
(function (root) {
  'use strict';

  const NAVY = 'FF1F3864';
  const ALT = 'FFD9E1F2';
  const WHITE = 'FFFFFFFF';
  const RED = 'FFC00000';
  const AMBER = 'FFFFF2CC';
  const AMBERLINE = 'FFFFE0A3';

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
        cell.font = cell.font || { name: 'Arial', size: 10 };
        if (!cell.font.name) cell.font = Object.assign({ name: 'Arial', size: 10 }, cell.font);
        cell.border = thin();
        if (alt && !cell.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ALT } };
        cell.alignment = Object.assign({ vertical: 'top' }, cell.alignment);
      }
    }
  }

  function sheet(wb, name) {
    return wb.addWorksheet(name, { views: [{ state: 'frozen', ySplit: 1, showGridLines: false }] });
  }

  function titleBlock(wb) {
    wb.creator = 'GATP AP Review — Phase 1';
    wb.created = new Date(2026, 0, 1); // fixed for reproducible output
  }

  // ===========================================================================
  //  VENDOR CATEGORISATION workbook
  // ===========================================================================
  function buildVendorWorkbook(ExcelJS, model, opts) {
    opts = opts || {};
    const wb = new ExcelJS.Workbook();
    titleBlock(wb);

    // ---- Sheet 1: Vendors > 1 COA -----------------------------------------
    const s1 = sheet(wb, 'Vendors > 1 COA');
    s1.addRow(['Vendor Name', "COA's", 'Month(s) Used']);
    s1.columns = [{ width: 40 }, { width: 52 }, { width: 34 }];

    let r = 2;
    const shadeRanges = [];
    model.vendors.forEach((v, vi) => {
      const startR = r;
      v.coas.forEach((coa, ci) => {
        const row = s1.getRow(r);
        row.getCell(1).value = ci === 0 ? v.vendor : '';
        row.getCell(2).value = coa.coa;
        row.getCell(3).value = coa.months.join(', ');
        row.getCell(3).alignment = { wrapText: true, vertical: 'top' };
        if (ci === 0) row.getCell(1).font = { name: 'Arial', size: 10, bold: true };
        r++;
      });
      shadeRanges.push({ from: startR, to: r - 1, alt: vi % 2 === 1 });
      // blank spacer row between vendors
      r++;
    });

    styleHeader(s1, 1, 3);
    const lastData = Math.max(2, r - 1);
    for (let rr = 2; rr <= lastData; rr++) {
      const row = s1.getRow(rr);
      for (let c = 1; c <= 3; c++) {
        const cell = row.getCell(c);
        if (!cell.font) cell.font = { name: 'Arial', size: 10 };
        cell.alignment = Object.assign({ vertical: 'top' }, cell.alignment);
      }
    }
    // group shading (whole vendor block same shade, alternating between vendors)
    shadeRanges.forEach((g) => {
      if (!g.alt) return;
      for (let rr = g.from; rr <= g.to; rr++) {
        for (let c = 1; c <= 3; c++) {
          s1.getRow(rr).getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ALT } };
        }
      }
    });
    // borders on all data cells
    for (let rr = 2; rr <= lastData; rr++) {
      for (let c = 1; c <= 3; c++) {
        const cell = s1.getRow(rr).getCell(c);
        if (s1.getRow(rr).getCell(1).value || s1.getRow(rr).getCell(2).value) cell.border = thin();
      }
    }

    // ---- Sheet 2: Summary --------------------------------------------------
    const s2 = sheet(wb, 'Summary');
    s2.addRow(['AP Review — Vendor Categorisation', '']);
    s2.getRow(1).getCell(1).font = { name: 'Arial', size: 12, bold: true, color: { argb: NAVY } };
    s2.mergeCells('A1:B1');
    s2.columns = [{ width: 52 }, { width: 18 }];
    const facts = [
      ['Vendors booked under more than one COA', model.stats.vendorsMultiCOA],
      ['Vendors seen in file (total)', model.stats.vendorsTotal],
      ['Transactions considered (excl. -Split-)', model.stats.transactionsConsidered],
      ['Rows skipped — Split shown as "-Split-"', model.stats.skippedSplit],
    ];
    let rr = 3;
    s2.getRow(rr).getCell(1).value = 'Metric';
    s2.getRow(rr).getCell(2).value = 'Value';
    styleHeader(s2, rr, 2);
    rr++;
    const factStart = rr;
    facts.forEach((f) => {
      const row = s2.getRow(rr);
      row.getCell(1).value = f[0];
      row.getCell(2).value = f[1];
      row.getCell(2).alignment = { horizontal: 'right' };
      rr++;
    });
    styleBody(s2, factStart, rr - 1, 2);
    s2.getRow(rr + 1).getCell(1).value =
      'COA = the "Split" column from the Transaction List by Vendor. The "Account" column ' +
      '(source bank/card) is ignored, and "-Split-" rows are skipped. Sorted by number of ' +
      'distinct COAs (most first), then vendor name.';
    s2.getRow(rr + 1).getCell(1).font = { name: 'Arial', size: 9, italic: true, color: { argb: 'FF5B6577' } };
    s2.getRow(rr + 1).getCell(1).alignment = { wrapText: true };
    s2.mergeCells(rr + 1, 1, rr + 1, 2);

    return wb;
  }

  // ===========================================================================
  //  COGS RECONCILIATION workbook (4 sheets)
  // ===========================================================================
  function buildCogsWorkbook(ExcelJS, model) {
    const wb = new ExcelJS.Workbook();
    titleBlock(wb);
    const st = model.stats;

    // ---- Sheet 1: Summary --------------------------------------------------
    const s1 = sheet(wb, 'Summary');
    s1.columns = [{ width: 50 }, { width: 16 }];
    s1.getRow(1).getCell(1).value = 'COGS Reconciliation — Category / Class by Account';
    s1.getRow(1).getCell(1).font = { name: 'Arial', size: 12, bold: true, color: { argb: NAVY } };
    s1.mergeCells('A1:B1');

    let r = 3;
    s1.getRow(r).values = ['Metric', 'Value'];
    styleHeader(s1, r, 2);
    r++;
    const mStart = r;
    const metrics = [
      ['Total bills in register', st.totalBills],
      ['Pharmacy Expense excluded', st.pharmacyExcluded],
      ['Bills reviewed', st.reviewed],
      ['— with an account # / key', st.withAccount],
      ['— without an account # (unverifiable)', st.withoutAccount],
      ['Distinct accounts / keys', st.distinctAccounts],
      ['Consistent accounts (1 category & 1 class)', st.consistent],
      ['Accounts with a CATEGORY mismatch', st.categoryMismatch],
      ['Accounts with a CLASS mismatch', st.classMismatch],
      ['Accounts requiring correction (total)', st.flagged],
    ];
    metrics.forEach((m) => {
      const row = s1.getRow(r);
      row.getCell(1).value = m[0];
      row.getCell(2).value = m[1];
      row.getCell(2).alignment = { horizontal: 'right' };
      r++;
    });
    styleBody(s1, mStart, r - 1, 2);

    // Accounts requiring correction — mini table
    r += 1;
    s1.getRow(r).getCell(1).value = 'Accounts requiring correction';
    s1.getRow(r).getCell(1).font = { name: 'Arial', size: 11, bold: true, color: { argb: NAVY } };
    r += 1;
    const corrHdrRow = r;
    s1.getRow(r).values = ['Account # / Key', 'Status'];
    styleHeader(s1, r, 2);
    r++;
    const corrStart = r;
    if (model.flagged.length === 0) {
      s1.getRow(r).getCell(1).value = 'None — every account carries a single Category and Class.';
      s1.mergeCells(r, 1, r, 2);
      r++;
    } else {
      model.flagged.forEach((g) => {
        s1.getRow(r).getCell(1).value = (g.keyType === 'name' ? '[name] ' : '') + g.key;
        s1.getRow(r).getCell(2).value = g.status;
        r++;
      });
    }
    styleBody(s1, corrStart, r - 1, 2);

    // Typo / variant notes
    r += 1;
    s1.getRow(r).getCell(1).value = 'Possible data-entry typos (kept as distinct keys)';
    s1.getRow(r).getCell(1).font = { name: 'Arial', size: 11, bold: true, color: { argb: NAVY } };
    r += 1;
    if (model.typoNotes.length === 0) {
      s1.getRow(r).getCell(1).value = 'None detected.';
      s1.getRow(r).getCell(1).font = { name: 'Arial', size: 10, italic: true };
      s1.mergeCells(r, 1, r, 2);
      r++;
    } else {
      model.typoNotes.forEach((n) => {
        s1.getRow(r).getCell(1).value = n.relation + ' — payee: ' + n.payee;
        s1.getRow(r).getCell(1).font = { name: 'Arial', size: 10 };
        s1.getRow(r).getCell(1).alignment = { wrapText: true };
        s1.mergeCells(r, 1, r, 2);
        r++;
      });
    }

    // ---- Sheet 2: Account Reconciliation -----------------------------------
    const s2 = sheet(wb, 'Account Reconciliation');
    const h2 = ['Key Type', 'Account # / Name', '# Bills', 'Total $', '# Categories',
      'Categories (with counts)', '# Classes', 'Classes (with counts)', 'Status'];
    s2.addRow(h2);
    s2.columns = [
      { width: 10 }, { width: 30 }, { width: 8 }, { width: 14 }, { width: 12 },
      { width: 48 }, { width: 10 }, { width: 40 }, { width: 22 },
    ];
    model.groups.forEach((g) => {
      const row = s2.addRow([
        g.keyType, g.key, g.billCount, g.total, g.catCount,
        g.catText, g.classCount, g.classText, g.status,
      ]);
      row.getCell(4).numFmt = '#,##0.00';
      row.getCell(6).alignment = { wrapText: true, vertical: 'top' };
      row.getCell(8).alignment = { wrapText: true, vertical: 'top' };
      if (g.status !== 'OK') {
        row.getCell(9).font = { name: 'Arial', size: 10, bold: true, color: { argb: RED } };
      }
    });
    const n2 = model.groups.length;
    // TOTAL row (formula)
    const totRow2 = s2.getRow(n2 + 2);
    totRow2.getCell(2).value = 'TOTAL';
    totRow2.getCell(2).font = { name: 'Arial', size: 10, bold: true };
    if (n2 >= 1) {
      totRow2.getCell(3).value = { formula: `SUM(C2:C${n2 + 1})` };
      totRow2.getCell(4).value = { formula: `SUM(D2:D${n2 + 1})` };
    } else {
      totRow2.getCell(3).value = 0; totRow2.getCell(4).value = 0;
    }
    totRow2.getCell(3).font = { name: 'Arial', size: 10, bold: true };
    totRow2.getCell(4).font = { name: 'Arial', size: 10, bold: true };
    totRow2.getCell(4).numFmt = '#,##0.00';
    styleHeader(s2, 1, 9);
    if (n2 >= 1) styleBody(s2, 2, n2 + 1, 9);

    // ---- Sheet 3: Exceptions (Detail) --------------------------------------
    const s3 = sheet(wb, 'Exceptions (Detail)');
    const h3 = ['Src Row', 'Date', 'Bill No.', 'Payee', 'Account #', 'Class (posted)',
      'Majority Class [review]', 'Category', 'Total $', 'Memo'];
    s3.addRow(h3);
    s3.columns = [
      { width: 8 }, { width: 12 }, { width: 14 }, { width: 26 }, { width: 26 },
      { width: 22 }, { width: 22 }, { width: 40 }, { width: 14 }, { width: 60 },
    ];
    model.exceptions.forEach((e) => {
      const row = s3.addRow([
        e.srcRow, e.date, e.no, e.payee, e.keyDisplay, e.klass,
        e.majorityClass, e.category, e.total, e.memo,
      ]);
      row.getCell(9).numFmt = '#,##0.00';
      row.getCell(10).alignment = { wrapText: true, vertical: 'top' };
      row.getCell(5).value = String(e.keyDisplay); row.getCell(5).numFmt = '@';
      if (e.isMinorityClass) {
        [6].forEach((c) => {
          row.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AMBERLINE } };
          row.getCell(c).font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF9C5700' } };
        });
      }
      if (e.isMinorityCat) {
        row.getCell(8).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AMBERLINE } };
        row.getCell(8).font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF9C5700' } };
      }
    });
    const n3 = model.exceptions.length;
    styleHeader(s3, 1, 10);
    if (n3 >= 1) {
      // styleBody but keep the amber highlights we set above
      for (let rr = 2; rr <= n3 + 1; rr++) {
        const row = s3.getRow(rr);
        const alt = (rr - 2) % 2 === 1;
        for (let c = 1; c <= 10; c++) {
          const cell = row.getCell(c);
          if (!cell.font) cell.font = { name: 'Arial', size: 10 };
          cell.border = thin();
          if (alt && !cell.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ALT } };
          cell.alignment = Object.assign({ vertical: 'top' }, cell.alignment);
        }
      }
    } else {
      s3.getRow(2).getCell(1).value = 'No flagged accounts — nothing to correct.';
      s3.mergeCells(2, 1, 2, 10);
    }

    // ---- Sheet 4: No Account # (Unverifiable) ------------------------------
    const s4 = sheet(wb, 'No Account # (Unverifiable)');
    const h4 = ['Src Row', 'Date', 'Type', 'Bill No.', 'Payee', 'Class', 'Category', 'Total $', 'Memo'];
    s4.addRow(h4);
    s4.columns = [
      { width: 8 }, { width: 12 }, { width: 10 }, { width: 14 }, { width: 26 },
      { width: 22 }, { width: 40 }, { width: 14 }, { width: 60 },
    ];
    model.noAccount.forEach((b) => {
      const row = s4.addRow([b.srcRow, b.date, b.type, b.no, b.payee, b.klass, b.category, b.total, b.memo]);
      row.getCell(8).numFmt = '#,##0.00';
      row.getCell(9).alignment = { wrapText: true, vertical: 'top' };
    });
    const n4 = model.noAccount.length;
    styleHeader(s4, 1, 9);
    if (n4 >= 1) styleBody(s4, 2, n4 + 1, 9);
    else { s4.getRow(2).getCell(1).value = 'None — every reviewed bill had an identifiable account.'; s4.mergeCells(2, 1, 2, 9); }

    return wb;
  }

  const api = { buildVendorWorkbook, buildCogsWorkbook };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.APXlsx = api;
})(typeof self !== 'undefined' ? self : this);
