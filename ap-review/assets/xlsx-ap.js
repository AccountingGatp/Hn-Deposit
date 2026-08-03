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
  const GREEN = 'FF1A7F45';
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
  //  COGS RECONCILIATION workbook
  //  Tabs: 1) Reconciliation (consistent GLs, month grid)
  //        2) Inconsistencies (month grid, changes highlighted)
  //        3) Summary — Changes Needed
  //        4) No Account # (Unverifiable)
  // ===========================================================================
  function buildCogsWorkbook(ExcelJS, model) {
    const wb = new ExcelJS.Workbook();
    titleBlock(wb);
    const st = model.stats;
    const months = model.months || [];
    const nMonths = months.length;

    // ---- Sheet 1: Reconciliation (Consistent GLs) --------------------------
    // Fixed cols then one column per month (bill count = activity), proving the
    // single Category/Class held every month.
    const s1 = sheet(wb, 'Reconciliation');
    const fixed1 = ['Key Type', 'Account # / GL', 'Payee', 'Category (GL)', 'Class', '# Bills', 'Total $', '# Months', 'Status'];
    const head1 = fixed1.concat(months.map((mo) => mo.label));
    s1.addRow(head1);
    s1.columns = [
      { width: 9 }, { width: 28 }, { width: 22 }, { width: 40 }, { width: 22 },
      { width: 8 }, { width: 14 }, { width: 9 }, { width: 14 },
    ].concat(months.map(() => ({ width: 9 })));
    const nc1 = head1.length;
    model.reconciliation.forEach((a) => {
      const base = [a.keyType, a.key, a.payee, a.singleCategory, a.singleClass, a.billCount, a.total, a.monthsActive, 'Consistent'];
      const monthCells = a.perMonth.map((pm) => (pm.count ? pm.count : ''));
      const row = s1.addRow(base.concat(monthCells));
      row.getCell(2).value = String(a.key); row.getCell(2).numFmt = '@';
      row.getCell(7).numFmt = '#,##0.00';
      row.getCell(4).alignment = { wrapText: true, vertical: 'top' };
      row.getCell(5).alignment = { wrapText: true, vertical: 'top' };
      row.getCell(9).font = { name: 'Arial', size: 10, bold: true, color: { argb: GREEN } };
    });
    const n1 = model.reconciliation.length;
    styleHeader(s1, 1, nc1);
    if (n1 >= 1) styleBody(s1, 2, n1 + 1, nc1);
    else { s1.getRow(2).getCell(1).value = 'No fully-consistent GLs found.'; s1.mergeCells(2, 1, 2, Math.max(2, nc1)); }
    s1.getCell('D1').note = { texts: [{ text: 'These GLs carry ONE Category and ONE Class across every month shown. Month columns show the number of bills posted that month.' }] };

    // ---- Sheet 2: Inconsistencies (month grid) -----------------------------
    // One row per inconsistent dimension (Category and/or Class) per account,
    // showing the value booked each month; cells that differ from the majority
    // are highlighted amber.
    const s2 = sheet(wb, 'Inconsistencies');
    const fixed2 = ['Key Type', 'Account # / GL', 'Payee', 'Field', 'Distinct Values (with counts)', 'Suggested [review]'];
    const head2 = fixed2.concat(months.map((mo) => mo.label));
    s2.addRow(head2);
    s2.columns = [
      { width: 9 }, { width: 26 }, { width: 20 }, { width: 10 }, { width: 46 }, { width: 26 },
    ].concat(months.map(() => ({ width: 22 })));
    const nc2 = head2.length;
    let r2 = 2;
    model.inconsistencies.forEach((a) => {
      const addLine = (field, valuesText, suggested, pick, isMis) => {
        const base = [a.keyType, a.key, a.payee, field, valuesText, suggested];
        const monthCells = a.perMonth.map((pm) => pick(pm).text);
        const row = s2.getRow(r2);
        base.concat(monthCells).forEach((v, i) => { row.getCell(i + 1).value = v; });
        row.getCell(2).value = String(a.key); row.getCell(2).numFmt = '@';
        row.getCell(5).alignment = { wrapText: true, vertical: 'top' };
        row.getCell(6).alignment = { wrapText: true, vertical: 'top' };
        // base styling
        for (let c = 1; c <= nc2; c++) {
          const cell = row.getCell(c);
          cell.font = cell.font || { name: 'Arial', size: 10 };
          cell.border = thin();
          cell.alignment = Object.assign({ vertical: 'top', wrapText: c > 6 }, cell.alignment);
        }
        // highlight changing month cells
        a.perMonth.forEach((pm, i) => {
          const info = pick(pm);
          const cell = row.getCell(7 + i);
          if (info.mismatch) {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AMBERLINE } };
            cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FF9C5700' } };
          }
        });
        r2 += 1;
      };
      if (a.catMis) addLine('Category', a.catText, a.majorityCategory, (pm) => ({ text: pm.cat, mismatch: pm.catMismatch }), true);
      if (a.clsMis) addLine('Class', a.classText, a.majorityClass, (pm) => ({ text: pm.cls, mismatch: pm.clsMismatch }), true);
    });
    styleHeader(s2, 1, nc2);
    if (r2 === 2) { s2.getRow(2).getCell(1).value = 'No inconsistencies — every GL is consistent across the months.'; s2.mergeCells(2, 1, 2, Math.max(2, nc2)); }

    // ---- Sheet 3: Summary — Changes Needed ---------------------------------
    const s3 = sheet(wb, 'Summary — Changes Needed');
    s3.columns = [{ width: 9 }, { width: 30 }, { width: 22 }, { width: 22 }, { width: 46 }, { width: 26 }, { width: 46 }, { width: 26 }, { width: 8 }, { width: 14 }];
    s3.getRow(1).getCell(1).value = 'COGS Reconciliation — GLs in which changes need to be made';
    s3.getRow(1).getCell(1).font = { name: 'Arial', size: 12, bold: true, color: { argb: NAVY } };
    s3.mergeCells('A1:J1');

    let r = 3;
    s3.getRow(r).values = ['Metric', 'Value'];
    styleHeader(s3, r, 2);
    r++;
    const mStart = r;
    const metrics = [
      ['Total bills in register', st.totalBills],
      ['"Due to / Due from" GLs eliminated', st.dueToFromExcluded],
      ['Bills reviewed', st.reviewed],
      ['— with an account # / GL key', st.withAccount],
      ['— without an account # (unverifiable)', st.withoutAccount],
      ['Months covered', st.monthsCovered],
      ['Distinct GLs / accounts', st.distinctAccounts],
      ['Consistent across all months', st.consistent],
      ['Inconsistent (need changes)', st.inconsistent],
      ['— of which CATEGORY changes', st.categoryMismatch],
      ['— of which CLASS changes', st.classMismatch],
    ];
    metrics.forEach((m) => {
      const row = s3.getRow(r);
      row.getCell(1).value = m[0]; row.getCell(2).value = m[1];
      row.getCell(2).alignment = { horizontal: 'right' };
      r++;
    });
    styleBody(s3, mStart, r - 1, 2);

    r += 1;
    const tHdr = r;
    const h3 = ['Key Type', 'Account # / GL', 'Payee', 'Issue', 'Categories (with counts)', 'Suggested Category [review]',
      'Classes (with counts)', 'Suggested Class [review]', '# Bills', 'Total $'];
    s3.getRow(r).values = h3;
    styleHeader(s3, r, h3.length);
    r++;
    const tStart = r;
    if (model.summary.length === 0) {
      s3.getRow(r).getCell(1).value = 'None — every GL is consistent across the months. 🎉';
      s3.mergeCells(r, 1, r, h3.length);
      r++;
    } else {
      model.summary.forEach((a) => {
        const row = s3.getRow(r);
        const vals = [a.keyType, a.key, a.payee, a.status, a.catText, a.catMis ? a.majorityCategory : '',
          a.classText, a.clsMis ? a.majorityClass : '', a.billCount, a.total];
        vals.forEach((v, i) => { row.getCell(i + 1).value = v; });
        row.getCell(2).value = String(a.key); row.getCell(2).numFmt = '@';
        row.getCell(10).numFmt = '#,##0.00';
        [5, 6, 7, 8].forEach((c) => { row.getCell(c).alignment = { wrapText: true, vertical: 'top' }; });
        row.getCell(4).font = { name: 'Arial', size: 10, bold: true, color: { argb: RED } };
        r++;
      });
    }
    styleBody(s3, tStart, r - 1, h3.length);

    // Typo / variant notes
    r += 1;
    s3.getRow(r).getCell(1).value = 'Possible data-entry typos (kept as distinct GL keys — confirm against source)';
    s3.getRow(r).getCell(1).font = { name: 'Arial', size: 11, bold: true, color: { argb: NAVY } };
    r += 1;
    if (model.typoNotes.length === 0) {
      s3.getRow(r).getCell(1).value = 'None detected.';
      s3.getRow(r).getCell(1).font = { name: 'Arial', size: 10, italic: true };
      s3.mergeCells(r, 1, r, h3.length);
    } else {
      model.typoNotes.forEach((n) => {
        s3.getRow(r).getCell(1).value = n.relation + ' — payee: ' + n.payee;
        s3.getRow(r).getCell(1).font = { name: 'Arial', size: 10 };
        s3.mergeCells(r, 1, r, h3.length);
        r++;
      });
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
