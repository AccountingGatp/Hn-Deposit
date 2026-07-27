/* ============================================================================
 * xlsx-build.js — build the styled multi-tab workbook with ExcelJS.
 * Tabs: Dataformat, JE_Healthnomics, JE_Sagebrush, JE_Hyson, JE_SCOld,
 *       No Ref — Manual Review, Summary.
 * GATP house style: navy #1F3864 headers, white bold Arial, alternating
 * #D9E1F2 fills, frozen panes, no gridlines.
 * ==========================================================================*/
(function (root) {
  'use strict';

  var NAVY = 'FF1F3864', ALT = 'FFD9E1F2', WHITE = 'FFFFFFFF';
  var RED = 'FFC00000', AMBER = 'FF9C6500', AMBER_BG = 'FFFFF2CC', GREEN = 'FF375623', GREEN_BG = 'FFE2EFDA';
  var MONEY = '#,##0.00';

  function thin() { return { style: 'thin', color: { argb: 'FFBFBFBF' } }; }
  function borderAll() { return { top: thin(), left: thin(), bottom: thin(), right: thin() }; }

  function styleHeader(row) {
    row.eachCell(function (cell) {
      cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: WHITE } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      cell.border = borderAll();
    });
    row.height = 26;
  }

  function styleBody(ws, startRow, endRow, moneyCols) {
    for (var r = startRow; r <= endRow; r++) {
      var row = ws.getRow(r);
      var alt = (r - startRow) % 2 === 1;
      row.eachCell({ includeEmpty: true }, function (cell, col) {
        cell.font = { name: 'Arial', size: 10 };
        cell.border = borderAll();
        if (alt) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ALT } };
        if (moneyCols && moneyCols.indexOf(col) !== -1) {
          cell.numFmt = MONEY;
          cell.alignment = { horizontal: 'right' };
        }
      });
    }
  }

  function autoWidth(ws, headers, maxW) {
    headers.forEach(function (h, i) {
      var w = String(h).length + 2;
      ws.getColumn(i + 1).width = Math.min(Math.max(w, 10), maxW || 40);
    });
  }

  function addSheet(wb, name, headers, rows, opts) {
    opts = opts || {};
    var ws = wb.addWorksheet(name, { views: [{ showGridLines: false, state: 'frozen', ySplit: 1 }] });
    ws.addRow(headers);
    styleHeader(ws.getRow(1));
    rows.forEach(function (r) { ws.addRow(r); });
    var last = ws.rowCount;
    if (rows.length) styleBody(ws, 2, last, opts.moneyCols);
    autoWidth(ws, headers, opts.maxW);
    if (opts.wideText) opts.wideText.forEach(function (ci) { ws.getColumn(ci).width = 46; });
    // total row
    if (opts.totalCols && rows.length) {
      var totals = headers.map(function () { return null; });
      totals[0] = 'TOTAL';
      var tr = ws.addRow(totals);
      opts.totalCols.forEach(function (ci) {
        var colLetter = ws.getColumn(ci).letter;
        tr.getCell(ci).value = { formula: 'SUM(' + colLetter + '2:' + colLetter + last + ')' };
        tr.getCell(ci).numFmt = MONEY;
      });
      tr.eachCell({ includeEmpty: true }, function (cell) {
        cell.font = { name: 'Arial', size: 10, bold: true };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ALT } };
        cell.border = { top: { style: 'double', color: { argb: 'FF808080' } }, bottom: thin(), left: thin(), right: thin() };
      });
    }
    return ws;
  }

  function buildWorkbook(result, params) {
    var Core = root.HNCore;
    var wb = new ExcelJS.Workbook();
    wb.creator = 'GATP — Healthnomics Deposit Builder';
    wb.created = new Date();

    /* ---- Dataformat -------------------------------------------------------*/
    var dfHeaders = ['JN', 'Date', 'Book Name', 'Reference Number', 'Deposit Amount']
      .concat(Core.ALLOC_COLUMNS).concat(['Difference']);
    var dfRows = result.dataformat.map(function (r) {
      var out = [r.jn, r.date, r.book, refText(r.ref), r.deposit];
      Core.ALLOC_COLUMNS.forEach(function (c) { out.push(r[c] || 0); });
      out.push(r.difference);
      return out;
    });
    var moneyStart = 6; // Deposit Amount col index
    var dfMoney = [5];
    for (var i = 0; i < Core.ALLOC_COLUMNS.length; i++) dfMoney.push(6 + i);
    dfMoney.push(6 + Core.ALLOC_COLUMNS.length); // difference
    var wsDf = addSheet(wb, 'Dataformat', dfHeaders, dfRows,
      { moneyCols: dfMoney, totalCols: [5].concat(dfMoney.slice(1)), maxW: 22 });
    // highlight Difference != 0
    var diffCol = dfHeaders.length;
    for (var rr = 2; rr <= result.dataformat.length + 1; rr++) {
      var d = result.dataformat[rr - 2].difference;
      if (Math.abs(d) >= 0.005) {
        var cell = wsDf.getRow(rr).getCell(diffCol);
        cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: RED } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AMBER_BG } };
      }
    }

    /* ---- JE sheets --------------------------------------------------------*/
    var jeHeaders = ['Journal No', 'Journal Date', 'Memo', 'Account', 'Amount',
      'Description', 'Name', 'Location', 'Class', 'Book Name', 'Book', 'Difference'];
    Core.ENTITIES.forEach(function (e) {
      var lines = result.jeSheets[e.key];
      var rows = lines.map(function (l) {
        return [l.journalNo, l.date, refText(l.memo), l.account, l.amount, refText(l.description),
          l.name, l.location, l.klass, l.bookName, l.book, l.difference];
      });
      var ws = addSheet(wb, 'JE_' + tabName(e), jeHeaders, rows, { moneyCols: [5, 12], maxW: 30 });
      // color debit/credit
      for (var r = 2; r <= rows.length + 1; r++) {
        var amt = lines[r - 2].amount;
        var c = ws.getRow(r).getCell(5);
        c.font = { name: 'Arial', size: 10, color: { argb: amt < 0 ? RED : 'FF1F3864' } };
      }
    });

    /* ---- No Ref — Manual Review ------------------------------------------*/
    var nrHeaders = ['Date', 'Bank Description', 'Amount', 'Book Name'];
    var nrRows = result.noRef.map(function (n) { return [n.date, n.description, n.amount, n.book || '']; });
    addSheet(wb, 'No Ref — Manual Review', nrHeaders, nrRows, { moneyCols: [3], wideText: [2], maxW: 50 });

    /* ---- Summary ----------------------------------------------------------*/
    buildSummary(wb, result, params, Core);

    return wb;
  }

  function tabName(e) {
    return e.key === 'SCOLD' ? 'SCOld' : e.name.replace(/[^A-Za-z0-9]/g, '');
  }
  // Store reference numbers as text so leading zeros survive.
  function refText(v) { return v == null || v === '' ? '' : { richText: [{ text: String(v) }] }; }

  function buildSummary(wb, result, params, Core) {
    var s = result.summary;
    var ws = wb.addWorksheet('Summary', { views: [{ showGridLines: false }] });
    ws.getColumn(1).width = 42; ws.getColumn(2).width = 22; ws.getColumn(3).width = 40;

    var title = ws.addRow(['Healthnomics Group — Deposit Allocation & Intercompany JE']);
    ws.mergeCells('A1:C1');
    title.getCell(1).font = { name: 'Arial', size: 13, bold: true, color: { argb: WHITE } };
    title.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
    title.getCell(1).alignment = { vertical: 'middle' };
    title.height = 28;
    ws.addRow([]);

    function section(t) {
      var r = ws.addRow([t]);
      r.getCell(1).font = { name: 'Arial', size: 11, bold: true, color: { argb: NAVY } };
      ws.mergeCells('A' + r.number + ':C' + r.number);
    }
    function kv(k, v, note, ok) {
      var r = ws.addRow([k, v, note || '']);
      r.getCell(1).font = { name: 'Arial', size: 10, bold: true };
      r.getCell(2).font = { name: 'Arial', size: 10 };
      if (typeof v === 'number') { r.getCell(2).numFmt = MONEY; r.getCell(2).alignment = { horizontal: 'right' }; }
      if (ok === true) { r.getCell(2).font = { name: 'Arial', size: 10, bold: true, color: { argb: GREEN } }; r.getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: GREEN_BG } }; }
      if (ok === false) { r.getCell(2).font = { name: 'Arial', size: 10, bold: true, color: { argb: RED } }; r.getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AMBER_BG } }; }
      r.getCell(3).font = { name: 'Arial', size: 9, color: { argb: 'FF808080' } };
      return r;
    }

    section('Run parameters');
    kv('Generated', new Date().toLocaleString());
    kv('Bank books', (params.bankBooks || []).join(', '));
    kv('Payment entities', (params.entities || []).join(', '));

    ws.addRow([]);
    section('Deposit reconciliation');
    kv('Deposits (rows)', s.depositCount);
    kv('Total bank deposits', s.totalDeposits);
    kv('Sum of 8 allocation columns', s.allocGrand);
    kv('Total Difference', s.diffTotal);
    kv('Alloc + Difference = Deposits', s.reconOk ? 'OK' : 'MISMATCH', 'must tie exactly', s.reconOk);
    kv('Matched payments', s.matchedPaymentCount, 'amount ' + s.matchedPaymentAmount.toFixed(2));

    ws.addRow([]);
    section('Journal entry checks');
    Core.ENTITIES.forEach(function (e) { kv('JE_' + tabName(e) + ' lines', s.jeLineCounts[e.name]); });
    kv('Every Journal No nets to 0.00', s.jeAllBalanced ? 'OK' : 'FAILED (' + s.jeBalanceIssues.length + ')', '', s.jeAllBalanced);

    ws.addRow([]);
    section('Review flags');
    kv('Deposits with Difference ≠ 0', s.diffFlags.length, s.diffFlags.length ? 'see Dataformat (amber)' : 'none', s.diffFlags.length === 0);
    kv('No-Ref deposits (manual review)', s.noRefCount, s.noRefCount ? 'see No Ref tab' : 'none');
    kv('Refs matched in >1 entity (shared)', s.sharedRefs.length, 'expected for multi-entity EOB deposits');

    if (s.sharedRefs.length) {
      ws.addRow([]);
      section('Shared reference numbers');
      var hr = ws.addRow(['Reference Number', 'Entities']);
      hr.eachCell(function (c) { c.font = { name: 'Arial', size: 10, bold: true, color: { argb: WHITE } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } }; });
      s.sharedRefs.slice(0, 200).forEach(function (x) {
        var r = ws.addRow([x.ref, x.entities.join(', ')]);
        r.getCell(1).font = { name: 'Arial', size: 10 }; r.getCell(2).font = { name: 'Arial', size: 10 };
      });
    }

    var ig = Object.keys(s.ignoredAccounts || {});
    if (ig.length) {
      ws.addRow([]);
      section('Matched payments in ignored accounts (not allocated)');
      var hr2 = ws.addRow(['Deposit-To Account', 'Count', 'Amount']);
      hr2.eachCell(function (c) { c.font = { name: 'Arial', size: 10, bold: true, color: { argb: WHITE } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } }; });
      ig.forEach(function (a) {
        var r = ws.addRow([a, s.ignoredAccounts[a].count, s.ignoredAccounts[a].amount]);
        r.getCell(1).font = { name: 'Arial', size: 10 };
        r.getCell(3).numFmt = MONEY;
      });
    }
  }

  root.HNXlsx = { buildWorkbook: buildWorkbook };
})(typeof window !== 'undefined' ? window : this);
