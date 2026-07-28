/*
 * xlsx-build.js — builds the styled multi-tab deposit-allocation workbook with
 * ExcelJS. DOM-free; the ExcelJS constructor is passed in so the same code runs
 * in the browser (vendored ExcelJS) and under Node for tests.
 *
 * Tabs (Step 7): Dataformat, JE_Healthnomics, JE_Sagebrush, JE_Hyson, JE_SCOld,
 * "No Ref — Manual Review", Summary. GATP house style throughout.
 */
(function (root) {
  'use strict';

  var NAVY = 'FF1F3864';
  var ALT = 'FFD9E1F2';
  var WHITE = 'FFFFFFFF';
  var RED = 'FFC00000';
  var AMBER = 'FFFFF2CC';

  function thin() {
    var c = { style: 'thin', color: { argb: 'FFBFBFBF' } };
    return { top: c, left: c, bottom: c, right: c };
  }

  function styleHeader(ws, rowNum, ncols) {
    var row = ws.getRow(rowNum);
    for (var c = 1; c <= ncols; c++) {
      var cell = row.getCell(c);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
      cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: WHITE } };
      cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
      cell.border = thin();
    }
    row.height = 26;
  }

  function styleBody(ws, first, last, ncols) {
    for (var r = first; r <= last; r++) {
      var row = ws.getRow(r);
      var alt = (r - first) % 2 === 1;
      for (var c = 1; c <= ncols; c++) {
        var cell = row.getCell(c);
        cell.font = { name: 'Arial', size: 10 };
        cell.border = thin();
        if (alt) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ALT } };
        cell.alignment = Object.assign({ vertical: 'middle' }, cell.alignment);
      }
    }
  }

  var MONEY = '#,##0.00';

  function fmtDateCell(cell, val, HnCore) {
    var d = HnCore.parseAnyDate(val);
    if (d) { cell.value = d; cell.numFmt = 'mm/dd/yyyy'; }
    else { cell.value = val == null ? '' : String(val); }
  }

  function buildWorkbook(ExcelJS, HnCore, res) {
    var wb = new ExcelJS.Workbook();
    wb.creator = 'GATP Healthnomics Deposit Allocation';
    wb.created = new Date(2026, 0, 1);

    buildDataformat(wb, HnCore, res);
    HnCore.ENTITIES.forEach(function (e) { buildJE(wb, HnCore, res, e); });
    buildNoRef(wb, HnCore, res);
    buildSummary(wb, HnCore, res);

    return wb;
  }

  // ---------------- Dataformat (allocation) ----------------
  function buildDataformat(wb, HnCore, res) {
    var ws = wb.addWorksheet('Dataformat', {
      views: [{ state: 'frozen', xSplit: 3, ySplit: 1, showGridLines: false }],
    });
    var ents = HnCore.ENTITIES;
    var headers = ['Date', 'Reference Number', 'JN', 'Book Name', 'Deposit Amount'];
    ents.forEach(function (e) {
      headers.push(e.label + ' - Undeposited');
      headers.push(e.label + ' - Copay');
    });
    headers.push('Difference');
    ws.addRow(headers);

    var widths = [12, 20, 7, 14, 15];
    ents.forEach(function () { widths.push(15, 13); });
    widths.push(13);
    ws.columns = widths.map(function (w) { return { width: w }; });

    var deps = res.deposits;
    var allocStart = 6;                    // first allocation column index
    var allocEnd = 5 + ents.length * 2;    // last allocation column index
    var diffCol = allocEnd + 1;

    deps.forEach(function (d) {
      var vals = [null, d.reference, d.jn, d.book, d.amount];
      ents.forEach(function (e) {
        vals.push(d.alloc[e.key].undep);
        vals.push(d.alloc[e.key].copay);
      });
      vals.push(d.difference);
      var row = ws.addRow(vals);
      fmtDateCell(row.getCell(1), d.date, HnCore);
      row.getCell(2).numFmt = '@';
      row.getCell(2).value = String(d.reference);
      row.getCell(5).numFmt = MONEY;
      for (var c = allocStart; c <= diffCol; c++) row.getCell(c).numFmt = MONEY;
      if (Math.abs(d.difference) >= 0.005) {
        row.getCell(diffCol).font = { name: 'Arial', size: 10, bold: true, color: { argb: RED } };
        row.getCell(diffCol).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AMBER } };
      }
    });

    var n = deps.length;
    // Formula total row.
    var totalRowNum = n + 2;
    var tr = ws.getRow(totalRowNum);
    tr.getCell(4).value = 'TOTAL';
    tr.getCell(4).font = { name: 'Arial', size: 10, bold: true };
    function colLetter(idx) { return ws.getColumn(idx).letter; }
    for (var c = 5; c <= diffCol; c++) {
      var L = colLetter(c);
      tr.getCell(c).value = n >= 1 ? { formula: 'SUM(' + L + '2:' + L + (n + 1) + ')' } : 0;
      tr.getCell(c).numFmt = MONEY;
      tr.getCell(c).font = { name: 'Arial', size: 10, bold: true };
      tr.getCell(c).border = { top: { style: 'double' }, bottom: { style: 'double' } };
    }

    styleHeader(ws, 1, headers.length);
    if (n >= 1) styleBody(ws, 2, n + 1, headers.length);

    ws.getCell('B1').note = {
      texts: [{ text: 'Allocation columns are filled from each entity\'s matched Receive-Payment export, ' +
        'grouped by Reference Number + Deposit-To account. Undeposited = "Undeposited Funds-Allscript EOB" or ' +
        '"Undeposited Funds"; Copay = "Copay Clearing Account". Difference = Deposit Amount − sum of the 8 ' +
        'allocation columns. A non-zero (highlighted) Difference means the deposit is unmatched or only ' +
        'partially matched — review it.' }],
    };
  }

  // ---------------- JE import sheet (one per entity) ----------------
  function buildJE(wb, HnCore, res, entity) {
    var tabName = 'JE_' + (entity.key === 'SC-Old' ? 'SCOld' : entity.key);
    var ws = wb.addWorksheet(tabName, {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    var headers = ['Journal No', 'Journal Date', 'Memo', 'Account', 'Amount',
      'Description', 'Name', 'Location', 'Class', 'Book Name', 'Book', 'Difference'];
    ws.addRow(headers);
    ws.columns = [
      { width: 11 }, { width: 13 }, { width: 18 }, { width: 30 }, { width: 14 },
      { width: 18 }, { width: 12 }, { width: 12 }, { width: 10 }, { width: 14 },
      { width: 12 }, { width: 13 },
    ];

    var lines = res.jeByEntity[entity.key];
    lines.forEach(function (l) {
      var row = ws.addRow([
        l.journalNo, null, l.memo, l.account, l.amount,
        l.description, l.name, l.location, l.klass, l.bookName, l.book, l.difference,
      ]);
      fmtDateCell(row.getCell(2), l.date, HnCore);
      row.getCell(3).numFmt = '@'; row.getCell(3).value = String(l.memo);
      row.getCell(5).numFmt = MONEY;
      row.getCell(6).numFmt = '@'; row.getCell(6).value = String(l.description);
      row.getCell(12).numFmt = MONEY;
      if (l.amount < 0) row.getCell(5).font = { name: 'Arial', size: 10, color: { argb: RED } };
    });

    var n = lines.length;
    styleHeader(ws, 1, headers.length);
    if (n >= 1) {
      styleBody(ws, 2, n + 1, headers.length);
      // Balance check row.
      var tr = ws.getRow(n + 2);
      tr.getCell(4).value = 'BALANCE (must be 0.00)';
      tr.getCell(4).font = { name: 'Arial', size: 10, bold: true };
      tr.getCell(5).value = { formula: 'SUM(E2:E' + (n + 1) + ')' };
      tr.getCell(5).numFmt = MONEY;
      tr.getCell(5).font = { name: 'Arial', size: 10, bold: true };
      tr.getCell(5).border = { top: { style: 'double' }, bottom: { style: 'double' } };
    } else {
      ws.getRow(2).getCell(1).value = 'No intercompany entries for ' + entity.label +
        ' — no other book\'s bank received ' + entity.label + ' payments in this register.';
      ws.getRow(2).getCell(1).font = { name: 'Arial', size: 10, italic: true };
    }
  }

  // ---------------- No Ref — Manual Review ----------------
  function buildNoRef(wb, HnCore, res) {
    var ws = wb.addWorksheet('No Ref — Manual Review', {
      views: [{ state: 'frozen', ySplit: 1, showGridLines: false }],
    });
    ws.addRow(['Date', 'Description', 'Amount']);
    ws.columns = [{ width: 12 }, { width: 60 }, { width: 14 }];
    var rows = res.noRef;
    rows.forEach(function (r) {
      var row = ws.addRow([null, r.description, r.amount]);
      fmtDateCell(row.getCell(1), r.date, HnCore);
      row.getCell(3).numFmt = MONEY;
    });
    styleHeader(ws, 1, 3);
    if (rows.length) styleBody(ws, 2, rows.length + 1, 3);
    else {
      ws.getRow(2).getCell(1).value = 'None — every deposit produced a reference number. 👍';
      ws.getRow(2).getCell(1).font = { name: 'Arial', size: 10, italic: true };
    }
  }

  // ---------------- Summary ----------------
  function buildSummary(wb, HnCore, res) {
    var ws = wb.addWorksheet('Summary', { views: [{ showGridLines: false }] });
    ws.columns = [{ width: 48 }, { width: 20 }, { width: 20 }];
    var v = res.validations;

    function title(t) {
      var r = ws.addRow([t]);
      r.getCell(1).font = { name: 'Arial', size: 12, bold: true, color: { argb: NAVY } };
      r.height = 22;
    }
    function kv(k, val, opts) {
      opts = opts || {};
      var r = ws.addRow([k, val]);
      r.getCell(1).font = { name: 'Arial', size: 10 };
      r.getCell(2).font = { name: 'Arial', size: 10, bold: !!opts.bold,
        color: { argb: opts.color || 'FF000000' } };
      if (opts.money) r.getCell(2).numFmt = MONEY;
      return r;
    }

    title('Healthnomics Deposit Allocation — Summary');
    ws.addRow([]);
    kv('Deposit channel', String(res.channel || '').toUpperCase());
    kv('Bank register book', res.bookKey);
    kv('Date range', HnCore.dateRange(res.deposits).label);
    kv('Deposits in register', v.depositCount);
    kv('Deposits with no reference (manual review)', res.noRef.length,
      { color: res.noRef.length ? RED : '', bold: !!res.noRef.length });
    ws.addRow([]);

    title('Validation 1 — every Journal No nets to 0.00');
    kv('Result', v.jeNetOk ? 'PASS — all journals balance' : 'FAIL — see below',
      { bold: true, color: v.jeNetOk ? 'FF0B6B3A' : RED });
    v.jeNetProblems.slice(0, 20).forEach(function (p) {
      kv('  ' + p.entity + ' — Journal ' + p.journalNo, p.net, { money: true, color: RED });
    });
    ws.addRow([]);

    title('Validation 2 — allocations + difference tie to bank total');
    kv('Total bank deposits', v.totalDeposits, { money: true });
    kv('Total of 8 allocation columns', v.totalAlloc, { money: true });
    kv('Total Difference', v.totalDiff, { money: true });
    kv('Tie-out (alloc + diff − deposits)', v.tieOut,
      { money: true, bold: true, color: v.tieOutOk ? 'FF0B6B3A' : RED });
    kv('Result', v.tieOutOk ? 'OK' : 'MISMATCH',
      { bold: true, color: v.tieOutOk ? 'FF0B6B3A' : RED });
    ws.addRow([]);

    title('Validation 3 — deposits flagged for review (Difference ≠ 0)');
    kv('Count', v.diffFlagCount, { bold: true, color: v.diffFlagCount ? RED : 'FF0B6B3A' });
    kv('', 'These are unmatched or partially matched deposits — see the highlighted rows on Dataformat.');
    ws.addRow([]);

    title('Validation 4 — reference numbers matched in more than one entity');
    kv('Count of shared references', res.sharedRefs.length);
    kv('', 'Shared refs are expected (one EOB deposit can contain multiple entities\' payments); listed for visibility.');
    if (res.sharedRefs.length) {
      var hr = ws.addRow(['Reference', 'Matched entities']);
      hr.getCell(1).font = { name: 'Arial', size: 10, bold: true };
      hr.getCell(2).font = { name: 'Arial', size: 10, bold: true };
      res.sharedRefs.slice(0, 200).forEach(function (s) {
        var r = ws.addRow([String(s.reference), s.entities.join(', ')]);
        r.getCell(1).numFmt = '@';
      });
    }
    ws.addRow([]);

    title('Per-entity JE line counts');
    HnCore.ENTITIES.forEach(function (e) {
      kv('JE_' + (e.key === 'SC-Old' ? 'SCOld' : e.key), res.jeByEntity[e.key].length);
    });
  }

  var api = { buildWorkbook: buildWorkbook };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.HnXlsx = api;
})(typeof self !== 'undefined' ? self : this);
