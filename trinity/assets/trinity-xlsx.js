/*
 * trinity-xlsx.js — writes the two SOP deliverables with ExcelJS:
 *   Working_Trinity_<Mon>.xlsx  (10 tabs, SOP section 4)
 *   Import_Trinity_<Mon>.xlsx   (Sheet1, 8 fixed columns, SOP section 5)
 * DOM-free; takes the ExcelJS constructor so it runs in browser and Node.
 */
(function (root) {
  'use strict';
  const NAVY = 'FF1F3864', ALT = 'FFD9E1F2', WHITE = 'FFFFFFFF', GREEN = 'FFE2EFDA', AMBER = 'FFFFF2CC';
  const MONEY = '#,##0.00;[Red]-#,##0.00', DATE = 'yyyy-mm-dd';
  const EPOCH_MS = Date.UTC(1899, 11, 30);
  const d = (s) => (s === null || s === undefined || Number.isNaN(s) ? null : new Date(EPOCH_MS + Math.round(s * 864e5)));
  const n = (x) => (x === null || x === undefined || Number.isNaN(x) ? null : x);
  const thin = { style: 'thin', color: { argb: 'FFBFBFBF' } };
  const border = { top: thin, left: thin, bottom: thin, right: thin };

  // cols: [{h, w, k(row)=>value, t:'money'|'date'|'text'}]
  function table(wb, name, cols, rows, o) {
    o = o || {};
    const ws = wb.addWorksheet(name, { views: [{ state: 'frozen', ySplit: 1, showGridLines: false }] });
    ws.columns = cols.map((c) => ({ header: c.h, width: c.w || 14 }));
    const hr = ws.getRow(1);
    hr.eachCell((cell) => {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } };
      cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: WHITE } };
      cell.border = border; cell.alignment = { vertical: 'middle' };
    });
    hr.height = 20;
    const styled = rows.length <= 5000; // keep huge tabs (ArReport) fast
    rows.forEach((r, i) => {
      const row = ws.addRow(cols.map((c) => { const v = c.k(r); return c.t === 'date' ? d(v) : c.t === 'money' ? n(v) : v === undefined ? null : v; }));
      cols.forEach((c, j) => {
        const cell = row.getCell(j + 1);
        if (c.t === 'money') cell.numFmt = MONEY;
        if (c.t === 'date') cell.numFmt = DATE;
        if (styled) {
          cell.font = { name: 'Arial', size: 10 };
          cell.border = border;
          const fill = o.fill || (i % 2 === 1 ? ALT : null);
          if (fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };
        }
      });
    });
    return ws;
  }
  function totalRow(ws, label, labelCol, valCol, firstRow, lastRow) {
    const r = ws.addRow([]);
    r.getCell(labelCol).value = label;
    const L = ws.getColumn(valCol).letter;
    r.getCell(valCol).value = { formula: 'SUM(' + L + firstRow + ':' + L + Math.max(firstRow, lastRow) + ')' };
    r.getCell(valCol).numFmt = MONEY;
    [labelCol, valCol].forEach((c) => { r.getCell(c).font = { name: 'Arial', size: 10, bold: true }; r.getCell(c).border = { top: { style: 'thin' }, bottom: { style: 'double' } }; });
    return r.number;
  }

  const base = [
    { h: 'ID', w: 7, k: (r) => r.ID },
    { h: 'Rx number', w: 12, k: (r) => r.rx },
    { h: 'Payer name', w: 24, k: (r) => r.name },
    { h: 'Dispense date', w: 12, k: (r) => r.disp, t: 'date' },
    { h: 'Remit date', w: 12, k: (r) => r.remit, t: 'date' },
    { h: 'Check/ACH number', w: 18, k: (r) => r.check },
    { h: 'Check/ACH date', w: 13, k: (r) => r.checkDate, t: 'date' },
    { h: 'Invoice number', w: 15, k: (r) => r.inv },
    { h: 'Remit amt', w: 12, k: (r) => r.amt, t: 'money' },
  ];
  const importCols = [
    { h: 'Ref No', w: 17, k: (r) => r.refNo },
    { h: 'Remit date', w: 12, k: (r) => r.remit, t: 'date' },
    { h: 'Customer', w: 28, k: (r) => r.customer },
    { h: 'Payment method', w: 15, k: () => 'Check' },
    { h: 'Deposit to account name', w: 24, k: () => 'Undeposited Funds' },
    { h: 'Invoice number', w: 15, k: (r) => r.inv },
    { h: 'Remit amt', w: 12, k: (r) => r.amt, t: 'money' },
    { h: 'Reference No', w: 17, k: (r) => r.refNo },
  ];

  function buildWorking(ExcelJS, res, mon) {
    const wb = new ExcelJS.Workbook();
    wb.creator = 'GATP — Trinity Payment Import'; wb.created = new Date(Date.UTC(2026, 0, 1));
    // 1-3 buckets
    table(wb, 'RecordGr0', base.concat([{ h: 'Arbal', k: (r) => r.arbal, t: 'money' }, { h: 'diff', k: (r) => r.diff, t: 'money' }]), res.recGr0, { fill: GREEN });
    table(wb, 'RecordGr0_1', base.concat([{ h: 'Invoice numberN', w: 16, k: (r) => r.invN }, { h: 'Arbal_1', k: (r) => r.arbal1, t: 'money' }, { h: 'diff_1', k: (r) => r.diff1, t: 'money' }]), res.inv1, { fill: GREEN });
    table(wb, 'Record Rest', base.concat([
      { h: 'Arbal', k: (r) => r.arbal, t: 'money' }, { h: 'Arbal_1', k: (r) => r.arbal1, t: 'money' },
      { h: 'Arbal_invno_D6', w: 16, k: (r) => r.arInvD6 }, { h: 'Arbal_D6', k: (r) => r.arbalD6, t: 'money' },
      { h: 'DifferenceRest', w: 14, k: (r) => r.diffRest, t: 'money' }, { h: 'Bucket', w: 11, k: (r) => r.bucket },
    ]), res.rest);
    // 4 ArReport
    const arCols = [{ h: 'ID', w: 7, k: (a) => a.ID }].concat(res.arHeaders.map((h) => ({
      h: h, w: h === 'Customer' ? 28 : 14,
      k: h === 'Num' ? (a) => a.Num : (a) => a.raw[h],
      t: /date/i.test(h) ? 'date' : /amount|balance/i.test(h) ? 'money' : undefined,
    }))).concat([{ h: 'invD6', w: 9, k: (a) => a.invD6 }]);
    table(wb, 'ArReport', arCols, res.arRows);
    // 5 Pivot
    const pv = table(wb, 'Pivot', [
      { h: 'Remit date', w: 12, k: (p) => p.remit, t: 'date' },
      { h: 'Check/ACH number', w: 20, k: (p) => p.check },
      { h: 'SumOfRemit amt', w: 16, k: (p) => p.amt, t: 'money' },
    ], res.pivot);
    const pvTot = totalRow(pv, 'Total', 2, 3, 2, res.pivot.length + 1);
    // 6 Advance
    const adv = table(wb, 'Advance', [
      { h: 'ID', w: 7, k: (r) => r.ID }, { h: 'Rx number', w: 12, k: (r) => r.rx }, { h: 'Payer name', w: 24, k: (r) => r.name },
      { h: 'Dispense date', w: 12, k: (r) => r.disp, t: 'date' }, { h: 'Remit date', w: 12, k: (r) => r.remit, t: 'date' },
      { h: 'Check/ACH number', w: 18, k: (r) => r.check }, { h: 'Invoice number', w: 15, k: (r) => r.inv },
      { h: 'Remit amt', w: 12, k: (r) => r.amt, t: 'money' }, { h: 'DifferenceRest', w: 14, k: (r) => r.diffRest, t: 'money' },
      { h: 'Reason', w: 36, k: (r) => r.advSource },
    ], res.adv);
    const advTot = totalRow(adv, 'Advance total', 7, 8, 2, res.adv.length + 1);
    // 7 Diff29
    table(wb, 'Diff29', base.concat([{ h: 'Arbal_D6', k: (r) => r.arbalD6, t: 'money' }, { h: 'DifferenceRest', w: 14, k: (r) => r.diffRest, t: 'money' }]), res.d29);
    // 8 ImportSheet + tie-out block (legacy layout)
    const imp = table(wb, 'ImportSheet', importCols, res.finalRows);
    const last = res.finalRows.length + 1;
    const impTot = totalRow(imp, 'Import total', 6, 7, 2, last);
    const block = [
      ['Advance total', { formula: 'Advance!H' + advTot }],
      ['Import + Advance', { formula: 'G' + impTot + '+G' + (impTot + 1) }],
      ['Pivot (source) total', { formula: 'Pivot!C' + pvTot }],
      ['Difference', { formula: 'ROUND(G' + (impTot + 3) + '-G' + (impTot + 2) + ',2)' }],
    ];
    block.forEach(([l, f]) => { const r = imp.addRow([]); r.getCell(6).value = l; r.getCell(7).value = f; r.getCell(7).numFmt = MONEY; r.getCell(6).font = r.getCell(7).font = { name: 'Arial', size: 10, bold: true }; });
    // 9 TieOut (+ validation checks)
    const tie = wb.addWorksheet('TieOut', { views: [{ showGridLines: false }] });
    tie.columns = [{ width: 46 }, { width: 18 }, { width: 70 }];
    const H = (r) => r.eachCell((c) => { c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: NAVY } }; c.font = { name: 'Arial', size: 10, bold: true, color: { argb: WHITE } }; });
    H(tie.addRow(['Check', 'Amount']));
    [['Source remittance total', res.SRC_TOTAL], ['Import total', res.IMP_TOTAL], ['Advance total', res.ADV_TOTAL],
      ['Import + Advance', Math.round((res.IMP_TOTAL + res.ADV_TOTAL) * 100) / 100], ['Difference (source - import - advance)', res.DIFF]]
      .forEach(([k, v]) => { const r = tie.addRow([k, v]); r.getCell(2).numFmt = MONEY; r.font = { name: 'Arial', size: 10 }; });
    tie.addRow([]);
    H(tie.addRow(['Validation check (SOP §6)', 'Result', 'Detail']));
    res.checks.forEach((c) => {
      const r = tie.addRow([c.n + '. ' + c.name, c.pass ? 'PASS' : 'FAIL', c.result]);
      r.font = { name: 'Arial', size: 10 };
      r.getCell(2).font = { name: 'Arial', size: 10, bold: true, color: { argb: c.pass ? 'FF1A7F45' : 'FFC0392B' } };
    });
    if (res.alerts.length) {
      tie.addRow([]); H(tie.addRow(['Alert', 'Level', 'Detail']));
      res.alerts.forEach((a) => { const r = tie.addRow([a.level === 'stop' ? 'Stop — needs reviewer' : a.level === 'warn' ? 'Highlight' : 'Info', a.level.toUpperCase(), a.text]); r.font = { name: 'Arial', size: 10 }; if (a.level === 'stop') r.getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: AMBER } }; });
    }
    if (res.arDupNums.length) {
      tie.addRow([]); H(tie.addRow(['A/R Num with different customers', 'Customer used', 'All customers']));
      res.arDupNums.forEach((x) => tie.addRow([x.Num, x.used, x.customers.join(' | ')]));
    }
    // 10 Review_Log
    table(wb, 'Review_Log', [
      { h: 'Step', w: 13, k: (l) => l.Step }, { h: 'ID', w: 14, k: (l) => l.ID }, { h: 'Rx', w: 11, k: (l) => l.Rx },
      { h: 'Invoice', w: 40, k: (l) => l.Invoice }, { h: 'Amount', w: 12, k: (l) => l.Amount, t: 'money' }, { h: 'Action', w: 60, k: (l) => l.Action },
    ], res.log);
    return wb;
  }

  function buildImport(ExcelJS, res) {
    const wb = new ExcelJS.Workbook();
    wb.creator = 'GATP — Trinity Payment Import'; wb.created = new Date(Date.UTC(2026, 0, 1));
    const ws = wb.addWorksheet('Sheet1');
    ws.columns = importCols.map((c) => ({ header: c.h, width: c.w }));
    ws.getRow(1).font = { bold: true };
    res.finalRows.forEach((r) => {
      const row = ws.addRow(importCols.map((c) => { const v = c.k(r); return c.t === 'date' ? d(v) : v; }));
      row.getCell(2).numFmt = DATE; row.getCell(7).numFmt = '0.00';
      row.getCell(6).numFmt = '@'; // invoice number stored as text
    });
    return wb;
  }

  const api = { buildWorking, buildImport };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.TrinityXlsx = api;
})(typeof window !== 'undefined' ? window : this);
