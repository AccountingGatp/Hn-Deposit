/*
 * xlsx-build.js — builds "Loyale JE <start> - <end>.xlsx" with ExcelJS, matching the
 * SOP §3 output format (tabs 11007, 11001, Sheet1, JE Check, Source [, Manual Review]).
 * DOM-free. Takes ExcelJS and LJCore as arguments so it runs in the browser and Node.
 */
(function (root) {
  'use strict';

  const HDR = ['Journal No', 'Journal Date', 'Memo', 'Account', 'Amount', 'Description', 'Name', 'Location', 'Class', 'Book'];
  const WIDTHS = { A: 12.6, B: 12, C: 10, D: 32, E: 9.9, F: 11.1 };

  function colLetter(i) { // 0-based -> A, B, …, AA
    let s = ''; i += 1;
    while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
    return s;
  }

  function buildWorkbook(ExcelJS, Core, src, res) {
    const wb = new ExcelJS.Workbook();
    wb.creator = 'GATP Loyale JE Builder';
    wb.created = new Date(Date.UTC(2026, 0, 1));
    wb.calcProperties = { fullCalcOnLoad: true };

    // ---- 11007 / 11001 -------------------------------------------------------
    function tab(name, list, creditAcct) {
      const ws = wb.addWorksheet(name);
      ws.addRow(HDR);
      const lines = Core.tabLines(list, creditAcct);
      lines.forEach((l) => {
        const row = ws.addRow([l.ref, l.date, l.ref, l.account, l.amount, l.ref, null, null, Core.CLASS, null]);
        row.getCell(2).numFmt = 'mm-dd-yy';
        row.getCell(5).numFmt = '0.00';
      });
      Object.keys(WIDTHS).forEach((k) => { ws.getColumn(k).width = WIDTHS[k]; });
      return lines;
    }
    const L7 = tab('11007', res.una, Core.UNA);
    const L1 = tab('11001', res.und, Core.UND);

    // ---- Sheet1 (account map) ---------------------------------------------------
    const s1 = wb.addWorksheet('Sheet1');
    [[Core.UNA, 11007], [Core.CLR, null], [Core.CLASS, null], [Core.UND, 11001]].forEach((r) => s1.addRow(r));

    // ---- JE Check -----------------------------------------------------------
    const c = wb.addWorksheet('JE Check');
    const src_ = wb.addWorksheet('Source'); // created now so tab order is …, JE Check, Source

    const n = src.rows.length + 1;
    const L = (h) => colLetter(src.col[Core.norm(h)]);
    const dep = L('Deposit Amount'), hn = L('Hn - Undeposited'), dif = L('Difference');
    const others = Core.OTHER.filter((h) => Core.norm(h) in src.col).map(L);
    const n1 = Math.max(L1.length + 1, 2), n7 = Math.max(L7.length + 1, 2);

    const chk = Core.checks(res);
    // Manual Review rows are not posted, so take them out of the expected totals. Manual Review
    // copies the Source columns in the same positions, so the same column letter applies.
    const less = (x) => (res.manual.length ? `-SUM('Manual Review'!${x}2:${x}${res.manual.length + 1})` : '');
    const bold = { bold: true };
    c.addRow(['Loyale JE Tie-out']); c.getCell('A1').font = { bold: true, size: 12 };
    c.addRow([]);
    c.addRow(['Check', 'Value', 'Expected', 'Status']); c.getRow(3).font = bold;

    const perJn = (t, m) => `SUMPRODUCT((ABS(SUMIFS('${t}'!$E$2:$E$${m},'${t}'!$A$2:$A$${m},'${t}'!A2:A${m}))>0.005)*1)`;
    const rowSum = [hn, dif].concat(others).map((x) => `Source!${x}2:${x}${n}`).join('+');
    const formulas = [
      [`SUMIFS('11001'!E:E,'11001'!D:D,"${Core.CLR}")`, `SUM(Source!${hn}2:${hn}${n})${less(hn)}`],
      [`-SUMIFS('11001'!E:E,'11001'!D:D,"${Core.UND}")`, `SUM(Source!${hn}2:${hn}${n})${less(hn)}`],
      [`SUMIFS('11007'!E:E,'11007'!D:D,"${Core.CLR}")`, `SUM(Source!${dif}2:${dif}${n})${less(dif)}`],
      [`-SUMIFS('11007'!E:E,'11007'!D:D,"${Core.UNA}")`, `SUM(Source!${dif}2:${dif}${n})${less(dif)}`],
      [`ROUND(SUM('11001'!E:E),2)`, null],
      [`ROUND(SUM('11007'!E:E),2)`, null],
      ['B4+B6', `SUM(Source!${dep}2:${dep}${n})${less(dep)}`],
      [perJn('11001', n1), null],
      [perJn('11007', n7), null],
      [`SUMPRODUCT((ABS(Source!${dep}2:${dep}${n}-(${rowSum}))>0.005)*1)`, null],
    ];
    chk.forEach((k, idx) => {
      const i = idx + 4;
      const [fv, fe] = formulas[idx];
      c.addRow([
        k.label,
        { formula: fv, result: k.value },
        fe ? { formula: fe, result: k.expected } : k.expected,
        { formula: `IF(ROUND(B${i}-C${i},2)=0,"PASS","FAIL")`, result: k.pass ? 'PASS' : 'FAIL' },
      ]);
      if (k.money) c.getCell('B' + i).numFmt = c.getCell('C' + i).numFmt = '#,##0.00';
    });
    if (res.manual.length) {
      c.addRow([]);
      c.addRow(['Note: Expected excludes ' + res.manual.length + ' Manual Review row(s) (not posted - see Manual Review tab).']);
      c.getCell('A' + c.rowCount).font = { italic: true };
    }
    c.addRow([]);
    c.addRow(['Split deposits (posted on both 11001 and 11007)']); c.getCell('A' + c.rowCount).font = bold;
    c.addRow(['Reference No', 'Deposit Amount', 'HN - Undeposited (11001)', 'Difference (11007)']);
    c.getRow(c.rowCount).font = bold;
    res.splits.forEach((sp) => c.addRow([sp.ref, sp.dep, sp.hn, sp.diff]));
    c.getColumn('A').width = 48;
    ['B', 'C', 'D'].forEach((k) => { c.getColumn(k).width = 22; });

    // ---- Source (copy of Dataformat, used by the formulas) ---------------------
    const di = src.col[Core.norm('Date')];
    const copyRow = (v) => v.map((x, i) => (i === di ? (Core.toDate(x) || x) : x));
    src_.addRow(src.headers);
    src.rows.forEach((r) => { src_.addRow(copyRow(r.values)).getCell(di + 1).numFmt = 'mm/dd/yyyy'; });

    // ---- Manual Review (only if needed) ---------------------------------------
    if (res.manual.length) {
      const m = wb.addWorksheet('Manual Review');
      m.addRow(src.headers.concat(['Reason (not posted)']));
      m.getRow(1).font = bold;
      res.manual.forEach((x) => {
        const row = m.addRow(copyRow(x.values).concat(['Not posted - SOP defines no account for: ' + x.cols.join(', ')]));
        row.getCell(di + 1).numFmt = 'mm/dd/yyyy';
      });
    }
    return wb;
  }

  const api = { buildWorkbook, colLetter, HDR };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.LJXlsx = api;
})(typeof self !== 'undefined' ? self : this);
