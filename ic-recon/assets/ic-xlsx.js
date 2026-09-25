/*
 * ic-xlsx.js — builds the SOP IC-01 deliverable workbook with ExcelJS.
 *
 * Tabs: Summary · <A>-<B> Recon (one per pair) · Missing Transactions ·
 *       Proposed JEs · Observations · Intake
 *
 * Formatting per SOP §5: Arial throughout; blue font = values keyed from the
 * source files, green = cross-tab links, black = formulas. Fills: green matched,
 * yellow timing, red genuine/misposted. Totals are formulas. Frozen header rows.
 * Every formula also carries its computed result so the file reads correctly
 * before Excel recalculates (fullCalcOnLoad is set as well).
 *
 * DOM-free: build(ExcelJS, result, opts) works in the browser and in Node.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./ic-core.js'));
  else root.ICXlsx = factory(root.ICCore);
})(typeof self !== 'undefined' ? self : this, function (IC) {
  'use strict';

  const NAVY = 'FF1F3864', BAND = 'FFD9E1F2', WHITE = 'FFFFFFFF';
  const BLUE = 'FF0000FF', GREEN = 'FF008000', BLACK = 'FF000000';
  const FILL = { green: 'FFE2EFDA', yellow: 'FFFFF2CC', red: 'FFFFC7CE', grey: 'FFEDEDED', band: 'FFEEF2FB' };
  const NUM = '#,##0.00;(#,##0.00);"–"';
  const NUM0 = '#,##0.00;(#,##0.00);0.00';
  const DATE = 'mm/dd/yyyy';

  const colL = (n) => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const q = (name) => "'" + String(name).replace(/'/g, "''") + "'";
  const r2 = IC.round2;

  function font(color, bold, size) { return { name: 'Arial', size: size || 10, bold: !!bold, color: { argb: color || BLACK } }; }
  function fill(argb) { return { type: 'pattern', pattern: 'solid', fgColor: { argb } }; }
  const thin = { style: 'thin', color: { argb: 'FFBFBFBF' } };
  const border = { top: thin, left: thin, bottom: thin, right: thin };

  function set(ws, addr, value, o) {
    o = o || {};
    const c = ws.getCell(addr);
    c.value = value;
    c.font = font(o.color, o.bold, o.size);
    if (o.fmt) c.numFmt = o.fmt;
    if (o.fill) c.fill = fill(o.fill);
    if (o.border) c.border = border;
    c.alignment = Object.assign({ vertical: 'top', wrapText: !!o.wrap }, o.align ? { horizontal: o.align } : {});
    return c;
  }
  const fx = (formula, result) => ({ formula, result: result == null ? undefined : result });
  const excelDate = (day) => new Date(day * 86400000); // UTC midnight -> ExcelJS writes the right serial

  function header(ws, row, labels, widths) {
    labels.forEach((t, i) => {
      const c = ws.getCell(row, i + 1);
      c.value = t; c.font = font(WHITE, true); c.fill = fill(NAVY); c.border = border;
      c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    });
    ws.getRow(row).height = 30;
    if (widths) widths.forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  }
  function title(ws, text, sub, lastCol) {
    set(ws, 'A1', text, { bold: true, size: 14, color: NAVY });
    if (sub) {
      set(ws, 'A2', sub, { color: 'FF404040', wrap: true });
      ws.mergeCells('A2:' + colL(lastCol) + '2');
      ws.getRow(2).height = Math.min(90, 14 * Math.max(1, Math.ceil(sub.length / 160)));
    }
  }
  const statusFill = (s) => (s === 'Green' ? FILL.green : s === 'Yellow' ? FILL.yellow : FILL.red);
  const catFill = (c) => (c === 'Timing' ? FILL.yellow : c === 'Genuine' || c === 'Misposted' ? FILL.red : null);

  async function build(ExcelJS, res, opts) {
    opts = opts || {};
    const client = opts.client || 'Client';
    const wb = new ExcelJS.Workbook();
    wb.creator = 'GATP Solutions — IC Recon (SOP IC-01)';
    wb.created = new Date();
    wb.calcProperties = { fullCalcOnLoad: true };

    const S = wb.addWorksheet('Summary', { views: [{ state: 'frozen', ySplit: 5, showGridLines: false }] });
    const pairSheets = res.pairs.map((P) => ({ P, ws: wb.addWorksheet(P.tab.slice(0, 31), { views: [{ state: 'frozen', ySplit: 21, showGridLines: false }] }) }));
    const MT = wb.addWorksheet('Missing Transactions', { views: [{ state: 'frozen', ySplit: 4, showGridLines: false }] });
    const JE = wb.addWorksheet('Proposed JEs', { views: [{ state: 'frozen', ySplit: 4, showGridLines: false }] });
    const OB = wb.addWorksheet('Observations', { views: [{ state: 'frozen', ySplit: 4, showGridLines: false }] });
    const IN = wb.addWorksheet('Intake', { views: [{ state: 'frozen', ySplit: 4, showGridLines: false }] });

    // ------------------------------------------------------------ pair tabs
    const refs = new Map(); // missing item -> {sheet, amtCell}
    const pairRef = new Map();
    for (const { P, ws } of pairSheets) buildPairSheet(ws, P, refs, pairRef, res);

    // ------------------------------------------------------------ missing register
    const mt = buildMissing(MT, res, refs);

    // ------------------------------------------------------------ JEs
    const je = buildJEs(JE, res, mt);

    // ------------------------------------------------------------ observations / intake
    buildObservations(OB, res);
    buildIntake(IN, res);

    // ------------------------------------------------------------ summary
    buildSummary(S, res, pairRef, mt, je, client, opts);
    return wb;
  }

  // ================================================================ pair sheet
  function buildPairSheet(ws, P, refs, pairRef, res) {
    const A = P.EA.code, B = P.EB.code;
    const sn = q(ws.name);
    title(ws, A + ' ↔ ' + B + ' Intercompany Reconciliation',
      'Book A: ' + P.EA.name + ' — "' + P.LA.title + '" (' + P.LA.file + ').   Book B: ' + P.EB.name + ' — "' + P.LB.title + '" (' + P.LB.file + ').   Period ending ' + res.periodEndStr + '. ' + P.factorBasis, 21);
    const widths = [11, 13, 9, 20, 30, 20, 13, 11, 13, 9, 20, 30, 20, 13, 13, 12, 20, 11, 36, 8, 8];
    widths.forEach((w, i) => { ws.getColumn(i + 1).width = w; });

    const HDR = 21, first = HDR + 1;
    const lines = P.lines;
    const last = first + Math.max(lines.length, 1) - 1;
    const tot = last + 1;
    const rng = (c) => c + first + ':' + c + last;

    // Statement
    set(ws, 'B4', 'RECONCILIATION STATEMENT', { bold: true, color: WHITE, fill: NAVY });
    ws.mergeCells('B4:E4');
    const sumA = r2(P.LA.rows.reduce((s, r) => s + r.amount, 0)), sumB = r2(P.LB.rows.reduce((s, r) => s + r.amount, 0));
    const stmt = [
      [5, 'Opening balance per ' + A + ' (Book A)', P.aOpen, BLUE, null],
      [6, 'Opening balance per ' + B + ' (Book B)', P.bOpen, BLUE, null],
      [7, 'Sign factor applied to Book B', P.f, BLACK, null],
      [8, 'Opening balance difference (A − B × factor)', P.openDiff, BLACK, 'E5-E6*E7'],
      [9, 'Closing balance per ' + A + ' (stated)', P.aEnd, BLUE, null],
      [10, 'Add: items recorded in ' + B + ', missing in ' + A, P.missingInA, BLACK, 'SUMIF(' + rng('Q') + ',"Missing in ' + A + '",' + rng('O') + ')'],
      [11, 'Adjusted balance per ' + A, P.adjA, BLACK, 'E9+E10'],
      [12, 'Closing balance per ' + B + ' (stated)', P.bEnd, BLUE, null],
      [13, 'Closing balance per ' + B + ' restated (× factor)', P.bRestated, BLACK, 'E12*E7'],
      [14, 'Add: items recorded in ' + A + ', missing in ' + B, P.missingInB, BLACK, 'SUMIF(' + rng('Q') + ',"Missing in ' + B + '",' + rng('G') + ')'],
      [15, 'Adjusted balance per ' + B + ' restated', P.adjB, BLACK, 'E13+E14'],
      [16, 'Unreconciled difference after adjustments', P.unreconciled, BLACK, 'E11-E15'],
      [17, 'Check: rebuilt − stated, Book A', r2(P.aOpen + sumA - P.aEnd), BLACK, 'E5+G' + tot + '-E9'],
      [18, 'Check: rebuilt − stated, Book B', r2(P.bOpen + sumB - P.bEnd), BLACK, 'E6+N' + tot + '-E12'],
    ];
    for (const [r, label, v, color, formula] of stmt) {
      set(ws, 'B' + r, label, { border: true, bold: r === 11 || r === 15 || r === 16 });
      ws.mergeCells('B' + r + ':D' + r);
      const isCheck = r === 8 || r >= 16;
      set(ws, 'E' + r, formula ? fx(formula, v) : v, { color, fmt: r === 7 ? '+0;-0' : isCheck ? NUM0 : NUM, border: true, bold: r === 11 || r === 15 || r === 16,
        fill: isCheck ? (Math.abs(v) < 0.005 ? FILL.green : FILL.red) : null });
    }
    set(ws, 'B19', 'Agreed balance: ' + P.agreedText, { bold: true, color: NAVY });
    ws.mergeCells('B19:P19');

    // Status counts
    set(ws, 'G4', 'STATUS COUNTS', { bold: true, color: WHITE, fill: NAVY }); ws.mergeCells('G4:I4');
    const counts = [
      ['Matched', 'Q', 'Matched'], ['Matched – date diff', 'Q', 'Matched – date diff'], ['Matched – combined', 'Q', 'Matched – combined'],
      ['Internal – nets to $0', 'Q', 'Internal – nets to $0'], ['Missing in ' + A, 'Q', 'Missing in ' + A], ['Missing in ' + B, 'Q', 'Missing in ' + B],
      ['Genuine', 'R', 'Genuine'], ['Timing', 'R', 'Timing'], ['Misposted', 'R', 'Misposted'],
    ];
    const countCell = {};
    counts.forEach(([label, c, crit], k) => {
      const r = 5 + k;
      const n = c === 'Q' ? lines.filter((l) => l.status === crit).length : lines.filter((l) => l.m && l.m.category === crit).length;
      set(ws, 'G' + r, label, { border: true }); ws.mergeCells('G' + r + ':H' + r);
      set(ws, 'I' + r, fx('COUNTIF(' + rng(c) + ',"' + crit + '")', n), { border: true, fmt: '0' });
      countCell[crit] = 'I' + r;
    });
    set(ws, 'K4', 'MATCHING RULES', { bold: true, color: WHITE, fill: NAVY }); ws.mergeCells('K4:P4');
    [
      'Equal amounts after the sign factor (±$0.005), dates within ±' + res.maxDays + ' days.',
      'Greedy, closest date first; each line used once (duplicates pair in date order).',
      'Memo text ignored — memos differ between books by design.',
      'Combined postings: one line = 2–3 lines in the same month.',
      'Class/reallocation entries netting to $0 in one book need no mirror.',
      'Genuine = closed month, or the missing book booked a later same-payee item.',
      'Timing = open month (' + res.openMonthLabel + ') with no later same-payee item yet.',
    ].forEach((t, k) => { set(ws, 'K' + (5 + k), '• ' + t, { color: 'FF404040' }); ws.mergeCells('K' + (5 + k) + ':P' + (5 + k)); });

    // Detail
    set(ws, 'A20', 'BOOK A — ' + P.EA.name, { bold: true, color: NAVY }); ws.mergeCells('A20:G20');
    set(ws, 'H20', 'BOOK B — ' + P.EB.name, { bold: true, color: NAVY }); ws.mergeCells('H20:N20');
    set(ws, 'O20', 'COMPARISON', { bold: true, color: NAVY }); ws.mergeCells('O20:U20');
    header(ws, HDR, ['Date', 'Type', 'Num', 'Name', 'Memo', 'Split', 'Amount ' + A, 'Date', 'Type', 'Num', 'Name', 'Memo', 'Split', 'Amount ' + B, B + ' restated', 'Difference', 'Match Status', 'Category', 'Notes / Evidence', 'Src row A', 'Src row B']);

    lines.forEach((l, k) => {
      const r = first + k;
      const a = l.a, b = l.b;
      const cat = l.m ? l.m.category : '';
      const rowFill = l.m ? catFill(cat) : l.status === 'Internal – nets to $0' ? FILL.grey : FILL.green;
      const put = (col, v, o) => set(ws, col + r, v, Object.assign({ border: true, fill: rowFill }, o || {}));
      if (a) {
        put('A', excelDate(a.day), { color: BLUE, fmt: DATE }); put('B', a.type, { color: BLUE }); put('C', a.num, { color: BLUE });
        put('D', a.name, { color: BLUE }); put('E', a.memo, { color: BLUE }); put('F', a.split, { color: BLUE }); put('G', a.amount, { color: BLUE, fmt: NUM });
        put('T', a.src, { color: BLUE, fmt: '0' });
      } else ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'T'].forEach((c) => put(c, null));
      if (b) {
        put('H', excelDate(b.day), { color: BLUE, fmt: DATE }); put('I', b.type, { color: BLUE }); put('J', b.num, { color: BLUE });
        put('K', b.name, { color: BLUE }); put('L', b.memo, { color: BLUE }); put('M', b.split, { color: BLUE }); put('N', b.amount, { color: BLUE, fmt: NUM });
        put('U', b.src, { color: BLUE, fmt: '0' });
      } else ['H', 'I', 'J', 'K', 'L', 'M', 'N', 'U'].forEach((c) => put(c, null));
      const rest = b ? r2(P.f * b.amount) : 0;
      put('O', fx('IF(ISNUMBER(N' + r + '),N' + r + '*$E$7,0)', rest), { fmt: NUM });
      put('P', fx('N(G' + r + ')-O' + r, r2((a ? a.amount : 0) - rest)), { fmt: NUM });
      put('Q', l.status, { bold: !!l.m });
      put('R', cat);
      put('S', l.m ? l.m.evidence : l.note || '', { wrap: true });
      if (l.m) refs.set(l.m, { sheet: ws.name, amt: (l.m.side === 'A' ? 'G' : 'N') + r, rest: 'O' + r, row: r });
    });
    if (!lines.length) { set(ws, 'A' + first, 'No activity in either book for the period (dormant pair).', { color: 'FF7F7F7F' }); ws.mergeCells('A' + first + ':S' + first); }

    // Totals
    set(ws, 'A' + tot, 'Totals', { bold: true, fill: BAND, border: true }); ws.mergeCells('A' + tot + ':F' + tot);
    set(ws, 'G' + tot, fx('SUM(' + rng('G') + ')', sumA), { bold: true, fmt: NUM0, fill: BAND, border: true });
    set(ws, 'H' + tot, null, { fill: BAND, border: true }); ws.mergeCells('H' + tot + ':M' + tot);
    set(ws, 'N' + tot, fx('SUM(' + rng('N') + ')', sumB), { bold: true, fmt: NUM0, fill: BAND, border: true });
    set(ws, 'O' + tot, fx('SUM(' + rng('O') + ')', r2(P.f * sumB)), { bold: true, fmt: NUM0, fill: BAND, border: true });
    set(ws, 'P' + tot, fx('SUM(' + rng('P') + ')', r2(sumA - P.f * sumB)), { bold: true, fmt: NUM0, fill: BAND, border: true });
    const rb = tot + 1;
    const lab = (r, t) => { set(ws, 'A' + r, t, { border: true }); ws.mergeCells('A' + r + ':F' + r); };
    lab(rb, 'Opening + activity = rebuilt closing'); set(ws, 'G' + rb, fx('E5+G' + tot, r2(P.aOpen + sumA)), { fmt: NUM0, border: true }); set(ws, 'N' + rb, fx('E6+N' + tot, r2(P.bOpen + sumB)), { fmt: NUM0, border: true });
    lab(rb + 1, 'Stated closing balance (source file)'); set(ws, 'G' + (rb + 1), fx('E9', P.aEnd), { fmt: NUM0, border: true }); set(ws, 'N' + (rb + 1), fx('E12', P.bEnd), { fmt: NUM0, border: true });
    lab(rb + 2, 'Rebuilt − stated (must be 0)');
    const ca = r2(P.aOpen + sumA - P.aEnd), cb = r2(P.bOpen + sumB - P.bEnd);
    set(ws, 'G' + (rb + 2), fx('G' + rb + '-G' + (rb + 1), ca), { fmt: NUM0, border: true, bold: true, fill: Math.abs(ca) < 0.005 ? FILL.green : FILL.red });
    set(ws, 'N' + (rb + 2), fx('N' + rb + '-N' + (rb + 1), cb), { fmt: NUM0, border: true, bold: true, fill: Math.abs(cb) < 0.005 ? FILL.green : FILL.red });

    pairRef.set(P, { sheet: ws.name, sn, countCell, matched: P.matched + P.dateDiff * 0 });
    ws.autoFilter = { from: { row: HDR, column: 1 }, to: { row: last, column: 21 } };
  }

  // ================================================================ missing register
  function buildMissing(ws, res, refs) {
    title(ws, 'Missing Transactions — consolidated register',
      'Every entry recorded in one book and missing from the other. Amount links to the pair tab (green). Red = genuine or misposted (correct now); yellow = timing (book before close). Period ending ' + res.periodEndStr + '; open month ' + res.openMonthLabel + '.', 12);
    header(ws, 4, ['#', 'Pair', 'Date', 'Amount (as recorded)', 'Amount (absolute)', 'Recorded in', 'Missing from', 'Category', 'Name / Memo', 'Evidence', 'Proposed entry', 'Source (file, row)'],
      [5, 12, 11, 15, 15, 11, 11, 12, 34, 48, 40, 34]);
    const first = 5;
    const rowOf = new Map();
    res.missing.forEach((m, k) => {
      const r = first + k;
      const ref = refs.get(m);
      const fl = catFill(m.category);
      const put = (col, v, o) => set(ws, col + r, v, Object.assign({ border: true, fill: fl }, o || {}));
      put('A', m.no, { fmt: '0' });
      put('B', m.pairLabel);
      put('C', excelDate(m.day), { fmt: DATE, color: BLUE });
      put('D', ref ? fx(q(ref.sheet) + '!' + ref.amt, m.amountRec) : m.amountRec, { fmt: NUM, color: GREEN });
      put('E', fx('ABS(D' + r + ')', Math.abs(m.amountRec)), { fmt: NUM });
      put('F', m.recordedCode); put('G', m.missingCode); put('H', m.category, { bold: true });
      put('I', [m.name, m.memo].filter(Boolean).join(' — '), { wrap: true, color: BLUE });
      put('J', m.evidence, { wrap: true });
      put('K', m.jeText || '', { wrap: true });
      put('L', m.ledger.file + ', row ' + m.row.src, { wrap: true });
      rowOf.set(m, r);
    });
    const last = first + Math.max(res.missing.length, 1) - 1;
    if (!res.missing.length) { set(ws, 'A' + first, 'No missing transactions.', { color: 'FF7F7F7F' }); ws.mergeCells('A' + first + ':L' + first); }
    const t = last + 2;
    const E = 'E' + first + ':E' + last, H = 'H' + first + ':H' + last;
    const T = res.totals;
    const rows = [
      ['Total missing (absolute)', fx('SUM(' + E + ')', T.total), 'total'],
      ['  of which Genuine', fx('SUMIF(' + H + ',"Genuine",' + E + ')', T.genuine), 'genuine'],
      ['  of which Timing', fx('SUMIF(' + H + ',"Timing",' + E + ')', T.timing), 'timing'],
      ['  of which Misposted', fx('SUMIF(' + H + ',"Misposted",' + E + ')', T.misposted), 'misposted'],
      ['Item count', fx('COUNTA(H' + first + ':H' + last + ')', res.missing.length), 'count'],
    ];
    const cells = {};
    rows.forEach(([label, v, key], k) => {
      set(ws, 'C' + (t + k), label, { bold: k === 0, border: true, fill: BAND }); ws.mergeCells('C' + (t + k) + ':D' + (t + k));
      set(ws, 'E' + (t + k), v, { fmt: key === 'count' ? '0' : NUM0, bold: k === 0, border: true, fill: BAND });
      cells[key] = 'E' + (t + k);
    });
    if (res.missing.length) ws.autoFilter = { from: { row: 4, column: 1 }, to: { row: last, column: 12 } };
    return { rowOf, cells };
  }

  // ================================================================ JEs
  function buildJEs(ws, res, mt) {
    title(ws, 'Proposed Journal Entries — for reviewer approval (not posted)',
      'Adjusting entries grouped by entity. Amounts link to the Missing Transactions register (green). Debit/credit per SOP 5.4: the sign a ledger shows for a cash payment to, or on behalf of, the counterparty (Dr Intercompany, Cr Bank) is that ledger\'s debit sign. Claude/this tool never posts to QuickBooks.', 10);
    header(ws, 4, ['JE #', 'Entity', 'Date', 'Account', 'Debit', 'Credit', 'Memo / basis', 'Register #', 'Type', 'Review flag'], [7, 9, 11, 40, 14, 14, 50, 10, 11, 34]);
    let r = 5;
    const drCells = [], crCells = [];
    let drTot = 0, crTot = 0;
    const byEnt = new Map();
    res.jes.forEach((j) => { if (!byEnt.has(j.entityCode)) byEnt.set(j.entityCode, []); byEnt.get(j.entityCode).push(j); });
    if (!res.jes.length) { set(ws, 'A5', 'No adjusting entries required.', { color: 'FF7F7F7F' }); r = 6; }
    for (const [code, list] of byEnt) {
      const ent = res.entities.find((e) => e.code === code);
      set(ws, 'A' + r, code + ' — ' + (ent ? ent.name : ''), { bold: true, color: WHITE, fill: 'FF2B4A80' }); ws.mergeCells('A' + r + ':J' + r); r++;
      const s0 = r;
      for (const j of list) {
        for (const l of j.lines) {
          const m = l.link, mr = mt.rowOf.get(m);
          const link = mr ? fx(q('Missing Transactions') + '!E' + mr, l.amount) : l.amount;
          const fl = j.kind === 'Timing' ? FILL.yellow : FILL.red;
          set(ws, 'A' + r, j.no, { border: true, fmt: '0', fill: fl });
          set(ws, 'B' + r, code, { border: true, fill: fl });
          set(ws, 'C' + r, excelDate(j.day), { border: true, fmt: DATE, fill: fl });
          set(ws, 'D' + r, (l.side === 'Cr' ? '      ' : '') + l.account, { border: true, fill: fl });
          set(ws, 'E' + r, l.side === 'Dr' ? link : null, { border: true, fmt: NUM, color: GREEN, fill: fl });
          set(ws, 'F' + r, l.side === 'Cr' ? link : null, { border: true, fmt: NUM, color: GREEN, fill: fl });
          set(ws, 'G' + r, l === j.lines[0] ? j.memo + (j.drHow ? ' [debit sign: ' + j.drHow + ']' : '') : l.memo, { border: true, wrap: true, fill: fl });
          set(ws, 'H' + r, m.no, { border: true, fmt: '0', fill: fl });
          set(ws, 'I' + r, j.kind, { border: true, fill: fl });
          set(ws, 'J' + r, l === j.lines[0] ? (j.review ? 'REVIEWER MUST CONFIRM: ' + j.review : j.drWeak ? 'Verify Dr/Cr direction (debit sign not proven)' : '') : '', { border: true, wrap: true, fill: fl, bold: !!j.review });
          if (l.side === 'Dr') drTot += l.amount; else crTot += l.amount;
          r++;
        }
      }
      const eDr = list.reduce((s, j) => s + j.lines.filter((l) => l.side === 'Dr').reduce((a, l) => a + l.amount, 0), 0);
      const eCr = list.reduce((s, j) => s + j.lines.filter((l) => l.side === 'Cr').reduce((a, l) => a + l.amount, 0), 0);
      set(ws, 'D' + r, 'Total ' + code, { bold: true, border: true, fill: BAND });
      set(ws, 'E' + r, fx('SUM(E' + s0 + ':E' + (r - 1) + ')', r2(eDr)), { bold: true, fmt: NUM0, border: true, fill: BAND });
      set(ws, 'F' + r, fx('SUM(F' + s0 + ':F' + (r - 1) + ')', r2(eCr)), { bold: true, fmt: NUM0, border: true, fill: BAND });
      drCells.push('E' + r); crCells.push('F' + r);
      r += 2;
    }
    set(ws, 'D' + r, 'Grand total', { bold: true, border: true, fill: BAND });
    set(ws, 'E' + r, fx(drCells.length ? drCells.join('+') : '0', r2(drTot)), { bold: true, fmt: NUM0, border: true, fill: BAND });
    set(ws, 'F' + r, fx(crCells.length ? crCells.join('+') : '0', r2(crTot)), { bold: true, fmt: NUM0, border: true, fill: BAND });
    const chk = r + 1;
    set(ws, 'D' + chk, 'Check: Debits − Credits (must be 0)', { bold: true, border: true });
    const diff = r2(drTot - crTot);
    set(ws, 'E' + chk, fx('E' + r + '-F' + r, diff), { bold: true, fmt: NUM0, border: true, fill: Math.abs(diff) < 0.005 ? FILL.green : FILL.red });
    return { check: 'E' + chk, dr: 'E' + r, cr: 'F' + r, diff };
  }

  // ================================================================ observations
  function buildObservations(ws, res) {
    title(ws, 'Observations — items that create no variance',
      'Engine-detected (duplicates, date differences, transfer coding, dormant/unpaired pairs, contrary balances, large JEs, process gaps). Add CPA judgement items below. Priority: High / Medium / Low.', 6);
    header(ws, 4, ['#', 'Priority', 'Pair / Entity', 'Type', 'Detail', 'Recommendation'], [5, 10, 18, 24, 70, 55]);
    const pf = { High: FILL.red, Medium: FILL.yellow, Low: FILL.green };
    res.observations.forEach((o, k) => {
      const r = 5 + k;
      set(ws, 'A' + r, o.no, { border: true, fmt: '0' });
      set(ws, 'B' + r, o.priority, { border: true, bold: true, fill: pf[o.priority] });
      set(ws, 'C' + r, o.scope, { border: true });
      set(ws, 'D' + r, o.type, { border: true });
      set(ws, 'E' + r, o.detail, { border: true, wrap: true });
      set(ws, 'F' + r, o.rec, { border: true, wrap: true });
    });
    if (!res.observations.length) set(ws, 'A5', 'No observations.', { color: 'FF7F7F7F' });
  }

  // ================================================================ intake
  function buildIntake(ws, res) {
    title(ws, 'Intake validation (SOP Step 2–3)', 'One row per ledger read. Rebuilt closing = opening + sum of activity; it must equal the stated running balance.', 14);
    header(ws, 4, ['File', 'Entity (row 1)', 'Code', 'Account title', 'Counterparty', 'Mapped by', 'Classification', 'Debit sign', 'Opening', 'Stated closing', 'Rebuilt closing', 'Rebuilt − stated', 'Rows (n)', 'Note'],
      [34, 28, 7, 32, 28, 26, 13, 10, 15, 15, 15, 14, 9, 40]);
    res.ledgers.forEach((L, k) => {
      const r = 5 + k;
      const d = r2(L.rebuiltEnd - L.end);
      set(ws, 'A' + r, L.file, { border: true, color: BLUE });
      set(ws, 'B' + r, L.entityRaw, { border: true, color: BLUE });
      set(ws, 'C' + r, L.own ? L.own.code : '', { border: true });
      set(ws, 'D' + r, L.title, { border: true, color: BLUE });
      set(ws, 'E' + r, L.cp ? L.cp.name + ' (' + L.cp.code + ')' : 'UNMAPPED', { border: true, fill: L.cp ? null : FILL.red });
      set(ws, 'F' + r, L.mapHow || '', { border: true, fill: /elimination|file name/.test(L.mapHow || '') ? FILL.yellow : null });
      set(ws, 'G' + r, L.klass, { border: true });
      set(ws, 'H' + r, L.dr ? (L.dr.sign > 0 ? '+ = Dr' : '− = Dr') : '', { border: true });
      set(ws, 'I' + r, L.opening, { border: true, fmt: NUM0, color: BLUE });
      set(ws, 'J' + r, L.end, { border: true, fmt: NUM0, color: BLUE });
      set(ws, 'K' + r, L.rebuiltEnd, { border: true, fmt: NUM0 });
      set(ws, 'L' + r, fx('K' + r + '-J' + r, d), { border: true, fmt: NUM0, bold: true, fill: Math.abs(d) < 0.005 ? FILL.green : FILL.red });
      set(ws, 'M' + r, L.n, { border: true, fmt: '0' });
      set(ws, 'N' + r, [L.n === 0 ? 'Zero-activity ledger (valid — dormant)' : '', L.signNote, L.noProof ? 'No Balance column — not provable' : '', L.firstBreak ? 'Running balance breaks at source row ' + L.firstBreak : ''].filter(Boolean).join('; '), { border: true, wrap: true });
    });
    let r = 6 + res.ledgers.length;
    if (res.unpaired.length) {
      set(ws, 'A' + r, 'One-sided ledgers (not reconciled – counterparty ledger not provided)', { bold: true, color: 'FFC00000' }); r++;
      res.unpaired.forEach((u) => { set(ws, 'A' + r, u.ledger.file + ' — ' + u.own.code + ' vs ' + u.cp.code + ': request ' + u.cp.name + '\'s ledger.', {}); r++; });
    }
  }

  // ================================================================ summary
  function buildSummary(ws, res, pairRef, mt, je, client, opts) {
    const widths = [14, 16, 16, 8, 16, 15, 15, 15, 14, 16, 9, 9, 90];
    widths.forEach((w, i) => { ws.getColumn(i + 1).width = w; });
    set(ws, 'A1', 'Intercompany Reconciliation — ' + client, { bold: true, size: 14, color: NAVY });
    set(ws, 'A2', 'Period ending ' + res.periodEndStr + '  ·  Open month ' + res.openMonthLabel + '  ·  Date tolerance ±' + res.maxDays + ' days  ·  SOP IC-01 v1.0  ·  Prepared ' + IC.fmtDate(Math.floor(Date.now() / 86400000)) + (opts.preparedBy ? ' by ' + opts.preparedBy : ''), { color: 'FF404040' });
    ws.mergeCells('A2:M2');
    const asm = [];
    asm.push('Entities: ' + res.entities.map((e) => e.code + ' = ' + e.name).join('; ') + '.');
    const mapNotes = res.ledgers.filter((L) => L.cp && L.mapHow && L.mapHow !== 'name match').map((L) => L.own.code + ' "' + L.title + '" → ' + L.cp.code + ' (' + L.mapHow + ')');
    if (mapNotes.length) asm.push('Mapping assumptions: ' + mapNotes.join('; ') + '.');
    asm.push('Sign factors: ' + res.pairs.map((P) => P.label + ' ' + (P.f > 0 ? '+1' : '−1')).join(', ') + '.');
    if (res.unpaired.length) asm.push('Not reconciled (counterparty ledger not provided): ' + res.unpaired.map((u) => u.own.code + ' ↔ ' + u.cp.code).join(', ') + '.');
    set(ws, 'A3', asm.join('  '), { color: 'FF404040', wrap: true });
    ws.mergeCells('A3:M3');
    ws.getRow(3).height = Math.min(120, 14 * Math.max(2, Math.ceil(asm.join('  ').length / 170)));

    header(ws, 5, ['Pair', 'Book A closing', 'Book B closing', 'Factor', 'Book B restated', 'Gross variance', 'Items missing in A', 'Items missing in B', 'Unexplained difference', 'Agreed balance (A)', 'Status', 'Matched', 'Finding']);
    const first = 6;
    res.pairs.forEach((P, k) => {
      const r = first + k, ref = pairRef.get(P), sn = ref.sn;
      set(ws, 'A' + r, P.label, { border: true, bold: true });
      set(ws, 'B' + r, fx(sn + '!E9', P.aEnd), { border: true, fmt: NUM0, color: GREEN });
      set(ws, 'C' + r, fx(sn + '!E12', P.bEnd), { border: true, fmt: NUM0, color: GREEN });
      set(ws, 'D' + r, fx(sn + '!E7', P.f), { border: true, fmt: '+0;-0', color: GREEN, align: 'center' });
      set(ws, 'E' + r, fx('C' + r + '*D' + r, P.bRestated), { border: true, fmt: NUM0 });
      set(ws, 'F' + r, fx('B' + r + '-E' + r, P.variance), { border: true, fmt: NUM0, bold: true });
      set(ws, 'G' + r, fx(sn + '!E10', P.missingInA), { border: true, fmt: NUM0, color: GREEN });
      set(ws, 'H' + r, fx(sn + '!E14', P.missingInB), { border: true, fmt: NUM0, color: GREEN });
      set(ws, 'I' + r, fx(sn + '!E16', P.unreconciled), { border: true, fmt: NUM0, color: GREEN, fill: Math.abs(P.unreconciled) < 0.005 ? FILL.green : FILL.red });
      set(ws, 'J' + r, fx(sn + '!E11', P.adjA), { border: true, fmt: NUM0, color: GREEN });
      set(ws, 'K' + r, P.status, { border: true, bold: true, fill: statusFill(P.status), align: 'center' });
      set(ws, 'L' + r, fx(sn + '!' + ref.countCell['Matched'] + '+' + sn + '!' + ref.countCell['Matched – date diff'], P.matched), { border: true, fmt: '0', color: GREEN, align: 'center' });
      set(ws, 'M' + r, P.finding, { border: true, wrap: true });
      ws.getRow(r).height = Math.min(110, 13 * Math.max(2, Math.ceil(P.finding.length / 120)));
    });
    const last = first + Math.max(res.pairs.length, 1) - 1;
    if (!res.pairs.length) set(ws, 'A' + first, 'No pairs could be reconciled — both ledgers of a pair are required.', { color: 'FFC00000' });
    const tr = last + 1;
    set(ws, 'A' + tr, 'Total', { bold: true, border: true, fill: BAND });
    set(ws, 'F' + tr, fx('SUMIF(F' + first + ':F' + last + ',">0")-SUMIF(F' + first + ':F' + last + ',"<0")', res.totals.absVariance), { bold: true, border: true, fmt: NUM0, fill: BAND });
    set(ws, 'I' + tr, fx('SUMIF(I' + first + ':I' + last + ',">0")-SUMIF(I' + first + ':I' + last + ',"<0")', r2(res.pairs.reduce((s, P) => s + Math.abs(P.unreconciled), 0))), { bold: true, border: true, fmt: NUM0, fill: BAND });
    set(ws, 'E' + tr, 'Σ |variance|', { border: true, fill: BAND, align: 'right' });

    // Missing totals
    let r = tr + 2;
    const mq = q('Missing Transactions') + '!';
    set(ws, 'A' + r, 'MISSING-ITEM TOTALS', { bold: true, color: WHITE, fill: NAVY }); ws.mergeCells('A' + r + ':C' + r); r++;
    const T = res.totals;
    [['Total missing', mt.cells.total, T.total], ['Genuine (correct now)', mt.cells.genuine, T.genuine], ['Timing (book before close)', mt.cells.timing, T.timing], ['Misposted (reclass)', mt.cells.misposted, T.misposted]].forEach(([label, cell, v], k) => {
      set(ws, 'A' + r, label, { border: true, bold: k === 0, fill: k === 1 || k === 3 ? FILL.red : k === 2 ? FILL.yellow : null }); ws.mergeCells('A' + r + ':B' + r);
      set(ws, 'C' + r, fx(mq + cell, v), { border: true, fmt: NUM0, color: GREEN, bold: k === 0 });
      r++;
    });
    set(ws, 'A' + r, 'Items (#)', { border: true }); ws.mergeCells('A' + r + ':B' + r);
    set(ws, 'C' + r, fx(mq + mt.cells.count, res.missing.length), { border: true, fmt: '0', color: GREEN });
    const totalMissRow = r - 4;

    // Quality checks (SOP Step 7)
    let qr = tr + 2;
    set(ws, 'E' + qr, 'QUALITY CHECKS (SOP STEP 7)', { bold: true, color: WHITE, fill: NAVY }); ws.mergeCells('E' + qr + ':J' + qr); qr++;
    const sheets = res.pairs.map((P) => pairRef.get(P).sn);
    const all = (cell) => (sheets.length ? 'AND(' + sheets.map((s) => 'ABS(' + s + '!' + cell + ')<0.005').join(',') + ')' : 'TRUE');
    const pairsOk = (fn) => res.pairs.every(fn);
    const checks = [
      ['Rebuilt − stated = 0 on every pair tab (both books)', 'IF(AND(' + all('E17') + ',' + all('E18') + '),"PASS","FAIL")', pairsOk((P) => Math.abs(r2(P.aOpen + P.LA.rows.reduce((s, x) => s + x.amount, 0) - P.aEnd)) < 0.005 && Math.abs(r2(P.bOpen + P.LB.rows.reduce((s, x) => s + x.amount, 0) - P.bEnd)) < 0.005)],
      ['Opening balance difference = 0 on every pair', 'IF(' + all('E8') + ',"PASS","EXPLAIN")', pairsOk((P) => Math.abs(P.openDiff) < 0.005)],
      ['Unreconciled difference after adjustments = 0.00', 'IF(' + all('E16') + ',"PASS","FAIL")', pairsOk((P) => Math.abs(P.unreconciled) < 0.005)],
      ['Missing total = Σ |gross variance| (else explain offsets)', 'IF(ABS(C' + totalMissRow + '-F' + tr + ')<0.005,"PASS","EXPLAIN")', Math.abs(T.total - T.absVariance) < 0.005],
      ['Every proposed entry balances (Debits = Credits)', 'IF(ABS(' + q('Proposed JEs') + '!' + je.check + ')<0.005,"PASS","FAIL")', Math.abs(je.diff) < 0.005],
    ];
    checks.forEach(([label, f, ok]) => {
      const res0 = ok ? 'PASS' : /EXPLAIN/.test(f) ? 'EXPLAIN' : 'FAIL';
      set(ws, 'E' + qr, label, { border: true }); ws.mergeCells('E' + qr + ':I' + qr);
      set(ws, 'J' + qr, fx(f, res0), { border: true, bold: true, align: 'center', fill: ok ? FILL.green : res0 === 'EXPLAIN' ? FILL.yellow : FILL.red });
      qr++;
    });
    ['Formula recalculation reports 0 errors (open & save in Excel)', 'Spot-check 3 matched rows + every unmatched row to source', 'Entity mapping assumptions stated in the subtitle (row 3)'].forEach((label) => {
      set(ws, 'E' + qr, label, { border: true }); ws.mergeCells('E' + qr + ':I' + qr);
      set(ws, 'J' + qr, '☐ Reviewer', { border: true, align: 'center' });
      qr++;
    });

    // Key findings
    let kr = Math.max(r, qr) + 2;
    res.keyFindingsRow = kr;
    set(ws, 'A' + kr, 'KEY FINDINGS', { bold: true, color: WHITE, fill: NAVY }); ws.mergeCells('A' + kr + ':M' + kr); kr++;
    res.keyFindings.forEach((t, k) => {
      set(ws, 'A' + kr, (k + 1) + '.', { bold: true, align: 'right' });
      set(ws, 'B' + kr, t, { wrap: true }); ws.mergeCells('B' + kr + ':M' + kr);
      ws.getRow(kr).height = Math.min(80, 14 * Math.max(1, Math.ceil(t.length / 190)));
      kr++;
    });

    // Legend
    kr++;
    set(ws, 'A' + kr, 'LEGEND', { bold: true, color: WHITE, fill: NAVY }); ws.mergeCells('A' + kr + ':M' + kr); kr++;
    [
      ['Green', FILL.green, 'Fully reconciled / matched — no correcting entry needed.'],
      ['Yellow', FILL.yellow, 'Timing only — open-month item, book before close.'],
      ['Red', FILL.red, 'Genuine missing or misposted item — needs a correcting / reclass entry now (or an unexplained difference).'],
    ].forEach(([n, f, t]) => { set(ws, 'A' + kr, n, { fill: f, bold: true, border: true, align: 'center' }); set(ws, 'B' + kr, t, {}); ws.mergeCells('B' + kr + ':M' + kr); kr++; });
    set(ws, 'A' + kr, 'Font', { bold: true, align: 'center' });
    const c = ws.getCell('B' + kr);
    c.value = { richText: [{ font: font(BLUE), text: 'Blue = values keyed from the source files   ' }, { font: font(GREEN), text: 'Green = cross-tab links   ' }, { font: font(BLACK), text: 'Black = formulas' }] };
    ws.mergeCells('B' + kr + ':M' + kr); kr += 2;

    // Sign-off
    set(ws, 'A' + kr, 'SIGN-OFF (SOP §7)', { bold: true, color: WHITE, fill: NAVY }); ws.mergeCells('A' + kr + ':M' + kr); kr++;
    [['Prepared by', opts.preparedBy || ''], ['CPA reviewer (initials)', opts.reviewer || ''], ['Review date', '']].forEach(([l, v]) => {
      set(ws, 'A' + kr, l, { bold: true, border: true }); ws.mergeCells('A' + kr + ':B' + kr);
      set(ws, 'C' + kr, v, { border: true, color: BLUE }); ws.mergeCells('C' + kr + ':E' + kr); kr++;
    });
    set(ws, 'A' + kr, 'All journal entries are proposals for the reviewer — nothing is posted to QuickBooks. Keep the source files, run_log.json and this workbook together in the client folder for the period.', { color: 'FF7F7F7F', wrap: true });
    ws.mergeCells('A' + kr + ':M' + kr);
  }

  return { build };
});
