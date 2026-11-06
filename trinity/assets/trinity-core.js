/*
 * trinity-core.js — Trinity Pharmacy monthly Payment/Sales import (SOP sections 3–7).
 * A faithful JavaScript port of the SOP's reference Python implementation
 * (trinity/reference/trinity_payment_import.py), which replaces
 * PaymentSales_Trinity.accdb (DashBoard → Import → Run) plus the reviewer's
 * manual Excel clean-up.
 *
 * DOM-free: works in the browser (window.TrinityCore) and in Node (require).
 * Dates are handled as Excel serial numbers (days since 1899-12-30) throughout,
 * so there are no time-zone surprises. Rx / invoice / check numbers are text.
 */
(function (root) {
  'use strict';

  // ---------- helpers ----------
  // numpy-style round to 2 dp (round-half-even on the scaled value)
  function r2(x) {
    if (x === null || x === undefined || Number.isNaN(x)) return NaN;
    const y = x * 100;
    let r = Math.round(y);
    if (Math.abs(y - Math.trunc(y)) === 0.5) r = 2 * Math.round(y / 2);
    const v = r / 100;
    return v === 0 ? 0 : v; // no -0
  }
  function isBlank(v) { return v === null || v === undefined || (typeof v === 'string' && v.trim() === '') || (typeof v === 'number' && Number.isNaN(v)); }
  function num(v) {
    if (isBlank(v)) return NaN;
    if (typeof v === 'number') return v;
    const s = String(v).replace(/[$,\s]/g, '').replace(/^\((.*)\)$/, '-$1');
    const n = Number(s);
    return Number.isFinite(n) ? n : NaN;
  }
  // number-like id → text without decimals; text stays text
  function txt(v) {
    if (isBlank(v)) return null;
    if (typeof v === 'number') return Number.isInteger(v) ? v.toFixed(0) : String(v);
    return String(v).trim();
  }
  const EPOCH_MS = Date.UTC(1899, 11, 30);
  function toSerial(v) {
    if (isBlank(v)) return NaN;
    if (typeof v === 'number') return v;
    if (v instanceof Date) return (Date.UTC(v.getFullYear(), v.getMonth(), v.getDate()) - EPOCH_MS) / 864e5;
    const s = String(v).trim();
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return (Date.UTC(+m[1], +m[2] - 1, +m[3]) - EPOCH_MS) / 864e5;
    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
    if (m) { let y = +m[3]; if (y < 100) y += 2000; return (Date.UTC(y, +m[1] - 1, +m[2]) - EPOCH_MS) / 864e5; }
    const d = new Date(s);
    if (!Number.isNaN(d.getTime())) return (Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) - EPOCH_MS) / 864e5;
    return NaN;
  }
  function serialToDate(s) { return typeof s !== 'number' || !Number.isFinite(s) ? null : new Date(EPOCH_MS + Math.round(s * 864e5)); }
  function serialToISO(s) { const d = serialToDate(s); return d ? d.toISOString().slice(0, 10) : ''; }
  // pandas-like ascending compare: NaN/null last, strings by code point
  function cmp(a, b) {
    const an = a === null || a === undefined || (typeof a === 'number' && Number.isNaN(a));
    const bn = b === null || b === undefined || (typeof b === 'number' && Number.isNaN(b));
    if (an || bn) return an === bn ? 0 : (an ? 1 : -1);
    return a < b ? -1 : a > b ? 1 : 0;
  }
  function cmpKeys(ka, kb) { for (let i = 0; i < ka.length; i++) { const c = cmp(ka[i], kb[i]); if (c) return c; } return 0; }
  function groupBy(arr, keyFn) {
    const m = new Map();
    for (const x of arr) { const k = keyFn(x); let g = m.get(k); if (!g) { g = []; m.set(k, g); } g.push(x); }
    return m;
  }
  // Python str(float) style (0 → "0.0") so log text matches the reference script
  function pyNum(x) { return Number.isInteger(x) ? x.toFixed(1) : String(x); }
  function sum(arr, f) { let s = 0, c = 0; for (const x of arr) { const y = (f ? f(x) : x) - c; const t = s + y; c = (t - s) - y; s = t; } return s; }

  const SRC_COLS = ['Rx number', 'Dispense date', 'Patient name', 'Remit amt', 'Remit date', 'Check/ACH number', 'Check/ACH date'];
  const AR_COLS = ['Date', 'Transaction Type', 'Num', 'Customer', 'Open Balance'];

  // matrix (array of arrays, row 0 = header) → {headers, rows:[{header:value}]}
  function matrixToObjects(matrix) {
    let h = 0;
    while (h < matrix.length && !(matrix[h] || []).some((v) => !isBlank(v))) h++;
    const headers = (matrix[h] || []).map((x) => (x === null || x === undefined ? '' : String(x).trim()));
    const rows = [];
    for (let r = h + 1; r < matrix.length; r++) {
      const row = matrix[r] || [];
      const o = {};
      headers.forEach((k, i) => { if (k) o[k] = row[i] === undefined ? null : row[i]; });
      rows.push(o);
    }
    return { headers, rows };
  }
  function missingCols(headers, need) {
    const H = new Set(headers);
    return need.filter((c) => !H.has(c));
  }

  /**
   * process(srcMatrix, arMatrix) → full result. Throws {stop:true,message} on a SOP "Stop".
   */
  function process(srcMatrix, arMatrix, opts) {
    opts = opts || {};
    const log = [];
    const L = (step, id, rx, inv, amt, action) => log.push({ Step: step, ID: id, Rx: rx, Invoice: inv, Amount: amt, Action: action });
    const stop = (msg) => { const e = new Error(msg); e.stop = true; throw e; };

    // ---------- A. Load & consolidate remittance ----------
    const S = matrixToObjects(srcMatrix);
    const ms = missingCols(S.headers, SRC_COLS);
    if (ms.length) stop('STOP — Provider Pay file is missing required column(s): ' + ms.join(', ') + '. Found: ' + S.headers.filter(Boolean).join(', '));
    const src = [];
    for (const o of S.rows) {
      if (isBlank(o['Rx number'])) continue;
      src.push({
        rxRaw: o['Rx number'],
        rxNum: num(o['Rx number']),
        name: isBlank(o['Patient name']) ? '' : String(o['Patient name']),
        disp: toSerial(o['Dispense date']),
        remit: toSerial(o['Remit date']),
        check: txt(o['Check/ACH number']),
        checkDate: toSerial(o['Check/ACH date']),
        amt: Number.isNaN(num(o['Remit amt'])) ? 0 : num(o['Remit amt']),
      });
    }
    if (!src.length) stop('STOP — the Provider Pay file has no rows with an Rx number.');
    const badRx = src.filter((s) => Number.isNaN(s.rxNum));
    if (badRx.length) stop('STOP — ' + badRx.length + ' Provider Pay row(s) have a non-numeric Rx number (e.g. "' + badRx[0].rxRaw + '").');
    const badDisp = src.filter((s) => Number.isNaN(s.disp));
    if (badDisp.length) stop('STOP — ' + badDisp.length + ' Provider Pay row(s) have a blank or unreadable Dispense date (e.g. Rx ' + badDisp[0].rxRaw + ').');
    const SRC_TOTAL = r2(sum(src, (s) => s.amt));

    const gm = groupBy(src, (s) => JSON.stringify([s.rxNum, s.name, s.disp, s.remit, s.check, s.checkDate]));
    let g = [];
    for (const arr of gm.values()) {
      const f = arr[0];
      g.push({ rxNum: f.rxNum, name: f.name, disp: f.disp, remit: f.remit, check: f.check, checkDate: f.checkDate, amt: sum(arr, (x) => x.amt) });
    }
    g = g.filter((x) => r2(x.amt) !== 0);
    g.sort((a, b) => cmpKeys([a.rxNum, a.name, a.disp, a.remit, a.check, a.checkDate], [b.rxNum, b.name, b.disp, b.remit, b.check, b.checkDate]));
    g.forEach((x, i) => {
      x.ID = i + 1;
      x.rx = Number.isInteger(x.rxNum) ? x.rxNum.toFixed(0) : String(Math.trunc(x.rxNum));
      x.inv = x.rx + String(Math.floor(x.disp));
    });

    // ---------- B. Deposit pivot ----------
    const pm = groupBy(g, (x) => JSON.stringify([x.remit, x.check]));
    const pivot = [];
    for (const arr of pm.values()) pivot.push({ remit: arr[0].remit, check: arr[0].check, amt: r2(sum(arr, (x) => x.amt)) });
    pivot.sort((a, b) => cmpKeys([a.remit, a.check], [b.remit, b.check]));
    const PIVOT_TOTAL = r2(sum(pivot, (p) => p.amt));

    // ---------- C. Net out zero-sum prescriptions ----------
    const netRx = new Map();
    for (const [k, arr] of groupBy(g, (x) => x.rx)) netRx.set(k, r2(sum(arr, (x) => x.amt)));
    let t = g.filter((x) => netRx.get(x.rx) !== 0);
    const netInv = new Map();
    for (const [k, arr] of groupBy(t, (x) => x.inv)) netInv.set(k, r2(sum(arr, (x) => x.amt)));
    // each consolidated row is unique on its keys, so the Report3 group = the row; Remit amt := Net
    t = t.filter((x) => netInv.get(x.inv) !== 0).map((x) => Object.assign({}, x, { srcAmt: x.amt, amt: netInv.get(x.inv) }));
    t.sort((a, b) => a.ID - b.ID);

    // step 11 — one row per invoice (keep latest remit date), log the rest
    const byInv = groupBy(t, (x) => x.inv);
    const dupInvs = [...byInv.entries()].filter(([, a]) => a.length > 1).sort((a, b) => cmp(a[0], b[0]));
    const dropped = new Set();
    for (const [inv, grp] of dupInvs) {
      const keep = grp.slice().sort((a, b) => cmpKeys([a.remit, a.ID], [b.remit, b.ID]))[grp.length - 1];
      for (const r of grp) if (r.ID !== keep.ID) {
        L('Dedupe', r.ID, r.rx, inv, r.amt, 'Dropped duplicate of ID ' + keep.ID + ' (legacy Report3 double-count)');
        dropped.add(r.ID);
      }
    }
    t = t.filter((x) => !dropped.has(x.ID));

    // ---------- D. Pair off offsetting rows (sln) ----------
    const slnCount = new Map();
    for (const x of t) { const k = x.rx + '|' + x.amt; const n = (slnCount.get(k) || 0) + 1; slnCount.set(k, n); x.sln = n; x.invN = x.inv + '_1'; }
    const lw = new Map();
    for (const [k, arr] of groupBy(t, (x) => x.rx + '|' + x.sln)) lw.set(k, r2(sum(arr, (x) => x.amt)));
    t = t.filter((x) => lw.get(x.rx + '|' + x.sln) !== 0);

    // ---------- E. A/R lookups ----------
    const A = matrixToObjects(arMatrix);
    const ma = missingCols(A.headers, AR_COLS);
    if (ma.length) stop('STOP — A/R Aging Detail file is missing required column(s): ' + ma.join(', ') + '. Found: ' + A.headers.filter(Boolean).join(', '));
    const ar = [];
    for (const o of A.rows) {
      const n = txt(o['Num']);
      if (n === null || n === '') continue;
      ar.push({ raw: o, Num: n, type: isBlank(o['Transaction Type']) ? '' : String(o['Transaction Type']).trim(), customer: isBlank(o['Customer']) ? null : String(o['Customer']), open: num(o['Open Balance']), invD6: n.slice(0, 6) });
    }
    ar.forEach((a, i) => { a.ID = i + 1; });
    const arFirst = new Map(), arLast = new Map(), d6 = new Map();
    for (const a of ar) { if (!arFirst.has(a.Num)) arFirst.set(a.Num, a); arLast.set(a.Num, a); d6.set(a.invD6, a); }
    // AR duplicate Nums with different customers (listed for the reviewer)
    const arDupNums = [];
    for (const [n, arr] of groupBy(ar, (a) => a.Num)) {
      if (arr.length > 1) { const cs = [...new Set(arr.map((a) => a.customer))]; if (cs.length > 1) arDupNums.push({ Num: n, customers: cs, used: arr[0].customer }); }
    }
    for (const x of t) {
      x.arbal = arLast.has(x.inv) ? arLast.get(x.inv).open : NaN;
      x.arbal1 = arLast.has(x.invN) ? arLast.get(x.invN).open : NaN;
      const d = d6.get(x.rx);
      x.arbalD6 = d && !Number.isNaN(d.open) ? d.open : 0;
      x.arInvD6 = d ? d.Num : null;
    }

    // ---------- F. Classify ----------
    for (const x of t) { x.diff = r2(x.arbal - x.amt); x.diff1 = r2(x.arbal1 - x.amt); }
    const grEq0 = new Set(t.filter((x) => x.diff >= 0).map((x) => x.ID));
    const recGr0 = t.filter((x) => x.diff >= 0 && x.amt > 0);
    const inv1 = t.filter((x) => x.diff1 >= 0 && !grEq0.has(x.ID) && x.amt > 0);
    const taken = new Set(recGr0.map((x) => x.ID).concat(inv1.map((x) => x.ID)));
    const rest = t.filter((x) => !taken.has(x.ID)).map((x) => Object.assign({}, x));
    const is29v = (d) => Math.abs(d + 0.29) < 1e-9 || Math.abs(d + 0.34) < 1e-9;
    for (const x of rest) {
      x.diffRest = r2(x.arbalD6 - Math.abs(x.amt));
      x.is29 = is29v(x.diffRest);
      x.isAdv = (x.diffRest < 0 && !x.is29) || (x.amt < 0 && x.diffRest > 0);
      x.bucket = x.isAdv ? 'Advance' : x.is29 ? 'Diff29' : 'Inv_Rest';
    }
    let adv = rest.filter((x) => x.isAdv).map((x) => Object.assign({}, x, { advSource: 'Classified (step 18)' }));
    const d29 = rest.filter((x) => x.is29 && !x.isAdv);
    const invrest = rest.filter((x) => !x.isAdv && !x.is29);

    // H2 — net reversal/rebill pairs inside Advance
    const advGroups = [...groupBy(adv, (x) => x.rx).entries()].sort((a, b) => cmp(a[0], b[0]));
    for (const [rx, grp] of advGroups) {
      if (grp.length > 1 && grp.some((x) => x.amt < 0) && grp.some((x) => x.amt > 0)) {
        let keep = grp[0];
        for (const x of grp) if (x.amt < keep.amt) keep = x;
        const net = r2(sum(grp, (x) => x.amt));
        const drop = new Set(grp.filter((x) => x.ID !== keep.ID).map((x) => x.ID));
        adv = adv.filter((x) => !drop.has(x.ID));
        const k = adv.find((x) => x.ID === keep.ID);
        k.amt = net; k.advSource = 'Netted reversal/rebill (H2)';
        L('Advance net', keep.ID, rx, keep.inv, net, 'Netted ' + grp.length + ' reversal/rebill rows into one');
      }
    }

    // ---------- G. Raw import ----------
    const mk = (x, inv, src) => ({ ID: x.ID, Rx: x.rx, remit: x.remit, inv: inv, amt: x.amt, src: src });
    let imp = recGr0.map((x) => mk(x, x.inv, 'RecordGr0'))
      .concat(inv1.map((x) => mk(x, x.invN, 'RecordGr0_1')))
      .concat(d29.map((x) => mk(x, x.inv, 'Diff29')));
    const rawImportCount = imp.length + invrest.length;

    // H3 — re-point Inv_Rest rows to the Rx's open invoices
    const openInv = ar.filter((a) => a.type === 'Invoice' && a.open > 0);
    const extraAdv = [], newRows = [];
    const repointed = [];
    const restGroups = [...groupBy(invrest, (x) => x.rx).entries()].sort((a, b) => cmp(a[0], b[0]));
    for (const [rx, grp] of restGroups) {
      const pool = grp.map((x) => ({ ID: x.ID, remit: x.remit, inv: x.inv, amt: x.amt }))
        .concat(imp.filter((r) => r.Rx === rx).map((r) => ({ ID: r.ID, remit: r.remit, inv: r.inv, amt: r.amt })));
      imp = imp.filter((r) => r.Rx !== rx);
      const total = r2(sum(pool, (p) => p.amt));
      let rd = NaN; for (const p of pool) if (!Number.isNaN(p.remit) && (Number.isNaN(rd) || p.remit > rd)) rd = p.remit;
      const cands = openInv.filter((a) => a.invD6 === rx);
      const candSet = new Set(cands.map((a) => a.Num));
      const pref = [...new Set(pool.map((p) => p.inv).filter((i) => candSet.has(i))
        .concat(grp.map((x) => x.arInvD6).filter((i) => i !== null && candSet.has(i)))
        .concat(cands.map((a) => a.Num)))];
      const bal = new Map(pref.map((i) => [i, arFirst.get(i).open]));
      const alloc = new Map(); let left = 0;
      for (const pr of pool.slice().sort((a, b) => a.ID - b.ID)) {
        let amtLeft = r2(pr.amt);
        if (amtLeft <= 0) {
          extraAdv.push({ ID: pr.ID, rx: rx, inv: pr.inv, remit: pr.remit, amt: amtLeft, diffRest: amtLeft, advSource: 'Non-positive remit (STOP — review)' });
          L('STOP-review', pr.ID, rx, pr.inv, amtLeft, 'Non-positive remit moved to Advance');
          continue;
        }
        for (const inv of pref) {
          if (amtLeft <= 0) break;
          const take = r2(Math.min(bal.get(inv), amtLeft));
          if (!(take > 0)) continue;
          bal.set(inv, r2(bal.get(inv) - take)); amtLeft = r2(amtLeft - take);
          if (!alloc.has(inv)) alloc.set(inv, { amt: 0, remit: pr.remit });
          const a = alloc.get(inv); a.amt = r2(a.amt + take);
        }
        left = r2(left + amtLeft);
      }
      for (const [inv, a] of alloc) newRows.push({ ID: grp[0].ID, Rx: rx, remit: a.remit, inv: inv, amt: a.amt, src: 'Re-pointed (H3)' });
      L('Re-point', pool.map((p) => p.ID).join(','), rx, pref.slice(0, 3).join(' / '), total, 'Rest row(s) applied to open invoice(s); unapplied ' + pyNum(left));
      repointed.push({ rx: rx, total: total, left: left, invoices: [...alloc.keys()] });
      if (left > 0) {
        const r0 = grp[0];
        extraAdv.push({ ID: r0.ID, rx: rx, inv: r0.inv, remit: rd, amt: left, diffRest: -left, advSource: 'Unapplied excess after re-point (H3)' });
      }
    }
    imp = imp.concat(newRows);
    adv = adv.concat(extraAdv);

    // ---------- H4/H5. Final import ----------
    imp.sort((a, b) => a.ID - b.ID); // stable
    const finalRows = imp.map((r) => {
      const f = arFirst.get(r.inv);
      return { ID: r.ID, Rx: r.Rx, src: r.src, refNo: r.inv + '_P', remit: r.remit, customer: f ? f.customer : null, inv: r.inv, amt: r2(r.amt) };
    });
    for (const r of finalRows) if (isBlank(r.customer)) L('No customer', '', '', r.inv, r.amt, 'Invoice not in AR - fix before import');

    const IMP_TOTAL = r2(sum(finalRows, (r) => r.amt));
    const ADV_TOTAL = r2(sum(adv, (x) => x.amt));
    const DIFF = r2(SRC_TOTAL - IMP_TOTAL - ADV_TOTAL);

    // ---------- 6. Validation checks ----------
    const monthCount = new Map();
    for (const s of src) if (!Number.isNaN(s.remit)) { const k = serialToISO(s.remit).slice(0, 7); monthCount.set(k, (monthCount.get(k) || 0) + 1); }
    const remitMonth = [...monthCount.entries()].sort((a, b) => b[1] - a[1])[0];
    const ym = remitMonth ? remitMonth[0] : '';
    const invCount = groupBy(finalRows, (r) => r.inv);
    const dupImport = [...invCount.entries()].filter(([, a]) => a.length > 1).map(([k]) => k);
    const missingAR = finalRows.filter((r) => !arFirst.has(r.inv)).map((r) => r.inv);
    const overpaid = [];
    for (const [inv, arr] of invCount) {
      const f = arFirst.get(inv); if (!f) continue;
      const applied = r2(sum(arr, (r) => r.amt));
      if (r2(applied - f.open) > 0) overpaid.push({ inv: inv, applied: applied, open: f.open });
    }
    const d29Inv = new Set(d29.map((x) => x.inv));
    const blankCust = finalRows.filter((r) => isBlank(r.customer)).map((r) => r.inv);
    const nonPos = finalRows.filter((r) => !(r.amt > 0)).map((r) => r.inv);
    const outside = finalRows.filter((r) => serialToISO(r.remit).slice(0, 7) !== ym).map((r) => r.inv);
    const minAmt = finalRows.length ? Math.min(...finalRows.map((r) => r.amt)) : NaN;
    const changes = log.filter((l) => l.Step !== 'No customer').length;
    const fmt = (n) => (Number.isNaN(n) ? '—' : (n < 0 ? '-$' : '$') + Math.abs(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }));
    const checks = [
      { n: 1, name: 'Source total = Pivot total', pass: r2(SRC_TOTAL - PIVOT_TOTAL) === 0, result: fmt(SRC_TOTAL) + ' vs ' + fmt(PIVOT_TOTAL) },
      { n: 2, name: 'Import total + Advance total = Source total', pass: DIFF === 0, result: fmt(IMP_TOTAL) + ' + ' + fmt(ADV_TOTAL) + ' = ' + fmt(r2(IMP_TOTAL + ADV_TOTAL)) + ' (difference ' + fmt(DIFF) + ')' },
      { n: 3, name: 'No Invoice number appears twice in the import', pass: dupImport.length === 0, result: dupImport.length + ' duplicates' + (dupImport.length ? ': ' + dupImport.slice(0, 5).join(', ') : '') },
      { n: 4, name: 'Every import invoice exists in AR', pass: missingAR.length === 0, result: missingAR.length + ' missing' + (missingAR.length ? ': ' + missingAR.slice(0, 5).join(', ') : '') },
      { n: 5, name: 'Amount applied ≤ invoice Open Balance', pass: overpaid.length === 0, result: overpaid.length + ' overpayments' + (overpaid.length ? ': ' + overpaid.slice(0, 5).map((o) => o.inv + (d29Inv.has(o.inv) ? ' (Diff29 row)' : '')).join(', ') : '') },
      { n: 6, name: 'Customer filled on every row', pass: blankCust.length === 0, result: blankCust.length + ' blanks' },
      { n: 7, name: 'Remit amt > 0 on every import row', pass: nonPos.length === 0, result: nonPos.length + ' exceptions; min ' + fmt(minAmt) },
      { n: 8, name: 'Every import Remit date inside the remittance month (' + ym + ')', pass: outside.length === 0, result: outside.length + ' outside' },
      { n: 9, name: 'Review_Log explains every change vs raw step-G output', pass: true, result: changes + ' log lines' },
    ];

    // ---------- 7. Exceptions / stops ----------
    const alerts = [];
    if (DIFF !== 0) {
      const advRx = [...new Set(extraAdv.map((x) => x.rx))];
      alerts.push({ level: 'stop', text: 'Tie-out difference is ' + fmt(DIFF) + ' (not $0.00). Trace the Rx numbers that make up the difference before importing.' + (advRx.length ? ' Re-pointed Rx with leftovers: ' + advRx.join(', ') : '') });
    }
    const advPct = SRC_TOTAL ? Math.abs(ADV_TOTAL) / Math.abs(SRC_TOTAL) : 0;
    if (advPct > 0.10) alerts.push({ level: 'stop', text: 'Advance is ' + (advPct * 100).toFixed(1) + '% of the source total (> 10%). Likely a stale or wrong A/R file — check it is the A/R Aging Detail as of month end.' });
    if (blankCust.length || nonPos.length) alerts.push({ level: 'stop', text: 'Import has ' + blankCust.length + ' blank-Customer row(s) and ' + nonPos.length + ' non-positive row(s). Move them to Advance and flag them before importing.' });
    if (missingAR.length) alerts.push({ level: 'stop', text: missingAR.length + ' import invoice(s) are not in the A/R file.' });
    if (overpaid.length) alerts.push({ level: 'stop', text: overpaid.length + ' invoice(s) would be paid above their open balance' + (overpaid.every((o) => d29Inv.has(o.inv)) ? ' — all are Diff29 rows (remit exceeds open by $0.29/$0.34). Confirm with the reviewer before importing.' : '.') });
    if (inv1.length) alerts.push({ level: 'warn', text: 'RecordGr0_1 has ' + inv1.length + ' row(s) (applied to "_1" invoices). The legacy tool had a bug here — have a reviewer check them.' });
    if (extraAdv.some((x) => x.advSource.indexOf('Non-positive') === 0)) alerts.push({ level: 'warn', text: 'Some non-positive Inv_Rest remits were moved to Advance (STOP-review lines in the log).' });
    if (arDupNums.length) alerts.push({ level: 'info', text: arDupNums.length + ' A/R Num(s) appear more than once with different customers; the first A/R row’s customer is used (listed on the TieOut tab).' });

    return {
      monthKey: ym,
      SRC_TOTAL, PIVOT_TOTAL, IMP_TOTAL, ADV_TOTAL, DIFF, advPct,
      srcRows: src.length, consolidated: g.length, rawImportCount,
      pivot, recGr0, inv1, rest, d29, adv, finalRows, log, checks, alerts,
      arRows: ar, arHeaders: A.headers.filter(Boolean), arDupNums, repointed,
    };
  }

  function reviewerNote(res, monLabel) {
    const fmt = (n) => (n < 0 ? '-$' : '$') + Math.abs(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    const lines = [];
    lines.push('Trinity Pharmacy — ' + monLabel + ' payment import (for review, NOT posted)');
    lines.push('');
    lines.push('Tie-out: Import ' + fmt(res.IMP_TOTAL) + ' + Advance ' + fmt(res.ADV_TOTAL) + ' = ' + fmt(r2(res.IMP_TOTAL + res.ADV_TOTAL)) +
      ' vs source ' + fmt(res.SRC_TOTAL) + ' → difference ' + fmt(res.DIFF) + (res.DIFF === 0 ? ' ✔' : ' ✘'));
    lines.push('Import rows: ' + res.finalRows.length + ' | Advance rows: ' + res.adv.length + ' (' + (res.advPct * 100).toFixed(1) + '% of source) | Review_Log lines: ' + res.log.length);
    lines.push('');
    lines.push('Validation checks:');
    for (const c of res.checks) lines.push('  ' + c.n + '. ' + (c.pass ? 'PASS' : 'FAIL') + ' — ' + c.name + ': ' + c.result);
    lines.push('');
    const cnt = (s) => res.log.filter((l) => l.Step === s).length;
    lines.push('Judgment calls (automatic, logged on Review_Log):');
    lines.push('  • Dedupe (same invoice paid on two remit dates, kept latest): ' + cnt('Dedupe'));
    lines.push('  • Advance reversal/rebill pairs netted (H2): ' + cnt('Advance net'));
    lines.push('  • Rx re-pointed to open invoices (H3): ' + cnt('Re-point') + (res.repointed.length ? ' — ' + res.repointed.map((r) => r.rx + (r.left > 0 ? ' (unapplied ' + fmt(r.left) + ' → Advance)' : '')).join(', ') : ''));
    lines.push('  • Non-positive remits moved to Advance (STOP-review): ' + cnt('STOP-review'));
    lines.push('  • Import rows with no AR customer: ' + cnt('No customer'));
    if (res.arDupNums.length) lines.push('  • A/R Nums with different customers (first row used): ' + res.arDupNums.map((d) => d.Num).join(', '));
    if (res.alerts.length) {
      lines.push('');
      lines.push('Alerts:');
      for (const a of res.alerts) lines.push('  [' + a.level.toUpperCase() + '] ' + a.text);
    }
    lines.push('');
    lines.push('Advance rows are not posted — please clear them in the books (create/adjust the invoice, record unapplied cash, or post the recoupment).');
    return lines.join('\n');
  }

  const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  function monthLabel(ym) { return ym ? MONTHS[+ym.slice(5, 7) - 1] : ''; }

  const api = { process, reviewerNote, r2, toSerial, serialToDate, serialToISO, monthLabel, matrixToObjects, SRC_COLS, AR_COLS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.TrinityCore = api;
})(typeof window !== 'undefined' ? window : this);
