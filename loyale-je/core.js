/*
 * core.js — Loyale Deposit JE Builder core logic (DOM-free, testable in Node & browser)
 *
 * Implements the GATP SOP "Loyale Deposit Journal Entry Builder"
 * (SOP_Loyale_JE_Builder.docx). No DOM, no I/O. The SheetJS object is passed in
 * so the same code runs in the browser (vendored SheetJS) and under Node.
 */
(function (root) {
  'use strict';

  const CLR = 'Clearing Accounts:Loyale Clearing';
  const UND = 'Undeposited Funds-Allscript EOB';
  const UNA = 'Unapplied Allscript Deposits';
  const CLASS = 'Corporate';

  const REQUIRED = ['Date', 'Reference Number', 'Deposit Amount', 'Hn - Undeposited', 'Difference'];
  const OTHER = ['Hn - Copay', 'Sagebrush - Undeposited', 'Sagebrush - Copay', 'Hyson - Undeposited',
    'Hyson - Copay', 'SC old - Undeposited', 'SC old - Copay'];

  // ---- Money: work in integer cents so there are never float artifacts --------
  function parseAmount(v) {
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'number') return v;
    let s = String(v).trim();
    if (s === '' || s === '-') return 0;
    let neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    s = s.replace(/[$,\s]/g, '');
    if (s.endsWith('-')) { neg = true; s = s.slice(0, -1); }
    if (s.startsWith('-')) { neg = true; s = s.slice(1); }
    const n = Number(s);
    if (s === '' || isNaN(n)) return NaN;
    return neg ? -n : n;
  }
  // Matches Python Decimal(str(x)).quantize(Decimal('0.01')) (round-half-even on the decimal string)
  function toCents(v) {
    const n = parseAmount(v);
    if (isNaN(n)) return NaN;
    const s = String(n);
    if (/e/i.test(s)) return Math.round(n * 100);
    const neg = s.startsWith('-');
    const [ip, fp = ''] = (neg ? s.slice(1) : s).split('.');
    let cents = Number(ip) * 100 + Number((fp + '00').slice(0, 2));
    const rest = fp.slice(2);
    if (rest) {
      const first = Number(rest[0]);
      const tail = /[1-9]/.test(rest.slice(1));
      if (first > 5 || (first === 5 && (tail || cents % 2 === 1))) cents += 1;
    }
    return neg ? -cents : cents;
  }
  const fromCents = (c) => (c === 0 ? 0 : c / 100);

  // ---- Dates -----------------------------------------------------------------
  // Excel serial -> JS Date at UTC midnight (ExcelJS writes Dates as UTC).
  function serialToDate(n) {
    return new Date(Math.round((n - 25569) * 86400000));
  }
  function toDate(v) {
    if (v === null || v === undefined || v === '') return null;
    if (v instanceof Date) return v;
    if (typeof v === 'number') return serialToDate(v);
    const s = String(v).trim();
    let m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/);
    if (m) {
      let y = Number(m[3]); if (y < 100) y += 2000;
      return new Date(Date.UTC(y, Number(m[1]) - 1, Number(m[2])));
    }
    m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
    return null;
  }
  const pad = (n) => String(n).padStart(2, '0');
  function fmtDate(d, style) {
    if (!d) return '';
    const mm = pad(d.getUTCMonth() + 1), dd = pad(d.getUTCDate()), y = d.getUTCFullYear();
    if (style === 'mm-dd-yy') return mm + '-' + dd + '-' + String(y).slice(2);
    return mm + '/' + dd + '/' + y;
  }

  // ---- Reading the source workbook ---------------------------------------------
  const norm = (h) => String(h == null ? '' : h).trim().replace(/\s+/g, ' ').toLowerCase();

  function findSheet(names, wanted) {
    return names.find((n) => norm(n) === norm(wanted)) || null;
  }

  // Returns { headers, col, rows, summary, warnings } or throws.
  function readSource(XLSX, data) {
    const wb = XLSX.read(data, { type: 'array', cellDates: false });
    const dfName = findSheet(wb.SheetNames, 'Dataformat');
    if (!dfName) {
      throw new Error('No "Dataformat" tab found. Tabs in this file: ' + wb.SheetNames.join(', ') +
        '. The SOP requires the Dataformat tab of the Loyale Deposit Output workbook.');
    }
    const matrix = XLSX.utils.sheet_to_json(wb.Sheets[dfName], { header: 1, raw: true, defval: null });
    if (!matrix.length) throw new Error('The Dataformat tab is empty.');
    const headers = matrix[0].map((h) => (h == null ? h : String(h).trim()));
    // Drop fully empty trailing header cells
    while (headers.length && (headers[headers.length - 1] == null || headers[headers.length - 1] === '')) headers.pop();

    const col = {};
    headers.forEach((h, i) => { if (h != null && !(norm(h) in col)) col[norm(h)] = i; });
    const missing = REQUIRED.filter((h) => !(norm(h) in col));
    if (missing.length) {
      throw new Error('Dataformat tab is missing required column(s): ' + missing.join(', ') +
        '. Found: ' + headers.filter(Boolean).join(' | '));
    }
    const warnings = [];
    const missingOther = OTHER.filter((h) => !(norm(h) in col));
    if (missingOther.length) warnings.push('Column(s) not found and treated as 0: ' + missingOther.join(', ') + '.');

    const di = col[norm('Date')];
    const rows = [];
    for (let r = 1; r < matrix.length; r++) {
      const raw = matrix[r] || [];
      if (raw[di] === null || raw[di] === undefined || String(raw[di]).trim() === '') continue; // skip blank rows
      const row = headers.map((_, i) => (raw[i] === undefined ? null : raw[i]));
      rows.push({ excelRow: r + 1, values: row });
    }

    let summary = null;
    const sName = findSheet(wb.SheetNames, 'Summary');
    if (sName) summary = XLSX.utils.sheet_to_json(wb.Sheets[sName], { header: 1, raw: true, defval: null });

    return { headers, col, rows, summary, sheetNames: wb.SheetNames, warnings };
  }

  // ---- Posting rules (SOP §2) -------------------------------------------------
  function build(src) {
    const { col, rows } = src;
    const get = (vals, h) => (norm(h) in col ? vals[col[norm(h)]] : null);

    const und = [], una = [], manual = [], errors = [], splits = [], problems = [];
    const tot = { dep: 0, hn: 0, diff: 0, other: 0 };
    const man = { dep: 0, hn: 0, diff: 0 }; // amounts on Manual Review rows (never posted)

    rows.forEach((r) => {
      const v = r.values;
      const dt = toDate(get(v, 'Date'));
      const refRaw = get(v, 'Reference Number');
      const refNum = Number(String(refRaw == null ? '' : refRaw).trim());
      const ref = refRaw !== null && String(refRaw).trim() !== '' && isFinite(refNum) ? Math.trunc(refNum) : refRaw;
      const dep = toCents(get(v, 'Deposit Amount'));
      const hn = toCents(get(v, 'Hn - Undeposited'));
      const diff = toCents(get(v, 'Difference'));
      const othBy = {};
      let oth = 0;
      OTHER.forEach((h) => { const c = toCents(get(v, h)); othBy[h] = c; oth += c; });

      if (!dt) problems.push('Row ' + r.excelRow + ': Date "' + get(v, 'Date') + '" is not a valid date.');
      if (typeof ref !== 'number') problems.push('Row ' + r.excelRow + ': Reference Number "' + refRaw + '" is not a number.');
      if ([dep, hn, diff, oth].some(isNaN)) {
        problems.push('Row ' + r.excelRow + ' (Ref ' + refRaw + '): one of the amount columns is not a number.');
        return;
      }
      tot.dep += dep; tot.hn += hn; tot.diff += diff; tot.other += oth;

      if (hn + diff + oth !== dep) {
        errors.push({ excelRow: r.excelRow, ref, dep: fromCents(dep), hn: fromCents(hn), diff: fromCents(diff),
          oth: fromCents(oth), gap: fromCents(dep - hn - diff - oth) });
      }
      if (oth !== 0) {
        man.dep += dep; man.hn += hn; man.diff += diff;
        manual.push({ excelRow: r.excelRow, ref, date: dt, dep: fromCents(dep), values: v,
          cols: OTHER.filter((h) => othBy[h] !== 0).map((h) => h + ' ' + fromCents(othBy[h]).toFixed(2)) });
        return;
      }
      if (hn) und.push({ date: dt, ref, cents: hn });
      if (diff) una.push({ date: dt, ref, cents: diff });
      if (hn && diff) splits.push({ ref, dep: fromCents(dep), hn: fromCents(hn), diff: fromCents(diff) });
    });

    const sum = (list) => list.reduce((a, x) => a + x.cents, 0);
    return {
      und, una, manual, errors, splits, problems,
      totals: {
        deposits: fromCents(tot.dep), hn: fromCents(tot.hn), diff: fromCents(tot.diff), other: fromCents(tot.other),
        und: fromCents(sum(und)), una: fromCents(sum(una)),
        manualDep: fromCents(man.dep), manualHn: fromCents(man.hn), manualDiff: fromCents(man.diff),
      },
      blocked: errors.length > 0 || problems.length > 0,
    };
  }

  // Lines for an output tab: all debits first (source order), then all credits.
  function tabLines(list, creditAcct) {
    return list.map((x) => ({ date: x.date, ref: x.ref, account: CLR, amount: fromCents(x.cents) }))
      .concat(list.map((x) => ({ date: x.date, ref: x.ref, account: creditAcct, amount: fromCents(-x.cents) })));
  }

  // ---- Validation mirror of the JE Check tab (SOP §4) ----------------------------
  function checks(res) {
    const L1 = tabLines(res.und, UND), L7 = tabLines(res.una, UNA);
    const c = (lines, acct, sign) => lines.filter((l) => l.account === acct).reduce((a, l) => a + toCents(l.amount), 0) * sign;
    const net = (lines) => lines.reduce((a, l) => a + toCents(l.amount), 0);
    // Expected = Source totals less Manual Review rows (those are not posted, so they must not be expected on 11001/11007)
    const t = res.totals;
    const hn = toCents(t.hn) - toCents(t.manualHn), diff = toCents(t.diff) - toCents(t.manualDiff);
    const dep = toCents(t.deposits) - toCents(t.manualDep);
    const perJn = (lines) => {
      const m = {};
      lines.forEach((l) => { m[l.ref] = (m[l.ref] || 0) + toCents(l.amount); });
      return Object.values(m).filter((x) => x !== 0).length;
    };
    const d1 = c(L1, CLR, 1), d7 = c(L7, CLR, 1);
    const list = [
      ['11001 Debits (Loyale Clearing)', d1, hn],
      ['11001 Credits (Undeposited)', c(L1, UND, -1), hn],
      ['11007 Debits (Loyale Clearing)', d7, diff],
      ['11007 Credits (Unapplied)', c(L7, UNA, -1), diff],
      ['11001 net (Dr - Cr)', net(L1), 0],
      ['11007 net (Dr - Cr)', net(L7), 0],
      ['Total Loyale Clearing debits vs Deposit Amount', d1 + d7, dep],
    ].map(([k, v, e]) => ({ label: k, value: fromCents(v), expected: fromCents(e), pass: v === e, money: true }));
    list.push({ label: '11001 Journal Nos not netting to 0.00', value: perJn(L1), expected: 0, pass: perJn(L1) === 0 });
    list.push({ label: '11007 Journal Nos not netting to 0.00', value: perJn(L7), expected: 0, pass: perJn(L7) === 0 });
    list.push({ label: 'Source rows where Hn + Difference + other ≠ Deposit Amount', value: res.errors.length, expected: 0,
      pass: res.errors.length === 0 });
    return list;
  }

  // ---- Summary tab cross-check (heuristic: find a label, take the nearest number) ----
  function summaryCheck(src, res) {
    if (!src.summary) return { found: false, items: [] };
    const M = src.summary;
    const targets = [
      ['Deposit Amount', res.totals.deposits],
      ['Hn - Undeposited', res.totals.hn],
      ['Difference', res.totals.diff],
    ];
    OTHER.forEach((h) => {
      if (norm(h) in src.col) {
        const t = src.rows.reduce((a, r) => a + (toCents(r.values[src.col[norm(h)]]) || 0), 0);
        targets.push([h, fromCents(t)]);
      }
    });
    const isNum = (x) => typeof x === 'number' && isFinite(x);
    const items = targets.map(([label, rowTotal]) => {
      let summaryVal = null;
      outer:
      for (let r = 0; r < M.length; r++) {
        const row = M[r] || [];
        for (let c = 0; c < row.length; c++) {
          if (norm(row[c]) !== norm(label)) continue;
          // number to the right on the same row …
          for (let k = c + 1; k < row.length; k++) if (isNum(row[k])) { summaryVal = row[k]; break outer; }
          // … otherwise the total below the header (last number in the column)
          let last = null;
          for (let k = r + 1; k < M.length; k++) { const x = (M[k] || [])[c]; if (isNum(x)) last = x; }
          if (last !== null) { summaryVal = last; break outer; }
        }
      }
      const agree = summaryVal === null ? null : toCents(summaryVal) === toCents(rowTotal);
      return { label, rowTotal, summaryVal, agree };
    });
    return { found: true, items };
  }

  // "Loyale Deposit Output 09.01.26 - 09.15.26.xlsx" -> "Loyale JE 09.01.26 - 09.15.26.xlsx"
  function outputName(inputName, res) {
    const m = String(inputName || '').replace(/\.[^.]+$/, '').match(/output\s*(.+?)\s*-\s*(.+)$/i);
    if (m) return 'Loyale JE ' + m[1].trim() + ' - ' + m[2].trim() + '.xlsx';
    const ds = res.und.concat(res.una).map((x) => x.date).filter(Boolean).sort((a, b) => a - b);
    if (!ds.length) return 'Loyale JE.xlsx';
    const f = (d) => pad(d.getUTCMonth() + 1) + '.' + pad(d.getUTCDate()) + '.' + String(d.getUTCFullYear()).slice(2);
    return 'Loyale JE ' + f(ds[0]) + ' - ' + f(ds[ds.length - 1]) + '.xlsx';
  }

  const api = {
    CLR, UND, UNA, CLASS, REQUIRED, OTHER,
    parseAmount, toCents, fromCents, toDate, fmtDate, norm,
    readSource, build, tabLines, checks, summaryCheck, outputName,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.LJCore = api;
})(typeof self !== 'undefined' ? self : this);
