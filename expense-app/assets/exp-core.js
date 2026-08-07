/*
 * exp-core.js — HN Bank Expense Categorization core logic (DOM-free, testable in Node & browser)
 *
 * Implements the "HN Bank Expense Categorization & QBO Import Sheet" prompt:
 *  1. Match each bank transaction to its MSO register line on Date + Amount
 *     (charges = negative/debit, payments/credits = positive), tie-broken by
 *     vendor/description text when a date+amount pair isn't unique.
 *  2. Category  = MSO register Account, colon-path last segment, leading MSO
 *     account number stripped, looked up in the Master COA list -> HN acct # + name.
 *  3. Class     = MSO register Class, colon-path last segment, looked up in the
 *     Master class list -> HN Class. Any HN account that is an intercompany
 *     "Due (to)/from Related Party" account (Battleborn, Sagebrush, etc.) forces
 *     Class = "Corporate", regardless of the register's own Class.
 *  4. Vendor    = MSO register Payee, looked up in the Master Vendor list -> HN Vendor.
 *  5. Anything without a clean match (no register line, or a missing COA/class/vendor
 *     mapping) is flagged on a separate Excluded / Needs Review list with a reason —
 *     never force-mapped, never dropped.
 *
 * No DOM, no I/O. Pure functions so the same logic runs in the browser and under
 * Node for tests.
 */
(function (root) {
  'use strict';

  // ---- Amount parsing -------------------------------------------------------
  // Handles: "$7,966.40", "($29,800.00)", "-1234.5", "1,234.00-", "", null
  function parseAmount(raw) {
    if (raw === null || raw === undefined) return NaN;
    let s = String(raw).trim();
    if (s === '') return NaN;
    let neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    s = s.replace(/[$,\s]/g, '');
    if (s.endsWith('-')) { neg = true; s = s.slice(0, -1); }
    if (s.startsWith('-')) { neg = true; s = s.slice(1); }
    if (s === '' || isNaN(Number(s))) return NaN;
    const n = Number(s);
    return neg ? -n : n;
  }

  function round2(n) { return Math.round((n + Number.EPSILON) * 100) / 100; }

  // ---- Date parsing / formatting --------------------------------------------
  function parseUSDate(s) {
    if (!s) return null;
    if (s instanceof Date) return isNaN(s) ? null : s;
    const str = String(s).trim();
    let m = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
    if (m) {
      let [, mo, da, yr] = m;
      yr = yr.length === 2 ? '20' + yr : yr;
      return new Date(Number(yr), Number(mo) - 1, Number(da));
    }
    m = str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    const d = new Date(str);
    return isNaN(d) ? null : d;
  }

  function fmtDate(d) {
    if (!d) return '';
    return (d.getMonth() + 1) + '/' + d.getDate() + '/' + d.getFullYear();
  }

  function dateKey(d) {
    if (!d) return '';
    return d.getFullYear() + '-' + (d.getMonth() + 1) + '-' + d.getDate();
  }

  function dateRange(rows) {
    const ds = rows.map((r) => r.dateObj).filter(Boolean).sort((a, b) => a - b);
    if (!ds.length) return { min: null, max: null, label: '' };
    return { min: ds[0], max: ds[ds.length - 1], label: fmtDate(ds[0]) + ' to ' + fmtDate(ds[ds.length - 1]) };
  }

  // ---- Text normalisation -----------------------------------------------------
  function norm(s) {
    return String(s || '').trim().toUpperCase().replace(/\s+/g, ' ');
  }
  function tokens(s) {
    return String(s || '').toUpperCase().replace(/[^A-Z0-9]+/g, ' ').split(' ').filter((t) => t.length >= 3);
  }
  // Last segment of a colon-delimited path, trimmed. "A:B:C" -> "C". "C" -> "C".
  function lastSegment(s) {
    const parts = String(s || '').split(':');
    return parts[parts.length - 1].trim();
  }
  // Strip a leading GL account number ("75000 Office Supplies" -> "Office Supplies").
  // Requires whitespace after the digits so things like "340B Pharmacy Expense" survive.
  function stripLeadingAcctNo(s) {
    return String(s || '').replace(/^\d{3,7}\s+/, '').trim();
  }

  function tokenOverlapScore(a, b) {
    const ta = new Set(tokens(a));
    const tb = tokens(b);
    let score = 0;
    for (const t of tb) if (ta.has(t)) score++;
    return score;
  }

  // ---- Lookup tables ----------------------------------------------------------
  function buildLookups(masterLists) {
    const coaMap = new Map(); // normalised MSO category -> row
    (masterLists.coa || []).forEach((r) => {
      const key = norm(r.msoCategory);
      if (key) coaMap.set(key, r);
    });
    const classMap = new Map(); // normalised MSO class -> row
    (masterLists.class || []).forEach((r) => {
      const key = norm(r.msoClass);
      if (key) classMap.set(key, r);
    });
    const vendorMap = new Map(); // normalised MSO vendor -> row
    (masterLists.vendor || []).forEach((r) => {
      const key = norm(r.msoVendor);
      if (key) vendorMap.set(key, r);
    });
    return { coaMap, classMap, vendorMap };
  }

  const INTERCOMPANY_RE = /due\s*\(?to\)?\/from\s*related\s*party/i;

  function isIntercompanyAccount(hnAccountText) {
    return INTERCOMPANY_RE.test(hnAccountText || '');
  }

  function lookupCategory(rawAccount, coaMap) {
    const cleaned = stripLeadingAcctNo(lastSegment(rawAccount));
    if (!cleaned) return { ok: false, reason: 'MSO register line has no Account/category.' };
    const row = coaMap.get(norm(cleaned));
    if (!row) return { ok: false, reason: 'No Master COA list mapping for MSO category "' + cleaned + '".' };
    if (norm(row.hnAccount) === '(NEEDS REVIEW)') {
      return { ok: false, reason: 'Master COA list flags "' + cleaned + '" as (needs review) — no HN account assigned yet.' };
    }
    const hnAccount = row.hnAcct ? (row.hnAcct + ' ' + row.hnAccount) : row.hnAccount;
    return { ok: true, cleaned, hnAcct: row.hnAcct || null, hnAccountName: row.hnAccount, hnAccount };
  }

  function lookupClass(rawClass, classMap) {
    const cleaned = lastSegment(rawClass);
    if (!cleaned) return { ok: false, reason: 'MSO register line has no Class.' };
    const row = classMap.get(norm(cleaned));
    if (!row) return { ok: false, reason: 'No Master class list mapping for MSO class "' + cleaned + '".' };
    return { ok: true, cleaned, hnClass: row.hnClass };
  }

  function lookupVendor(rawPayee, vendorMap) {
    const cleaned = String(rawPayee || '').trim();
    if (!cleaned) return { ok: false, reason: 'MSO register line has no Payee.' };
    const row = vendorMap.get(norm(cleaned));
    if (!row) return { ok: false, reason: 'No Master Vendor list mapping for MSO vendor "' + cleaned + '".' };
    return { ok: true, cleaned, hnVendor: row.hnVendor };
  }

  // ---- Bank <-> Register matching ---------------------------------------------
  // bankRows: [{ date, dateObj, description, amount }]
  // registerRows: [{ date, dateObj, payee, memo, klass, account, amount }]
  function matchTransactions(bankRows, registerRows) {
    const pool = new Map(); // dateKey|amount -> [{row, idx, used}]
    registerRows.forEach((row, idx) => {
      if (row.dateObj === null || isNaN(row.amount)) return;
      const key = dateKey(row.dateObj) + '|' + round2(row.amount).toFixed(2);
      if (!pool.has(key)) pool.set(key, []);
      pool.get(key).push({ row, idx, used: false });
    });

    return bankRows.map((b) => {
      if (b.dateObj === null || isNaN(b.amount)) {
        return { bank: b, register: null, tieBreak: false, matchNote: 'Bank row has an unparseable date or amount.' };
      }
      const key = dateKey(b.dateObj) + '|' + round2(b.amount).toFixed(2);
      const candidates = (pool.get(key) || []).filter((c) => !c.used);
      if (candidates.length === 0) {
        return { bank: b, register: null, tieBreak: false, matchNote: 'No MSO register line found for ' + fmtDate(b.dateObj) + ' / ' + b.amount.toFixed(2) + '.' };
      }
      if (candidates.length === 1) {
        candidates[0].used = true;
        return { bank: b, register: candidates[0].row, tieBreak: false, matchNote: null };
      }
      // Tie-break: highest token overlap between bank description and register payee+memo.
      let best = candidates[0], bestScore = -1;
      for (const c of candidates) {
        const score = tokenOverlapScore(b.description, c.row.payee + ' ' + c.row.memo);
        if (score > bestScore) { bestScore = score; best = c; }
      }
      best.used = true;
      return {
        bank: b, register: best.row, tieBreak: true,
        matchNote: candidates.length + ' MSO register lines share this date & amount — matched by closest vendor/description text (verify).',
      };
    });
  }

  // ---- Main processing ----------------------------------------------------------
  // opts: { bankAccountLabel }
  function process(bankRows, registerRows, masterLists, opts) {
    opts = opts || {};
    const { coaMap, classMap, vendorMap } = buildLookups(masterLists);
    const matches = matchTransactions(bankRows, registerRows);

    const imported = [];
    const excluded = [];

    matches.forEach((m) => {
      const b = m.bank;
      if (!m.register) {
        excluded.push({
          date: b.date, bank: opts.bankAccountLabel || '', bankDescription: b.description, amount: b.amount,
          registerPayee: '', registerMemo: '', registerAccount: '', reason: m.matchNote,
          partial: { payee: null, account: null, klass: null, memo: '' },
        });
        return;
      }
      const reg = m.register;
      const cat = lookupCategory(reg.account, coaMap);
      const ven = lookupVendor(reg.payee, vendorMap);

      let klassResult;
      let forcedCorporate = false;
      if (cat.ok && isIntercompanyAccount(cat.hnAccount)) {
        klassResult = { ok: true, cleaned: reg.klass, hnClass: 'Corporate' };
        forcedCorporate = true;
      } else {
        klassResult = lookupClass(reg.klass, classMap);
      }

      const problems = [];
      if (!cat.ok) problems.push(cat.reason);
      if (!klassResult.ok) problems.push(klassResult.reason);
      if (!ven.ok) problems.push(ven.reason);

      if (problems.length) {
        excluded.push({
          date: b.date, bank: opts.bankAccountLabel || '', bankDescription: b.description, amount: b.amount,
          registerPayee: reg.payee, registerMemo: reg.memo, registerAccount: reg.account,
          reason: problems.join(' '),
          partial: {
            payee: ven.ok ? ven.hnVendor : null,
            account: cat.ok ? cat.hnAccount : null,
            klass: klassResult.ok ? klassResult.hnClass : null,
            memo: reg.memo || '',
          },
        });
        return;
      }

      imported.push({
        date: b.date,
        dateObj: b.dateObj,
        payee: ven.hnVendor,
        account: cat.hnAccount,
        description: b.description,
        amount: b.amount,
        memo: reg.memo || '',
        klass: klassResult.hnClass,
        tieBreak: m.tieBreak,
        forcedCorporate: forcedCorporate,
        matchNote: m.matchNote,
        registerPayee: reg.payee,
      });
    });

    return { imported, excluded };
  }

  // ---- Dashboard aggregation --------------------------------------------------
  // Groups imported rows by `field`, sums |amount|, folds the long tail past
  // `topN` into "Other". Sorted descending by amount. Used by the dashboard page.
  function aggregate(imported, field, topN) {
    const map = new Map();
    imported.forEach((r) => {
      const key = r[field] || '(blank)';
      if (!map.has(key)) map.set(key, { key, amount: 0, count: 0 });
      const e = map.get(key);
      e.amount += Math.abs(r.amount);
      e.count += 1;
    });
    const rows = Array.from(map.values()).sort((a, b) => b.amount - a.amount);
    if (!topN || rows.length <= topN) return rows;
    const head = rows.slice(0, topN - 1);
    const tail = rows.slice(topN - 1);
    const other = tail.reduce((acc, r) => ({ key: 'Other', amount: acc.amount + r.amount, count: acc.count + r.count }), { key: 'Other', amount: 0, count: 0 });
    head.push(other);
    return head;
  }

  function aggregateReasons(excluded) {
    const map = new Map();
    excluded.forEach((e) => {
      // First clause of the reason string is the dominant driver of a multi-cause reason.
      const key = String(e.reason || '(no reason)').split('.')[0].trim() + '.';
      if (!map.has(key)) map.set(key, { key, amount: 0, count: 0 });
      const g = map.get(key);
      g.amount += Math.abs(e.amount || 0);
      g.count += 1;
    });
    return Array.from(map.values()).sort((a, b) => b.count - a.count);
  }

  function reconcile(bankRows, imported, excluded) {
    const bankTotal = bankRows.reduce((a, r) => a + (isNaN(r.amount) ? 0 : r.amount), 0);
    const impTotal = imported.reduce((a, r) => a + r.amount, 0);
    const excTotal = excluded.reduce((a, r) => a + (isNaN(r.amount) ? 0 : r.amount), 0);
    const ok = Math.abs(bankTotal - (impTotal + excTotal)) < 0.005;
    return { bankTotal, impTotal, excTotal, ok };
  }

  const api = {
    parseAmount, parseUSDate, fmtDate, dateKey, dateRange, round2,
    norm, tokens, lastSegment, stripLeadingAcctNo, tokenOverlapScore,
    buildLookups, isIntercompanyAccount, lookupCategory, lookupClass, lookupVendor,
    matchTransactions, process, reconcile, aggregate, aggregateReasons,
  };

  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.ExpCore = api;
})(typeof self !== 'undefined' ? self : this);
