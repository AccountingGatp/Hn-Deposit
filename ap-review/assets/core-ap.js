/*
 * core-ap.js — AP Review Phase 1 core logic (DOM-free, testable in Node & browser)
 *
 * Two independent engines:
 *   1. Vendor Categorisation  — vendors booked under more than one COA (from a
 *      QuickBooks "Transaction List by Vendor" report; the Split column is the COA).
 *   2. COGS Reconciliation    — Category / Class consistency across a bills register,
 *      grouped by the account number carried in the memo.
 *
 * No DOM, no I/O. Pure functions so the same code runs in the browser and under Node
 * for tests.
 */
(function (root) {
  'use strict';

  // ===========================================================================
  //  Shared helpers
  // ===========================================================================

  function clean(s) {
    return String(s === null || s === undefined ? '' : s).replace(/\s+/g, ' ').trim();
  }

  function findHeaderRow(rows, required) {
    // rows: array-of-arrays. required: array of lowercased header names that must all
    // be present in the same row. Returns { idx, cols:{name->colIndex} } or null.
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r] || [];
      const map = {};
      for (let c = 0; c < row.length; c++) {
        const h = clean(row[c]).toLowerCase().replace(/\.$/, '');
        if (h) map[h] = c;
      }
      const hit = required.every((name) => name in map);
      if (hit) return { idx: r, cols: map, raw: row };
    }
    return null;
  }

  // Locate a column by trying several candidate header names (already lowercased).
  function pickCol(cols, candidates) {
    for (const cand of candidates) {
      if (cand in cols) return cols[cand];
      // loose: any header that starts with / contains the candidate
      const key = Object.keys(cols).find((k) => k === cand || k.indexOf(cand) === 0 || k.indexOf(cand) !== -1);
      if (key) return cols[key];
    }
    return -1;
  }

  const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

  // Parse a date-ish cell into { y, m } (m: 0-11) or null. Handles US strings,
  // ISO strings and Excel serial numbers.
  function parseDateParts(v) {
    if (v === null || v === undefined || v === '') return null;
    if (typeof v === 'number' && isFinite(v)) {
      // Excel serial date → JS date (epoch 1899-12-30)
      const d = new Date(Math.round((v - 25569) * 86400 * 1000));
      if (!isNaN(d)) return { y: d.getUTCFullYear(), m: d.getUTCMonth() };
    }
    const s = clean(v);
    let m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/); // US m/d/y
    if (m) {
      let [, mo, , yr] = m;
      yr = yr.length === 2 ? Number('20' + yr) : Number(yr);
      return { y: yr, m: Number(mo) - 1 };
    }
    m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/); // ISO y-m-d
    if (m) return { y: Number(m[1]), m: Number(m[2]) - 1 };
    const d = new Date(s);
    if (!isNaN(d)) return { y: d.getFullYear(), m: d.getMonth() };
    return null;
  }

  function parseAmount(raw) {
    if (raw === null || raw === undefined) return 0;
    if (typeof raw === 'number') return raw;
    let s = String(raw).trim();
    if (s === '') return 0;
    let neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    s = s.replace(/[$,\s]/g, '');
    if (s.endsWith('-')) { neg = true; s = s.slice(0, -1); }
    if (s.startsWith('-')) { neg = true; s = s.slice(1); }
    const n = Number(s);
    if (isNaN(n)) return 0;
    return neg ? -n : n;
  }

  function isSplitPlaceholder(v) {
    // Skip the QuickBooks "-Split-" / "--Split--" placeholder (COA not resolvable).
    return /^[-–—\s]*split[-–—\s]*$/i.test(clean(v));
  }

  // ===========================================================================
  //  1) VENDOR CATEGORISATION
  // ===========================================================================
  //
  // Accepts a "Transaction List by Vendor" export in one of two shapes:
  //   (a) a flat table with a Vendor/Name column populated on every row, or
  //   (b) the grouped QuickBooks layout where each vendor is a header row and its
  //       transactions follow underneath (Total rows are ignored).
  // In both cases the COA is read from the "Split" column; the "Account" column
  // (the source bank/card) is ignored. Rows whose Split is "-Split-" are skipped.
  //
  // rows: array-of-arrays (whole sheet). Returns:
  //   { vendors:[{vendor, coas:[{coa, months:[names], order}], coaCount}], stats:{...} }
  function analyseVendors(rows) {
    const hdr = findHeaderRow(rows, ['split']);
    if (!hdr) {
      throw new Error('Could not find a "Split" column. Export a "Transaction List by Vendor" report that includes the Split column.');
    }
    const cols = hdr.cols;
    const cSplit = pickCol(cols, ['split']);
    const cDate = pickCol(cols, ['date']);
    const cVendor = pickCol(cols, ['vendor', 'name', 'payee', 'supplier']);
    const cType = pickCol(cols, ['transaction type', 'type']);
    const cAmount = pickCol(cols, ['amount', 'total']);

    // vendor -> Map(coa -> Map(sortKey -> {y,m}))
    const data = new Map();
    let currentVendor = null;
    let considered = 0, skippedSplit = 0, skippedNoDate = 0;

    function isTotalRow(row) {
      const joined = row.map((c) => clean(c)).join(' ').toLowerCase();
      return /^total\b/.test(joined) || /\btotal for\b/.test(joined) || joined === 'total';
    }

    for (let r = hdr.idx + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      if (row.every((c) => clean(c) === '')) continue;      // blank spacer
      if (isTotalRow(row)) continue;                        // subtotal / grand total

      const dateParts = cDate >= 0 ? parseDateParts(row[cDate]) : null;
      const splitVal = cSplit >= 0 ? clean(row[cSplit]) : '';

      // Determine the vendor for this row.
      let vendor = cVendor >= 0 ? clean(row[cVendor]) : '';

      // Grouped layout: a header row has a vendor name but no transaction date.
      if (!dateParts) {
        // Candidate vendor header = the left-most non-empty text cell that isn't a
        // number/date, on a row that has no date (i.e. not a transaction). The vendor
        // name commonly sits in the first column, which may also be the Date column,
        // so we scan every column here.
        const label = vendor || firstTextCell(row, [cSplit, cAmount]);
        if (label && !/^total/i.test(label)) currentVendor = label;
        continue; // header/blank rows never carry a COA
      }

      // Transaction row.
      if (!vendor) vendor = currentVendor;
      if (!vendor) continue;                 // orphan transaction, no vendor context
      if (!splitVal) continue;               // no COA value at all
      if (isSplitPlaceholder(splitVal)) { skippedSplit++; continue; }
      if (!dateParts) { skippedNoDate++; continue; }

      considered++;
      if (!data.has(vendor)) data.set(vendor, new Map());
      const coaMap = data.get(vendor);
      if (!coaMap.has(splitVal)) coaMap.set(splitVal, new Map());
      const monthMap = coaMap.get(splitVal);
      const key = dateParts.y * 100 + dateParts.m;
      if (!monthMap.has(key)) monthMap.set(key, dateParts);
    }

    // Detect whether the file spans more than one calendar year (affects labels).
    const years = new Set();
    data.forEach((coaMap) => coaMap.forEach((mm) => mm.forEach((p) => years.add(p.y))));
    const multiYear = years.size > 1;

    const vendors = [];
    data.forEach((coaMap, vendor) => {
      if (coaMap.size < 2) return; // only vendors under MORE THAN ONE COA
      const coas = [];
      coaMap.forEach((monthMap, coa) => {
        const parts = Array.from(monthMap.values()).sort((a, b) => (a.y - b.y) || (a.m - b.m));
        const months = parts.map((p) => MONTHS[p.m] + (multiYear ? " '" + String(p.y).slice(-2) : ''));
        const firstKey = parts.length ? parts[0].y * 100 + parts[0].m : 999999;
        coas.push({ coa, months, firstKey });
      });
      coas.sort((a, b) => (a.firstKey - b.firstKey) || a.coa.localeCompare(b.coa));
      vendors.push({ vendor, coas, coaCount: coas.length });
    });

    vendors.sort((a, b) => (b.coaCount - a.coaCount) || a.vendor.localeCompare(b.vendor));

    return {
      vendors,
      stats: {
        vendorsMultiCOA: vendors.length,
        transactionsConsidered: considered,
        vendorsTotal: data.size,
        skippedSplit,
        multiYear,
      },
    };
  }

  function firstTextCell(row, excludeCols) {
    const ex = new Set(excludeCols.filter((c) => c >= 0));
    for (let c = 0; c < row.length; c++) {
      if (ex.has(c)) continue;
      const v = clean(row[c]);
      if (!v) continue;
      if (parseDateParts(v)) continue;                 // looks like a date
      if (/^\(?-?\$?[\d,]+\.?\d*\)?$/.test(v)) continue; // looks like a number/amount
      return v;
    }
    return '';
  }

  // ===========================================================================
  //  2) COGS RECONCILIATION
  // ===========================================================================

  // Identify the account key from a memo string.
  //   type 'num'  — leading run of 4+ digits (kept as text, leading zeros preserved)
  //   type 'name' — descriptive text up to & including "340B" (or up to first street #)
  //   type 'none' — blank / unresolvable
  function extractAccountKey(memoRaw) {
    const m = clean(memoRaw);
    if (!m) return { type: 'none', key: null, raw: m };

    const lead = m.match(/^(\d{4,})/);
    if (lead) return { type: 'num', key: lead[1], raw: m };

    const up = m.toUpperCase();
    const idx = up.indexOf('340B');
    if (idx >= 0) {
      return { type: 'name', key: clean(m.slice(0, idx + 4)), raw: m };
    }
    // No number, no 340B marker: take the text before the first street number.
    const cut = m.split(/\s\d{2,}/)[0];
    const key = clean(cut) || m.slice(0, 40);
    return { type: 'name', key, raw: m };
  }

  function majorityOf(counts) {
    // counts: Map(value -> n). Returns the value with the highest n (ties → first).
    let best = null, bestN = -1;
    counts.forEach((n, v) => { if (n > bestN) { bestN = n; best = v; } });
    return best;
  }

  function fmtCounts(counts) {
    // "CORPORATE (147) | CT Rheumatology (54)" — sorted by count desc.
    return Array.from(counts.entries())
      .sort((a, b) => b[1] - a[1] || String(a[0]).localeCompare(String(b[0])))
      .map(([v, n]) => `${v} (${n})`)
      .join(' | ');
  }

  // "Due to / Due from" inter-company GLs are clearing accounts, not real
  // expense/COGS GLs — they are eliminated before reconciliation.
  function isDueToFrom(cat) {
    const s = clean(cat).toLowerCase();
    return /\bdue\b/.test(s) && /\b(to|from)\b/.test(s);
  }

  // rows: array-of-arrays (whole sheet). Returns full reconciliation model, with a
  // month-by-month view of every account's GL (Category) and Class.
  function analyseCogs(rows) {
    const hdr = findHeaderRow(rows, ['category', 'memo']);
    if (!hdr) {
      throw new Error('Could not find the expected columns. The bills register needs at least "Category" and "Memo" headers (and ideally Date, Type, No., Payee, Class, Total).');
    }
    const cols = hdr.cols;
    const cDate = pickCol(cols, ['date']);
    const cType = pickCol(cols, ['type']);
    const cNo = pickCol(cols, ['no', 'num', 'bill no', 'ref no', 'ref']);
    const cPayee = pickCol(cols, ['payee', 'vendor', 'name']);
    const cClass = pickCol(cols, ['class']);
    const cCat = pickCol(cols, ['category', 'account']);
    const cMemo = pickCol(cols, ['memo', 'description', 'memo/description']);
    const cTotal = pickCol(cols, ['total', 'amount']);

    const bills = [];
    let dueToFromExcluded = 0;

    for (let r = hdr.idx + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      if (row.every((c) => clean(c) === '')) continue;
      const joined = row.map((c) => clean(c)).join(' ').toLowerCase();
      if (/^total\b/.test(joined)) continue;

      const category = cCat >= 0 ? clean(row[cCat]) : '';
      const memo = cMemo >= 0 ? clean(row[cMemo]) : '';
      // A real bill needs at least a category or memo; skip stray rows.
      if (!category && !memo && !(cTotal >= 0 && parseAmount(row[cTotal]))) continue;

      // Eliminate "Due to / Due from" GLs; every other GL is kept.
      if (isDueToFrom(category)) { dueToFromExcluded += 1; continue; }

      const acct = extractAccountKey(memo);
      const dp = cDate >= 0 ? parseDateParts(row[cDate]) : null;
      bills.push({
        srcRow: r + 1, // 1-based, matching the spreadsheet row number
        date: cDate >= 0 ? clean(row[cDate]) : '',
        type: cType >= 0 ? clean(row[cType]) : '',
        no: cNo >= 0 ? clean(row[cNo]) : '',
        payee: cPayee >= 0 ? clean(row[cPayee]) : '',
        klass: cClass >= 0 ? clean(row[cClass]) : '',
        category,
        memo,
        total: cTotal >= 0 ? parseAmount(row[cTotal]) : 0,
        acctType: acct.type,
        acctKey: acct.key,
        monthKey: dp ? dp.y * 100 + dp.m : null,
        y: dp ? dp.y : null,
        m: dp ? dp.m : null,
      });
    }

    // Group reconcilable bills by account key, tracking per-month coding.
    const groups = new Map(); // key -> group
    const noAccount = [];
    for (const b of bills) {
      if (b.acctType === 'none' || !b.acctKey) { noAccount.push(b); continue; }
      const gk = b.acctType + '::' + b.acctKey;
      if (!groups.has(gk)) {
        groups.set(gk, {
          keyType: b.acctType, key: b.acctKey,
          bills: [], catCounts: new Map(), classCounts: new Map(),
          splitCat: 0, splitClass: 0,
          payees: new Set(), total: 0,
          byMonth: new Map(),
        });
      }
      const g = groups.get(gk);
      g.bills.push(b);
      g.total += b.total;
      g.payees.add(b.payee);
      // A Category/Class of "-Split-" is a QuickBooks item-split, not a real
      // distinct value — count it separately so it never triggers a mismatch.
      const catSplit = isSplitPlaceholder(b.category);
      const clsSplit = isSplitPlaceholder(b.klass);
      if (catSplit) g.splitCat += 1; else g.catCounts.set(b.category, (g.catCounts.get(b.category) || 0) + 1);
      if (clsSplit) g.splitClass += 1; else g.classCounts.set(b.klass, (g.classCounts.get(b.klass) || 0) + 1);
      if (b.monthKey != null) {
        if (!g.byMonth.has(b.monthKey)) {
          g.byMonth.set(b.monthKey, { cats: new Map(), classes: new Map(), splitCat: 0, splitClass: 0, count: 0, total: 0 });
        }
        const mm = g.byMonth.get(b.monthKey);
        mm.count += 1; mm.total += b.total;
        if (catSplit) mm.splitCat += 1; else mm.cats.set(b.category, (mm.cats.get(b.category) || 0) + 1);
        if (clsSplit) mm.splitClass += 1; else mm.classes.set(b.klass, (mm.classes.get(b.klass) || 0) + 1);
      }
    }

    // Global, chronological list of months present across all grouped bills.
    const mkeys = new Map();
    const years = new Set();
    groups.forEach((g) => g.bills.forEach((b) => {
      if (b.monthKey != null) { mkeys.set(b.monthKey, { y: b.y, m: b.m }); years.add(b.y); }
    }));
    const multiYear = years.size > 1;
    const months = Array.from(mkeys.entries())
      .sort((a, b) => a[0] - b[0])
      .map(([key, p]) => ({ key, y: p.y, m: p.m, label: MONTHS[p.m] + (multiYear ? " '" + String(p.y).slice(-2) : '') }));

    const joinCell = (map, split) => {
      const vals = Array.from(map.keys());
      let s = vals.join(' / ');
      if (split) s = s ? s + ' / –Split–' : '–Split–';
      return s;
    };

    // Build per-account entries with a month-by-month grid.
    const accounts = [];
    groups.forEach((g) => {
      const catMis = g.catCounts.size > 1;
      const clsMis = g.classCounts.size > 1;
      let status = 'OK';
      if (catMis && clsMis) status = 'CATEGORY+CLASS MISMATCH';
      else if (catMis) status = 'CATEGORY MISMATCH';
      else if (clsMis) status = 'CLASS MISMATCH';
      const splitNote = (base, n) => (n ? (base ? base + ' · ' + n + ' –Split–' : n + ' –Split–') : base);
      const majorityCategory = majorityOf(g.catCounts);
      const majorityClass = majorityOf(g.classCounts);

      let monthsActive = 0;
      const perMonth = months.map((mo) => {
        const mm = g.byMonth.get(mo.key);
        if (!mm) return { count: 0, total: 0, cat: '', cls: '', catMismatch: false, clsMismatch: false };
        monthsActive += 1;
        const catVals = Array.from(mm.cats.keys());
        const clsVals = Array.from(mm.classes.keys());
        return {
          count: mm.count,
          total: mm.total,
          cat: joinCell(mm.cats, mm.splitCat),
          cls: joinCell(mm.classes, mm.splitClass),
          catMismatch: catMis && catVals.some((c) => c !== majorityCategory),
          clsMismatch: clsMis && clsVals.some((c) => c !== majorityClass),
        };
      });

      accounts.push({
        keyType: g.keyType,
        key: g.key,
        keyDisplay: (g.keyType === 'name' ? '[name] ' : '') + g.key,
        payee: Array.from(g.payees).filter(Boolean).join(', '),
        billCount: g.bills.length,
        total: g.total,
        monthsActive,
        catCount: g.catCounts.size,
        catText: splitNote(fmtCounts(g.catCounts), g.splitCat),
        classCount: g.classCounts.size,
        classText: splitNote(fmtCounts(g.classCounts), g.splitClass),
        singleCategory: g.catCounts.size === 1 ? majorityCategory : '',
        singleClass: g.classCounts.size === 1 ? majorityClass : '',
        majorityCategory, majorityClass,
        status, catMis, clsMis,
        perMonth,
        payees: Array.from(g.payees).filter(Boolean),
      });
    });

    // Likely typo/variant numeric keys (truncated forms of one another, same payee).
    const typoNotes = detectTypos(accounts);

    const rank = (s) => (s === 'CATEGORY+CLASS MISMATCH' ? 0 : s === 'CATEGORY MISMATCH' ? 1 : s === 'CLASS MISMATCH' ? 2 : 3);
    const byTotal = (a, b) => b.total - a.total;
    const reconciliation = accounts.filter((a) => a.status === 'OK').sort(byTotal);
    const inconsistencies = accounts.filter((a) => a.status !== 'OK')
      .sort((a, b) => (rank(a.status) - rank(b.status)) || byTotal(a, b));

    return {
      months,
      accounts,
      reconciliation,   // consistent GLs (accurate across the months)
      inconsistencies,  // GLs whose Category/Class changes
      summary: inconsistencies, // GLs in which changes need to be made
      noAccount,
      typoNotes,
      stats: {
        totalBills: bills.length + dueToFromExcluded,
        dueToFromExcluded,
        reviewed: bills.length,
        withAccount: bills.length - noAccount.length,
        withoutAccount: noAccount.length,
        distinctAccounts: accounts.length,
        monthsCovered: months.length,
        consistent: reconciliation.length,
        inconsistent: inconsistencies.length,
        categoryMismatch: accounts.filter((a) => a.catMis).length,
        classMismatch: accounts.filter((a) => a.clsMis).length,
      },
    };
  }

  function detectTypos(groupList) {
    const nums = groupList.filter((g) => g.keyType === 'num');
    const notes = [];
    for (let i = 0; i < nums.length; i++) {
      for (let j = i + 1; j < nums.length; j++) {
        let a = nums[i], b = nums[j];
        if (a.key.length > b.key.length) { const t = a; a = b; b = t; } // a shorter
        const dl = b.key.length - a.key.length;
        if (dl < 1 || dl > 2) continue;
        const suffix = b.key.slice(dl) === a.key;   // b = extra leading char(s) + a
        const prefix = b.key.slice(0, a.key.length) === a.key; // b = a + extra trailing
        if (!suffix && !prefix) continue;
        const sharePayee = a.payees.some((p) => b.payees.includes(p));
        if (!sharePayee) continue;
        notes.push({
          shorter: a.key, longer: b.key,
          relation: suffix ? `"${a.key}" looks like "${b.key}" missing ${dl} leading digit(s)`
            : `"${a.key}" looks like "${b.key}" missing ${dl} trailing digit(s)`,
          payee: a.payees.find((p) => b.payees.includes(p)) || '',
        });
      }
    }
    return notes;
  }

  const api = {
    // shared
    clean, findHeaderRow, pickCol, parseDateParts, parseAmount, isSplitPlaceholder, MONTHS,
    // vendor
    analyseVendors,
    // cogs
    extractAccountKey, isDueToFrom, analyseCogs, detectTypos, fmtCounts, majorityOf,
  };

  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.APCore = api;
})(typeof self !== 'undefined' ? self : this);
