/*
 * cura-core.js — Curascript Bills → QBO Import core logic (DOM-free, testable).
 *
 * Implements the GATP "Curascript" SOP:
 *   Step 1 — Extract from each Curascript invoice:
 *              Invoice #, Invoice Date, Due Date, Total Amount, Ship-To (Customer) #.
 *   Step 2 — Look up the Ship-To # in the General Ledger to recover
 *              Account/Category, Class, Memo (address block) and Vendor name.
 *   Step 3 — Populate one import row per invoice; flag anything missing/ambiguous
 *              with [REVIEW NEEDED].
 *   Step 4 — Emit a QBO-ready import workbook + a summary.
 *
 * No DOM, no I/O. Pure functions so the same code runs in the browser and under
 * Node for unit tests.
 */
(function (root) {
  'use strict';

  var VENDOR_DEFAULT = 'Curascript Sd Speciality Dist';
  var REVIEW = '[REVIEW NEEDED]';

  // ---- Built-in ship-to mapping (learned from Sagebrush GL, Jan–Jun 2026) -----
  // Fallback used when no GL is uploaded, or for ship-tos the GL doesn't cover.
  // account = the offsetting expense / due-from account a Curascript Bill is
  // debited to; class = the QBO class; memo = the exact Memo/Description block
  // QuickBooks stored for that ship-to.
  function builtinMap() {
    var M = {
      '120089566': { name: 'SAGEBRUSH HEALTH SERVICES', account: '60005 Medical Supplies (Buy and bill 340B (owned clinics))', klass: 'NV Clinics:Eastern Rheumatology', addr: '8440 S EASTERN AVE STE A\nLAS VEGAS, NV 89123 US' },
      '120089567': { name: 'SAGEBRUSH HEALTH SERVICES', account: '60005 Medical Supplies (Buy and bill 340B (owned clinics))', klass: 'NV Clinics:Eastern Rheumatology', addr: '8440 S EASTERN AVE STE A\nLAS VEGAS, NV 89123 US' },
      '120090223': { name: 'ARTHRITIS & OSTEOPOROSIS CTR', account: '60005 Medical Supplies (Buy and bill 340B (owned clinics))', klass: 'South Carolina Rheumatology', addr: '1768 VILLAGE PARK DR\nORANGEBURG, SC 29118 US' },
      '120090224': { name: 'SAGEBRUSH HEALTH RHEUMATOLOGY', account: '60005 Medical Supplies (Buy and bill 340B (owned clinics))', klass: 'CT Clinics:CT Rheumatology Southington', addr: '1131 WEST ST STE 1\nSOUTHINGTON, CT 06489 US' },
      '120092462': { name: 'SAGEBRUSH RHEUMATOLOGY 340 B', account: '60005 Medical Supplies (Buy and bill 340B (owned clinics))', klass: 'CT Clinics:CT Rheumatology Southington', addr: '1131 WEST ST STE 1\nSOUTHINGTON, CT 06489 US' },
      '120093743': { name: 'HUMMINGBIRD MEDICAL GROUP', account: '20038 Due (to)/from Hummingbird Medical Group', klass: 'CORPORATE', addr: '5550 PAINTED MIRAGE RD STE 110\nLAS VEGAS, NV 89149 US' },
      '120095824': { name: 'SAGEBRUSH HEALTH SERVICES', account: '60007 Medical Supplies (Prescription 340B (Owned & Community Outreach Clinics))', klass: 'NV Clinics:Fire Mesa ID', addr: '8379 W SUNSET RD STE 210\nLAS VEGAS, NV 89113 US' },
    };
    // Derive the stored Memo block (ship-to# + name + address) for each entry.
    Object.keys(M).forEach(function (k) {
      M[k].shipTo = k;
      M[k].source = 'built-in';
      M[k].memo = k + '\n' + M[k].name + '\n' + M[k].addr;
    });
    return M;
  }

  // ---- Amount parsing -------------------------------------------------------
  function parseAmount(raw) {
    if (raw === null || raw === undefined) return NaN;
    var s = String(raw).trim();
    if (s === '') return NaN;
    var neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    s = s.replace(/[$,\s]/g, '');
    if (s.endsWith('-')) { neg = true; s = s.slice(0, -1); }
    if (s.startsWith('-')) { neg = true; s = s.slice(1); }
    if (s === '' || isNaN(Number(s))) return NaN;
    var n = Number(s);
    return neg ? -n : n;
  }

  // ---- Invoice field extraction ---------------------------------------------
  // `text` is the plain text of one Curascript invoice PDF (line breaks kept).
  function parseInvoiceText(text, fileName) {
    var t = String(text || '');
    var flat = t.replace(/\r/g, '');

    function m1(re) { var m = flat.match(re); return m ? m[1].trim() : null; }

    var invoiceNo = m1(/INVOICE\s*NO\.?\s*:?\s*(\d+)/i) ||
                    m1(/Invoice\s*#\s*:?\s*(\d+)/i) ||
                    m1(/Invoice\s*No\.?\s*:?\s*(\d+)/i);

    var invoiceDate = m1(/INVOICE\s*DATE\.?\s*:?\s*(\d{1,2}\/\d{1,2}\/\d{2,4})/i) ||
                      m1(/Invoice\s*Date\s*:?\s*(\d{1,2}\/\d{1,2}\/\d{2,4})/i);

    var dueDate = m1(/NET\s*DUE\s*DATE\s*:?\s*(\d{1,2}\/\d{1,2}\/\d{2,4})/i) ||
                  m1(/Total\s*Due\s*By\s*:?\s*(\d{1,2}\/\d{1,2}\/\d{2,4})/i) ||
                  m1(/Due\s*Date\s*:?\s*(\d{1,2}\/\d{1,2}\/\d{2,4})/i);

    // Amount: prefer the value tied to "Invoice Total", then a bare TOTAL:, then SUBTOTAL.
    var amount = null;
    var amt =
      m1(/\$?([\d,]+\.\d{2})\s*(?:\n|\s)+Invoice\s*Total/i) ||
      m1(/Invoice\s*Total\s*:?\s*\$?([\d,]+\.\d{2})/i) ||
      m1(/(?:^|\n)\s*TOTAL\s*:\s*\$?([\d,]+\.\d{2})/i) ||
      m1(/(?:^|\n)\s*SUBTOTAL\s*:\s*\$?([\d,]+\.\d{2})/i);
    if (amt) amount = parseAmount(amt);

    // Ship-to / Customer number: the value under the "Customer #" table header,
    // else the first Curascript-style 9-digit account number in the document.
    var shipTo =
      m1(/Customer\s*#[\s\S]{0,120}?(?:\n|\s)(\d{9})\b/i) ||
      m1(/\b(1200\d{5})\b/) ||
      m1(/Customer\s*#\s*:?\s*(\d{6,})/i);

    // Terms (best-effort, informational) — e.g. "DIRECT DEBIT".
    var terms = null;
    var tm = flat.match(/Customer\s*#[\s\S]{0,160}?\n\s*\d{6,}[^\n]*?\b(DIRECT\s+DEBIT|NET\s*\d+)\b/i);
    if (tm) terms = tm[1].replace(/\s+/g, ' ').toUpperCase();

    var missing = [];
    if (!invoiceNo) missing.push('Invoice #');
    if (!invoiceDate) missing.push('Invoice Date');
    if (!dueDate) missing.push('Due Date');
    if (amount === null || isNaN(amount)) missing.push('Amount');
    if (!shipTo) missing.push('Ship-To #');

    return {
      file: fileName || '',
      invoiceNo: invoiceNo,
      invoiceDate: invoiceDate,
      dueDate: dueDate,
      amount: (amount === null || isNaN(amount)) ? null : amount,
      shipTo: shipTo,
      terms: terms,
      missing: missing,
    };
  }

  // ---- Learn ship-to mappings from an uploaded GL ---------------------------
  // matrix: array of row-arrays from the "General Ledger" sheet (header:1).
  // Column layout (0-based): 0 section/account header, 1 Date, 2 Transaction
  // Type, 3 Num, 4 Adj, 5 Name, 6 Memo/Description, 7 Split, 8 Amount, 9 Balance,
  // 10 Class. A Curascript "Bill" appears under two account sections — the AP
  // (12000) credit and the expense/due-from debit. We keep the non-AP section as
  // the Account/Category.
  function buildMapFromGL(matrix) {
    var map = {};
    if (!matrix || !matrix.length) return map;
    var section = null;
    var TITLES = /^(Sagebrush Health|General Ledger|January|February|March|April|May|June|July|August|September|October|November|December)/i;

    for (var r = 0; r < matrix.length; r++) {
      var row = matrix[r] || [];
      var a = (row[0] == null ? '' : String(row[0])).trim();
      var rest = row.slice(1).some(function (v) { return v != null && String(v).trim() !== ''; });

      // Account-section header: text in col A, nothing else on the row.
      if (a && !rest) {
        if (!/^Total for/i.test(a) && !TITLES.test(a)) section = a;
        continue;
      }

      var type = (row[2] == null ? '' : String(row[2])).trim();
      var name = (row[5] == null ? '' : String(row[5])).trim();
      if (type.toLowerCase() !== 'bill') continue;
      if (name.toLowerCase().indexOf('curascript') === -1) continue;

      var acct = section || '';
      if (/^12000\b/.test(acct)) continue;         // skip the A/P side
      if (!acct) continue;

      var memo = (row[6] == null ? '' : String(row[6])).replace(/\r/g, '').trim();
      var mm = memo.match(/(\d{9})/);
      if (!mm) continue;
      var shipTo = mm[1];
      var klass = (row[10] == null ? '' : String(row[10])).trim();

      var lines = memo.split('\n').map(function (s) { return s.trim(); }).filter(Boolean);
      var nm = '', addr = '';
      // memo looks like: "<shipto>\n<NAME>\n<addr line>\n<addr line>"
      var idx = lines.findIndex(function (l) { return /\d{9}/.test(l); });
      if (idx !== -1) {
        var after = lines.slice(idx + 1);
        // Sometimes the ship-to number shares a line with a P.O. note + name.
        if (after.length === 0) after = lines.slice(0, idx);
        nm = after[0] || '';
        addr = after.slice(1).join('\n');
      }

      // Prefer the cleanest memo we've seen (one that starts with the number).
      var clean = /^\s*\d{9}/.test(memo);
      if (!map[shipTo] || (clean && map[shipTo].source !== 'gl-clean')) {
        map[shipTo] = {
          shipTo: shipTo, name: nm, account: acct, klass: klass,
          addr: addr, memo: memo, source: clean ? 'gl-clean' : 'gl',
        };
      }
    }
    return map;
  }

  // Merge learned GL map over the built-in fallback (GL wins where present).
  function combinedMap(glMap) {
    var out = builtinMap();
    if (glMap) {
      Object.keys(glMap).forEach(function (k) { out[k] = glMap[k]; });
    }
    return out;
  }

  // ---- Build import rows -----------------------------------------------------
  // invoices: [parseInvoiceText output]; map: ship-to -> mapping; opts: { vendor }
  function process(invoices, map, opts) {
    opts = opts || {};
    var vendor = (opts.vendor || VENDOR_DEFAULT);
    var rows = [];
    var unmatched = 0;
    for (var i = 0; i < invoices.length; i++) {
      var inv = invoices[i];
      var mp = (inv.shipTo && map[inv.shipTo]) ? map[inv.shipTo] : null;
      var review = inv.missing.slice();
      if (!mp && inv.shipTo) review.push('Ship-To # not found in GL');

      var memo = mp ? mp.memo
        : (inv.shipTo ? inv.shipTo : REVIEW);

      var row = {
        file: inv.file,
        billNo: inv.invoiceNo || REVIEW,
        vendor: vendor,
        billDate: inv.invoiceDate || REVIEW,
        dueDate: inv.dueDate || REVIEW,
        terms: inv.terms || '',
        account: mp ? mp.account : REVIEW,
        amount: (inv.amount === null) ? null : inv.amount,
        memo: memo,
        klass: mp ? mp.klass : REVIEW,
        shipTo: inv.shipTo || REVIEW,
        customer: mp ? mp.name : (inv.shipTo || REVIEW),
        matched: !!mp && review.length === 0,
        review: review,
        source: mp ? mp.source : null,
      };
      if (!row.matched) unmatched++;
      rows.push(row);
    }
    return {
      rows: rows,
      unmatched: unmatched,
      total: rows.reduce(function (a, b) { return a + (b.amount || 0); }, 0),
    };
  }

  // Distinct list of accounts/classes we know about (for the review dropdowns).
  function knownAccounts(map) {
    var s = {};
    Object.keys(map).forEach(function (k) { if (map[k].account) s[map[k].account] = 1; });
    return Object.keys(s).sort();
  }
  function knownClasses(map) {
    var s = {};
    Object.keys(map).forEach(function (k) { if (map[k].klass) s[map[k].klass] = 1; });
    return Object.keys(s).sort();
  }

  var api = {
    VENDOR_DEFAULT: VENDOR_DEFAULT, REVIEW: REVIEW,
    builtinMap: builtinMap, buildMapFromGL: buildMapFromGL, combinedMap: combinedMap,
    parseAmount: parseAmount, parseInvoiceText: parseInvoiceText,
    process: process, knownAccounts: knownAccounts, knownClasses: knownClasses,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.CuraCore = api;
})(typeof self !== 'undefined' ? self : this);
