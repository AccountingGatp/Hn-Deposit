/*
 * mck-core.js — McKesson Bills → QBO Import core logic (DOM-free, testable).
 *
 * Implements the GATP SOP "Recording McKesson Bills":
 *   1. From each McKesson invoice extract: Billing No, Billing Date, Due Date,
 *      Amount, and Customer Number (the account # in the invoice header box).
 *   2. Look the Customer Number up in the General Ledger to find the booked
 *      Class, expense Category (account), store Name, Mailing Address and Vendor.
 *   3. Emit one import row per invoice, in the exact template column order.
 *
 * No DOM and no I/O here — the browser layer (mck-app.js) reads the PDF/GL files
 * and hands plain text / arrays-of-arrays to these pure functions, so the same
 * logic runs under Node for unit tests.
 */
(function (root) {
  'use strict';

  // Import template columns, in the exact order QBO/Saasant expects them.
  const TEMPLATE_COLUMNS = [
    'vendor name', 'mailing address', 'bill date', 'due date', 'bill no',
    'category', 'description', 'amount', 'class', 'memo',
  ];

  const DEFAULT_VENDOR = 'McKesson Speciality Care Dist';
  const REVIEW = '[REVIEW NEEDED]';
  const AP_ACCOUNT_RE = /accounts payable/i;

  // ---- helpers --------------------------------------------------------------
  function parseMoney(raw) {
    if (raw === null || raw === undefined) return NaN;
    const s = String(raw).replace(/[^0-9.\-]/g, '');
    if (s === '' || s === '-' || s === '.') return NaN;
    return Number(s);
  }

  // Turn "0 6/25/2026" / "06/25/2026" / "06252026" into "06/25/2026".
  function normalizeDate(raw) {
    if (!raw) return null;
    const d = String(raw).replace(/[^0-9]/g, '');
    if (d.length === 8) return d.slice(0, 2) + '/' + d.slice(2, 4) + '/' + d.slice(4);
    if (d.length === 6) return d.slice(0, 2) + '/' + d.slice(2, 4) + '/20' + d.slice(4);
    // Already looks like a slashed date? keep the first m/d/y run.
    const m = String(raw).match(/(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
    if (m) {
      const yy = m[3].length === 2 ? '20' + m[3] : m[3];
      return pad2(m[1]) + '/' + pad2(m[2]) + '/' + yy;
    }
    return null;
  }
  function pad2(x) { x = String(x); return x.length < 2 ? '0' + x : x; }

  // ---- invoice parsing ------------------------------------------------------
  /*
   * Parse the plain text of one McKesson invoice (page 1 is enough).
   * `text` should have newlines; `lines` is the same text split into visual
   * lines (the app rebuilds these from pdf.js text items by their Y position).
   */
  function parseInvoiceText(text, lines) {
    text = String(text || '').replace(/\r/g, '');
    lines = lines || text.split('\n');
    const warnings = [];

    const billNo = pick(text, /Billing\s*No\.?\s*:?\s*([0-9]{6,})/i);
    const billDate = normalizeDate(pick(text, /Billing\s*Date\s*:?\s*([0-9]{1,2}\/[0-9]{1,2}\/[0-9]{2,4})/i));

    // Due date + amount from the "NET PAYABLE BY STATEMENT DATE <date>: $<amt>" line.
    let dueDate = null, amount = NaN;
    const net = text.match(/NET PAYABLE BY STATEMENT DATE([\s\S]{0,40}?):\s*\$?\s*([0-9][0-9,]*\.[0-9]{2})/i);
    if (net) {
      dueDate = normalizeDate(net[1]);
      amount = parseMoney(net[2]);
    } else {
      // Fallbacks: an explicit "Total Due By" / "Due Date", then invoice total.
      const due2 = pick(text, /(?:Total Due By|Due Date)\s*:?\s*([0-9]{1,2}\/[0-9]{1,2}\/[0-9]{2,4})/i);
      if (due2) dueDate = normalizeDate(due2);
      const amt2 = pick(text, /(?:Total Amount|Invoice Total|Amount Due)\s*:?\s*\$?\s*([0-9][0-9,]*\.[0-9]{2})/i);
      if (amt2) amount = parseMoney(amt2);
    }

    // Customer number = the account # in the header box:
    //   "331106 LV0 095 1 of 2"  ->  <cust> <route> <stop> <page> of <pages>
    let custNo = null;
    for (const ln of lines) {
      const m = ln.match(/(?:^|[\s:])(\d{5,8})\s+([A-Z0-9]{2,4})\s+(\d{3})\s+\d+\s+of\s+\d+\s*$/);
      if (m) { custNo = m[1]; break; }
    }

    // Ship-to block on the invoice (clean fallback for the mailing address).
    const shipTo = extractBlock(lines, /^SHIP\s*TO:?/i);

    if (!billNo) warnings.push('Billing No. not found');
    if (!billDate) warnings.push('Billing Date not found');
    if (!dueDate) warnings.push('Due date (NET PAYABLE) not found');
    if (!(amount > 0)) warnings.push('Amount not found');
    if (!custNo) warnings.push('Customer number not found in header box');

    return { billNo, billDate, dueDate, amount, custNo, shipTo, warnings };
  }

  function pick(text, re) { const m = text.match(re); return m ? m[1].trim() : null; }

  // Grab the address block that follows a label line (SHIP TO / BILL TO),
  // stopping at the next blank line, "Sold-To"/"Ship-To GLN", or DEA/PHCY marker.
  function extractBlock(lines, labelRe) {
    for (let i = 0; i < lines.length; i++) {
      if (labelRe.test(lines[i].trim())) {
        const out = [];
        // The label itself may share the line with the first value.
        const after = lines[i].replace(labelRe, '').trim();
        if (after) out.push(after);
        for (let j = i + 1; j < lines.length && out.length < 4; j++) {
          const s = lines[j].trim();
          if (!s) break;
          if (/^(Sold-To|Ship-To|Bill To|DEA:|PHCY:|Phone:|Invoice)\b/i.test(s)) break;
          out.push(s);
        }
        if (out.length) return out.join(', ').replace(/\s{2,}/g, ' ');
      }
    }
    return null;
  }

  // ---- General Ledger parsing ----------------------------------------------
  /*
   * Build a customer-number -> booked-info map from the GL (array-of-arrays,
   * as produced by SheetJS sheet_to_json(header:1)). We only trust rows whose
   * Name is a McKesson vendor and whose Memo/Description starts with the
   * customer account number, e.g. "331106 ROSEMONT NV/SHS NV PHS\n2435 FIRE...".
   */
  function parseGL(aoa) {
    // Locate the header row (contains "Memo/Description").
    let hIdx = -1, cols = {};
    for (let i = 0; i < aoa.length && i < 40; i++) {
      const row = (aoa[i] || []).map((c) => String(c == null ? '' : c).trim().toLowerCase());
      const memoAt = row.findIndex((c) => c.includes('memo'));
      if (memoAt !== -1 && row.some((c) => c === 'name')) {
        hIdx = i;
        cols.name = row.findIndex((c) => c === 'name');
        cols.memo = memoAt;
        cols.split = row.findIndex((c) => c === 'split');
        cols.klass = row.findIndex((c) => c === 'class');
        cols.type = row.findIndex((c) => c.includes('transaction type') || c === 'type');
        break;
      }
    }
    if (hIdx === -1) throw new Error('Could not find the GL header row (expected a "Memo/Description" column).');

    const map = {};             // custNo -> aggregate
    let vendorName = null;
    for (let i = hIdx + 1; i < aoa.length; i++) {
      const row = aoa[i] || [];
      const name = cell(row, cols.name);
      const memo = cell(row, cols.memo);
      const split = cell(row, cols.split);
      const klass = cell(row, cols.klass);
      if (!name || !/ckesson/i.test(name)) continue;
      if (/ckesson/i.test(name) && /dist|speciality|specialty/i.test(name)) vendorName = name;
      if (!memo) continue;
      const m = memo.match(/^\s*(\d{5,8})\b([\s\S]*)$/);
      if (!m) continue;
      const cn = m[1];
      const rest = m[2].replace(/\r/g, '').split('\n').map((s) => s.trim()).filter(Boolean);
      const e = map[cn] || (map[cn] = { store: {}, addr: null, klass: {}, category: {} });

      // Store name = first line after the number (skip junk like "SHIP TO:").
      const first = rest.find((s) => !/^(ship|hip|bill)\s*to:?$/i.test(s) && !/^ATTN/i.test(s));
      if (first) e.store[cleanStore(first)] = (e.store[cleanStore(first)] || 0) + 1;

      // Address = the lines after the store name (best, longest wins).
      const addrLines = rest.filter((s) =>
        !/^(ship|hip|bill)\s*to:?$/i.test(s) && s !== first && !/^ATTN/i.test(s));
      const addr = addrLines.join(', ').replace(/\s{2,}/g, ' ');
      if (addr && (!e.addr || addr.length > e.addr.length)) e.addr = addr;

      if (klass) e.klass[klass] = (e.klass[klass] || 0) + 1;
      // Category = the booked line account that is NOT Accounts Payable.
      if (split && !AP_ACCOUNT_RE.test(split) && split !== '-Split-') {
        e.category[split] = (e.category[split] || 0) + 1;
      }
    }

    // Reduce aggregates to single best values.
    const out = {};
    Object.keys(map).forEach((cn) => {
      const e = map[cn];
      out[cn] = {
        store: mostCommon(e.store),
        mailingAddress: e.addr,
        klass: mostCommon(e.klass),
        category: mostCommon(e.category),
      };
    });
    return { customers: out, vendorName: vendorName || DEFAULT_VENDOR, count: Object.keys(out).length };
  }

  function cell(row, idx) {
    if (idx == null || idx < 0) return '';
    const v = row[idx];
    return v == null ? '' : String(v).trim();
  }
  function cleanStore(s) {
    // Drop a trailing address fragment some memos append after the store name.
    return s.replace(/\s{2,}.*$/, '').trim();
  }
  function mostCommon(obj) {
    let best = null, n = -1;
    Object.keys(obj || {}).forEach((k) => { if (obj[k] > n) { n = obj[k]; best = k; } });
    return best;
  }

  // ---- row assembly ---------------------------------------------------------
  /*
   * Combine one parsed invoice with the GL map + parameters into a template row.
   * Missing / unmatched data is filled with [REVIEW NEEDED] rather than dropped.
   */
  function buildRow(inv, gl, opts) {
    opts = opts || {};
    const flags = (inv.warnings || []).slice();
    const info = (gl.customers && inv.custNo) ? gl.customers[inv.custNo] : null;
    const matched = !!info;
    if (inv.custNo && !matched) flags.push('Customer number ' + inv.custNo + ' not found in GL');

    const store = info && info.store ? info.store : null;
    const mailing = (info && info.mailingAddress) || inv.shipTo ||
      (store ? store : REVIEW);

    const row = {
      'vendor name': opts.vendor || gl.vendorName || DEFAULT_VENDOR,
      'mailing address': store ? (store + (info.mailingAddress ? ', ' + info.mailingAddress : '')) : mailing,
      'bill date': inv.billDate || REVIEW,
      'due date': inv.dueDate || REVIEW,
      'bill no': inv.billNo || REVIEW,
      'category': (info && info.category) || REVIEW,
      'description': store || (inv.custNo ? ('Cust# ' + inv.custNo) : REVIEW),
      'amount': (inv.amount > 0) ? inv.amount : REVIEW,
      'class': (info && info.klass) || (opts.klass || REVIEW),
      'memo': inv.custNo ? (inv.custNo + (store ? ' ' + store : '')) : REVIEW,
    };

    const needsReview = flags.length > 0 ||
      TEMPLATE_COLUMNS.some((c) => row[c] === REVIEW);

    return {
      row, matched, needsReview, flags,
      custNo: inv.custNo || null,
      billNo: inv.billNo || null,
      sourceFile: inv.sourceFile || null,
    };
  }

  function summarize(results) {
    let total = 0, unmatched = 0, review = 0;
    results.forEach((r) => {
      if (typeof r.row.amount === 'number') total += r.row.amount;
      if (!r.matched) unmatched += 1;
      if (r.needsReview) review += 1;
    });
    return { count: results.length, total, unmatched, review };
  }

  const api = {
    TEMPLATE_COLUMNS, DEFAULT_VENDOR, REVIEW,
    parseMoney, normalizeDate, parseInvoiceText, parseGL, buildRow, summarize,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.MckCore = api;
})(typeof self !== 'undefined' ? self : this);
