/*
 * phreesia-core.js — Phreesia deposit → Journal Entry logic (DOM-free).
 *
 * Business rules (from the GATP "Phreesia JE creation" SOP):
 *   • Match each Phreesia deposit against the Payments export using the
 *     REFERENCE NUMBER (Phreesia "Number"  ==  Payments "Reference No").
 *   • MATCHED deposit   → move 11001 Undeposited Funds-Allscript EOB
 *                         through 11003 Phreesia Clearing.
 *   • UNMATCHED deposit → move 11007 Unapplied Allscript Deposits
 *                         through 11003 Phreesia Clearing.
 *
 * Each Journal Entry is a balanced two-line entry that shares one Journal No
 * (the Phreesia deposit number):
 *     Line 1  Clearing Accounts:Phreesia Clearing   + amount
 *     Line 2  <target account>                       - amount
 * A sign toggle flips the two lines for shops that book the clearing side as a
 * credit. The output columns mirror the client's JE import sample:
 *     Journal No | Journal Date | Memo | Account | Amount |
 *     Description | Name | Location | Class | Book
 */
(function (root) {
  'use strict';

  /* ---- normalisation helpers -------------------------------------------- */

  // Reference numbers arrive as numbers (65404948), floats (65404948.0) or
  // strings ("0015121638VT6"). Normalise to a comparable string key.
  function normRef(v) {
    if (v === null || v === undefined) return '';
    if (typeof v === 'number') {
      // integer-valued floats -> plain integer string, no ".0"
      return Number.isInteger(v) ? String(v) : String(v);
    }
    let s = String(v).trim();
    if (s === '') return '';
    // strip a single trailing ".0" produced by spreadsheet number coercion
    s = s.replace(/\.0+$/, '');
    return s;
  }

  function toNum(v) {
    if (v === null || v === undefined || v === '') return 0;
    if (typeof v === 'number') return v;
    const n = parseFloat(String(v).replace(/[$,\s]/g, ''));
    return isNaN(n) ? 0 : n;
  }

  function round2(n) { return Math.round((n + Number.EPSILON) * 100) / 100; }

  /* ---- header detection -------------------------------------------------- */

  // Given a matrix (array-of-arrays) find the header row index and a map of
  // logical field -> column index, using fuzzy header matching.
  function locateColumns(rows, wanted) {
    for (let r = 0; r < Math.min(rows.length, 20); r++) {
      const row = rows[r] || [];
      const lower = row.map((c) => String(c == null ? '' : c).trim().toLowerCase());
      const map = {};
      let hits = 0;
      for (const key in wanted) {
        const aliases = wanted[key];
        let idx = -1;
        for (let c = 0; c < lower.length; c++) {
          if (aliases.some((a) => lower[c] === a)) { idx = c; break; }
        }
        if (idx === -1) {
          for (let c = 0; c < lower.length; c++) {
            if (aliases.some((a) => lower[c].includes(a))) { idx = c; break; }
          }
        }
        if (idx !== -1) { map[key] = idx; hits++; }
      }
      if (hits >= Math.min(2, Object.keys(wanted).length)) {
        return { headerRow: r, cols: map };
      }
    }
    return null;
  }

  /* ---- parse the Phreesia deposit input --------------------------------- */

  function parseDeposits(rows) {
    const found = locateColumns(rows, {
      date: ['date', 'deposit date'],
      number: ['number', 'ref', 'ref no', 'reference', 'reference no'],
      amount: ['amount', 'amt'],
    });
    if (!found) throw new Error('Could not find Date / Number / Amount columns in the Phreesia input file.');
    const { headerRow, cols } = found;
    const out = [];
    for (let r = headerRow + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      const number = cols.number != null ? row[cols.number] : null;
      const amount = cols.amount != null ? row[cols.amount] : null;
      const date = cols.date != null ? row[cols.date] : null;
      const key = normRef(number);
      if (key === '' && (amount == null || amount === '')) continue; // blank row
      if (key === '') continue;
      out.push({ date: date, number: key, amount: round2(toNum(amount)) });
    }
    return out;
  }

  /* ---- parse the Payments export into a reference lookup ---------------- */

  // Returns a Map: normRef -> { count, amount, customer } (first occurrence).
  function buildPaymentIndex(rows) {
    const found = locateColumns(rows, {
      ref: ['reference no', 'reference', 'ref no'],
      amount: ['amount', 'amt'],
      customer: ['customer', 'name'],
      account: ['deposit to account name', 'account'],
    });
    if (!found) throw new Error('Could not find a "Reference No" column in the Payments file.');
    const { headerRow, cols } = found;
    if (cols.ref == null) throw new Error('The Payments file has no "Reference No" column.');
    const index = new Map();
    for (let r = headerRow + 1; r < rows.length; r++) {
      const row = rows[r];
      if (!row) continue;
      const key = normRef(row[cols.ref]);
      if (key === '') continue;
      const existing = index.get(key);
      if (existing) {
        existing.count++;
        existing.amount = round2(existing.amount + toNum(cols.amount != null ? row[cols.amount] : 0));
      } else {
        index.set(key, {
          count: 1,
          amount: round2(toNum(cols.amount != null ? row[cols.amount] : 0)),
          customer: cols.customer != null ? (row[cols.customer] || '') : '',
          account: cols.account != null ? (row[cols.account] || '') : '',
        });
      }
    }
    return index;
  }

  /* ---- default options --------------------------------------------------- */

  const DEFAULTS = {
    clearingAccount: 'Clearing Accounts:Phreesia Clearing',
    matchedAccount: 'Undeposited Funds-Allscript EOB',
    unmatchedAccount: 'Unapplied Allscript Deposits',
    klass: 'Corporate',
    book: '',
    dateMode: 'deposit',        // 'deposit' | 'single'
    singleDate: null,           // JS Date when dateMode === 'single'
    clearingSign: 1,            // +1 => clearing line positive; -1 => flipped
    includeZero: false,         // drop $0 deposits from the JE by default
  };

  /* ---- build the journal entries ---------------------------------------- */

  function buildJEs(deposits, paymentIndex, options) {
    const opts = Object.assign({}, DEFAULTS, options || {});
    const lines = [];
    const matched = [];
    const unmatched = [];
    const zero = [];

    deposits.forEach((d) => {
      const hit = paymentIndex.get(d.number);
      const isMatched = !!hit;
      const rec = {
        date: d.date,
        number: d.number,
        amount: d.amount,
        matched: isMatched,
        paymentAmount: hit ? hit.amount : null,
        paymentCustomer: hit ? hit.customer : '',
        amountMatches: hit ? Math.abs(round2(hit.amount) - round2(d.amount)) < 0.005 : null,
      };

      if (isMatched) matched.push(rec); else unmatched.push(rec);

      if (round2(d.amount) === 0 && !opts.includeZero) {
        zero.push(rec);
        return; // a $0 journal has no effect — skip unless asked
      }

      const target = isMatched ? opts.matchedAccount : opts.unmatchedAccount;
      const status = isMatched ? 'Matched' : 'Unmatched';
      const jDate = opts.dateMode === 'single' && opts.singleDate ? opts.singleDate : d.date;
      const amt = round2(d.amount) * (opts.clearingSign >= 0 ? 1 : -1);

      // Line 1 — Phreesia Clearing (conduit)
      lines.push({
        journalNo: d.number, journalDate: jDate, memo: d.number,
        account: opts.clearingAccount, amount: amt,
        description: d.number, name: '', location: '', klass: opts.klass, book: opts.book,
        matched: isMatched, status: status,
      });
      // Line 2 — target account (offset): 11001 for matched, 11007 for unmatched
      lines.push({
        journalNo: d.number, journalDate: jDate, memo: d.number,
        account: target, amount: round2(-amt),
        description: d.number, name: '', location: '', klass: opts.klass, book: opts.book,
        matched: isMatched, status: status,
      });
    });

    const sumAmt = (arr) => round2(arr.reduce((s, r) => s + r.amount, 0));
    const summary = {
      totalDeposits: deposits.length,
      matchedCount: matched.length,
      unmatchedCount: unmatched.length,
      zeroCount: zero.length,
      matchedAmount: sumAmt(matched),
      unmatchedAmount: sumAmt(unmatched),
      totalAmount: sumAmt(deposits.map((d) => ({ amount: d.amount }))),
      journalCount: lines.length / 2,
      lineCount: lines.length,
      amountMismatchCount: matched.filter((m) => m.amountMatches === false).length,
    };

    return { lines, matched, unmatched, zero, summary, options: opts };
  }

  const api = {
    normRef, toNum, round2, locateColumns,
    parseDeposits, buildPaymentIndex, buildJEs, DEFAULTS,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.PhreesiaCore = api;
})(typeof self !== 'undefined' ? self : this);
