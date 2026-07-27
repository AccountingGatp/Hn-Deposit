/* ============================================================================
 * core.js — Healthnomics Group Deposit Allocation & Intercompany JE Builder
 * Pure, DOM-free SOP logic. Runs in the browser and under Node (for tests).
 * Replaces the Access "Database.mdb" DashBoard deposit macro.
 * ==========================================================================*/
(function (root) {
  'use strict';

  /* ---- Entity model ------------------------------------------------------ */
  // Canonical books that receive allocations and get JE sheets.
  var ENTITIES = [
    {
      key: 'HN', name: 'Healthnomics',
      undepCol: 'Hn - Undeposited', copayCol: 'Hn - Copay',
      loanAccount: 'Loan_Healthnomic Partners LLC',
      creditUndepAccount: 'Undeposited Funds-Allscript EOB',
      aliases: ['healthnomics', 'healthnomic partners', 'healthnomic', 'compiled', 'hn']
    },
    {
      key: 'SAGE', name: 'Sagebrush',
      undepCol: 'Sagebrush - Undeposited', copayCol: 'Sagebrush - Copay',
      loanAccount: 'Loan_Sagebrush',
      creditUndepAccount: 'Undeposited Funds-Allscript EOB',
      aliases: ['sagebrush', 'sage']
    },
    {
      key: 'HYSON', name: 'Hyson',
      undepCol: 'Hyson - Undeposited', copayCol: 'Hyson - Copay',
      loanAccount: 'Loan to/from Hyson',
      creditUndepAccount: 'Undeposited Funds-Allscript EOB',
      aliases: ['hyson']
    },
    {
      key: 'SCOLD', name: 'SC-Old',
      undepCol: 'SC old - Undeposited', copayCol: 'SC old - Copay',
      loanAccount: 'Loan_SC Old',
      // Exception: SC-Old credits plain "Undeposited Funds" instead of the EOB account.
      creditUndepAccount: 'Undeposited Funds',
      aliases: ['sc-old', 'sc old', 'scold', 'southcarolina', 'south carolina', 'sc']
    }
  ];
  // Roseff is matched for reference only — no allocation columns, no JE.
  var ROSEFF = { key: 'ROSEFF', name: 'Roseff', aliases: ['roseff'] };

  var ALLOC_COLUMNS = [];
  ENTITIES.forEach(function (e) { ALLOC_COLUMNS.push(e.undepCol, e.copayCol); });

  var COPAY_ACCOUNT = 'Copay Clearing Account';

  // Deposit-to accounts that count as "Undeposited"/"Copay" (case/space-insensitive).
  var UNDEPOSITED_ACCOUNTS = ['undeposited funds-allscript eob', 'undeposited funds'];
  var COPAY_ACCOUNTS = ['copay clearing account'];

  /* ---- Small helpers ----------------------------------------------------- */
  function norm(s) { return String(s == null ? '' : s).trim().toLowerCase().replace(/\s+/g, ' '); }
  function round2(n) { return Math.round((Number(n) + Number.EPSILON) * 100) / 100; }
  function num(v) {
    if (v == null || v === '') return 0;
    if (typeof v === 'number') return v;
    var s = String(v).replace(/[$,\s]/g, '');
    var neg = /^\(.*\)$/.test(s);
    s = s.replace(/[()]/g, '');
    var n = parseFloat(s);
    if (isNaN(n)) return 0;
    return neg ? -n : n;
  }

  // Detect which allocation bucket a deposit-to account belongs to.
  function accountBucket(acctName) {
    var n = norm(acctName);
    if (UNDEPOSITED_ACCOUNTS.indexOf(n) !== -1) return 'undeposited';
    if (COPAY_ACCOUNTS.indexOf(n) !== -1) return 'copay';
    return null; // ignored (Billpay, 340b, Allowance, Pipeline, etc.)
  }

  // Resolve a free-text label (file name / column value) to a canonical entity.
  function resolveEntity(label) {
    var n = norm(label);
    if (!n) return null;
    var best = null;
    var all = ENTITIES.concat([ROSEFF]);
    for (var i = 0; i < all.length; i++) {
      var e = all[i];
      for (var j = 0; j < e.aliases.length; j++) {
        var a = e.aliases[j];
        if (n.indexOf(a) !== -1) {
          if (!best || a.length > best.alen) best = { entity: e, alen: a.length };
        }
      }
    }
    return best ? best.entity : null;
  }

  function entityByKey(key) {
    var all = ENTITIES.concat([ROSEFF]);
    for (var i = 0; i < all.length; i++) if (all[i].key === key) return all[i];
    return null;
  }

  /* ---- Step 1: extract the reference number ------------------------------ */
  // TRN*1*<ref>* -> <ref>;  else a plain numeric/EFT trace -> as-is;  else ''.
  function extractRef(description) {
    var d = String(description == null ? '' : description);
    var m = d.match(/TRN\*1\*([^*\\\s]+)/i);
    if (m) return m[1].trim();
    var t = d.trim();
    if (/^[0-9]{4,}$/.test(t)) return t;                       // bare numeric trace
    if (/^[A-Za-z0-9._\-]{6,}$/.test(t) && /[0-9]/.test(t)) return t; // alnum trace
    return '';
  }

  /* ---- Column detection for uploaded sheets ------------------------------ */
  // wanted: { key: {alts:[...], partial:[...], required:bool} }
  function findHeader(rows, wanted) {
    for (var r = 0; r < Math.min(rows.length, 30); r++) {
      var row = rows[r] || [];
      var found = {};
      for (var c = 0; c < row.length; c++) {
        var h = norm(row[c]);
        if (!h) continue;
        for (var k in wanted) {
          if (found[k] != null) continue;
          var w = wanted[k];
          if (w.alts && w.alts.indexOf(h) !== -1) { found[k] = c; continue; }
          if (w.partial) for (var p = 0; p < w.partial.length; p++) if (h.indexOf(w.partial[p]) !== -1) { found[k] = c; break; }
        }
      }
      var ok = true;
      for (var kk in wanted) if (wanted[kk].required && found[kk] == null) ok = false;
      if (ok && Object.keys(found).length) return { headerRow: r, idx: found };
    }
    return null;
  }

  /* ---- Date helpers ------------------------------------------------------ */
  function isoDate(d) {
    var y = d.getUTCFullYear(), m = ('0' + (d.getUTCMonth() + 1)).slice(-2), day = ('0' + d.getUTCDate()).slice(-2);
    return y + '-' + m + '-' + day;
  }
  function fmtDate(v) {
    if (v == null || v === '') return '';
    if (v instanceof Date) return isoDate(v);
    if (typeof v === 'number' && v > 20000 && v < 90000) {
      var epoch = new Date(Date.UTC(1899, 11, 30));
      return isoDate(new Date(epoch.getTime() + Math.round(v) * 86400000));
    }
    return String(v).trim();
  }

  /* ---- Parse a bank register --------------------------------------------- */
  function parseBank(sheetRows, defaultBook) {
    var spec = {
      date:  { alts: ['date', 'posted date', 'transaction date', 'txn date'], required: true },
      desc:  { alts: ['description', 'full description', 'details', 'memo/description'], partial: ['description'], required: true },
      credit:{ alts: ['credit amount', 'received', 'deposit amount', 'deposit', 'amount', 'credit'] },
      debit: { alts: ['debit amount', 'debit', 'withdrawal'] },
      book:  { alts: ['cname', 'book', 'book name', 'company', 'entity'] }
    };
    var hdr = findHeader(sheetRows, spec);
    if (!hdr) throw new Error('Bank file: could not find a header row with Date / Description columns.');
    var ix = hdr.idx;
    var deposits = [], noRef = [];
    for (var r = hdr.headerRow + 1; r < sheetRows.length; r++) {
      var row = sheetRows[r] || [];
      if (!row.length) continue;
      var desc = row[ix.desc];
      var dateV = row[ix.date];
      var amt = ix.credit != null ? num(row[ix.credit]) : 0;
      if (!amt) continue;      // skip non-deposit / zero-credit rows (debits ignored)
      if (amt < 0) continue;   // transfers out are not deposits
      if (dateV == null && (desc == null || String(desc).trim() === '')) continue;
      var book = defaultBook;
      if (ix.book != null && row[ix.book] != null && String(row[ix.book]).trim() !== '') {
        var re = resolveEntity(row[ix.book]);
        book = re ? re.name : String(row[ix.book]).trim();
      }
      var ref = extractRef(desc);
      var dep = {
        date: fmtDate(dateV), rawDate: dateV,
        description: String(desc == null ? '' : desc).trim(),
        amount: round2(amt), book: book, ref: ref
      };
      deposits.push(dep);
      if (!ref) noRef.push({ date: dep.date, description: dep.description, amount: dep.amount, book: dep.book });
    }
    return { deposits: deposits, noRef: noRef };
  }

  /* ---- Parse a payment export -------------------------------------------- */
  function parsePayments(sheetRows) {
    var spec = {
      memo:    { alts: ['memo', 'reference no', 'reference number', 'ref no', 'reference'], required: true },
      account: { alts: ['deposit to account name', 'deposit to account', 'deposit to', 'account'], partial: ['deposit to account'], required: true },
      amount:  { alts: ['amount'], required: true },
      customer:{ alts: ['customer', 'name', 'payer'] },
      date:    { alts: ['payment date', 'date', 'txn date'] }
    };
    var hdr = findHeader(sheetRows, spec);
    if (!hdr) throw new Error('Payment file: could not find Memo / Deposit To Account Name / Amount columns.');
    var ix = hdr.idx;
    var out = [];
    for (var r = hdr.headerRow + 1; r < sheetRows.length; r++) {
      var row = sheetRows[r] || [];
      var amount = row[ix.amount];
      var memo = ix.memo != null ? row[ix.memo] : '';
      if ((amount == null || amount === '') && (memo == null || memo === '')) continue;
      var a = num(amount);
      if (a === 0 && (memo == null || String(memo).trim() === '')) continue;
      var acct = ix.account != null ? row[ix.account] : '';
      out.push({
        memo: memo == null ? '' : String(memo).trim(),
        account: String(acct == null ? '' : acct).trim(),
        amount: round2(a),
        customer: ix.customer != null ? String(row[ix.customer] == null ? '' : row[ix.customer]) : '',
        date: ix.date != null ? fmtDate(row[ix.date]) : '',
        bucket: accountBucket(acct)
      });
    }
    return out;
  }

  /* ========================================================================
   * build() — the whole pipeline (Steps 2–7)
   * ======================================================================*/
  function build(inputs) {
    var deposits = inputs.deposits.slice();
    var noRef = inputs.noRef ? inputs.noRef.slice() : [];
    var paymentSets = inputs.paymentSets || [];

    // Step 2 — sequential JN starting at 1.
    deposits.forEach(function (d, i) { d.jn = i + 1; });

    // index deposits by ref
    var depRefs = {};
    deposits.forEach(function (d) { if (d.ref) (depRefs[d.ref] = depRefs[d.ref] || []).push(d); });

    // Step 3/4 — aggregate matched payments per entity by ref + bucket.
    var agg = {};
    var refEntityHits = {};
    var ignoredAccounts = {};
    paymentSets.forEach(function (ps) {
      var ek = ps.entityKey;
      agg[ek] = agg[ek] || {};
      ps.payments.forEach(function (p) {
        if (!p.memo || !depRefs[p.memo]) return; // only matched payments participate
        (refEntityHits[p.memo] = refEntityHits[p.memo] || {})[ek] = true;
        if (ek === ROSEFF.key) return;           // Roseff: reference only
        if (!p.bucket) {
          var kk = p.account || '(blank)';
          ignoredAccounts[kk] = ignoredAccounts[kk] || { count: 0, amount: 0 };
          ignoredAccounts[kk].count++;
          ignoredAccounts[kk].amount = round2(ignoredAccounts[kk].amount + p.amount);
          return;
        }
        var slot = agg[ek][p.memo] || (agg[ek][p.memo] = { undeposited: 0, copay: 0 });
        slot[p.bucket] = round2(slot[p.bucket] + p.amount);
      });
    });

    // Step 5 — Dataformat: one row per deposit.
    var dataformat = deposits.map(function (d) {
      var row = { jn: d.jn, date: d.date, book: d.book, ref: d.ref, deposit: d.amount, description: d.description };
      var allocSum = 0;
      ENTITIES.forEach(function (e) {
        var a = (agg[e.key] && d.ref && agg[e.key][d.ref]) || { undeposited: 0, copay: 0 };
        row[e.undepCol] = round2(a.undeposited || 0);
        row[e.copayCol] = round2(a.copay || 0);
        allocSum = round2(allocSum + row[e.undepCol] + row[e.copayCol]);
      });
      row.difference = round2(d.amount - allocSum);
      return row;
    });

    // Step 6 — intercompany JE sheets, one per canonical entity X.
    var jeSheets = {};
    ENTITIES.forEach(function (X) {
      var lines = [];
      dataformat.forEach(function (row) {
        if (norm(row.book) === norm(X.name)) return;   // own bank → no JE
        var u = row[X.undepCol] || 0, c = row[X.copayCol] || 0;
        if (u === 0 && c === 0) return;
        var recvBook = resolveEntity(row.book);
        var loanAcct = recvBook && recvBook.loanAccount ? recvBook.loanAccount : ('Loan_' + row.book);
        var base = { journalNo: row.jn, date: row.date, memo: row.ref, ref: row.ref,
                     bookName: row.book, book: X.name, difference: row.difference };
        var debit = round2(u + c);
        if (debit !== 0) lines.push(mkJE(base, loanAcct, debit));
        if (u !== 0) lines.push(mkJE(base, X.creditUndepAccount, round2(-u)));
        if (c !== 0) lines.push(mkJE(base, COPAY_ACCOUNT, round2(-c)));
      });
      lines.sort(function (a, b) {
        if (a.memo < b.memo) return -1; if (a.memo > b.memo) return 1;
        return b.amount - a.amount;
      });
      jeSheets[X.key] = lines;
    });

    // Step 7 — validations / Summary.
    var totalDeposits = round2(deposits.reduce(function (s, d) { return s + d.amount; }, 0));
    var allocTotals = {}, allocGrand = 0;
    ALLOC_COLUMNS.forEach(function (cName) {
      var t = round2(dataformat.reduce(function (s, r) { return s + (r[cName] || 0); }, 0));
      allocTotals[cName] = t; allocGrand = round2(allocGrand + t);
    });
    var diffTotal = round2(dataformat.reduce(function (s, r) { return s + r.difference; }, 0));

    var jeBalance = [];
    ENTITIES.forEach(function (X) {
      var byJn = {};
      jeSheets[X.key].forEach(function (l) { byJn[l.journalNo] = round2((byJn[l.journalNo] || 0) + l.amount); });
      Object.keys(byJn).forEach(function (jn) {
        if (Math.abs(byJn[jn]) >= 0.005) jeBalance.push({ sheet: X.name, jn: jn, net: byJn[jn] });
      });
    });

    var diffFlags = dataformat.filter(function (r) { return Math.abs(r.difference) >= 0.005; });

    var sharedRefs = [];
    Object.keys(refEntityHits).forEach(function (ref) {
      var keys = Object.keys(refEntityHits[ref]);
      if (keys.length > 1) sharedRefs.push({ ref: ref, entities: keys.map(function (k) { var e = entityByKey(k); return e ? e.name : k; }) });
    });

    var matchedPaymentCount = 0, matchedPaymentAmount = 0;
    paymentSets.forEach(function (ps) {
      ps.payments.forEach(function (p) {
        if (p.memo && depRefs[p.memo]) { matchedPaymentCount++; matchedPaymentAmount = round2(matchedPaymentAmount + p.amount); }
      });
    });

    return {
      deposits: deposits, dataformat: dataformat, jeSheets: jeSheets, noRef: noRef,
      summary: {
        depositCount: deposits.length,
        totalDeposits: totalDeposits,
        allocTotals: allocTotals, allocGrand: allocGrand,
        diffTotal: diffTotal,
        reconOk: Math.abs(round2(allocGrand + diffTotal - totalDeposits)) < 0.005,
        jeBalanceIssues: jeBalance, jeAllBalanced: jeBalance.length === 0,
        diffFlags: diffFlags, sharedRefs: sharedRefs,
        noRefCount: noRef.length,
        matchedPaymentCount: matchedPaymentCount, matchedPaymentAmount: matchedPaymentAmount,
        ignoredAccounts: ignoredAccounts,
        jeLineCounts: ENTITIES.reduce(function (o, e) { o[e.name] = jeSheets[e.key].length; return o; }, {})
      },
      entities: ENTITIES, allocColumns: ALLOC_COLUMNS
    };
  }

  function mkJE(base, account, amount) {
    return {
      journalNo: base.journalNo, date: base.date, memo: base.memo,
      account: account, amount: amount, description: base.ref,
      name: '', location: '', klass: '',
      bookName: base.bookName, book: base.book, difference: base.difference
    };
  }

  var API = {
    ENTITIES: ENTITIES, ROSEFF: ROSEFF, ALLOC_COLUMNS: ALLOC_COLUMNS,
    COPAY_ACCOUNT: COPAY_ACCOUNT, UNDEPOSITED_ACCOUNTS: UNDEPOSITED_ACCOUNTS,
    norm: norm, num: num, round2: round2, accountBucket: accountBucket,
    resolveEntity: resolveEntity, entityByKey: entityByKey,
    extractRef: extractRef, findHeader: findHeader,
    parseBank: parseBank, parsePayments: parsePayments, build: build, fmtDate: fmtDate
  };

  if (typeof module !== 'undefined' && module.exports) module.exports = API;
  root.HNCore = API;
})(typeof window !== 'undefined' ? window : this);
