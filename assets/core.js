/*
 * core.js — Healthnomics group deposit allocation + intercompany JE engine.
 * DOM-free and pure, so the exact same logic runs in the browser and under Node
 * for tests.
 *
 * Replaces the Access "Database.mdb" DashBoard deposit macro. Implements the
 * 7-step SOP in PhreesiaLoyaleremote_prompts:
 *
 *   1. Extract the Reference Number from the bank register.
 *   2. Build the deposit register (one row per deposit, sequential JN).
 *   3. Match each entity's payment export to deposits by Memo = Reference Number.
 *   4. Aggregate matched payments per Reference Number + Deposit-To account.
 *   5. Build the Dataformat allocation sheet (8 allocation columns + Difference).
 *   6. Generate one intercompany JE import sheet per entity.
 *   7. Run validations for the Summary tab.
 *
 * The bank register can come from any of three deposit channels — Phreesia,
 * Remote or Loyale — which only differ in how the reference is read from the
 * register; the allocation/JE logic downstream is identical.
 */
(function (root) {
  'use strict';

  // ---- Entity configuration -------------------------------------------------
  // The four books that get allocation columns + JE sheets. Roseff is handled
  // separately (reference-only). `col` is the Dataformat column prefix.
  var ENTITIES = [
    {
      key: 'Healthnomics', label: 'Healthnomics', col: 'Hn',
      loan: 'Loan_Healthnomic Partners LLC',
      undepCredit: 'Undeposited Funds-Allscript EOB',
    },
    {
      key: 'Sagebrush', label: 'Sagebrush', col: 'Sagebrush',
      loan: 'Loan_Sagebrush',
      undepCredit: 'Undeposited Funds-Allscript EOB',
    },
    {
      key: 'Hyson', label: 'Hyson', col: 'Hyson',
      loan: 'Loan to/from Hyson',
      undepCredit: 'Undeposited Funds-Allscript EOB',
    },
    {
      key: 'SC-Old', label: 'SC old', col: 'SCold',
      loan: 'Loan_SC Old',
      undepCredit: 'Undeposited Funds', // Step 6 exception: SC-Old credits plain Undeposited Funds
    },
  ];

  var COPAY_CREDIT = 'Copay Clearing Account';

  // Loan account of a *receiving* book (used as the debit account in the JE).
  function loanAccountOf(bookKey) {
    for (var i = 0; i < ENTITIES.length; i++) {
      if (ENTITIES[i].key === bookKey) return ENTITIES[i].loan;
    }
    return 'Loan_' + bookKey;
  }

  function entityByKey(key) {
    for (var i = 0; i < ENTITIES.length; i++) {
      if (ENTITIES[i].key === key) return ENTITIES[i];
    }
    return null;
  }

  // ---- Amount parsing -------------------------------------------------------
  // Handles "$1,234.56", "(1,234.56)", "1234.56-", plain numbers, and blanks.
  function parseAmount(raw) {
    if (raw === null || raw === undefined || raw === '') return 0;
    if (typeof raw === 'number') return isNaN(raw) ? 0 : raw;
    var s = String(raw).trim();
    if (s === '') return 0;
    var neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    s = s.replace(/[$,\s]/g, '');
    if (s.slice(-1) === '-') { neg = true; s = s.slice(0, -1); }
    if (s.charAt(0) === '-') { neg = true; s = s.slice(1); }
    if (s === '' || isNaN(Number(s))) return 0;
    var n = Number(s);
    return neg ? -n : n;
  }

  // ---- Reference normalisation ---------------------------------------------
  // A reference is compared as an exact string. Excel often hands us numbers
  // (e.g. 34233694 or 34233694.0) where the user sees text, so normalise both
  // sides the same way: integers lose the ".0", everything else is trimmed.
  function normRef(raw) {
    if (raw === null || raw === undefined) return '';
    if (typeof raw === 'number') {
      if (isNaN(raw)) return '';
      return Number.isInteger(raw) ? String(raw) : String(raw);
    }
    var s = String(raw).trim();
    // "34233694.0" -> "34233694"
    if (/^\d+\.0+$/.test(s)) s = s.replace(/\.0+$/, '');
    return s;
  }

  // ---- Step 1: derive the reference from a bank register row ----------------
  // channel is one of 'phreesia' | 'remote' | 'loyale'. For Phreesia the
  // register carries the reference in a dedicated Number column; Remote/Loyale
  // registers carry it in a free-text description, from which we pull the
  // longest alphanumeric token (falling back to the whole trimmed string).
  function extractReference(rawRef, channel) {
    var ref = normRef(rawRef);
    if (ref === '') return '';
    if (channel === 'phreesia') return ref;
    // remote / loyale: description-based. If it's already a clean token, keep
    // it; otherwise take the longest run of ref-like characters.
    if (/^[A-Za-z0-9\-]+$/.test(ref)) return ref;
    var tokens = ref.match(/[A-Za-z0-9\-]{4,}/g);
    if (!tokens || !tokens.length) return ref;
    tokens.sort(function (a, b) { return b.length - a.length; });
    return tokens[0];
  }

  // ---- Account classification (Step 5 bucket rules) -------------------------
  // Returns 'undep' | 'copay' | null. Anything else (Billpay, 340b, Pipeline,
  // Allowance, ...) is ignored for allocation.
  function classifyAccount(acct) {
    var s = String(acct || '').toLowerCase().replace(/\s+/g, ' ').trim();
    if (!s) return null;
    if (s.indexOf('copay clearing') !== -1) return 'copay';
    if (s.indexOf('undeposited funds') === 0) return 'undep';
    return null;
  }

  // ---- Payment index --------------------------------------------------------
  // For one entity's payment export, build:
  //   byRef: Map ref -> { undep, copay, rows:[...] } aggregated (Step 4)
  //   refs:  Set of every ref present in the export (for shared-ref detection)
  // paymentRows: [{ memo, account, amount, customer, date }]
  function indexPayments(paymentRows) {
    var byRef = new Map();
    var refs = new Set();
    for (var i = 0; i < paymentRows.length; i++) {
      var p = paymentRows[i];
      var ref = normRef(p.memo);
      if (ref === '') continue;
      refs.add(ref);
      var bucket = byRef.get(ref);
      if (!bucket) { bucket = { undep: 0, copay: 0, rows: [] }; byRef.set(ref, bucket); }
      bucket.rows.push(p);
      var cls = classifyAccount(p.account);
      var amt = parseAmount(p.amount);
      if (cls === 'undep') bucket.undep += amt;
      else if (cls === 'copay') bucket.copay += amt;
    }
    return { byRef: byRef, refs: refs };
  }

  function round2(n) { return Math.round((n + Number.EPSILON) * 100) / 100; }

  // ---- Main processing (Steps 2-6) -----------------------------------------
  // bankRows: [{ date, rawRef, description, amountRaw }]
  // exports:  { Healthnomics:[rows], Sagebrush:[rows], Hyson:[rows],
  //             'SC-Old':[rows], Roseff:[rows] (optional) }
  //   each `rows` = [{ memo, account, amount, customer, date }]
  // opts:     { channel, bookKey, startJN }
  function process(bankRows, exportsByEntity, opts) {
    opts = opts || {};
    var channel = opts.channel || 'phreesia';
    var bookKey = opts.bookKey || 'Healthnomics';
    var startJN = parseInt(opts.startJN, 10);
    if (isNaN(startJN)) startJN = 1;

    // Index every provided export (including optional Roseff).
    var indexes = {}; // entityKey -> { byRef, refs }
    ENTITIES.forEach(function (e) {
      indexes[e.key] = indexPayments((exportsByEntity && exportsByEntity[e.key]) || []);
    });
    var roseffIndex = indexPayments((exportsByEntity && exportsByEntity.Roseff) || []);

    // Step 1 + 2: deposit register with exceptions for missing references.
    var deposits = [];
    var noRef = [];
    var jn = startJN;
    for (var i = 0; i < bankRows.length; i++) {
      var b = bankRows[i];
      var ref = extractReference(b.rawRef, channel);
      var amount = parseAmount(b.amountRaw);
      if (ref === '') {
        noRef.push({ date: b.date, description: b.description || b.rawRef || '', amount: amount });
        continue;
      }
      deposits.push({
        jn: jn++,
        date: b.date,
        reference: ref,
        amount: amount,
        book: bookKey,
        description: b.description || '',
      });
    }

    // Steps 3-5: allocation per deposit.
    var sharedRefs = []; // refs matched in >1 entity export (visibility only)
    deposits.forEach(function (d) {
      d.alloc = {};        // entityKey -> { undep, copay }
      d.matchedEntities = [];
      ENTITIES.forEach(function (e) {
        var bucket = indexes[e.key].byRef.get(d.reference);
        var undep = bucket ? round2(bucket.undep) : 0;
        var copay = bucket ? round2(bucket.copay) : 0;
        d.alloc[e.key] = { undep: undep, copay: copay };
        if (indexes[e.key].refs.has(d.reference)) d.matchedEntities.push(e.key);
      });
      if (roseffIndex.refs.has(d.reference)) d.matchedEntities.push('Roseff');

      var sum8 = 0;
      ENTITIES.forEach(function (e) { sum8 += d.alloc[e.key].undep + d.alloc[e.key].copay; });
      d.sum8 = round2(sum8);
      d.difference = round2(d.amount - sum8);

      if (d.matchedEntities.length > 1) {
        sharedRefs.push({ reference: d.reference, entities: d.matchedEntities.slice() });
      }
    });

    // Step 6: intercompany JE sheets, one per entity X.
    var jeByEntity = {};
    ENTITIES.forEach(function (X) {
      var lines = [];
      deposits.forEach(function (d) {
        if (d.book === X.key) return;               // own-bank deposit → no JE
        var a = d.alloc[X.key];
        if (a.undep === 0 && a.copay === 0) return; // X had no money here
        var debit = round2(a.undep + a.copay);
        var receivingBook = d.book;

        // Debit the receiving book's loan account.
        if (debit !== 0) {
          lines.push(mkLine(d, loanAccountOf(receivingBook), debit, receivingBook, X.key));
        }
        // Credit Undeposited (SC-Old credits plain "Undeposited Funds").
        if (a.undep !== 0) {
          lines.push(mkLine(d, X.undepCredit, round2(-a.undep), receivingBook, X.key));
        }
        // Credit Copay Clearing.
        if (a.copay !== 0) {
          lines.push(mkLine(d, COPAY_CREDIT, round2(-a.copay), receivingBook, X.key));
        }
      });
      // Sort by Memo (reference) asc, then Amount desc.
      lines.sort(function (p, q) {
        if (p.memo < q.memo) return -1;
        if (p.memo > q.memo) return 1;
        return q.amount - p.amount;
      });
      jeByEntity[X.key] = lines;
    });

    // Step 7: validations.
    var validations = buildValidations(deposits, jeByEntity);

    return {
      channel: channel,
      bookKey: bookKey,
      deposits: deposits,
      noRef: noRef,
      jeByEntity: jeByEntity,
      sharedRefs: dedupeShared(sharedRefs),
      validations: validations,
      entities: ENTITIES,
    };
  }

  function mkLine(d, account, amount, receivingBook, postingBook) {
    return {
      journalNo: d.jn,
      date: d.date,
      memo: d.reference,
      account: account,
      amount: round2(amount),
      description: d.reference,
      name: '',
      location: '',
      klass: '',
      bookName: receivingBook,   // receiving book
      book: postingBook,          // posting entity (X)
      difference: d.difference,
    };
  }

  function dedupeShared(shared) {
    var seen = new Set();
    var out = [];
    shared.forEach(function (s) {
      if (seen.has(s.reference)) return;
      seen.add(s.reference);
      out.push(s);
    });
    return out;
  }

  // ---- Validations (Summary tab) -------------------------------------------
  function buildValidations(deposits, jeByEntity) {
    // 1) Every Journal No on every JE sheet nets to 0.
    var jeNetProblems = [];
    Object.keys(jeByEntity).forEach(function (X) {
      var byJN = new Map();
      jeByEntity[X].forEach(function (l) {
        byJN.set(l.journalNo, round2((byJN.get(l.journalNo) || 0) + l.amount));
      });
      byJN.forEach(function (net, jno) {
        if (Math.abs(net) >= 0.005) jeNetProblems.push({ entity: X, journalNo: jno, net: net });
      });
    });

    // 2) Total allocations + total difference = total bank deposits.
    var totalDeposits = 0, totalAlloc = 0, totalDiff = 0;
    deposits.forEach(function (d) {
      totalDeposits += d.amount;
      totalAlloc += d.sum8;
      totalDiff += d.difference;
    });
    totalDeposits = round2(totalDeposits);
    totalAlloc = round2(totalAlloc);
    totalDiff = round2(totalDiff);
    var tieOut = round2(totalAlloc + totalDiff - totalDeposits);

    // 3) Deposits with Difference != 0.
    var diffFlags = deposits.filter(function (d) { return Math.abs(d.difference) >= 0.005; });

    return {
      jeNetProblems: jeNetProblems,
      jeNetOk: jeNetProblems.length === 0,
      totalDeposits: totalDeposits,
      totalAlloc: totalAlloc,
      totalDiff: totalDiff,
      tieOut: tieOut,
      tieOutOk: Math.abs(tieOut) < 0.005,
      diffFlagCount: diffFlags.length,
      depositCount: deposits.length,
    };
  }

  // ---- Date range helper (for file naming / display) ------------------------
  function parseAnyDate(v) {
    if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
    if (typeof v === 'number') {
      // Excel serial date
      if (v > 20000 && v < 90000) {
        var epoch = new Date(Date.UTC(1899, 11, 30));
        return new Date(epoch.getTime() + v * 86400000);
      }
      return null;
    }
    var s = String(v || '').trim();
    var m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/);
    if (m) {
      var mo = +m[1], da = +m[2], yr = +m[3];
      if (yr < 100) yr += 2000;
      if (mo > 12 && da <= 12) { var t = mo; mo = da; da = t; } // tolerate D/M/Y
      var d = new Date(yr, mo - 1, da);
      return isNaN(d.getTime()) ? null : d;
    }
    var d2 = new Date(s);
    return isNaN(d2.getTime()) ? null : d2;
  }

  function fmtDate(v) {
    var d = parseAnyDate(v);
    if (!d) return String(v == null ? '' : v);
    return (d.getMonth() + 1) + '/' + d.getDate() + '/' + d.getFullYear();
  }

  function dateRange(deposits) {
    var ds = deposits.map(function (r) { return parseAnyDate(r.date); })
      .filter(Boolean).sort(function (a, b) { return a - b; });
    if (!ds.length) return { min: null, max: null, label: '' };
    return { min: ds[0], max: ds[ds.length - 1], label: fmtDate(ds[0]) + ' to ' + fmtDate(ds[ds.length - 1]) };
  }

  var api = {
    ENTITIES: ENTITIES, COPAY_CREDIT: COPAY_CREDIT,
    parseAmount: parseAmount, normRef: normRef, extractReference: extractReference,
    classifyAccount: classifyAccount, indexPayments: indexPayments,
    loanAccountOf: loanAccountOf, entityByKey: entityByKey,
    process: process, dateRange: dateRange, fmtDate: fmtDate, parseAnyDate: parseAnyDate,
    round2: round2,
  };

  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.HnCore = api;
})(typeof self !== 'undefined' ? self : this);
