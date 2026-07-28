/*
 * ameri-core.js — Amerisource/Cencora bill → QBO Bill Import core logic.
 *
 * DOM-free and I/O-free so the exact same logic runs in the browser and under
 * Node for unit tests.  Implements the GATP SOP for recording Amerisource bills:
 *
 *   1. Extract from each Amerisource/Cencora invoice PDF:
 *        Invoice #, Invoice Date, Due Date, Total Amount, Customer (ship-to) #,
 *        and the ship-to program name.
 *   2. Look the Customer # up in the client's General Ledger (QuickBooks GL
 *        detail export).  The GL is the reference that tells us, for each
 *        ship-to program, the Vendor, Class, Category (expense/COGS account),
 *        the memo block and mailing address the client already uses.
 *   3. Assemble one import row per invoice in the exact template column order,
 *        flagging anything missing or ambiguous with [REVIEW NEEDED].
 *
 * The output template columns (from "bills prompt.xlsx"):
 *   vendor name | mailing address | bill date | due date | bill no |
 *   category | description | amount | class | memo
 */
(function (root) {
  'use strict';

  var TEMPLATE_COLUMNS = [
    'vendor name', 'mailing address', 'bill date', 'due date', 'bill no',
    'category', 'description', 'amount', 'class', 'memo',
  ];

  var REVIEW = '[REVIEW NEEDED]';
  var DEFAULT_VENDOR_RE = /AMERISOURCE|CENCORA|ASD SPECIALTY|BESSE/i;

  // ---------------------------------------------------------------------------
  // Amount parsing — "4,166.41", "$25,150.52", "(1,234.00)"
  // ---------------------------------------------------------------------------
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

  function pad2(n) { return (n < 10 ? '0' : '') + n; }

  function parseUSDate(s) {
    if (!s) return null;
    var m = String(s).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
    if (!m) return null;
    var mo = +m[1], da = +m[2], yr = m[3];
    yr = yr.length === 2 ? +('20' + yr) : +yr;
    var d = new Date(yr, mo - 1, da);
    if (d.getFullYear() !== yr || d.getMonth() !== mo - 1 || d.getDate() !== da) return null;
    return d;
  }

  function fmtUSDate(d) {
    if (!d) return '';
    return pad2(d.getMonth() + 1) + '/' + pad2(d.getDate()) + '/' + d.getFullYear();
  }

  function addDays(d, n) {
    var x = new Date(d.getTime());
    x.setDate(x.getDate() + n);
    return x;
  }

  // ---------------------------------------------------------------------------
  // Invoice PDF text → structured fields.
  //
  // `text` is the concatenated text of the invoice (whitespace between items).
  // Regexes are whitespace-tolerant so they work regardless of whether the PDF
  // reader inserts spaces or newlines between text runs.
  // ---------------------------------------------------------------------------
  function parseInvoiceText(text, fileName) {
    var t = String(text || '').replace(/ /g, ' ');
    var flat = t.replace(/\s+/g, ' ');

    var out = {
      fileName: fileName || '',
      invoiceNo: null,
      invoiceDate: null,   // 'MM/DD/YYYY'
      dueDate: null,       // 'MM/DD/YYYY'
      amount: NaN,
      customerNo: null,
      shipToProgram: null,
      missing: [],
      warnings: [],
    };

    // Invoice number — "Invoice Number: 3254781014"
    var mInv = flat.match(/Invoice\s*(?:Number|No\.?|#)\s*:?\s*([0-9]{6,})/i);
    if (mInv) out.invoiceNo = mInv[1];

    // Invoice date — "Invoice Date: 06/19/2026"
    var mDate = flat.match(/Invoice\s*Date\s*:?\s*(\d{1,2}\/\d{1,2}\/\d{2,4})/i);
    if (mDate) out.invoiceDate = mDate[1];
    var invD = parseUSDate(out.invoiceDate);

    // Customer (ship-to) number — appears as "100548504 / 100548504".
    var mCust = flat.match(/(\d{9})\s*\/\s*\1/);
    if (mCust) {
      out.customerNo = mCust[1];
    } else {
      // Fallback: first 9-digit run after the "CUSTOMER NUMBER" label.
      var mCust2 = flat.match(/CUSTOMER\s*NUMBER[\s\S]{0,60}?(\d{9})/i);
      if (mCust2) out.customerNo = mCust2[1];
    }

    // Ship-to program — the 340B program name that precedes the first
    // "SAGEBRUSH HEALTH SERVICES" (this is only a display fallback; the GL is
    // the authoritative source once the customer number is matched).
    var mProg = flat.match(/([A-Z0-9][A-Z0-9 &.,'\/\-]*?340B)\s+SAGEBRUSH\s+HEALTH\s+SERVICES/i);
    if (mProg) out.shipToProgram = mProg[1].trim();
    else {
      var mProg2 = flat.match(/([A-Z0-9][A-Z0-9 &.,'\/\-]*?340B)/);
      if (mProg2) out.shipToProgram = mProg2[1].trim();
    }

    // Amount — prefer the explicit "Total Amount:" then the DOCUMENT TOTAL that
    // sits next to the due date; finally fall back to the largest money token.
    var amt = NaN, dueStr = null;
    var mTot = flat.match(/Total\s*Amount\s*:?\s*([\d,]+\.\d{2})/i);
    if (mTot) amt = parseAmount(mTot[1]);

    // DOCUMENT TOTAL + DUE DATE — "4,166.41 07/19/2026"
    var mDocDue = flat.match(/([\d,]+\.\d{2})\s+(\d{1,2}\/\d{1,2}\/\d{4})/);
    if (mDocDue) {
      if (isNaN(amt)) amt = parseAmount(mDocDue[1]);
      dueStr = mDocDue[2];
    }

    // Due date fallbacks: any date later than the invoice date, else +30 days.
    if (!dueStr && invD) {
      var dates = (flat.match(/\d{1,2}\/\d{1,2}\/\d{4}/g) || [])
        .map(parseUSDate).filter(Boolean)
        .filter(function (d) { return d.getTime() > invD.getTime(); })
        .sort(function (a, b) { return a - b; });
      if (dates.length) dueStr = fmtUSDate(dates[dates.length - 1]);
    }
    if (!dueStr && invD) dueStr = fmtUSDate(addDays(invD, 30)); // "Invoice Due in 30 days"
    out.dueDate = dueStr;

    if (isNaN(amt)) {
      // last resort: biggest currency value on the page
      var money = (flat.match(/[\d,]+\.\d{2}/g) || []).map(parseAmount).filter(function (n) { return !isNaN(n); });
      if (money.length) amt = Math.max.apply(null, money);
    }
    out.amount = amt;

    // Record missing required fields.
    if (!out.invoiceNo) out.missing.push('Invoice #');
    if (!out.invoiceDate) out.missing.push('Invoice Date');
    if (!out.dueDate) out.missing.push('Due Date');
    if (isNaN(out.amount) || out.amount <= 0) out.missing.push('Amount');
    if (!out.customerNo) out.missing.push('Customer #');

    return out;
  }

  // ---------------------------------------------------------------------------
  // General Ledger → reference map keyed by customer (ship-to) number.
  //
  // `matrix` is the GL sheet as an array of rows (array-of-arrays).  We locate
  // the header row dynamically, track the current account-section header, and
  // for every Amerisource "Bill"/"Vendor Credit" line whose memo starts with a
  // 9-digit customer number we tally the Class, the expense/COGS account
  // (Category), the memo block and mailing address.
  // ---------------------------------------------------------------------------
  function isBlank(v) { return v === null || v === undefined || String(v).trim() === ''; }

  function findHeaderRow(matrix) {
    for (var r = 0; r < Math.min(matrix.length, 40); r++) {
      var row = matrix[r].map(function (c) { return String(c == null ? '' : c).trim().toLowerCase(); });
      if (row.indexOf('transaction type') !== -1 && row.indexOf('memo/description') !== -1) {
        return { index: r, cols: colIndices(row) };
      }
    }
    return null;
  }

  function colIndices(hdr) {
    function find(names) {
      for (var i = 0; i < names.length; i++) {
        var idx = hdr.indexOf(names[i]);
        if (idx !== -1) return idx;
      }
      return -1;
    }
    return {
      date: find(['date']),
      type: find(['transaction type', 'type']),
      num: find(['num', 'no', '#']),
      name: find(['name', 'vendor', 'payee']),
      memo: find(['memo/description', 'memo', 'description']),
      split: find(['split', 'account']),
      amount: find(['amount']),
      klass: find(['class']),
    };
  }

  // Split into memo lines, trimming empties.
  function memoLines(memo) {
    return String(memo == null ? '' : memo)
      .split(/\r?\n/)
      .map(function (s) { return s.trim(); })
      .filter(function (s) { return s.length; });
  }

  // Parse a GL Amerisource memo block into {customerNo, program, mailingAddress}.
  // The client stores these inconsistently — sometimes newline-separated, sometimes
  // all on one line — so we parse on the "340B" program marker, which is stable.
  //   "100548504\nACCREDO ORLANDO 340B\nSAGEBRUSH HEALTH SERVICES\n6272 ...\nORLANDO FL 32822"
  //   "100564146 PHARMA BUDIES LLC 340B SAGEBRUSH HEALTH SERVICES 2435 ..., LAS VEGAS NV 89128"
  function parseMemoBlock(memo) {
    var raw = String(memo == null ? '' : memo).trim();
    var mCn = raw.match(/^(\d{9})\b/);
    var customerNo = mCn ? mCn[1] : null;
    var body = customerNo ? raw.slice(mCn[0].length).replace(/^[\s\-–:]+/, '') : raw;

    var program = '', mailingAddress = '';
    var mProg = body.match(/^([\s\S]*?340B)\b/);
    if (mProg) {
      program = mProg[1].replace(/\s+/g, ' ').trim();
      mailingAddress = body.slice(mProg[0].length).replace(/^[\s,;\-]+/, '').trim();
    } else {
      // No "340B" marker — take the first line as the program.
      var lines = memoLines(body);
      program = (lines[0] || '').trim();
      mailingAddress = lines.slice(1).join('\n').trim();
    }

    // Drop trailing license / DEA noise that sometimes rides along in the memo.
    mailingAddress = mailingAddress
      .replace(/[\s,;\r\n]*(STATE\s*LIC|LIC|DEA)\b[\s\S]*$/i, '')
      .replace(/[\s,;]+$/, '')
      .trim();

    return { customerNo: customerNo, program: program, mailingAddress: mailingAddress };
  }

  // Count "structure" of a memo — prefer parses that yield a real mailing address.
  function memoQuality(parsed) {
    return (parsed.program ? parsed.program.length : 0) +
           (parsed.mailingAddress ? parsed.mailingAddress.length * 2 : 0);
  }

  function isAP(split) { return /accounts payable|\bA\/P\b|^12000\b/i.test(String(split || '')); }

  function topKey(counter) {
    var best = null, bestN = -1;
    Object.keys(counter).forEach(function (k) {
      if (counter[k] > bestN) { best = k; bestN = counter[k]; }
    });
    return best;
  }

  function buildGLReference(matrix, opts) {
    opts = opts || {};
    var vendorRe = opts.vendorRe || DEFAULT_VENDOR_RE;
    if (!matrix || !matrix.length) throw new Error('The General Ledger file appears to be empty.');

    var hdr = findHeaderRow(matrix);
    if (!hdr) {
      throw new Error('Could not find the GL header row (expected columns like "Transaction Type" and "Memo/Description").');
    }
    var c = hdr.cols;
    if (c.name === -1 || c.memo === -1) {
      throw new Error('The GL is missing a Name and/or Memo column.');
    }

    var byCust = {}; // custNo -> aggregation
    function agg(cn) {
      if (!byCust[cn]) {
        byCust[cn] = {
          customerNo: cn,
          vendorNames: {}, classes: {}, categories: {},
          memo: null, program: null, mailingAddress: null,
          rowCount: 0,
        };
      }
      return byCust[cn];
    }

    var section = null;
    for (var r = hdr.index + 1; r < matrix.length; r++) {
      var row = matrix[r] || [];
      var a0 = row[0];
      // account-section header: col 0 set, and the data cells blank
      if (!isBlank(a0) && isBlank(row[c.type]) && isBlank(row[c.memo]) && isBlank(row[c.amount])) {
        section = String(a0).trim();
        continue;
      }
      var name = String(row[c.name] == null ? '' : row[c.name]);
      var type = String(row[c.type] == null ? '' : row[c.type]).trim();
      var memo = row[c.memo];
      if (!vendorRe.test(name)) continue;
      if (!/^(Bill|Vendor Credit)$/i.test(type)) continue;

      var lines = memoLines(memo);
      if (!lines.length) continue;
      var mCn = lines[0].match(/^(\d{9})\b/);
      if (!mCn) continue;
      var cn = mCn[1];

      var e = agg(cn);
      e.rowCount++;
      e.vendorNames[name.trim()] = (e.vendorNames[name.trim()] || 0) + 1;

      var kls = row[c.klass];
      if (!isBlank(kls)) e.classes[String(kls).trim()] = (e.classes[String(kls).trim()] || 0) + 1;

      var split = row[c.split];
      if (!isBlank(split) && !isAP(split)) {
        var sp = String(split).trim();
        e.categories[sp] = (e.categories[sp] || 0) + 1;
      }

      // Parse the memo block; keep the best-quality parse for this customer #.
      var parsed = parseMemoBlock(lines.join('\n'));
      if (parsed.program) {
        var q = memoQuality(parsed);
        if (q > (e._memoQ || -1)) {
          e._memoQ = q;
          e.program = parsed.program;
          e.mailingAddress = parsed.mailingAddress;
          // Normalised, consistent memo regardless of how the source was stored.
          e.memo = cn + '\n' + parsed.program + (parsed.mailingAddress ? '\n' + parsed.mailingAddress : '');
        }
      }
    }

    // Resolve each customer to a single reference, noting conflicts.
    var ref = {};
    Object.keys(byCust).forEach(function (cn) {
      var e = byCust[cn];
      var klass = topKey(e.classes);
      var category = topKey(e.categories);
      var vendorName = topKey(e.vendorNames);
      var classConflicts = Object.keys(e.classes).filter(function (k) { return k !== klass; });
      var catConflicts = Object.keys(e.categories).filter(function (k) { return k !== category; });
      ref[cn] = {
        customerNo: cn,
        vendorName: vendorName,
        class: klass || '',
        category: category || '',
        memo: e.memo || '',
        program: e.program || '',
        mailingAddress: e.mailingAddress || '',
        rowCount: e.rowCount,
        classConflicts: classConflicts,
        categoryConflicts: catConflicts,
      };
    });

    return { byCustomer: ref, header: hdr, vendorRe: vendorRe };
  }

  // ---------------------------------------------------------------------------
  // Join one invoice to its GL reference and produce a template row + flags.
  // ---------------------------------------------------------------------------
  function assembleRow(inv, glRef, opts) {
    opts = opts || {};
    var flags = [];
    var ref = inv.customerNo ? glRef.byCustomer[inv.customerNo] : null;

    // Carry through any extraction problems.
    inv.missing.forEach(function (m) { flags.push('Missing on invoice: ' + m); });

    var vendorName, mailingAddress, category, klass, memo, description;

    if (ref) {
      vendorName = ref.vendorName || 'AMERISOURCEBERGEN DRUG CORP';
      mailingAddress = ref.mailingAddress || '';
      category = ref.category || '';
      klass = ref.class || '';
      // NOTE: description carries the full GL memo block; memo carries the short program.
      description = ref.memo || '';
      memo = ref.program || inv.shipToProgram || '';
      if (!category) flags.push('No Category (expense account) found in GL for customer ' + inv.customerNo);
      if (!klass) flags.push('No Class found in GL for customer ' + inv.customerNo);
      if (ref.classConflicts && ref.classConflicts.length) {
        flags.push('Class ambiguous in GL — using "' + klass + '"; also seen: ' + ref.classConflicts.join(', '));
      }
      if (ref.categoryConflicts && ref.categoryConflicts.length) {
        flags.push('Category ambiguous in GL — using most common; also seen: ' + ref.categoryConflicts.join(' | '));
      }
    } else {
      vendorName = 'AMERISOURCEBERGEN DRUG CORP';
      mailingAddress = '';
      category = '';
      klass = '';
      description = inv.customerNo ? (inv.customerNo + '\n' + (inv.shipToProgram || '')) : '';
      memo = inv.shipToProgram || '';
      if (inv.customerNo) {
        flags.push('Customer # ' + inv.customerNo + ' not found in the General Ledger — Class/Category/Memo need manual entry');
      }
    }

    var amountNum = isNaN(inv.amount) ? null : inv.amount;

    var row = {
      'vendor name': vendorName || REVIEW,
      'mailing address': mailingAddress || (ref ? REVIEW : ''),
      'bill date': inv.invoiceDate || REVIEW,
      'due date': inv.dueDate || REVIEW,
      'bill no': inv.invoiceNo || REVIEW,
      'category': category || REVIEW,
      'description': description || '',
      'amount': amountNum === null ? REVIEW : amountNum,
      'class': klass, // class can legitimately be blank for some entries
      'memo': memo || '',
    };

    return {
      row: row,
      flags: flags,
      matched: !!ref,
      invoice: inv,
      ref: ref || null,
      needsReview: flags.length > 0,
    };
  }

  // invoices: [parseInvoiceText output]; glRef: buildGLReference output.
  function processInvoices(invoices, glRef, opts) {
    opts = opts || {};
    var results = invoices.map(function (inv) { return assembleRow(inv, glRef, opts); });

    // Duplicate invoice-number detection.
    var seen = {};
    results.forEach(function (res) {
      var no = res.invoice.invoiceNo;
      if (!no) return;
      seen[no] = (seen[no] || 0) + 1;
    });
    results.forEach(function (res) {
      var no = res.invoice.invoiceNo;
      if (no && seen[no] > 1) {
        res.flags.push('Duplicate invoice # ' + no + ' appears ' + seen[no] + ' times');
        res.needsReview = true;
      }
    });

    var matched = results.filter(function (r) { return r.matched; }).length;
    var review = results.filter(function (r) { return r.needsReview; }).length;
    var total = results.reduce(function (a, r) {
      var v = r.row.amount;
      return a + (typeof v === 'number' ? v : 0);
    }, 0);

    return {
      results: results,
      columns: TEMPLATE_COLUMNS.slice(),
      summary: {
        invoices: results.length,
        matched: matched,
        unmatched: results.length - matched,
        needsReview: review,
        totalAmount: total,
      },
    };
  }

  var api = {
    TEMPLATE_COLUMNS: TEMPLATE_COLUMNS,
    REVIEW: REVIEW,
    parseAmount: parseAmount,
    parseUSDate: parseUSDate,
    fmtUSDate: fmtUSDate,
    addDays: addDays,
    parseInvoiceText: parseInvoiceText,
    buildGLReference: buildGLReference,
    assembleRow: assembleRow,
    processInvoices: processInvoices,
    memoLines: memoLines,
  };

  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.AmeriCore = api;
})(typeof self !== 'undefined' ? self : this);
