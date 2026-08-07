/*
 * cardinal-core.js — Cardinal Health bills → QBO Import core logic.
 *
 * DOM-free and I/O-free so the exact same functions run in the browser
 * (vendored pdf.js + SheetJS) and under Node for unit tests.
 *
 * Pipeline (mirrors the GATP "Cardinal bills" SOP):
 *   1. parseInvoiceText(text)  — pull fields out of one Cardinal invoice's text layer
 *   2. buildGLIndex(matrix)    — index the General Ledger by Ship-To number
 *   3. assembleRows(invoices, glIndex, opts) — join the two into import rows
 *
 * The import template columns (from "bills prompt.xlsx") are, in order:
 *   vendor name | mailing address | bill date | due date | bill no |
 *   category | description | amount | class | memo
 */
(function (root) {
  'use strict';

  var REVIEW = '[REVIEW NEEDED]';

  // ----------------------------------------------------------------------- //
  //  Small helpers
  // ----------------------------------------------------------------------- //

  function clean(s) {
    return String(s == null ? '' : s).replace(/[ \t]+/g, ' ').trim();
  }

  // Parse a US "MM/DD/YYYY" (or M/D/YY) date to a normalised "MM/DD/YYYY".
  function normDate(s) {
    if (!s) return '';
    var m = String(s).trim().match(/(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
    if (!m) return String(s).trim();
    var mo = m[1], da = m[2], yr = m[3];
    if (yr.length === 2) yr = '20' + yr;
    return pad2(mo) + '/' + pad2(da) + '/' + yr;
  }
  function pad2(n) { n = String(parseInt(n, 10)); return n.length < 2 ? '0' + n : n; }

  // Parse a currency string like "12,172.62" or "0.00 " → Number.
  function parseAmount(raw) {
    if (raw === null || raw === undefined) return NaN;
    var s = String(raw).replace(/[$,\s]/g, '');
    if (s === '') return NaN;
    var n = Number(s);
    return isNaN(n) ? NaN : n;
  }

  // ----------------------------------------------------------------------- //
  //  1) Invoice parsing
  // ----------------------------------------------------------------------- //
  //
  // `text` is the extracted text layer of a single Cardinal invoice page
  // (from pdf.js in the browser, or a fixture in tests). Field labels are
  // stable across Cardinal invoices; only their reading order wobbles a
  // little, so every pattern is whitespace-tolerant.

  function parseInvoiceText(text, fileName) {
    var t = String(text || '').replace(/\r/g, '');
    var flat = t.replace(/\n/g, ' ');            // single-line view for label/value pairs
    var out = {
      fileName: fileName || '',
      invoiceNo: '',
      invoiceDate: '',
      dueDate: '',
      amount: NaN,
      shipTo: '',
      shipToName: '',
      shipToAddress: '',
      cardinalEntity: '',
      warnings: [],
    };

    // -- Invoice number: the "INVOICE" field (not "INVOICE DATE") --
    var mInv = flat.match(/\bINVOICE\b(?!\s+DATE)\s*[:#]?\s*(\d{6,})/i);
    if (!mInv) mInv = flat.match(/INVOICE\s+DATE\s+[\d/]+\s+INVOICE\s+(\d{6,})/i);
    out.invoiceNo = mInv ? mInv[1] : '';

    // -- Invoice date --
    var mDate = flat.match(/INVOICE\s+DATE\s+(\d{1,2}\/\d{1,2}\/\d{2,4})/i);
    out.invoiceDate = mDate ? normDate(mDate[1]) : '';

    // -- Due date: "Total Due By" (preferred) or "Due Date" --
    var mDue = flat.match(/TOTAL\s+DUE\s+BY\s+(\d{1,2}\/\d{1,2}\/\d{2,4})/i) ||
               flat.match(/DUE\s+DATE\s+(\d{1,2}\/\d{1,2}\/\d{2,4})/i);
    out.dueDate = mDue ? normDate(mDue[1]) : '';

    // -- Grand total --
    out.amount = extractGrandTotal(t, flat);

    // -- Cardinal legal entity (vendor confirmation) --
    var mEnt = t.match(/(CARDINAL\s+HEALTH[^\n]*?LLC[^\n]*)/i);
    if (mEnt) out.cardinalEntity = clean(mEnt[1]);

    // -- Vendor mailing (remit-to) address from the REMITTANCE block --
    out.remitAddress = extractRemit(t);

    // -- Ship-To number + name/address block --
    var ship = extractShipTo(t, flat);
    out.shipTo = ship.number;
    out.shipToName = ship.name;
    out.shipToAddress = ship.address;

    // -- Sanity warnings (surfaced, never silently dropped) --
    if (!out.invoiceNo) out.warnings.push('Invoice number not found');
    if (!out.invoiceDate) out.warnings.push('Invoice date not found');
    if (!out.dueDate) out.warnings.push('Due date not found');
    if (isNaN(out.amount)) out.warnings.push('Grand Total not found');
    if (!out.shipTo) out.warnings.push('Ship-To number not found');

    return out;
  }

  // The Grand Total sits in the bottom-right totals box. Grab the first
  // currency value that follows the "GRAND TOTAL" label; fall back to
  // NET AMOUNT if the label/value got separated in the text layer.
  function extractGrandTotal(t, flat) {
    var m = flat.match(/GRAND\s+TOTAL\s*\$?\s*([\d,]+\.\d{2})/i);
    if (m) return parseAmount(m[1]);
    // label and number on different lines
    var idx = t.search(/GRAND\s+TOTAL/i);
    if (idx !== -1) {
      var after = t.slice(idx, idx + 80);
      var m2 = after.match(/([\d,]+\.\d{2})/);
      if (m2) return parseAmount(m2[1]);
    }
    var mNet = flat.match(/NET\s+AMOUNT\s*\$?\s*([\d,]+\.\d{2})/i);
    if (mNet) return parseAmount(mNet[1]);
    return NaN;
  }

  // The vendor's pay-to (mailing) address, from the invoice's REMITTANCE
  // block — e.g. "CARDINAL HEALTH 110, LLC, PO Box 56412, Los Angeles CA
  // 90074-6412". This is the "mailing address" for the bill (whom you pay),
  // as opposed to the ship-to/delivery store address.
  function extractRemit(t) {
    t = String(t || '').replace(/\r/g, '');
    var m = t.match(/REMITTANCE\s*([\s\S]*?)(?:Please\s+remit|SUB\s+TOTAL|FOR\s+SDS|IN\s+THE\s+ABSENCE)/i);
    var blk = m ? m[1] : t;
    var company = (blk.match(/(CARDINAL\s+HEALTH[^\n]*?LLC)/i) || [])[1];
    var po = (blk.match(/P\.?\s*O\.?\s*Box\s*\d+/i) || [])[0];
    var csz = (blk.match(/([A-Za-z .]+?,?\s*[A-Z]{2}\s*\d{5}(?:-\d{4})?)/) || [])[1];
    var parts = [company, po, csz].filter(Boolean).map(clean);
    return parts.join(', ');
  }

  // Cardinal ship-to numbers are 9–11 digit account ids that print right
  // next to the "SHIP TO" label — sometimes before it, sometimes after,
  // and (depending on the PDF text layer) either inline or stacked. Work on
  // the flattened text so reading order doesn't matter. The name + address
  // block runs from "SHIP TO" up to "GLN".
  function extractShipTo(t, flat) {
    flat = flat || t.replace(/\n/g, ' ');
    var number = '';
    // Prefer the number that FOLLOWS the "SHIP TO" label.
    var mAfter = flat.match(/SHIP\s*TO\s+(\d{9,11})\b/i);
    if (mAfter) {
      number = mAfter[1];
    } else {
      // Otherwise the nearest number that PRECEDES the label — but never the
      // bill-to id that can sit just before it (e.g. "BILL TO 350... SHIP TO").
      var mBefore = flat.match(/(?:^|[^\d])(\d{9,11})\s+SHIP\s*TO\b/i);
      if (mBefore && !/BILL\s*TO\s*$/i.test(flat.slice(0, mBefore.index + mBefore[0].indexOf(mBefore[1])))) {
        number = mBefore[1];
      }
    }

    // Name + address block: text between "SHIP TO" and "GLN"
    var name = '', address = '';
    var mBlock = t.match(/SHIP\s*TO\s*\n([\s\S]*?)\n\s*GLN\b/i);
    if (mBlock) {
      var lines = mBlock[1].split('\n')
        .map(function (l) { return clean(l); })
        .filter(function (l) { return l !== ''; });
      // drop a leading pure-number line (the ship-to id inside the block)
      if (lines.length && /^\d{9,11}$/.test(lines[0])) {
        if (!number) number = lines[0];
        lines = lines.slice(1);
      }
      if (lines.length) {
        name = lines[0];
        address = lines.slice(1).join(', ');
      }
    }
    return { number: number, name: name, address: address };
  }

  // ----------------------------------------------------------------------- //
  //  2) General Ledger index (Ship-To → Class / Category / Vendor)
  // ----------------------------------------------------------------------- //
  //
  // `matrix` is the GL as an array-of-arrays (row 0 = first sheet row).
  // We locate the header row (has "Memo/Description" + "Split"), then walk
  // the Cardinal rows. Each recorded bill spans two lines that share a
  // Ship-To number in the memo:
  //   • the expense line  — Split = the Category/account
  //   • the A/P line       — carries the Class in the Class column
  // We tally both per Ship-To and keep the most common of each.

  function buildGLIndex(matrix) {
    var idx = {};
    if (!matrix || !matrix.length) return idx;

    var header = findGLHeader(matrix);
    if (!header) throw new Error(
      'Could not find the General Ledger header row (expected columns like ' +
      '"Memo/Description", "Split", "Class").');

    var col = header.cols;
    for (var r = header.row + 1; r < matrix.length; r++) {
      var row = matrix[r] || [];
      var name = clean(col.name != null ? row[col.name] : '');
      var memo = String(row[col.memo] != null ? row[col.memo] : '');
      var split = clean(col.split != null ? row[col.split] : '');
      var klass = clean(col.klass != null ? row[col.klass] : '');
      if (!memo) continue;
      // Only consider Cardinal vendor rows (ties the ship-to memo to Cardinal).
      if (name && !/CARDINAL/i.test(name)) continue;

      var st = shipToFromMemo(memo);
      if (!st) continue;

      var e = idx[st] || (idx[st] = {
        shipTo: st, category: counter(), klass: counter(),
        vendor: counter(), name: '', address: '', memoSample: '',
      });

      if (name) e.vendor.add(name);
      if (klass) e.klass.add(klass);
      if (split && !/Accounts\s+Payable|\bA\/P\b/i.test(split)) e.category.add(split);

      // capture a human-readable name/address from the memo once
      if (!e.memoSample) e.memoSample = clean(memo.replace(/\n/g, ' '));
      if (!e.name) {
        var na = nameAddrFromMemo(memo, st);
        if (na.name) e.name = na.name;
        if (na.address) e.address = na.address;
      }
    }

    // collapse counters → best value
    var final = {};
    Object.keys(idx).forEach(function (k) {
      var e = idx[k];
      final[k] = {
        shipTo: e.shipTo,
        category: e.category.best(),
        klass: e.klass.best(),
        vendor: e.vendor.best(),
        name: e.name,
        address: e.address,
        memoSample: e.memoSample,
      };
    });
    return final;
  }

  function findGLHeader(matrix) {
    for (var r = 0; r < Math.min(matrix.length, 40); r++) {
      var row = (matrix[r] || []).map(function (c) { return clean(c).toLowerCase(); });
      var memo = indexOfAny(row, ['memo/description', 'memo', 'description']);
      var split = indexOfAny(row, ['split', 'account']);
      if (memo !== -1 && split !== -1) {
        return {
          row: r,
          cols: {
            memo: memo,
            split: split,
            klass: indexOfAny(row, ['class']),
            name: indexOfAny(row, ['name', 'vendor', 'payee']),
            date: indexOfAny(row, ['date']),
            num: indexOfAny(row, ['num', 'no']),
          },
        };
      }
    }
    return null;
  }

  function indexOfAny(row, cands) {
    for (var i = 0; i < cands.length; i++) {
      var j = row.indexOf(cands[i]);
      if (j !== -1) return j;
    }
    // partial contains
    for (var c = 0; c < cands.length; c++) {
      for (var k = 0; k < row.length; k++) {
        if (row[k] && row[k].indexOf(cands[c]) !== -1) return k;
      }
    }
    return -1;
  }

  // The ship-to number is the leading 9–11 digit run of a Cardinal memo,
  // e.g. "2150438345SHIP TO..." or "2150426242 WALGREENS 15312 340B ...".
  function shipToFromMemo(memo) {
    var m = String(memo).match(/(\d{9,11})/);
    return m ? m[1] : '';
  }

  function nameAddrFromMemo(memo, st) {
    var lines = String(memo).split('\n')
      .map(function (l) { return clean(l); })
      .filter(function (l) { return l !== ''; });
    // first line often starts with the ship-to number and/or "SHIP TO"
    if (lines.length) {
      lines[0] = lines[0].replace(new RegExp('^' + st + '\\s*'), '')
                         .replace(/^SHIP\s*TO\s*/i, '').trim();
      if (lines[0] === '') lines = lines.slice(1);
    }
    var name = lines[0] || '';
    var address = lines.slice(1).join(', ');
    return { name: name, address: address };
  }

  function counter() {
    var map = {};
    return {
      add: function (v) { if (v == null || v === '') return; map[v] = (map[v] || 0) + 1; },
      best: function () {
        var bk = '', bn = -1;
        Object.keys(map).forEach(function (k) { if (map[k] > bn) { bn = map[k]; bk = k; } });
        return bk;
      },
    };
  }

  // ----------------------------------------------------------------------- //
  //  3) Assemble import rows
  // ----------------------------------------------------------------------- //
  //
  // opts: { vendorName } — default vendor label when GL doesn't supply one.
  // Returns { rows, summary } where each row carries both the template
  // fields and review flags for the UI.

  function assembleRows(invoices, glIndex, opts) {
    opts = opts || {};
    var defVendor = clean(opts.vendorName) || 'CARDINAL HEALTH';
    var rows = invoices.map(function (inv) {
      var gl = inv.shipTo ? glIndex[inv.shipTo] : null;
      var matched = !!gl;

      var vendor = (gl && gl.vendor) || defVendor;
      var category = (gl && gl.category) || REVIEW;
      var klass = (gl && gl.klass) || REVIEW;

      // Description = the store name; prefer the invoice's, fall back to GL.
      var description = inv.shipToName || (gl && gl.name) || '';
      // Mailing address = the vendor's pay-to (remit) address from the bill;
      // fall back to the ship-to/GL address only if the remit block is missing.
      var mailing = inv.remitAddress || inv.shipToAddress || (gl && gl.address) || '';
      // Memo = the ship-to reference, matching how the GL records it.
      var memo = (inv.shipTo ? inv.shipTo + ' ' : '') + (inv.shipToName || (gl && gl.name) || '');
      memo = clean(memo);

      var reviewFields = [];
      if (!matched) reviewFields.push('Ship-To not found in GL');
      inv.warnings.forEach(function (w) { reviewFields.push(w); });
      if (category === REVIEW) reviewFields.push('Category');
      if (klass === REVIEW) reviewFields.push('Class');

      return {
        // template columns
        vendorName: vendor,
        mailingAddress: mailing,
        billDate: inv.invoiceDate,
        dueDate: inv.dueDate,
        billNo: inv.invoiceNo,
        category: category,
        description: description,
        amount: isNaN(inv.amount) ? '' : inv.amount,
        klass: klass,
        memo: memo,
        // meta for the UI / summary
        shipTo: inv.shipTo,
        matched: matched,
        review: reviewFields,
        fileName: inv.fileName,
      };
    });

    var summary = {
      total: rows.length,
      matched: rows.filter(function (r) { return r.matched && r.review.length === 0; }).length,
      needReview: rows.filter(function (r) { return r.review.length > 0; }).length,
      unmatched: rows.filter(function (r) { return !r.matched; }).length,
      amount: rows.reduce(function (a, r) { return a + (typeof r.amount === 'number' ? r.amount : 0); }, 0),
    };

    return { rows: rows, summary: summary };
  }

  // ----------------------------------------------------------------------- //
  //  CSV export (same 10 template columns, in order)
  // ----------------------------------------------------------------------- //

  var CSV_HEADERS = [
    'vendor name', 'mailing address', 'bill date', 'due date', 'bill no',
    'category', 'description', 'amount', 'class', 'memo',
  ];

  function csvCell(v) {
    var s = v == null ? '' : String(v);
    if (/[",\n\r]/.test(s)) s = '"' + s.replace(/"/g, '""') + '"';
    return s;
  }

  function toCSV(rows) {
    var lines = [CSV_HEADERS.map(csvCell).join(',')];
    (rows || []).forEach(function (r) {
      lines.push([
        r.vendorName, r.mailingAddress, r.billDate, r.dueDate, r.billNo,
        r.category, r.description,
        (typeof r.amount === 'number' ? r.amount.toFixed(2) : r.amount),
        r.klass, r.memo,
      ].map(csvCell).join(','));
    });
    return lines.join('\r\n');
  }

  var api = {
    REVIEW: REVIEW,
    CSV_HEADERS: CSV_HEADERS,
    parseAmount: parseAmount,
    normDate: normDate,
    parseInvoiceText: parseInvoiceText,
    buildGLIndex: buildGLIndex,
    shipToFromMemo: shipToFromMemo,
    assembleRows: assembleRows,
    toCSV: toCSV,
  };

  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.CardinalCore = api;
})(typeof self !== 'undefined' ? self : this);
