/* =====================================================================
   Payroll Journal Entry → QBO (RightTool import) — core logic
   DOM-free, unit-testable. Implements the GATP Payroll JE SOP exactly.

   Output columns (RightTool import order):
     ACCOUNT | DEBITS | CREDITS | DESCRIPTION | NAME | LOCATION | CLASS
   ===================================================================== */
(function (root) {
  "use strict";

  var DEFAULT_CLASS = "Consolidated:Non 340B";

  /* ---- money helpers -------------------------------------------------- */

  // Parse "$2,080.00", "2080", "(50.00)", "" → Number (0 for blank/invalid)
  function parseMoney(v) {
    if (v == null) return 0;
    if (typeof v === "number") return isFinite(v) ? v : 0;
    var s = String(v).trim();
    if (!s) return 0;
    var neg = /^\(.*\)$/.test(s);
    s = s.replace(/[()]/g, "").replace(/[$,\s]/g, "");
    if (s === "" || s === "-") return 0;
    var n = parseFloat(s);
    if (!isFinite(n)) return 0;
    return neg ? -n : n;
  }

  // Number → "$2,080.00" (RightTool amount format). Blank string for null.
  function formatMoney(n) {
    if (n == null || n === "" ) return "";
    var num = typeof n === "number" ? n : parseMoney(n);
    var neg = num < 0;
    num = Math.abs(num);
    var s = num.toFixed(2);
    var parts = s.split(".");
    parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ",");
    return (neg ? "-$" : "$") + parts[0] + "." + parts[1];
  }

  function round2(n) { return Math.round((n + Number.EPSILON) * 100) / 100; }

  /* ---- employer-tax account map (exact per SOP §4) -------------------- */
  // NOTE the deliberate asymmetry from the worked reference:
  //   SOCSEC / MEDCARE employer EXPENSE accounts have NO "-ER" suffix,
  //   the SUI employer EXPENSE account DOES ("<ST> SUI-ER").
  function employerTaxAccounts(key, state) {
    var st = (state || "").trim().toUpperCase();
    switch (key) {
      case "socsec":
        return { expense: "Payroll Expenses:Payroll Taxes:FED SOCSEC",
                 payable: "Payroll Payable:FED SOCSEC-ER", desc: "FED SOCSEC-ER" };
      case "medcare":
        return { expense: "Payroll Expenses:Payroll Taxes:FED MEDCARE",
                 payable: "Payroll Payable:FED MEDCARE-ER", desc: "FED MEDCARE-ER" };
      case "sui":
        return { expense: "Payroll Expenses:Payroll Taxes:" + st + " SUI-ER",
                 payable: "Payroll Payable:" + st + " SUI-ER", desc: st + " SUI-ER" };
      case "futa":
        return { expense: "Payroll Expenses:Payroll Taxes:FED FUTA",
                 payable: "Payroll Payable:FED FUTA-ER", desc: "FED FUTA-ER" };
      default:
        return null;
    }
  }

  /* ---- line factory --------------------------------------------------- */
  function line(account, debit, credit, description, name, opts) {
    return {
      account: account,
      debit: debit == null ? null : round2(debit),
      credit: credit == null ? null : round2(credit),
      description: description || "",
      name: name || "",
      location: (opts && opts.location) || "",
      klass: (opts && opts.klass != null) ? opts.klass : DEFAULT_CLASS,
      _group: opts && opts._group
    };
  }

  /* ---- main builder --------------------------------------------------- */
  /*
    model = {
      settings: { klass, location, state },
      employees:   [ { name, gross, fit, socsec, medcare, net,
                        extras:[{account,description,amount}] } ],
      contractors: [ { name, comp } ],
      employer:    { socsec, medcare, sui, futa, extras:[{expense,payable,description,amount}] }
    }
    Returns { lines, totals, flags }
  */
  function buildJournal(model) {
    model = model || {};
    var settings = model.settings || {};
    var klass = settings.klass != null && settings.klass !== "" ? settings.klass : DEFAULT_CLASS;
    var location = settings.location || "";
    var state = settings.state || "";
    var opts = { klass: klass, location: location };

    var lines = [];
    var flags = [];

    /* ---- W-2 employees ---- */
    (model.employees || []).forEach(function (e, idx) {
      var name = (e.name || "").trim();
      var gross = parseMoney(e.gross);
      var fit = parseMoney(e.fit);
      var socsec = parseMoney(e.socsec);
      var medcare = parseMoney(e.medcare);
      var net = parseMoney(e.net);
      var extras = (e.extras || []).map(function (x) {
        return { account: (x.account || "").trim(), description: (x.description || "").trim(), amount: parseMoney(x.amount) };
      }).filter(function (x) { return x.amount !== 0 && x.account; });

      if (!name) flags.push("Employee row " + (idx + 1) + " has no NAME.");
      if (gross <= 0) flags.push("Employee \"" + (name || "row " + (idx + 1)) + "\" has no gross wages.");

      var g = Object.assign({}, opts, { _group: "emp:" + idx });
      lines.push(line("Payroll Expenses:Payroll wages", gross, null, "Regular", name, g));
      if (fit > 0) lines.push(line("Payroll Payable:FED FIT", null, fit, "FED FIT", name, g));
      if (socsec > 0) lines.push(line("Payroll Payable:FED SOCSEC", null, socsec, "FED SOCSEC", name, g));
      if (medcare > 0) lines.push(line("Payroll Payable:FED MEDCARE", null, medcare, "FED MEDCARE", name, g));
      extras.forEach(function (x) {
        lines.push(line(x.account, null, x.amount, x.description || x.account, name, g));
      });
      lines.push(line("Payroll Payable", null, net, "Payable", name, g));

      // per-employee self-balance: gross = withheld + net
      var withheld = fit + socsec + medcare + extras.reduce(function (a, x) { return a + x.amount; }, 0);
      var diff = round2(gross - (withheld + net));
      if (Math.abs(diff) >= 0.005) {
        flags.push("Employee \"" + (name || "row " + (idx + 1)) + "\" does not self-balance: gross " +
          formatMoney(gross) + " vs withheld+net " + formatMoney(withheld + net) +
          " (off by " + formatMoney(diff) + ").");
      }
    });

    /* ---- 1099 contractors ---- */
    (model.contractors || []).forEach(function (c, idx) {
      var name = (c.name || "").trim();
      var comp = parseMoney(c.comp);
      if (!name) flags.push("Contractor row " + (idx + 1) + " has no NAME.");
      if (comp <= 0) flags.push("Contractor \"" + (name || "row " + (idx + 1)) + "\" has no compensation.");
      var g = Object.assign({}, opts, { _group: "con:" + idx });
      lines.push(line("Payroll Expenses:1099 Compensation", comp, null, "1099 Compensation", name, g));
      lines.push(line("Payroll Payable", null, comp, "Payable", name, g));
    });

    /* ---- employer taxes (company level, entered once, NAME blank) ---- */
    var emp = model.employer || {};
    var er = Object.assign({}, opts, { _group: "er" });
    function pushEmployer(key, amount) {
      amount = parseMoney(amount);
      if (amount <= 0) return;
      var acc = employerTaxAccounts(key, state);
      if (key === "sui" && !state) {
        flags.push("State SUI-ER has an amount but no state code — account will read \" SUI-ER\". Set the state.");
      }
      lines.push(line(acc.expense, amount, null, acc.desc, "", er));
      lines.push(line(acc.payable, null, amount, acc.desc, "", er));
    }
    pushEmployer("socsec", emp.socsec);
    pushEmployer("medcare", emp.medcare);
    pushEmployer("sui", emp.sui);
    pushEmployer("futa", emp.futa);
    (emp.extras || []).forEach(function (x) {
      var amount = parseMoney(x.amount);
      var expense = (x.expense || "").trim();
      var payable = (x.payable || "").trim();
      var desc = (x.description || "").trim();
      if (amount <= 0) return;
      if (!expense || !payable) { flags.push("Custom employer tax \"" + (desc || "?") + "\" needs both expense and payable accounts."); return; }
      lines.push(line(expense, amount, null, desc, "", er));
      lines.push(line(payable, null, amount, desc, "", er));
    });

    var totals = computeTotals(lines);
    if (!totals.balanced) {
      flags.push("Journal does not balance: debits " + formatMoney(totals.debits) +
        " vs credits " + formatMoney(totals.credits) + " (off by " + formatMoney(totals.diff) + ").");
    }

    return { lines: lines, totals: totals, flags: flags };
  }

  function computeTotals(lines) {
    var debits = 0, credits = 0, payable = 0;
    lines.forEach(function (l) {
      if (l.debit) debits += l.debit;
      if (l.credit) credits += l.credit;
      if (l.credit && /^Payroll Payable\b/.test(l.account)) payable += l.credit;
    });
    debits = round2(debits); credits = round2(credits); payable = round2(payable);
    var diff = round2(debits - credits);
    return { debits: debits, credits: credits, payable: payable, diff: diff,
             balanced: Math.abs(diff) < 0.005, count: lines.length };
  }

  /* ---- CSV export (RightTool format) --------------------------------- */
  function csvField(v) { return '"' + String(v == null ? "" : v).replace(/"/g, '""') + '"'; }

  function toCSV(lines) {
    var out = [];
    // header — mirrors the RightTool export exactly, incl. trailing empty column
    out.push(['ACCOUNT','DEBITS','CREDITS','DESCRIPTION','NAME','LOCATION','CLASS',''].map(csvField).join(','));
    lines.forEach(function (l) {
      out.push([
        l.account,
        l.debit != null ? formatMoney(l.debit) : "",
        l.credit != null ? formatMoney(l.credit) : "",
        l.description,
        l.name,
        l.location || "",
        l.klass,
        ""
      ].map(csvField).join(','));
    });
    return out.join("\r\n") + "\r\n";
  }

  // Tab-separated (for paste into a grid / RightTool bulk box) — no header option
  function toTSV(lines, withHeader) {
    var out = [];
    if (withHeader) out.push(['ACCOUNT','DEBITS','CREDITS','DESCRIPTION','NAME','LOCATION','CLASS'].join("\t"));
    lines.forEach(function (l) {
      out.push([
        l.account,
        l.debit != null ? formatMoney(l.debit) : "",
        l.credit != null ? formatMoney(l.credit) : "",
        l.description, l.name, l.location || "", l.klass
      ].join("\t"));
    });
    return out.join("\n");
  }

  /* ---- CSV import (read an existing RightTool export back) ------------ */
  function parseCSV(text) {
    var rows = [], row = [], field = "", i = 0, inQ = false, c;
    text = String(text).replace(/^﻿/, "");
    while (i < text.length) {
      c = text[i];
      if (inQ) {
        if (c === '"') {
          if (text[i + 1] === '"') { field += '"'; i += 2; continue; }
          inQ = false; i++; continue;
        }
        field += c; i++; continue;
      }
      if (c === '"') { inQ = true; i++; continue; }
      if (c === ',') { row.push(field); field = ""; i++; continue; }
      if (c === '\r') { i++; continue; }
      if (c === '\n') { row.push(field); rows.push(row); row = []; field = ""; i++; continue; }
      field += c; i++;
    }
    if (field.length || row.length) { row.push(field); rows.push(row); }
    return rows.filter(function (r) { return r.some(function (x) { return String(x).trim() !== ""; }); });
  }

  // Turn a RightTool-format CSV back into { lines } for review / re-validation.
  function linesFromCSV(text) {
    var rows = parseCSV(text);
    if (!rows.length) return [];
    var header = rows[0].map(function (h) { return String(h).trim().toUpperCase(); });
    var idx = {
      account: header.indexOf("ACCOUNT"), debit: header.indexOf("DEBITS"), credit: header.indexOf("CREDITS"),
      description: header.indexOf("DESCRIPTION"), name: header.indexOf("NAME"),
      location: header.indexOf("LOCATION"), klass: header.indexOf("CLASS")
    };
    var start = idx.account >= 0 ? 1 : 0;
    if (idx.account < 0) { idx = { account: 0, debit: 1, credit: 2, description: 3, name: 4, location: 5, klass: 6 }; }
    var out = [];
    for (var r = start; r < rows.length; r++) {
      var row = rows[r];
      var acc = (row[idx.account] || "").trim();
      if (!acc) continue;
      var d = parseMoney(row[idx.debit]);
      var cr = parseMoney(row[idx.credit]);
      out.push(line(acc, d ? d : null, cr ? cr : null,
        (row[idx.description] || "").trim(), (row[idx.name] || "").trim(),
        { location: (row[idx.location] || "").trim(), klass: (row[idx.klass] || "").trim() || DEFAULT_CLASS }));
    }
    return out;
  }

  /* ---- bulk paste parsing (spreadsheet rows) ------------------------- */
  // A cell is "money" if it holds only digits/$/(),.- and at least one digit.
  function isMoneyCell(c) { return /\d/.test(c) && /^[\s$()\-\d,.]+$/.test(c); }

  // Collapse thousand-separator commas ("2,501" -> "2501") so a remaining
  // comma can be treated as a field delimiter.
  function collapseGroups(ln) {
    var prev;
    do { prev = ln; ln = ln.replace(/(\d),(\d{3})(?=\D|$)/g, "$1$2"); } while (ln !== prev);
    return ln;
  }

  // Split a pasted block into rows of cells (tab first — safest — else comma, else 2+ spaces).
  function splitPasted(text) {
    return String(text).split(/\r?\n/).map(function (ln) { return ln.trim(); })
      .filter(Boolean).map(function (ln) {
        if (ln.indexOf("\t") >= 0) return ln.split("\t").map(function (c) { return c.trim(); });
        var g = collapseGroups(ln);
        if (g.indexOf(",") >= 0) return g.split(",").map(function (c) { return c.trim(); });
        return g.split(/\s{2,}/).map(function (c) { return c.trim(); });
      });
  }

  // Split each row's cells into { name, nums } — names carry no digits in payroll.
  function nameAndNums(cells) {
    var nums = [], parts = [];
    cells.forEach(function (c) { if (isMoneyCell(c)) nums.push(parseMoney(c)); else if (c) parts.push(c); });
    return { name: parts.join(" ").replace(/\s+,/g, ",").trim(), nums: nums };
  }

  // Employees: Name, Gross, [FIT], [SOCSEC], [MEDCARE], Net
  function parseEmployeesPaste(text) {
    return splitPasted(text).map(function (cells) {
      var r = nameAndNums(cells), nums = r.nums;
      var gross = nums.length ? nums[0] : 0;
      var net = nums.length > 1 ? nums[nums.length - 1] : 0;
      var mid = nums.slice(1, -1);
      return { name: r.name, gross: gross, fit: mid[0] || 0, socsec: mid[1] || 0, medcare: mid[2] || 0, net: net };
    }).filter(function (e) { return e.name; });
  }

  // Contractors: Name, Comp
  function parseContractorsPaste(text) {
    return splitPasted(text).map(function (cells) {
      var r = nameAndNums(cells);
      return { name: r.name, comp: r.nums.length ? r.nums[r.nums.length - 1] : 0 };
    }).filter(function (c) { return c.name; });
  }

  /* ---- known-good example: Trinity 7/21/2026 run --------------------- */
  function exampleModel() {
    return {
      settings: { klass: DEFAULT_CLASS, location: "", state: "NV" },
      employees: [
        { name: "Bayabo Pagaduan, Maria C", gross: 2080.00, fit: 165.75, socsec: 128.96, medcare: 30.16, net: 1755.13 },
        { name: "Bernabe, Zorah C",         gross: 5300.00, fit: 988.69, socsec: 328.60, medcare: 76.85, net: 3905.86 },
        { name: "Arianne Joy De Ocampo",    gross: 1444.00, fit: 0,      socsec: 89.53,  medcare: 20.94, net: 1333.53 }
      ],
      contractors: [
        { name: "David Martinez",   comp: 2501.50 },
        { name: "Sosa, Marybeth R", comp: 1280.00 },
        { name: "HC Consultants LLC", comp: 9230.00 },
        { name: "Rongomas, Laura",  comp: 4875.00 }
      ],
      employer: { socsec: 547.09, medcare: 127.95, sui: 42.29, futa: 0, extras: [] }
    };
  }

  var api = {
    DEFAULT_CLASS: DEFAULT_CLASS,
    parseMoney: parseMoney, formatMoney: formatMoney, round2: round2,
    buildJournal: buildJournal, computeTotals: computeTotals,
    toCSV: toCSV, toTSV: toTSV, parseCSV: parseCSV, linesFromCSV: linesFromCSV,
    parseEmployeesPaste: parseEmployeesPaste, parseContractorsPaste: parseContractorsPaste,
    exampleModel: exampleModel
  };

  if (typeof module !== "undefined" && module.exports) module.exports = api;
  root.PayrollJE = api;
})(typeof window !== "undefined" ? window : this);
