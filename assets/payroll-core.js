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

  /* ==================================================================
     Paychex "Payroll Details" report parser
     Reads the text extracted from a Paychex Payroll Details PDF (or a
     pasted copy of it) and returns a model {settings, employees,
     contractors, employer}. Best-effort: always review in the grid.
     ================================================================== */
  function isNumberLine(s) {
    // 2,080.00  |  26.0000  |  $1,755.13  |  (50.00) — not dates/SSNs
    return /^\(?\$?-?[\d,]+\.\d{2,4}\)?$/.test(String(s).trim());
  }

  function parsePaychexText(text) {
    var raw = String(text).split(/\r?\n/).map(function (s) { return s.trim(); }).filter(function (s) { return s.length; });

    // Stitch the "FED" / "MEDCARE" label that the PDF splits across two lines.
    var lines = [];
    for (var k = 0; k < raw.length; k++) {
      if (raw[k] === "FED" && raw[k + 1] && /^MEDCARE/.test(raw[k + 1])) { lines.push("FED " + raw[k + 1]); k++; }
      else lines.push(raw[k]);
    }

    var employees = [], contractors = [];
    var employer = { socsec: 0, medcare: 0, sui: 0, futa: 0, extras: [] };
    var state = "";
    var flags = [];

    function firstNumberAfter(arr, labelTest, opts) {
      opts = opts || {};
      for (var i = 0; i < arr.length; i++) {
        if (labelTest(arr[i])) {
          var skip = opts.skip || 0;
          for (var j = i + 1; j < arr.length; j++) {
            if (isNumberLine(arr[j])) { if (skip-- > 0) continue; return parseMoney(arr[j]); }
          }
        }
      }
      return null;
    }
    function lastDollarAmount(arr) {
      for (var i = arr.length - 1; i >= 0; i--) {
        if (/^\$[\d,]+\.\d{2}$/.test(arr[i])) return parseMoney(arr[i]);
      }
      return null;
    }

    // Split into "Employee:" blocks (stop each at the next Employee/totals marker).
    var stops = /^(Employee:|Pay Frequency Totals|Company Totals|Total Employees)/;
    var blocks = [];
    for (var i = 0; i < lines.length; i++) {
      if (/^Employee:/.test(lines[i])) {
        var name = lines[i].replace(/^Employee:\s*/, "").trim();
        var body = [];
        for (var j = i + 1; j < lines.length && !stops.test(lines[j]); j++) body.push(lines[j]);
        blocks.push({ name: name, body: body });
      }
    }

    blocks.forEach(function (b) {
      var body = b.body;
      var joined = body.join(" ");
      var is1099 = /1099/.test(joined) && /Compensation/.test(joined) && !/\bRegular\b/.test(joined);
      var net = lastDollarAmount(body);
      if (is1099) {
        var comp = net;
        if (comp == null) comp = firstNumberAfter(body, function (s) { return /Compensation/.test(s); }, { skip: 1 });
        contractors.push({ name: b.name, comp: comp || 0 });
      } else {
        var fit = firstNumberAfter(body, function (s) { return s === "FED FIT"; }) || 0;
        var socsec = firstNumberAfter(body, function (s) { return s === "FED SOCSEC"; }) || 0;
        var medcare = firstNumberAfter(body, function (s) { return s === "FED MEDCARE"; }) || 0;
        // gross = 3rd number after the "Regular" (Hours, Rate, Amount)
        var gross = firstNumberAfter(body, function (s) { return s === "Regular"; }, { skip: 2 });
        if (gross == null) gross = round2(fit + socsec + medcare + (net || 0));
        employees.push({ name: b.name, gross: gross, fit: fit, socsec: socsec, medcare: medcare, net: net || 0 });
      }
    });

    // Employer taxes — prefer "Company Totals", else "Pay Frequency Totals".
    function totalsSlice(marker) {
      var start = -1;
      for (var i = 0; i < lines.length; i++) { if (lines[i].indexOf(marker) === 0) { start = i; break; } }
      if (start < 0) return null;
      var out = [];
      for (var j = start + 1; j < lines.length && !/^Total Employees/.test(lines[j]); j++) out.push(lines[j]);
      return out;
    }
    var totals = totalsSlice("Company Totals") || totalsSlice("Pay Frequency Totals");
    if (totals) {
      employer.socsec = firstNumberAfter(totals, function (s) { return s === "FED SOCSEC-ER"; }) || 0;
      employer.medcare = firstNumberAfter(totals, function (s) { return s === "FED MEDCARE-ER"; }) || 0;
      var futa = firstNumberAfter(totals, function (s) { return /^FED FUTA-ER$/.test(s); });
      employer.futa = futa || 0;
      for (var t = 0; t < totals.length; t++) {
        var m = /^([A-Z]{2}) SUI-ER$/.exec(totals[t]);
        if (m) { state = m[1]; employer.sui = firstNumberAfter(totals.slice(t), function (s) { return s === totals[t]; }) || 0; break; }
      }
    } else {
      flags.push("Could not find a Company Totals / Pay Frequency Totals section for employer taxes — enter them manually.");
    }

    if (!employees.length && !contractors.length) {
      flags.push("No employees or contractors were found in this file. If it is a scanned PDF, the text could not be read — enter rows manually.");
    }

    return {
      settings: { klass: DEFAULT_CLASS, location: "", state: state },
      employees: employees, contractors: contractors, employer: employer, flags: flags
    };
  }

  /* ==================================================================
     JE template — learn the output column layout & CLASS/LOCATION
     defaults from a user-supplied CSV/rows. Fall back to RightTool.
     ================================================================== */
  var STD_COLUMNS = ['ACCOUNT', 'DEBITS', 'CREDITS', 'DESCRIPTION', 'NAME', 'LOCATION', 'CLASS'];

  // rows = array-of-arrays (from parseCSV / a sheet). Returns a template descriptor.
  function parseTemplate(rows) {
    var tmpl = { columns: STD_COLUMNS.slice(), trailingEmpty: false, defaults: {}, source: "standard" };
    if (!rows || !rows.length) return tmpl;
    // header = first row that contains ACCOUNT (case-insensitive)
    var hIdx = -1;
    for (var r = 0; r < rows.length && r < 15; r++) {
      if (rows[r].some(function (c) { return String(c).trim().toUpperCase() === "ACCOUNT"; })) { hIdx = r; break; }
    }
    if (hIdx < 0) return tmpl; // no recognizable header → keep standard
    var header = rows[hIdx].map(function (c) { return String(c).trim(); });
    // trailing empty column? (RightTool export ends with an extra "")
    tmpl.trailingEmpty = header.length > 0 && header[header.length - 1] === "";
    tmpl.columns = header.filter(function (c) { return c !== ""; });
    tmpl.source = "uploaded";
    // learn CLASS / LOCATION defaults from the first data row that has them
    var up = tmpl.columns.map(function (c) { return c.toUpperCase(); });
    var ci = up.indexOf("CLASS"), li = up.indexOf("LOCATION");
    for (var d = hIdx + 1; d < rows.length; d++) {
      var row = rows[d];
      if (!row.some(function (c) { return String(c).trim() !== ""; })) continue;
      if (ci >= 0 && String(row[ci] || "").trim() && tmpl.defaults.klass == null) tmpl.defaults.klass = String(row[ci]).trim();
      if (li >= 0 && String(row[li] || "").trim() && tmpl.defaults.location == null) tmpl.defaults.location = String(row[li]).trim();
      if (tmpl.defaults.klass != null) break;
    }
    return tmpl;
  }

  // Map one JE line object to a template column name.
  function lineValueForColumn(l, colUpper) {
    switch (colUpper) {
      case "ACCOUNT": return l.account;
      case "DEBITS": case "DEBIT": return l.debit != null ? formatMoney(l.debit) : "";
      case "CREDITS": case "CREDIT": return l.credit != null ? formatMoney(l.credit) : "";
      case "DESCRIPTION": case "MEMO": case "DESC": return l.description;
      case "NAME": case "ENTITY": return l.name;
      case "LOCATION": return l.location || "";
      case "CLASS": return l.klass;
      default: return "";
    }
  }

  function toCSVWithTemplate(lines, tmpl) {
    tmpl = tmpl || parseTemplate(null);
    var cols = tmpl.columns.slice();
    var headerCells = cols.slice();
    if (tmpl.trailingEmpty) headerCells.push("");
    var out = [headerCells.map(csvField).join(',')];
    lines.forEach(function (l) {
      var cells = cols.map(function (c) { return lineValueForColumn(l, c.toUpperCase()); });
      if (tmpl.trailingEmpty) cells.push("");
      out.push(cells.map(csvField).join(','));
    });
    return out.join("\r\n") + "\r\n";
  }

  var api = {
    DEFAULT_CLASS: DEFAULT_CLASS, STD_COLUMNS: STD_COLUMNS,
    parseMoney: parseMoney, formatMoney: formatMoney, round2: round2,
    buildJournal: buildJournal, computeTotals: computeTotals,
    toCSV: toCSV, toTSV: toTSV, parseCSV: parseCSV, linesFromCSV: linesFromCSV,
    parseEmployeesPaste: parseEmployeesPaste, parseContractorsPaste: parseContractorsPaste,
    parsePaychexText: parsePaychexText, parseTemplate: parseTemplate, toCSVWithTemplate: toCSVWithTemplate
  };

  if (typeof module !== "undefined" && module.exports) module.exports = api;
  root.PayrollJE = api;
})(typeof window !== "undefined" ? window : this);
