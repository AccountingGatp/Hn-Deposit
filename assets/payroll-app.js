/* =====================================================================
   Payroll JE → QBO — UI controller
   Workflow: upload Paychex report -> upload JE template -> review grids
             -> build & validate -> export in the template's format.
   ===================================================================== */
(function () {
  "use strict";
  var P = window.PayrollJE;
  var $ = function (id) { return document.getElementById(id); };
  var money = P.formatMoney, parseMoney = P.parseMoney;

  var templateDescriptor = null; // set when a template is uploaded

  /* ---------- tiny DOM helper ---------- */
  function el(tag, attrs, kids) {
    var n = document.createElement(tag);
    if (attrs) Object.keys(attrs).forEach(function (k) {
      if (k === "class") n.className = attrs[k];
      else if (k === "text") n.textContent = attrs[k];
      else n.setAttribute(k, attrs[k]);
    });
    (kids || []).forEach(function (c) { n.appendChild(c); });
    return n;
  }
  function moneyInput(val) {
    var i = el("input", { type: "text", inputmode: "decimal", class: "cell-num", placeholder: "0.00" });
    if (val != null && val !== 0 && val !== "") i.value = money(val);
    i.addEventListener("blur", function () { var n = parseMoney(i.value); i.value = n ? money(n) : ""; recheckRow(i); });
    return i;
  }
  function textInput(val, ph) {
    var i = el("input", { type: "text", class: "cell-text", placeholder: ph || "" });
    if (val) i.value = val;
    return i;
  }

  /* ---------- employee / contractor rows ---------- */
  function addEmpRow(data) {
    data = data || {};
    var tr = el("tr");
    var name = textInput(data.name, "Name as in QBO");
    var gross = moneyInput(data.gross), fit = moneyInput(data.fit),
        soc = moneyInput(data.socsec), med = moneyInput(data.medcare), net = moneyInput(data.net);
    var chk = el("td", { class: "n check-cell" });
    var del = el("button", { class: "rowdel", title: "Remove", text: "✕" });
    del.addEventListener("click", function () { tr.remove(); });
    [name, gross, fit, soc, med, net].forEach(function (inp, i) {
      tr.appendChild(el("td", { class: i === 0 ? "" : "n" }, [inp]));
    });
    tr.appendChild(chk);
    tr.appendChild(el("td", { class: "n" }, [del]));
    tr._fields = { name: name, gross: gross, fit: fit, socsec: soc, medcare: med, net: net, chk: chk };
    $("empBody").appendChild(tr);
    recheckRow(gross);
    return tr;
  }
  function recheckRow(anyInput) {
    var tr = anyInput.closest && anyInput.closest("tr");
    if (!tr || !tr._fields || !tr._fields.chk) return;
    var f = tr._fields;
    var g = parseMoney(f.gross.value), sum = parseMoney(f.fit.value) + parseMoney(f.socsec.value) +
            parseMoney(f.medcare.value) + parseMoney(f.net.value);
    var diff = P.round2(g - sum);
    if (!g && !sum) { f.chk.textContent = ""; f.chk.className = "n check-cell"; return; }
    if (Math.abs(diff) < 0.005) { f.chk.textContent = "✓"; f.chk.className = "n check-cell ok"; }
    else { f.chk.textContent = money(diff); f.chk.className = "n check-cell bad"; }
  }
  function addConRow(data) {
    data = data || {};
    var tr = el("tr");
    var name = textInput(data.name, "Name as in QBO");
    var comp = moneyInput(data.comp);
    var del = el("button", { class: "rowdel", title: "Remove", text: "✕" });
    del.addEventListener("click", function () { tr.remove(); });
    tr.appendChild(el("td", {}, [name]));
    tr.appendChild(el("td", { class: "n" }, [comp]));
    tr.appendChild(el("td", { class: "n" }, [del]));
    tr._fields = { name: name, comp: comp };
    $("conBody").appendChild(tr);
    return tr;
  }

  /* ---------- model <-> DOM ---------- */
  function collectModel() {
    var employees = [];
    Array.prototype.forEach.call($("empBody").children, function (tr) {
      var f = tr._fields;
      if (!f.name.value.trim() && !parseMoney(f.gross.value)) return;
      employees.push({ name: f.name.value, gross: parseMoney(f.gross.value), fit: parseMoney(f.fit.value),
        socsec: parseMoney(f.socsec.value), medcare: parseMoney(f.medcare.value), net: parseMoney(f.net.value) });
    });
    var contractors = [];
    Array.prototype.forEach.call($("conBody").children, function (tr) {
      var f = tr._fields;
      if (!f.name.value.trim() && !parseMoney(f.comp.value)) return;
      contractors.push({ name: f.name.value, comp: parseMoney(f.comp.value) });
    });
    return {
      settings: { klass: $("klass").value, location: $("location").value, state: $("state").value },
      employees: employees, contractors: contractors,
      employer: { socsec: parseMoney($("erSocsec").value), medcare: parseMoney($("erMedcare").value),
        sui: parseMoney($("erSui").value), futa: parseMoney($("erFuta").value), extras: [] }
    };
  }
  function loadModel(m, opts) {
    opts = opts || {};
    $("empBody").innerHTML = ""; $("conBody").innerHTML = "";
    var s = m.settings || {};
    if (s.klass != null && s.klass !== "") $("klass").value = s.klass;
    if (s.location != null) $("location").value = s.location || "";
    if (s.state) $("state").value = s.state;
    (m.employees || []).forEach(addEmpRow);
    (m.contractors || []).forEach(addConRow);
    var e = m.employer || {};
    $("erSocsec").value = e.socsec ? money(e.socsec) : "";
    $("erMedcare").value = e.medcare ? money(e.medcare) : "";
    $("erSui").value = e.sui ? money(e.sui) : "";
    $("erFuta").value = e.futa ? money(e.futa) : "";
    if (!(m.employees || []).length && !opts.noBlank) addEmpRow();
    if (!(m.contractors || []).length && !opts.noBlank) addConRow();
    syncSuiLabel();
  }

  /* ---------- read Paychex file (PDF / CSV / XLSX) ---------- */
  function handlePaychex(file) {
    var ext = (file.name.split(".").pop() || "").toLowerCase();
    setStatus("paychexStatus", "Reading " + file.name + " …", "");
    if (ext === "pdf") return readPdfText(file).then(applyPaychexText, function (err) {
      setStatus("paychexStatus", "Could not read the PDF: " + err + ". If it is a scanned image, enter rows manually.", "bad");
    });
    if (ext === "csv") { var r = new FileReader(); r.onload = function () { applyPaychexText(csvToText(r.result)); }; r.readAsText(file); return; }
    if (ext === "xls" || ext === "xlsx") return readSheetRows(file).then(function (rows) {
      applyPaychexText(rows.map(function (row) { return row.join("\n"); }).join("\n"));
    }, function (err) { setStatus("paychexStatus", "Could not read the spreadsheet: " + err, "bad"); });
    setStatus("paychexStatus", "Unsupported file type.", "bad");
  }
  function csvToText(csv) {
    // put each cell on its own line so the Paychex label/number parser can work
    return P.parseCSV(csv).map(function (r) { return r.join("\n"); }).join("\n");
  }
  function applyPaychexText(text) {
    var m = P.parsePaychexText(text);
    loadModel(m, { noBlank: false });
    if (m.settings.klass) $("klass").value = m.settings.klass;
    var n = m.employees.length, c = m.contractors.length;
    var msg = "Extracted <b>" + n + "</b> W-2 employee" + (n === 1 ? "" : "s") +
      " and <b>" + c + "</b> 1099 contractor" + (c === 1 ? "" : "s") + ".";
    if (m.settings.state) msg += " State: <b>" + m.settings.state + "</b>.";
    if (m.employer && (m.employer.socsec || m.employer.medcare || m.employer.sui))
      msg += " Employer taxes loaded from the totals page.";
    msg += " <b>Review the rows below</b> — especially that each NAME matches your QBO name list.";
    var extra = (m.flags || []);
    if (extra.length) msg += "<ul>" + extra.map(function (f) { return "<li>" + escapeHtml(f) + "</li>"; }).join("") + "</ul>";
    setStatus("paychexStatus", msg, (n + c) ? "ok" : "bad");
  }

  function readPdfText(file) {
    return new Promise(function (resolve, reject) {
      if (!window.pdfjsLib) return reject("PDF reader library did not load (offline / blocked CDN).");
      try { pdfjsLib.GlobalWorkerOptions.workerSrc = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js"; } catch (e) {}
      var r = new FileReader();
      r.onload = function () {
        pdfjsLib.getDocument({ data: new Uint8Array(r.result) }).promise.then(function (pdf) {
          var jobs = [];
          for (var p = 1; p <= pdf.numPages; p++) jobs.push(pdf.getPage(p).then(function (pg) { return pg.getTextContent(); }));
          Promise.all(jobs).then(function (contents) {
            var text = contents.map(function (ct) {
              return ct.items.map(function (it) { return (it.str || "").trim(); }).filter(Boolean).join("\n");
            }).join("\n");
            resolve(text);
          }).catch(function (e) { reject(String(e)); });
        }).catch(function (e) { reject(String(e)); });
      };
      r.onerror = function () { reject("file read error"); };
      r.readAsArrayBuffer(file);
    });
  }

  /* ---------- read template (CSV / XLSX) ---------- */
  function handleTemplate(file) {
    var ext = (file.name.split(".").pop() || "").toLowerCase();
    setStatus("templateStatus", "Reading " + file.name + " …", "");
    function apply(rows) {
      templateDescriptor = P.parseTemplate(rows);
      var t = templateDescriptor;
      var msg = "Template columns: <b>" + t.columns.join(" · ") + "</b>.";
      if (t.defaults.klass) { msg += " Default Class: <b>" + escapeHtml(t.defaults.klass) + "</b>."; $("klass").value = t.defaults.klass; }
      if (t.defaults.location) { $("location").value = t.defaults.location; }
      if (t.source !== "uploaded") msg = "No <code>ACCOUNT</code> header found — using the standard RightTool format.";
      setStatus("templateStatus", msg, t.source === "uploaded" ? "ok" : "bad");
    }
    if (ext === "csv") { var r = new FileReader(); r.onload = function () { apply(P.parseCSV(r.result)); }; r.readAsText(file); return; }
    if (ext === "xls" || ext === "xlsx") return readSheetRows(file).then(apply, function (err) {
      setStatus("templateStatus", "Could not read the template: " + err, "bad");
    });
    setStatus("templateStatus", "Unsupported file type.", "bad");
  }

  function readSheetRows(file) {
    return new Promise(function (resolve, reject) {
      if (!window.XLSX) return reject("spreadsheet reader library did not load (offline / blocked CDN).");
      var r = new FileReader();
      r.onload = function () {
        try {
          var wb = XLSX.read(new Uint8Array(r.result), { type: "array" });
          var ws = wb.Sheets[wb.SheetNames[0]];
          var rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: "" });
          resolve(rows.map(function (row) { return row.map(function (c) { return c == null ? "" : String(c); }); }));
        } catch (e) { reject(String(e)); }
      };
      r.onerror = function () { reject("file read error"); };
      r.readAsArrayBuffer(file);
    });
  }

  /* ---------- build + render ---------- */
  var lastLines = null;
  function build() {
    var res = P.buildJournal(collectModel());
    lastLines = res.lines;
    renderTiles(res.totals);
    renderTable(res.lines);
    renderFlags(res.flags);
    $("resultsCard").classList.remove("hidden");
    $("resultsCard").scrollIntoView({ behavior: "smooth", block: "start" });
  }
  function renderFlags(flags) {
    var box = $("flagBox");
    if (!flags.length) { box.className = "err hidden"; box.innerHTML = ""; return; }
    box.className = "flags";
    box.innerHTML = "<b>⚠ " + flags.length + " item(s) to review:</b><ul>" +
      flags.map(function (f) { return "<li>" + escapeHtml(f) + "</li>"; }).join("") + "</ul>";
  }
  function renderTiles(t) {
    var tiles = $("tiles"); tiles.innerHTML = "";
    function tile(k, v, cls) { tiles.appendChild(el("div", { class: "tile " + (cls || "") },
      [el("div", { class: "k", text: k }), el("div", { class: "v", text: v })])); }
    tile("Total debits", money(t.debits));
    tile("Total credits", money(t.credits));
    tile("Balanced", t.balanced ? "✓ Yes" : "✗ No", t.balanced ? "good" : "warnv");
    tile("Payroll Payable", money(t.payable));
  }
  function renderTable(lines) {
    var tbl = $("jeTable"); tbl.innerHTML = "";
    $("jeCount").textContent = lines.length;
    var head = el("tr");
    ["ACCOUNT", "DEBITS", "CREDITS", "DESCRIPTION", "NAME", "LOCATION", "CLASS"].forEach(function (h) {
      head.appendChild(el("th", { text: h }));
    });
    tbl.appendChild(el("thead", {}, [head]));
    var tbody = el("tbody");
    var lastGroup = null;
    lines.forEach(function (l) {
      var tr = el("tr");
      if (l._group && l._group !== lastGroup) { tr.className = "grpstart"; lastGroup = l._group; }
      tr.appendChild(el("td", { text: l.account }));
      tr.appendChild(el("td", { class: "num", text: l.debit != null ? money(l.debit) : "" }));
      tr.appendChild(el("td", { class: "num", text: l.credit != null ? money(l.credit) : "" }));
      tr.appendChild(el("td", { text: l.description }));
      tr.appendChild(el("td", { text: l.name }));
      tr.appendChild(el("td", { text: l.location || "" }));
      tr.appendChild(el("td", { text: l.klass }));
      tbody.appendChild(tr);
    });
    var t = P.computeTotals(lines);
    var trt = el("tr", { class: "totalrow" });
    trt.appendChild(el("td", { text: "TOTAL" }));
    trt.appendChild(el("td", { class: "num", text: money(t.debits) }));
    trt.appendChild(el("td", { class: "num", text: money(t.credits) }));
    trt.appendChild(el("td", { text: t.balanced ? "Balanced ✓" : "OUT OF BALANCE" }));
    trt.appendChild(el("td")); trt.appendChild(el("td")); trt.appendChild(el("td"));
    tbody.appendChild(trt);
    tbl.appendChild(tbody);
  }

  /* ---------- export ---------- */
  function fileStamp() {
    var d = new Date();
    var mm = String(d.getMonth() + 1).padStart(2, "0"), dd = String(d.getDate()).padStart(2, "0");
    return d.getFullYear() + "-" + mm + "-" + dd;
  }
  function download() {
    if (!lastLines) return;
    var csv = P.toCSVWithTemplate(lastLines, templateDescriptor);
    var client = ($("client").value || "Payroll").trim().replace(/[^\w.-]+/g, "_");
    var name = client + "_Payroll_JE_" + fileStamp() + ".csv";
    var blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    var a = el("a", { href: URL.createObjectURL(blob), download: name });
    document.body.appendChild(a); a.click(); a.remove();
    var b = $("dlBadge"); b.className = "badge ok"; b.textContent = "Saved " + name;
  }
  function copyTSV() {
    if (!lastLines) return;
    var tsv = P.toTSV(lastLines, true);
    navigator.clipboard.writeText(tsv).then(function () {
      var b = $("dlBadge"); b.className = "badge ok"; b.textContent = "Copied " + lastLines.length + " lines";
    }, function () {
      var b = $("dlBadge"); b.className = "badge bad"; b.textContent = "Copy failed — select the table manually";
    });
  }

  /* ---------- paste modal ---------- */
  var pasteTarget = null;
  function openPaste(kind) {
    pasteTarget = kind;
    $("pasteTitle").textContent = kind === "emp" ? "Paste W-2 employee rows" : "Paste 1099 contractor rows";
    $("pasteHelp").innerHTML = kind === "emp"
      ? "One employee per line: <b>Name, Gross, FED FIT, FED SOCSEC, FED MEDCARE, Net</b>. Tab-, comma-, or 2-space separated. Missing taxes → 0."
      : "One contractor per line: <b>Name, Compensation</b>.";
    $("pasteArea").value = "";
    $("pasteModal").classList.remove("hidden");
    $("pasteArea").focus();
  }
  function applyPaste() {
    var txt = $("pasteArea").value;
    if (pasteTarget === "emp") P.parseEmployeesPaste(txt).forEach(addEmpRow);
    else P.parseContractorsPaste(txt).forEach(addConRow);
    $("pasteModal").classList.add("hidden");
  }

  /* ---------- misc ---------- */
  function setStatus(id, html, kind) {
    var b = $(id); b.innerHTML = html; b.classList.remove("hidden");
    b.className = "assump" + (kind === "ok" ? " good-note" : kind === "bad" ? " bad-note" : "");
  }
  function syncSuiLabel() { $("suiLabel").textContent = ($("state").value || "").toUpperCase() || "ST"; }
  function escapeHtml(s) { return String(s).replace(/[&<>"']/g, function (c) {
    return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); }
  function fileLabel(input, spanId) {
    input.addEventListener("change", function () { $(spanId).textContent = input.files[0] ? input.files[0].name : ""; });
  }

  /* ---------- wire up ---------- */
  function init() {
    fileLabel($("paychexInput"), "paychexName");
    fileLabel($("templateInput"), "templateName");
    $("paychexInput").addEventListener("change", function (e) { if (e.target.files[0]) handlePaychex(e.target.files[0]); });
    $("templateInput").addEventListener("change", function (e) { if (e.target.files[0]) handleTemplate(e.target.files[0]); });

    $("addEmpBtn").addEventListener("click", function () { addEmpRow(); });
    $("addConBtn").addEventListener("click", function () { addConRow(); });
    $("pasteEmpBtn").addEventListener("click", function () { openPaste("emp"); });
    $("pasteConBtn").addEventListener("click", function () { openPaste("con"); });
    $("pasteApply").addEventListener("click", applyPaste);
    $("pasteCancel").addEventListener("click", function () { $("pasteModal").classList.add("hidden"); });
    $("pasteModal").addEventListener("click", function (e) { if (e.target === $("pasteModal")) $("pasteModal").classList.add("hidden"); });
    $("buildBtn").addEventListener("click", build);
    $("downloadBtn").addEventListener("click", download);
    $("copyBtn").addEventListener("click", copyTSV);
    $("clearAllBtn").addEventListener("click", function () {
      templateDescriptor = null;
      $("paychexInput").value = ""; $("templateInput").value = "";
      $("paychexName").textContent = ""; $("templateName").textContent = "";
      $("paychexStatus").classList.add("hidden"); $("templateStatus").classList.add("hidden");
      $("klass").value = "Consolidated:Non 340B"; $("location").value = ""; $("state").value = ""; $("client").value = "Payroll";
      loadModel({ settings: {}, employees: [], contractors: [], employer: {} });
      $("resultsCard").classList.add("hidden"); lastLines = null;
    });
    $("state").addEventListener("input", syncSuiLabel);

    loadModel({ settings: {}, employees: [], contractors: [], employer: {} });
  }
  document.addEventListener("DOMContentLoaded", init);
})();
