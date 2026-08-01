/* =====================================================================
   Payroll JE → QBO — UI controller (file reading, grid, validation, export)
   ===================================================================== */
(function () {
  "use strict";
  var P = window.PayrollJE;
  var $ = function (id) { return document.getElementById(id); };
  var money = P.formatMoney, parseMoney = P.parseMoney;

  /* ---------- small helpers ---------- */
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
    i.addEventListener("blur", function () {
      var n = parseMoney(i.value);
      i.value = n ? money(n) : "";
      recheckRow(i);
    });
    i.addEventListener("input", function () { markDirty(); });
    return i;
  }
  function textInput(val, ph) {
    var i = el("input", { type: "text", class: "cell-text", placeholder: ph || "" });
    if (val) i.value = val;
    i.addEventListener("input", markDirty);
    return i;
  }
  var dirty = false;
  function markDirty() { dirty = true; }

  /* ---------- employee rows ---------- */
  function addEmpRow(data) {
    data = data || {};
    var tr = el("tr");
    var name = textInput(data.name, "Name as in QBO");
    var gross = moneyInput(data.gross), fit = moneyInput(data.fit),
        soc = moneyInput(data.socsec), med = moneyInput(data.medcare), net = moneyInput(data.net);
    var chk = el("td", { class: "n check-cell" });
    var del = el("button", { class: "rowdel", title: "Remove", text: "✕" });
    del.addEventListener("click", function () { tr.remove(); markDirty(); });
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

  /* ---------- contractor rows ---------- */
  function addConRow(data) {
    data = data || {};
    var tr = el("tr");
    var name = textInput(data.name, "Name as in QBO");
    var comp = moneyInput(data.comp);
    var del = el("button", { class: "rowdel", title: "Remove", text: "✕" });
    del.addEventListener("click", function () { tr.remove(); markDirty(); });
    tr.appendChild(el("td", {}, [name]));
    tr.appendChild(el("td", { class: "n" }, [comp]));
    tr.appendChild(el("td", { class: "n" }, [del]));
    tr._fields = { name: name, comp: comp };
    $("conBody").appendChild(tr);
    return tr;
  }

  /* ---------- gather model from the DOM ---------- */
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

  /* ---------- load a model into the DOM ---------- */
  function loadModel(m) {
    $("empBody").innerHTML = ""; $("conBody").innerHTML = "";
    var s = m.settings || {};
    if (s.klass != null) $("klass").value = s.klass;
    $("location").value = s.location || "";
    if (s.state) $("state").value = s.state;
    (m.employees || []).forEach(addEmpRow);
    (m.contractors || []).forEach(addConRow);
    var e = m.employer || {};
    $("erSocsec").value = e.socsec ? money(e.socsec) : "";
    $("erMedcare").value = e.medcare ? money(e.medcare) : "";
    $("erSui").value = e.sui ? money(e.sui) : "";
    $("erFuta").value = e.futa ? money(e.futa) : "";
    if (!(m.employees || []).length) addEmpRow();
    if (!(m.contractors || []).length) addConRow();
    syncSuiLabel();
  }

  /* ---------- build + render ---------- */
  var lastLines = null;
  function build() {
    var model = collectModel();
    var res = P.buildJournal(model);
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
    var thead = el("thead", {}, [head]); tbl.appendChild(thead);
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
    // totals row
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
    var csv = P.toCSV(lastLines);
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
      var b = $("dlBadge"); b.className = "badge ok"; b.textContent = "Copied " + lastLines.length + " lines to clipboard";
    }, function () {
      var b = $("dlBadge"); b.className = "badge bad"; b.textContent = "Copy failed — select the table manually";
    });
  }

  /* ---------- import RightTool CSV (review existing export) ---------- */
  function importCSV(file) {
    var r = new FileReader();
    r.onload = function () {
      var lines = P.linesFromCSV(r.result);
      if (!lines.length) { alert("No journal lines found in that CSV."); return; }
      lastLines = lines;
      renderTiles(P.computeTotals(lines));
      renderTable(lines);
      renderFlags(P.computeTotals(lines).balanced ? [] : ["Imported CSV does not balance."]);
      $("resultsCard").classList.remove("hidden");
      $("resultsCard").scrollIntoView({ behavior: "smooth" });
    };
    r.readAsText(file);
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
    markDirty();
  }

  /* ---------- misc ---------- */
  function syncSuiLabel() {
    var st = ($("state").value || "").toUpperCase() || "ST";
    $("suiLabel").textContent = st;
  }
  function escapeHtml(s) { return String(s).replace(/[&<>"']/g, function (c) {
    return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); }

  /* ---------- wire up ---------- */
  function init() {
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
    $("loadExampleBtn").addEventListener("click", function () { loadModel(P.exampleModel()); });
    $("clearAllBtn").addEventListener("click", function () {
      loadModel({ settings: { klass: "Consolidated:Non 340B", location: "", state: "NV" }, employees: [], contractors: [], employer: {} });
      $("resultsCard").classList.add("hidden"); lastLines = null;
    });
    $("importCsv").addEventListener("change", function (e) { if (e.target.files[0]) importCSV(e.target.files[0]); e.target.value = ""; });
    $("state").addEventListener("input", syncSuiLabel);
    // start with one empty row of each
    loadModel({ settings: { klass: "Consolidated:Non 340B", location: "", state: "NV" }, employees: [], contractors: [], employer: {} });
  }
  document.addEventListener("DOMContentLoaded", init);
})();
