/* Loyale Deposit Import & JE Builder — all logic runs in the browser.
   Libraries: SheetJS (read any csv/xlsx) + ExcelJS (write formatted xlsx). */
(function () {
  "use strict";

  // ---------- small helpers ----------
  const $ = (id) => document.getElementById(id);
  const NAVY = "FF1F3864";

  function money(n) {
    return (n < 0 ? "-$" : "$") + Math.abs(n).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }
  function cents(n) { return Math.round((Number(n) || 0) * 100); }       // integer cents, avoids float drift
  function parseAmount(v) {
    if (v == null || v === "") return NaN;
    if (typeof v === "number") return v;
    const s = String(v).replace(/[^0-9.\-]/g, "");
    return s === "" ? NaN : parseFloat(s);
  }
  function pad2(n) { return String(n).padStart(2, "0"); }
  function toDate(v) {
    if (v == null || v === "") return null;
    if (v instanceof Date) return v;
    if (typeof v === "number") {                 // Excel serial
      const o = XLSX.SSF ? XLSX.SSF.parse_date_code(v) : null;
      if (o) return new Date(o.y, o.m - 1, o.d);
    }
    const s = String(v).trim();
    let m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);   // MM/DD/YYYY
    if (m) {
      let y = +m[3]; if (y < 100) y += 2000;
      return new Date(y, +m[1] - 1, +m[2]);
    }
    m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);                  // YYYY-MM-DD
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    const d = new Date(s);
    return isNaN(d) ? null : d;
  }
  function fmtDate(d) { return d ? pad2(d.getMonth() + 1) + "/" + pad2(d.getDate()) + "/" + d.getFullYear() : ""; }
  function ymd(d) { return d.getFullYear() + pad2(d.getMonth() + 1) + pad2(d.getDate()); }
  function norm(s) { return String(s == null ? "" : s).trim().toLowerCase().replace(/[\s_]+/g, " "); }

  // Read a File into an array-of-arrays (header:1) using SheetJS.
  function readGrid(file) {
    return new Promise((resolve, reject) => {
      const r = new FileReader();
      r.onerror = () => reject(new Error("Could not read " + file.name));
      r.onload = (e) => {
        try {
          const wb = XLSX.read(new Uint8Array(e.target.result), { type: "array", cellDates: true });
          const ws = wb.Sheets[wb.SheetNames[0]];
          resolve(XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: false }));
        } catch (err) { reject(err); }
      };
      r.readAsArrayBuffer(file);
    });
  }

  // Find the header row + a map of {logicalName: colIndex} by matching predicates.
  function locateHeader(rows, needByPredicate, maxScan = 8) {
    for (let i = 0; i < Math.min(rows.length, maxScan); i++) {
      const row = rows[i] || [];
      const map = {};
      for (const key in needByPredicate) {
        const idx = row.findIndex((c) => c != null && needByPredicate[key](norm(c), String(c)));
        if (idx >= 0) map[key] = idx;
      }
      if (Object.keys(map).length === Object.keys(needByPredicate).length) return { headerRow: i, cols: map, header: row };
    }
    return null;
  }

  // ---------- state ----------
  const state = { bankFile: null, detailFiles: [], payFile: null, payHeaders: [], result: null };

  // ---------- parsing ----------
  async function parseBank(file) {
    const rows = await readGrid(file);
    const loc = locateHeader(rows, {
      date: (n) => n === "date" || n.includes("posted") || (n.includes("date") && !n.includes("payment")),
      amount: (n) => n === "amount" || n === "amt",
      desc: (n) => n.includes("desc"),
    });
    if (!loc) throw new Error(`"${file.name}" is missing DATE / DESCRIPTION / AMOUNT columns.`);
    const payeeIdx = (loc.header || []).findIndex((c) => norm(c).includes("payee"));
    const deposits = [];
    for (let i = loc.headerRow + 1; i < rows.length; i++) {
      const row = rows[i] || [];
      const amt = parseAmount(row[loc.cols.amount]);
      const date = toDate(row[loc.cols.date]);
      if (isNaN(amt) || amt === 0 || !date) continue;
      deposits.push({
        date, amount: amt,
        description: row[loc.cols.desc] != null ? String(row[loc.cols.desc]).trim() : "",
        payee: payeeIdx >= 0 && row[payeeIdx] != null ? String(row[payeeIdx]).trim() : "",
      });
    }
    if (!deposits.length) throw new Error(`No deposit rows found in "${file.name}".`);
    return deposits;
  }

  async function parseDetail(file) {
    const rows = await readGrid(file);
    const loc = locateHeader(rows, {
      txn: (n) => n.includes("transaction id"),
      amount: (n) =>
        n.includes("line item amount") ||
        (n === "amount" && true), // exact "Amount" (per-line settlement amount)
    });
    if (!loc) throw new Error(`"${file.name}" has no "Transaction Id" / "Amount" columns.`);
    // Prefer a dedicated "line item amount" column if present; never use fund/fee/settled.
    const header = loc.header.map(norm);
    let amtIdx = header.findIndex((h) => h.includes("line item amount"));
    if (amtIdx < 0) amtIdx = header.findIndex((h) => h === "amount");
    if (amtIdx < 0) amtIdx = loc.cols.amount;

    const items = [];
    for (let i = loc.headerRow + 1; i < rows.length; i++) {
      const row = rows[i] || [];
      const txn = row[loc.cols.txn];
      const amt = parseAmount(row[amtIdx]);
      if (txn == null || String(txn).trim() === "" || isNaN(amt)) continue;   // skips blank + summary rows
      items.push({ txn: String(txn).trim(), amount: amt });
    }
    const total = items.reduce((s, it) => s + it.amount, 0);
    // amount hinted by the file name, e.g. "...897.73.xlsx"
    const m = file.name.match(/(\d[\d,]*\.\d{2})/);
    const fileAmt = m ? parseAmount(m[1]) : NaN;
    return { name: file.name, items, total, fileAmt };
  }

  async function readPayHeaders(file) {
    const rows = await readGrid(file);
    const loc = locateHeader(rows, { any: () => true }, 1) || { header: rows[0] || [] };
    return (rows[0] || []).map((c) => (c == null ? "" : String(c)));
  }

  // build reference set from the chosen payment column
  async function buildPaymentIndex(file, colIndex) {
    const rows = await readGrid(file);
    const set = new Set();
    for (let i = 1; i < rows.length; i++) {
      const v = (rows[i] || [])[colIndex];
      if (v != null && String(v).trim() !== "") set.add(String(v).trim());
    }
    return set;
  }

  // ---------- core matching ----------
  function buildResult(deposits, details, cfg) {
    // Match each detail file to a bank deposit by AMOUNT (cent-exact, greedy, one-to-one).
    const usedDep = new Array(deposits.length).fill(false);
    const pairs = [];          // {detail, deposit}
    const orphanDetails = [];
    for (const d of details) {
      const key = cents(d.total);
      let di = deposits.findIndex((dep, i) => !usedDep[i] && cents(dep.amount) === key);
      if (di < 0 && !isNaN(d.fileAmt))                       // fall back to file-name amount
        di = deposits.findIndex((dep, i) => !usedDep[i] && cents(dep.amount) === cents(d.fileAmt));
      if (di >= 0) { usedDep[di] = true; pairs.push({ detail: d, deposit: deposits[di] }); }
      else orphanDetails.push(d);
    }
    const orphanDeposits = deposits.filter((_, i) => !usedDep[i]);

    // Assign LOYALE_n chronologically by bank-deposit date.
    pairs.sort((a, b) => a.deposit.date - b.deposit.date || a.detail.total - b.detail.total);
    pairs.forEach((p, i) => { p.ref = `${cfg.refPrefix}_${i + 1}`; });

    // Validation: sum(line items) == bank deposit amount
    pairs.forEach((p) => {
      p.lineSum = p.detail.items.reduce((s, it) => s + it.amount, 0);
      p.valid = cents(p.lineSum) === cents(p.deposit.amount);
    });
    return { pairs, orphanDetails, orphanDeposits, cfg };
  }

  function buildImportRows(res) {
    const rows = [];
    for (const p of res.pairs) {
      for (const it of p.detail.items) {
        rows.push({
          ref: p.ref, date: p.deposit.date, account: res.cfg.cAccount,
          received: res.cfg.cReceived, category: res.cfg.cCategory,
          description: it.txn, amount: it.amount, klass: res.cfg.cClass, reference: p.ref,
        });
      }
    }
    return rows;
  }

  function classifyJE(res, payIndex) {
    // A deposit is "matched" if ANY of its line-item Transaction IDs exists in the payments column.
    res.pairs.forEach((p) => {
      let hits = 0;
      if (payIndex) for (const it of p.detail.items) if (payIndex.has(it.txn)) hits++;
      p.jeMatched = payIndex ? hits > 0 : null;
      p.jeHits = hits;
    });
  }

  // ---------- xlsx writers (ExcelJS) ----------
  async function writeImportWorkbook(res, importRows) {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Import", { views: [{ state: "frozen", ySplit: 1 }] });
    const headers = ["Ref", "Date", "Account", "Received from", "Account (Category)", "Description", "Amount", "Class", "Reference"];
    ws.columns = [
      { width: 12 }, { width: 12 }, { width: 26 }, { width: 26 }, { width: 26 },
      { width: 18 }, { width: 14 }, { width: 12 }, { width: 12 },
    ];
    // header
    const hr = ws.addRow(headers);
    hr.eachCell((c) => {
      c.font = { bold: true, color: { argb: "FFFFFFFF" }, size: 11 };
      c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: NAVY } };
      c.alignment = { vertical: "middle", horizontal: "center" };
      c.border = thin();
    });
    hr.height = 20;

    let rIdx = 2, shade = false, grand = 0, grandCount = 0;
    const groups = groupBy(importRows, (r) => r.ref);
    for (const ref of Object.keys(groups)) {
      const grp = groups[ref];
      shade = !shade;                            // alternate shading per REF group
      let sub = 0;
      for (const r of grp) {
        const row = ws.addRow([r.ref, fmtDate(r.date), r.account, r.received, r.category, r.description, r.amount, r.klass, r.reference]);
        styleData(row, shade);
        row.getCell(7).numFmt = '$#,##0.00';
        sub += r.amount; rIdx++;
      }
      // subtotal per REF
      sub = Math.round(sub * 100) / 100;
      const st = ws.addRow([`${ref} subtotal`, "", "", "", "", `${grp.length} txns`, sub, "", ""]);
      st.eachCell((c, n) => {
        c.font = { bold: true }; c.border = thin();
        c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFEEF2FA" } };
        if (n === 7) c.numFmt = '$#,##0.00';
      });
      grand += sub; grandCount += grp.length; rIdx++;
    }
    // grand total
    grand = Math.round(grand * 100) / 100;
    const gt = ws.addRow(["GRAND TOTAL", "", "", "", "", `${grandCount} txns`, grand, "", ""]);
    gt.eachCell((c, n) => {
      c.font = { bold: true, color: { argb: "FF1F3864" } }; c.border = thin();
      c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDFE6F4" } };
      if (n === 7) c.numFmt = '$#,##0.00';
    });
    return wb;
  }

  async function writeJEWorkbook(res) {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Journal Entries", { views: [{ state: "frozen", ySplit: 1 }] });
    const headers = ["Journal No", "Journal Date", "Memo", "Account", "Amount", "Description", "Name", "Location", "Class", "Book"];
    ws.columns = [{ width: 16 }, { width: 13 }, { width: 34 }, { width: 30 }, { width: 14 }, { width: 22 }, { width: 24 }, { width: 12 }, { width: 12 }, { width: 10 }];
    const hr = ws.addRow(headers);
    hr.eachCell((c) => {
      c.font = { bold: true, color: { argb: "FFFFFFFF" } };
      c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: NAVY } };
      c.alignment = { horizontal: "center" }; c.border = thin();
    });
    hr.height = 20;

    const cfg = res.cfg;
    let shade = false;
    res.pairs.forEach((p, i) => {
      const matched = p.jeMatched === true;
      const target = matched ? cfg.jMatched : cfg.jUnmatched;
      const jno = `JE-${p.ref}`;
      const memo = `${p.ref} — ${matched ? "matched to payments" : "no payment match"} — deposit ${fmtDate(p.deposit.date)} ${money(p.deposit.amount)}`;
      shade = !shade;
      // Line 1: debit target account (money moves INTO target)
      addJE(ws, [jno, fmtDate(p.deposit.date), memo, target, p.deposit.amount, `${p.ref} deposit`, cfg.cReceived, "", cfg.cClass, "Accrual"], shade);
      // Line 2: credit clearing account
      addJE(ws, [jno, fmtDate(p.deposit.date), memo, cfg.jClearing, -p.deposit.amount, `${p.ref} clearing`, cfg.cReceived, "", cfg.cClass, "Accrual"], shade);
    });
    return wb;
  }

  function addJE(ws, arr, shade) {
    const row = ws.addRow(arr);
    row.eachCell((c, n) => {
      c.border = thin();
      if (shade) c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF7F9FD" } };
      if (n === 5) { c.numFmt = '$#,##0.00;[Red]-$#,##0.00'; c.alignment = { horizontal: "right" }; }
    });
  }

  function thin() {
    const s = { style: "thin", color: { argb: "FFD9DEE8" } };
    return { top: s, left: s, bottom: s, right: s };
  }
  function styleData(row, shade) {
    row.eachCell((c) => {
      c.border = thin();
      if (shade) c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFF4F7FC" } };
    });
  }
  function groupBy(arr, fn) {
    const o = {};
    for (const x of arr) { const k = fn(x); (o[k] = o[k] || []).push(x); }
    return o;
  }
  async function downloadWorkbook(wb, filename) {
    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob); a.download = filename;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  }

  // ---------- UI wiring ----------
  const bankInput = $("bankInput"), detailInput = $("detailInput"), payInput = $("payInput");

  function setDrop(dropId, nameId, text, filled) {
    $(dropId).classList.toggle("filled", filled);
    $(nameId).textContent = text || "";
  }
  function refreshReady() {
    const ok = state.bankFile && state.detailFiles.length;
    $("processBtn").disabled = !ok;
    $("readyHint").textContent = ok ? "Ready — click to process." : "Upload a bank deposit file and at least one detail file.";
  }

  bankInput.addEventListener("change", (e) => {
    state.bankFile = e.target.files[0] || null;
    setDrop("dropBank", "bankFileName", state.bankFile && state.bankFile.name, !!state.bankFile);
    refreshReady();
  });
  detailInput.addEventListener("change", (e) => {
    state.detailFiles = Array.from(e.target.files || []);
    const t = state.detailFiles.length ? `${state.detailFiles.length} file(s): ` + state.detailFiles.map((f) => f.name).join(", ") : "";
    setDrop("dropDetail", "detailFileName", t, !!state.detailFiles.length);
    refreshReady();
  });
  payInput.addEventListener("change", async (e) => {
    state.payFile = e.target.files[0] || null;
    setDrop("dropPay", "payFileName", state.payFile && state.payFile.name, !!state.payFile);
    const sel = $("payMatchCol");
    sel.innerHTML = "";
    if (state.payFile) {
      try {
        state.payHeaders = await readPayHeaders(state.payFile);
        state.payHeaders.forEach((h, i) => {
          const o = document.createElement("option"); o.value = i; o.textContent = h || `Column ${i + 1}`; sel.appendChild(o);
        });
        // auto-pick a reference-like column: prefer an exact "Reference No"/"Reference Number"
        const H = state.payHeaders.map(norm);
        let guess = H.findIndex((h) => h === "reference no" || h === "reference number" || h === "reference");
        if (guess < 0) guess = H.findIndex((h) => h.includes("reference") && !h.includes("receive"));
        if (guess < 0) guess = H.findIndex((h) => h.includes("ref no") && !h.includes("receive"));
        sel.value = guess >= 0 ? guess : 0;
      } catch (err) {
        const o = document.createElement("option"); o.textContent = "Could not read headers"; sel.appendChild(o);
      }
    } else {
      const o = document.createElement("option"); o.value = ""; o.textContent = "— upload payments file —"; sel.appendChild(o);
    }
  });

  document.querySelectorAll(".clear").forEach((btn) => {
    btn.addEventListener("click", (e) => {
      e.preventDefault(); e.stopPropagation();
      const w = btn.dataset.clear;
      if (w === "bank") { state.bankFile = null; bankInput.value = ""; setDrop("dropBank", "bankFileName", "", false); }
      if (w === "detail") { state.detailFiles = []; detailInput.value = ""; setDrop("dropDetail", "detailFileName", "", false); }
      if (w === "pay") { state.payFile = null; payInput.value = ""; setDrop("dropPay", "payFileName", "", false); payInput.dispatchEvent(new Event("change")); }
      refreshReady();
    });
  });
  // drag styling
  ["dropBank", "dropDetail", "dropPay"].forEach((id) => {
    const el = $(id);
    ["dragenter", "dragover"].forEach((ev) => el.addEventListener(ev, (e) => { e.preventDefault(); el.classList.add("dragover"); }));
    ["dragleave", "drop"].forEach((ev) => el.addEventListener(ev, () => el.classList.remove("dragover")));
  });

  function showError(msg) {
    const b = $("errBox"); b.textContent = "⚠ " + msg; b.classList.remove("hidden");
  }

  $("processBtn").addEventListener("click", async () => {
    $("errBox").classList.add("hidden");
    $("processBtn").disabled = true; $("processBtn").textContent = "⏳ Processing…";
    try {
      const cfg = {
        refPrefix: $("refPrefix").value.trim() || "LOYALE",
        cAccount: $("cAccount").value, cReceived: $("cReceived").value, cCategory: $("cCategory").value,
        cClass: $("cClass").value, jClearing: $("jClearing").value, jMatched: $("jMatched").value, jUnmatched: $("jUnmatched").value,
      };
      const deposits = await parseBank(state.bankFile);
      const details = [];
      for (const f of state.detailFiles) details.push(await parseDetail(f));

      const res = buildResult(deposits, details, cfg);
      res.deposits = deposits;

      // JE classification if payments provided
      let payIndex = null;
      const colVal = $("payMatchCol").value;
      if (state.payFile && colVal !== "") payIndex = await buildPaymentIndex(state.payFile, +colVal);
      classifyJE(res, payIndex);
      res.hasPay = !!payIndex;

      state.result = res;
      state.importRows = buildImportRows(res);
      render(res);
    } catch (err) {
      console.error(err);
      showError(err.message || String(err));
    } finally {
      $("processBtn").disabled = false; $("processBtn").textContent = "⚙️ Process & reconcile";
    }
  });

  // ---------- rendering ----------
  function tile(k, v, cls) { return `<div class="tile ${cls || ""}"><div class="k">${k}</div><div class="v">${v}</div></div>`; }

  function render(res) {
    $("resultsCard").classList.remove("hidden");
    const importRows = state.importRows;
    const grand = importRows.reduce((s, r) => s + r.amount, 0);
    const badGroups = res.pairs.filter((p) => !p.valid).length;

    // tiles
    const tiles = [
      tile("Deposits matched", res.pairs.length, "ok"),
      tile("Line items", importRows.length),
      tile("Import total", money(grand)),
      tile("Validation", badGroups ? `${badGroups} ✕` : "All OK", badGroups ? "err" : "ok"),
    ];
    if (res.orphanDeposits.length) tiles.push(tile("Deposits w/o detail", res.orphanDeposits.length, "warn"));
    if (res.orphanDetails.length) tiles.push(tile("Details w/o deposit", res.orphanDetails.length, "warn"));
    if (res.hasPay) {
      const m = res.pairs.filter((p) => p.jeMatched === true).length;
      tiles.push(tile("JE matched", m, "ok"));
      tiles.push(tile("JE unapplied", res.pairs.length - m, "warn"));
    }
    $("tiles").innerHTML = tiles.join("");

    // banners
    let banners = "";
    if (badGroups) {
      banners += `<div class="banner err"><b>Validation failed for ${badGroups} deposit group(s).</b> The line-item total does not equal the bank deposit amount — review before importing.</div>`;
    } else {
      banners += `<div class="banner ok"><b>Validation passed.</b> Every LOYALE group's line-item total equals its bank deposit amount.</div>`;
    }
    if (res.orphanDeposits.length) {
      banners += `<div class="banner warn"><b>${res.orphanDeposits.length} bank deposit(s) have no matching detail file</b> — not included in the import sheet:<ul>` +
        res.orphanDeposits.map((d) => `<li>${fmtDate(d.date)} — ${money(d.amount)}${d.description ? " — " + esc(d.description) : ""}</li>`).join("") + `</ul></div>`;
    }
    if (res.orphanDetails.length) {
      banners += `<div class="banner warn"><b>${res.orphanDetails.length} detail file(s) matched no bank deposit</b> (by amount):<ul>` +
        res.orphanDetails.map((d) => `<li>${esc(d.name)} — total ${money(d.total)}</li>`).join("") + `</ul></div>`;
    }
    if (!res.hasPay) banners += `<div class="banner warn">Upload a <b>payments file</b> and pick a match column to generate Journal Entries.</div>`;
    $("banners").innerHTML = banners;

    // match table
    let mt = `<tr><th>Ref</th><th>Deposit date</th><th class="num">Bank amount</th><th class="num">Line-item total</th><th class="num">Txns</th><th>Detail file</th><th>Validation</th>${res.hasPay ? "<th>Payment match</th>" : ""}</tr>`;
    res.pairs.forEach((p) => {
      mt += `<tr><td><span class="pill ref">${p.ref}</span></td><td>${fmtDate(p.deposit.date)}</td>` +
        `<td class="num">${money(p.deposit.amount)}</td><td class="num">${money(p.lineSum)}</td>` +
        `<td class="num">${p.detail.items.length}</td><td>${esc(p.detail.name)}</td>` +
        `<td>${p.valid ? '<span class="pill ok">OK</span>' : '<span class="pill err">MISMATCH</span>'}</td>` +
        (res.hasPay ? `<td>${p.jeMatched ? `<span class="pill ok">matched (${p.jeHits})</span>` : '<span class="pill warn">unapplied</span>'}</td>` : "") + `</tr>`;
    });
    $("matchTable").innerHTML = mt;

    // import preview (first 60 rows)
    const cols = ["Ref", "Date", "Account", "Received from", "Account (Category)", "Description", "Amount", "Class", "Reference"];
    let it = "<tr>" + cols.map((c, i) => `<th class="${i === 6 ? "num" : ""}">${c}</th>`).join("") + "</tr>";
    const groups = groupBy(importRows, (r) => r.ref);
    let shown = 0;
    for (const ref of Object.keys(groups)) {
      const g = groups[ref];
      for (const r of g) {
        if (shown < 60) {
          it += `<tr><td><span class="pill ref">${r.ref}</span></td><td>${fmtDate(r.date)}</td><td>${esc(r.account)}</td>` +
            `<td>${esc(r.received)}</td><td>${esc(r.category)}</td><td>${esc(r.description)}</td>` +
            `<td class="num">${money(r.amount)}</td><td>${esc(r.klass)}</td><td>${esc(r.reference)}</td></tr>`;
          shown++;
        }
      }
      const sub = g.reduce((s, r) => s + r.amount, 0);
      it += `<tr class="subtotal"><td colspan="5">${ref} subtotal</td><td>${g.length} txns</td><td class="num">${money(sub)}</td><td colspan="2"></td></tr>`;
    }
    it += `<tr class="grand"><td colspan="5">GRAND TOTAL</td><td>${importRows.length} txns</td><td class="num">${money(grand)}</td><td colspan="2"></td></tr>`;
    if (importRows.length > 60) it += `<tr><td colspan="9" class="muted">…preview shows first 60 line items; full data is in the download.</td></tr>`;
    $("importTable").innerHTML = it;
    $("rowCount").textContent = importRows.length;

    // JE table + button
    if (res.hasPay) {
      $("jeSection").classList.remove("hidden"); $("dlJE").classList.remove("hidden");
      let jt = `<tr><th>Journal No</th><th>Date</th><th>Account</th><th class="num">Amount</th><th>Type</th><th>Memo</th></tr>`;
      res.pairs.forEach((p) => {
        const matched = p.jeMatched === true;
        const target = matched ? res.cfg.jMatched : res.cfg.jUnmatched;
        jt += `<tr><td>JE-${p.ref}</td><td>${fmtDate(p.deposit.date)}</td><td>${esc(target)}</td><td class="num">${money(p.deposit.amount)}</td>` +
          `<td>${matched ? '<span class="pill ok">matched</span>' : '<span class="pill warn">unapplied</span>'}</td><td>${esc(p.ref)} → via ${esc(res.cfg.jClearing)}</td></tr>`;
        jt += `<tr><td></td><td></td><td>${esc(res.cfg.jClearing)}</td><td class="num">${money(-p.deposit.amount)}</td><td class="muted">offset</td><td></td></tr>`;
      });
      $("jeTable").innerHTML = jt;
      $("jeCount").textContent = `${res.pairs.length} entries (${res.pairs.filter((p) => p.jeMatched).length} matched, ${res.pairs.filter((p) => !p.jeMatched).length} unapplied)`;
    } else {
      $("jeSection").classList.add("hidden"); $("dlJE").classList.add("hidden");
    }

    $("resultsCard").scrollIntoView({ behavior: "smooth", block: "start" });
  }
  function esc(s) { return String(s == null ? "" : s).replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c])); }

  // ---------- downloads ----------
  $("dlImport").addEventListener("click", async () => {
    if (!state.result) return;
    const wb = await writeImportWorkbook(state.result, state.importRows);
    await downloadWorkbook(wb, `Loyale_Deposit_Import_${ymd(new Date())}.xlsx`);
  });
  $("dlJE").addEventListener("click", async () => {
    if (!state.result || !state.result.hasPay) return;
    const wb = await writeJEWorkbook(state.result);
    await downloadWorkbook(wb, `Loyale_Journal_Entries_${ymd(new Date())}.xlsx`);
  });
})();
