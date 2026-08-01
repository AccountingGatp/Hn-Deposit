/*
 * app-ap.js — UI controller for AP Review Phase 1.
 * Wires the two tools (Vendor Categorisation, COGS Reconciliation) to core-ap.js and
 * xlsx-ap.js. All parsing/analysis runs in the browser; no data leaves the machine.
 */
(function () {
  'use strict';

  const $ = (id) => document.getElementById(id);
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"]/g, (c) => (
    { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const money = (n) => (Number(n) || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

  // ---- Read any spreadsheet/CSV into an array-of-arrays --------------------
  function readSheet(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('Could not read the file.'));
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target.result);
          const wb = XLSX.read(data, { type: 'array', cellDates: false });
          const ws = wb.Sheets[wb.SheetNames[0]];
          const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true });
          resolve(rows);
        } catch (err) { reject(new Error('This file could not be parsed as a spreadsheet. ' + err.message)); }
      };
      reader.readAsArrayBuffer(file);
    });
  }

  function download(buffer, name) {
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
  }

  function tile(k, v, cls) {
    return `<div class="tile ${cls || ''}"><div class="k">${esc(k)}</div><div class="v">${esc(v)}</div></div>`;
  }

  // Wire a dropzone + file input.
  function wireDrop(dropId, inputId, nameId, onFile) {
    const drop = $(dropId), input = $(inputId), nameEl = $(nameId);
    input.addEventListener('change', () => { if (input.files[0]) { nameEl.textContent = input.files[0].name; onFile(input.files[0]); } });
    ['dragenter', 'dragover'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('dragover'); }));
    ['dragleave', 'drop'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('dragover'); }));
    drop.addEventListener('drop', (e) => {
      const f = e.dataTransfer.files[0];
      if (f) { input.files = e.dataTransfer.files; nameEl.textContent = f.name; onFile(f); }
    });
  }

  // ========================================================================
  //  Tabs
  // ========================================================================
  document.querySelectorAll('.tab').forEach((btn) => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('.tab').forEach((b) => b.classList.remove('active'));
      document.querySelectorAll('.panel').forEach((p) => p.classList.remove('active'));
      btn.classList.add('active');
      $(btn.dataset.target).classList.add('active');
    });
  });

  // ========================================================================
  //  TOOL 1 — Vendor Categorisation
  // ========================================================================
  const V = { rows: null, model: null };

  wireDrop('vDrop', 'vInput', 'vFileName', (file) => {
    hide('vErr');
    readSheet(file).then((rows) => { V.rows = rows; $('vProcess').disabled = false; $('vReady').textContent = 'Ready — click Analyse.'; })
      .catch((err) => { showErr('vErr', err.message); V.rows = null; $('vProcess').disabled = true; });
  });

  $('vProcess').addEventListener('click', () => {
    hide('vErr');
    if (!V.rows) return;
    try {
      V.model = APCore.analyseVendors(V.rows);
      renderVendors(V.model);
      $('vResults').classList.remove('hidden');
      $('vResults').scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    } catch (err) { showErr('vErr', err.message); }
  });

  function renderVendors(model) {
    const s = model.stats;
    $('vTiles').innerHTML =
      tile('Vendors > 1 COA', s.vendorsMultiCOA, s.vendorsMultiCOA ? 'warnv' : 'good') +
      tile('Vendors in file', s.vendorsTotal) +
      tile('Transactions used', s.transactionsConsidered) +
      tile('“-Split-” skipped', s.skippedSplit);

    let html = '<thead><tr><th>Vendor Name</th><th>COA’s</th><th>Month(s) Used</th></tr></thead><tbody>';
    if (!model.vendors.length) {
      html += '<tr><td colspan="3" class="muted">No vendor is booked under more than one COA. 🎉</td></tr>';
    } else {
      model.vendors.forEach((v) => {
        v.coas.forEach((coa, ci) => {
          const first = ci === 0;
          html += `<tr class="${first ? 'vend-first' : ''}">` +
            `<td class="vend-name">${first ? esc(v.vendor) + ` <span class="muted">(${v.coaCount})</span>` : ''}</td>` +
            `<td>${esc(coa.coa)}</td>` +
            `<td class="wrap">${esc(coa.months.join(', '))}</td></tr>`;
        });
      });
    }
    html += '</tbody>';
    $('vTable').innerHTML = html;
    $('vCount').textContent = model.vendors.length;
    $('vDownload').disabled = !model.vendors.length;
  }

  $('vDownload').addEventListener('click', async () => {
    if (!V.model) return;
    const wb = APXlsx.buildVendorWorkbook(ExcelJS, V.model, {});
    const buf = await wb.xlsx.writeBuffer();
    download(buf, 'Vendor_Categorisation_Multi_COA.xlsx');
    badge('vDlBadge', 'Downloaded ✓');
  });

  // ========================================================================
  //  TOOL 2 — COGS Reconciliation
  // ========================================================================
  const C = { rows: null, model: null };

  wireDrop('cDrop', 'cInput', 'cFileName', (file) => {
    hide('cErr');
    readSheet(file).then((rows) => { C.rows = rows; $('cProcess').disabled = false; $('cReady').textContent = 'Ready — click Reconcile.'; })
      .catch((err) => { showErr('cErr', err.message); C.rows = null; $('cProcess').disabled = true; });
  });

  $('cProcess').addEventListener('click', () => {
    hide('cErr');
    if (!C.rows) return;
    try {
      C.model = APCore.analyseCogs(C.rows);
      renderCogs(C.model);
      $('cResults').classList.remove('hidden');
      $('cResults').scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    } catch (err) { showErr('cErr', err.message); }
  });

  function statusCell(status) {
    const cls = status === 'OK' ? 'status-OK' : 'status-bad';
    return `<span class="status-pill ${cls}">${esc(status)}</span>`;
  }

  function renderCogs(model) {
    const s = model.stats;
    $('cTiles').innerHTML =
      tile('Bills reviewed', s.reviewed) +
      tile('Distinct accounts', s.distinctAccounts) +
      tile('Need correction', s.flagged, s.flagged ? 'warnv' : 'good') +
      tile('No account #', s.withoutAccount);

    // Summary line
    $('cSummaryLine').innerHTML =
      `${s.totalBills} bills in file · ${s.pharmacyExcluded} Pharmacy Expense excluded · ` +
      `${s.consistent} consistent · <b>${s.categoryMismatch}</b> category mismatch · ` +
      `<b>${s.classMismatch}</b> class mismatch.`;

    // Typo notes
    if (model.typoNotes.length) {
      $('cTypo').classList.remove('hidden');
      $('cTypo').innerHTML = '<b>⚠ Possible data-entry typos</b> (kept as distinct keys — confirm against source):<ul>' +
        model.typoNotes.map((n) => `<li>${esc(n.relation)} — payee <b>${esc(n.payee)}</b></li>`).join('') + '</ul>';
    } else { $('cTypo').classList.add('hidden'); }

    // Account Reconciliation table (mismatches first, already sorted; show flagged + top few OK)
    let html = '<thead><tr><th>Key</th><th>Account # / Name</th><th>#Bills</th><th class="num">Total $</th>' +
      '<th>Categories (count)</th><th>Classes (count)</th><th>Status</th></tr></thead><tbody>';
    const show = model.groups.filter((g) => g.status !== 'OK')
      .concat(model.groups.filter((g) => g.status === 'OK').slice(0, 20));
    show.forEach((g) => {
      html += `<tr class="${g.status !== 'OK' ? 'flagrow' : ''}">` +
        `<td>${esc(g.keyType)}</td><td class="mono wrap">${esc(g.key)}</td>` +
        `<td class="num">${g.billCount}</td><td class="num">${money(g.total)}</td>` +
        `<td class="wrap">${esc(g.catText)}</td><td class="wrap">${esc(g.classText)}</td>` +
        `<td>${statusCell(g.status)}</td></tr>`;
    });
    if (model.groups.filter((g) => g.status === 'OK').length > 20) {
      html += `<tr><td colspan="7" class="muted">…plus ${model.groups.filter((g) => g.status === 'OK').length - 20} more consistent accounts (all in the download).</td></tr>`;
    }
    html += '</tbody>';
    $('cReconTable').innerHTML = html;
    $('cReconCount').textContent = model.groups.length;

    // Exceptions detail
    let eh = '<thead><tr><th>Src Row</th><th>Date</th><th>Bill No.</th><th>Payee</th><th>Account #</th>' +
      '<th>Class (posted)</th><th>Majority Class</th><th>Category</th><th class="num">Total $</th></tr></thead><tbody>';
    if (!model.exceptions.length) {
      eh += '<tr><td colspan="9" class="muted">No flagged accounts — nothing to correct. 🎉</td></tr>';
    } else {
      model.exceptions.forEach((e) => {
        eh += '<tr>' +
          `<td>${e.srcRow}</td><td>${esc(e.date)}</td><td class="mono">${esc(e.no)}</td>` +
          `<td class="wrap">${esc(e.payee)}</td><td class="mono wrap">${esc(e.keyDisplay)}</td>` +
          `<td class="${e.isMinorityClass ? 'minority' : ''}">${esc(e.klass)}</td>` +
          `<td>${esc(e.majorityClass)}</td>` +
          `<td class="${e.isMinorityCat ? 'minority' : ''} wrap">${esc(e.category)}</td>` +
          `<td class="num">${money(e.total)}</td></tr>`;
      });
    }
    eh += '</tbody>';
    $('cExcTable').innerHTML = eh;
    $('cExcCount').textContent = model.exceptions.length;

    $('cDownload').disabled = false;
  }

  $('cDownload').addEventListener('click', async () => {
    if (!C.model) return;
    const wb = APXlsx.buildCogsWorkbook(ExcelJS, C.model);
    const buf = await wb.xlsx.writeBuffer();
    download(buf, 'COGS_Reconciliation.xlsx');
    badge('cDlBadge', 'Downloaded ✓');
  });

  // ---- small helpers ------------------------------------------------------
  function showErr(id, msg) { const el = $(id); el.textContent = msg; el.classList.remove('hidden'); }
  function hide(id) { $(id).classList.add('hidden'); }
  function badge(id, text) { const el = $(id); el.textContent = text; el.className = 'badge ok'; }
})();
