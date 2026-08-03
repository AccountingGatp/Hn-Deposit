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
    const months = model.months || [];
    const monthTh = months.map((m) => `<th class="num">${esc(m.label)}</th>`).join('');

    $('cTiles').innerHTML =
      tile('Bills reviewed', s.reviewed) +
      tile('Distinct GLs', s.distinctAccounts) +
      tile('Consistent', s.consistent, 'good') +
      tile('Need changes', s.inconsistent, s.inconsistent ? 'warnv' : 'good');

    $('cSummaryLine').innerHTML =
      `${s.totalBills} bills · <b>${s.dueToFromExcluded}</b> “Due to/Due from” eliminated · ${s.monthsCovered} months · ` +
      `<b>${s.consistent}</b> GLs consistent across all months · <b>${s.inconsistent}</b> need changes ` +
      `(${s.categoryMismatch} category, ${s.classMismatch} class) · ${s.withoutAccount} without an account #.`;

    // Typo notes
    if (model.typoNotes.length) {
      $('cTypo').classList.remove('hidden');
      $('cTypo').innerHTML = '<b>⚠ Possible data-entry typos</b> (kept as distinct GL keys — confirm against source):<ul>' +
        model.typoNotes.map((n) => `<li>${esc(n.relation)} — payee <b>${esc(n.payee)}</b></li>`).join('') + '</ul>';
    } else { $('cTypo').classList.add('hidden'); }

    // Reconciliation (consistent GLs) — month grid (activity per month)
    let html = '<thead><tr><th>Account # / GL</th><th>Category (GL)</th><th>Class</th><th class="num">#Mo</th>' +
      `<th class="num">#Bills</th><th class="num">Total $</th>${monthTh}</tr></thead><tbody>`;
    const span1 = 6 + months.length;
    if (!model.reconciliation.length) {
      html += `<tr><td colspan="${span1}" class="muted">No fully-consistent GLs found.</td></tr>`;
    } else {
      model.reconciliation.slice(0, 15).forEach((a) => {
        const mc = a.perMonth.map((pm) => `<td class="num">${pm.count || ''}</td>`).join('');
        html += `<tr><td class="mono wrap">${esc(a.key)}</td><td class="wrap">${esc(a.singleCategory)}</td>` +
          `<td class="wrap">${esc(a.singleClass)}</td><td class="num">${a.monthsActive}</td>` +
          `<td class="num">${a.billCount}</td><td class="num">${money(a.total)}</td>${mc}</tr>`;
      });
      if (model.reconciliation.length > 15) {
        html += `<tr><td colspan="${span1}" class="muted">…plus ${model.reconciliation.length - 15} more consistent GLs (all in the Reconciliation tab of the download).</td></tr>`;
      }
    }
    html += '</tbody>';
    $('cReconTable').innerHTML = html;
    $('cReconCount').textContent = model.reconciliation.length;

    // Inconsistencies — month grid, changing months highlighted
    let eh = '<thead><tr><th>Account # / GL</th><th>Field</th><th>Suggested [review]</th>' +
      `${monthTh}</tr></thead><tbody>`;
    const span2 = 3 + months.length;
    if (!model.inconsistencies.length) {
      eh += `<tr><td colspan="${span2}" class="muted">No inconsistencies — every GL is consistent across the months. 🎉</td></tr>`;
    } else {
      model.inconsistencies.forEach((a) => {
        const addRow = (field, suggested, pick) => {
          const mc = a.perMonth.map((pm) => { const info = pick(pm); return `<td class="wrap ${info.mismatch ? 'minority' : ''}">${esc(info.text)}</td>`; }).join('');
          eh += `<tr class="flagrow"><td class="mono wrap">${esc(a.key)}</td><td>${esc(field)}</td><td class="wrap">${esc(suggested)}</td>${mc}</tr>`;
        };
        if (a.catMis) addRow('Category', a.majorityCategory, (pm) => ({ text: pm.cat, mismatch: pm.catMismatch }));
        if (a.clsMis) addRow('Class', a.majorityClass, (pm) => ({ text: pm.cls, mismatch: pm.clsMismatch }));
      });
    }
    eh += '</tbody>';
    $('cExcTable').innerHTML = eh;
    $('cExcCount').textContent = model.inconsistencies.length;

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
