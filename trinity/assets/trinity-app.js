/* trinity-app.js — UI controller: file reading, results view, downloads. */
(function () {
  'use strict';
  const $ = (id) => document.getElementById(id);
  const C = window.TrinityCore;
  const state = { src: null, ar: null, srcName: '', arName: '', res: null, tab: 'import' };
  const fmt = (n) => (n === null || n === undefined || Number.isNaN(n) ? '' : n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }));
  const money = (n) => (n < 0 ? '−$' + fmt(-n) : '$' + fmt(n));
  const esc = (s) => String(s === null || s === undefined ? '' : s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

  function readMatrix(file) {
    return new Promise((resolve, reject) => {
      const r = new FileReader();
      r.onload = (e) => {
        try {
          const wb = XLSX.read(e.target.result, { type: 'array' });
          const ws = wb.Sheets[wb.SheetNames[0]];
          resolve(XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: false }));
        } catch (err) { reject(new Error('Could not read "' + file.name + '": ' + err.message)); }
      };
      r.onerror = () => reject(new Error('Could not read "' + file.name + '".'));
      r.readAsArrayBuffer(file);
    });
  }

  function hookDrop(dropId, inputId, nameId, key) {
    const drop = $(dropId), input = $(inputId);
    const take = async (file) => {
      if (!file) return;
      $(nameId).textContent = '⏳ ' + file.name;
      try {
        state[key] = await readMatrix(file);
        state[key + 'Name'] = file.name;
        $(nameId).textContent = '✔ ' + file.name + ' (' + Math.max(0, state[key].length - 1).toLocaleString() + ' rows)';
        if (key === 'src') guessMonth();
      } catch (err) { state[key] = null; $(nameId).textContent = ''; showErr(err.message); }
      refreshReady();
    };
    input.addEventListener('change', () => take(input.files[0]));
    ['dragenter', 'dragover'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('dragover'); }));
    ['dragleave', 'drop'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('dragover'); }));
    drop.addEventListener('drop', (e) => take(e.dataTransfer.files[0]));
  }

  function guessMonth() {
    try {
      const S = C.matrixToObjects(state.src);
      const cnt = {};
      for (const r of S.rows) { const s = C.toSerial(r['Remit date']); if (!Number.isNaN(s)) { const k = C.serialToISO(s).slice(0, 7); cnt[k] = (cnt[k] || 0) + 1; } }
      const top = Object.entries(cnt).sort((a, b) => b[1] - a[1])[0];
      if (top && !$('mon').dataset.touched) $('mon').value = C.monthLabel(top[0]);
    } catch (e) { /* ignore */ }
  }

  function refreshReady() {
    const ok = !!(state.src && state.ar);
    $('runBtn').disabled = !ok;
    $('readyHint').textContent = ok ? 'Ready.' : 'Upload both files to enable.';
  }
  function showErr(msg) { $('errBox').textContent = msg; $('errBox').classList.remove('hidden'); }
  function clearErr() { $('errBox').classList.add('hidden'); }

  function run() {
    clearErr();
    $('runBtn').disabled = true; $('runBtn').textContent = '⏳ Working…';
    setTimeout(() => {
      try {
        state.res = C.process(state.src, state.ar);
        if (!$('mon').value.trim()) $('mon').value = C.monthLabel(state.res.monthKey) || 'Month';
        render();
        $('resultsCard').classList.remove('hidden');
        $('resultsCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
      } catch (err) {
        $('resultsCard').classList.add('hidden');
        showErr(err.message || String(err));
        console.error(err);
      } finally {
        $('runBtn').disabled = false; $('runBtn').textContent = '⚙️ Build payment import';
      }
    }, 30);
  }

  function mon() { return ($('mon').value.trim() || 'Month').replace(/[^\w-]+/g, '_'); }

  function render() {
    const r = state.res;
    const tiles = [
      ['Source total', money(r.SRC_TOTAL), r.srcRows.toLocaleString() + ' remit lines', ''],
      ['Import total', money(r.IMP_TOTAL), r.finalRows.length.toLocaleString() + ' rows', 'good'],
      ['Advance total', money(r.ADV_TOTAL), r.adv.length + ' rows · ' + (r.advPct * 100).toFixed(1) + '% of source', r.advPct > 0.1 ? 'warnv' : ''],
      ['Tie-out difference', money(r.DIFF), r.DIFF === 0 ? 'Import + Advance = Source ✔' : 'Must be $0.00', r.DIFF === 0 ? 'good' : 'warnv'],
    ];
    $('tiles').innerHTML = tiles.map(([k, v, s, cls]) => '<div class="tile ' + cls + '"><div class="k">' + k + '</div><div class="v">' + v + '</div><div class="muted" style="font-size:12px;margin-top:2px;">' + s + '</div></div>').join('');
    const lbl = { stop: 'STOP', warn: 'CHECK', info: 'NOTE' };
    $('alerts').innerHTML = r.alerts.map((a) => '<div class="alert ' + a.level + '"><b>' + lbl[a.level] + '</b>' + esc(a.text) + '</div>').join('');
    $('checksTable').innerHTML = '<thead><tr><th>#</th><th>Check</th><th>Result</th><th>Detail</th></tr></thead><tbody>' +
      r.checks.map((c) => '<tr><td>' + c.n + '</td><td>' + esc(c.name) + '</td><td class="' + (c.pass ? 'pass' : 'fail') + '">' + (c.pass ? '✔ PASS' : '✘ FAIL') + '</td><td>' + esc(c.result) + '</td></tr>').join('') + '</tbody>';
    const stops = r.alerts.filter((a) => a.level === 'stop').length;
    $('dlBadge').className = 'badge ' + (stops ? 'bad' : 'ok');
    $('dlBadge').textContent = stops ? stops + ' stop item(s) — reviewer must clear before import' : 'All checks passed — ready for reviewer approval';
    $('noteBox').textContent = C.reviewerNote(r, $('mon').value.trim() || 'Month');
    renderTabs();
  }

  const date = (s) => C.serialToISO(s);
  const VIEWS = {
    import: { t: 'Import', rows: (r) => r.finalRows, cols: [['Ref No', (x) => x.refNo], ['Remit date', (x) => date(x.remit)], ['Customer', (x) => x.customer], ['Invoice number', (x) => x.inv], ['Remit amt', (x) => x.amt, 1], ['Source', (x) => x.src]] },
    adv: { t: 'Advance', rows: (r) => r.adv, cols: [['ID', (x) => x.ID], ['Rx number', (x) => x.rx], ['Payer name', (x) => x.name], ['Dispense', (x) => date(x.disp)], ['Remit date', (x) => date(x.remit)], ['Invoice number', (x) => x.inv], ['Remit amt', (x) => x.amt, 1], ['Reason', (x) => x.advSource]] },
    log: { t: 'Review_Log', rows: (r) => r.log, cols: [['Step', (x) => x.Step], ['ID', (x) => x.ID], ['Rx', (x) => x.Rx], ['Invoice', (x) => x.Invoice], ['Amount', (x) => x.Amount, 1], ['Action', (x) => x.Action]] },
    rest: { t: 'Record Rest', rows: (r) => r.rest, cols: [['ID', (x) => x.ID], ['Rx number', (x) => x.rx], ['Invoice number', (x) => x.inv], ['Remit amt', (x) => x.amt, 1], ['Arbal_D6', (x) => x.arbalD6, 1], ['DifferenceRest', (x) => x.diffRest, 1], ['Bucket', (x) => x.bucket]] },
    gr01: { t: 'RecordGr0_1', rows: (r) => r.inv1, cols: [['ID', (x) => x.ID], ['Rx number', (x) => x.rx], ['Invoice numberN', (x) => x.invN], ['Remit amt', (x) => x.amt, 1], ['Arbal_1', (x) => x.arbal1, 1], ['diff_1', (x) => x.diff1, 1]] },
    pivot: { t: 'Deposit pivot', rows: (r) => r.pivot, cols: [['Remit date', (x) => date(x.remit)], ['Check/ACH number', (x) => x.check], ['SumOfRemit amt', (x) => x.amt, 1]] },
  };
  function renderTabs() {
    const r = state.res;
    $('tabs').innerHTML = Object.entries(VIEWS).map(([k, v]) => '<button role="tab" data-k="' + k + '" class="' + (k === state.tab ? 'on' : '') + '">' + v.t + '<span class="c">' + v.rows(r).length.toLocaleString() + '</span></button>').join('');
    renderView();
  }
  function renderView() {
    const v = VIEWS[state.tab], all = v.rows(state.res);
    const q = $('filter').value.trim().toLowerCase();
    const rows = q ? all.filter((x) => v.cols.some(([, f]) => String(f(x) ?? '').toLowerCase().indexOf(q) !== -1)) : all;
    const shown = rows.slice(0, 1000);
    $('tabCount').textContent = rows.length.toLocaleString() + ' row(s)' + (rows.length > shown.length ? ' — showing first 1,000 (full list in the workbook)' : '') +
      (v.cols.some((c) => c[2]) && rows.length ? ' · total ' + money(C.r2(rows.reduce((s, x) => s + (Number(v.cols.find((c) => c[2])[1](x)) || 0), 0))) : '');
    $('viewTable').innerHTML = '<thead><tr>' + v.cols.map((c) => '<th>' + c[0] + '</th>').join('') + '</tr></thead><tbody>' +
      (shown.length ? shown.map((x) => '<tr>' + v.cols.map(([, f, isNum]) => isNum ? '<td class="num">' + fmt(f(x)) + '</td>' : '<td>' + esc(f(x)) + '</td>').join('') + '</tr>').join('')
        : '<tr><td colspan="' + v.cols.length + '" class="muted">No rows.</td></tr>') + '</tbody>';
  }

  async function download(wb, name) {
    const buf = await wb.xlsx.writeBuffer();
    saveBlob(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), name);
  }
  function saveBlob(blob, name) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  }
  async function withBusy(btn, fn) {
    const t = btn.textContent; btn.disabled = true; btn.textContent = '⏳ Building…';
    try { await fn(); } catch (e) { showErr('Download failed: ' + e.message); console.error(e); } finally { btn.disabled = false; btn.textContent = t; }
  }

  hookDrop('dropSrc', 'srcInput', 'srcFileName', 'src');
  hookDrop('dropAr', 'arInput', 'arFileName', 'ar');
  $('mon').addEventListener('input', () => { $('mon').dataset.touched = '1'; if (state.res) $('noteBox').textContent = C.reviewerNote(state.res, $('mon').value.trim() || 'Month'); });
  $('runBtn').addEventListener('click', run);
  $('dlImport').addEventListener('click', (e) => withBusy(e.currentTarget, () => download(TrinityXlsx.buildImport(ExcelJS, state.res), 'Import_Trinity_' + mon() + '.xlsx')));
  $('dlWorking').addEventListener('click', (e) => withBusy(e.currentTarget, () => download(TrinityXlsx.buildWorking(ExcelJS, state.res, mon()), 'Working_Trinity_' + mon() + '.xlsx')));
  $('dlNote').addEventListener('click', () => saveBlob(new Blob([$('noteBox').textContent], { type: 'text/plain' }), 'Reviewer_Note_Trinity_' + mon() + '.txt'));
  $('copyNote').addEventListener('click', async (e) => { try { await navigator.clipboard.writeText($('noteBox').textContent); e.currentTarget.textContent = '✔ Copied'; } catch (_) { e.currentTarget.textContent = 'Select and copy manually'; } });
  $('tabs').addEventListener('click', (e) => { const b = e.target.closest('button[data-k]'); if (!b) return; state.tab = b.dataset.k; renderTabs(); });
  $('filter').addEventListener('input', renderView);
})();
