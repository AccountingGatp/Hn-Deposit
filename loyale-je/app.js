/* app.js — UI controller. Ties the DOM to LJCore (logic) and LJXlsx (workbook). */
(function () {
  'use strict';

  const $ = (id) => document.getElementById(id);
  const state = { src: null, res: null, fileName: '', tab: '11007' };
  const fmt2 = (n) => (typeof n === 'number' && isFinite(n)
    ? n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '');
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const tile = (k, v, cls) => '<div class="tile ' + (cls || '') + '"><div class="k">' + k + '</div><div class="v">' + v + '</div></div>';

  function showErr(msg) {
    const box = $('errBox');
    box.classList.toggle('hidden', !msg);
    box.innerHTML = msg ? '⚠ ' + msg : '';
  }

  function handleFile(file) {
    state.fileName = file.name;
    $('srcFileName').textContent = '✓ ' + file.name;
    showErr('');
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        state.src = LJCore.readSource(XLSX, new Uint8Array(e.target.result));
        if (!state.src.rows.length) throw new Error('The Dataformat tab has no rows with a Date.');
        state.res = LJCore.build(state.src);
        render();
      } catch (err) {
        state.src = state.res = null;
        $('resultsCard').classList.add('hidden');
        $('downloadCard').classList.add('hidden');
        showErr(esc(err.message));
      }
    };
    reader.onerror = () => showErr('Could not read the file.');
    reader.readAsArrayBuffer(file);
  }

  function render() {
    const { src, res } = state;
    const t = res.totals;
    const chk = LJCore.checks(res);
    const allPass = !res.blocked && chk.every((c) => c.pass);

    // Blocking problems (SOP §4.5: stop and report)
    const bb = $('blockBox');
    if (res.blocked) {
      let h = '<b>STOP: the workbook cannot be built until these are fixed in the source file.</b><ul>';
      res.errors.forEach((e) => {
        h += '<li>Row ' + e.excelRow + ', Ref ' + esc(e.ref) + ': Deposit ' + fmt2(e.dep) + ' ≠ Hn ' + fmt2(e.hn) +
          ' + Difference ' + fmt2(e.diff) + ' + other ' + fmt2(e.oth) + ' (off by ' + fmt2(e.gap) + ')</li>';
      });
      res.problems.forEach((p) => { h += '<li>' + esc(p) + '</li>'; });
      bb.innerHTML = h + '</ul>';
      bb.classList.remove('hidden');
    } else bb.classList.add('hidden');

    $('tiles').innerHTML = [
      tile('11001 · Undeposited', res.und.length + ' JEs<div class="muted" style="font-size:14px;font-weight:700">$' + fmt2(t.und) + '</div>'),
      tile('11007 · Unapplied', res.una.length + ' JEs<div class="muted" style="font-size:14px;font-weight:700">$' + fmt2(t.una) + '</div>'),
      tile('Deposits (' + src.rows.length + ' rows)', '$' + fmt2(t.deposits)),
      tile('JE Check', allPass ? 'ALL PASS' : 'FAIL', allPass ? 'good' : 'warnv'),
    ].join('');

    // Notes
    const notes = [];
    src.warnings.forEach((w) => notes.push('<div class="note">' + esc(w) + '</div>'));
    if (res.manual.length) {
      notes.push('<div class="note"><b>' + res.manual.length + ' row(s) sent to Manual Review ($' + fmt2(t.manualDep) +
        ').</b> They are not posted. JE Check takes them out of the expected totals.</div>');
    }
    $('notes').innerHTML = notes.join('');

    // JE Check table
    let h = '<thead><tr><th>Check</th><th class="num">Value</th><th class="num">Expected</th><th>Status</th></tr></thead><tbody>';
    chk.forEach((c) => {
      const f = (x) => (c.money ? fmt2(x) : x);
      h += '<tr class="' + (c.pass ? '' : 'fail') + '"><td>' + esc(c.label) + '</td><td class="num">' + f(c.value) +
        '</td><td class="num">' + f(c.expected) + '</td><td><span class="badge ' + (c.pass ? 'ok">PASS' : 'bad">FAIL') + '</span></td></tr>';
    });
    $('checkTable').innerHTML = h + '</tbody>';

    // Summary tab cross-check
    const sc = LJCore.summaryCheck(src, res);
    const scItems = sc.items.filter((i) => i.summaryVal !== null || i.rowTotal !== 0);
    $('summaryWrap').classList.toggle('hidden', !sc.found);
    if (sc.found) {
      h = '<thead><tr><th>Column</th><th class="num">Dataformat rows</th><th class="num">Summary tab</th><th>Result</th></tr></thead><tbody>';
      scItems.forEach((i) => {
        const r = i.agree === null ? '<span class="muted">not found on Summary</span>'
          : '<span class="badge ' + (i.agree ? 'ok">Agrees' : 'bad">Disagrees by ' + fmt2(i.rowTotal - i.summaryVal)) + '</span>';
        h += '<tr class="' + (i.agree === false ? 'fail' : '') + '"><td>' + esc(i.label) + '</td><td class="num">' + fmt2(i.rowTotal) +
          '</td><td class="num">' + (i.summaryVal === null ? '' : fmt2(i.summaryVal)) + '</td><td>' + r + '</td></tr>';
      });
      $('summaryTable').innerHTML = h + '</tbody>';
    }

    // Splits
    $('splitWrap').classList.toggle('hidden', !res.splits.length);
    $('splitCount').textContent = res.splits.length;
    h = '<thead><tr><th>Reference No</th><th class="num">Deposit Amount</th><th class="num">HN - Undeposited (11001)</th><th class="num">Difference (11007)</th></tr></thead><tbody>';
    res.splits.forEach((s) => {
      h += '<tr><td>' + esc(s.ref) + '</td><td class="num">' + fmt2(s.dep) + '</td><td class="num">' + fmt2(s.hn) + '</td><td class="num">' + fmt2(s.diff) + '</td></tr>';
    });
    $('splitTable').innerHTML = h + '</tbody>';

    // Manual review
    $('manualWrap').classList.toggle('hidden', !res.manual.length);
    $('manualCount').textContent = res.manual.length;
    h = '<thead><tr><th>Row</th><th>Date</th><th>Reference No</th><th class="num">Deposit Amount</th><th>Unmapped amounts</th></tr></thead><tbody>';
    res.manual.forEach((m) => {
      h += '<tr><td>' + m.excelRow + '</td><td>' + LJCore.fmtDate(m.date) + '</td><td>' + esc(m.ref) + '</td><td class="num">' +
        fmt2(m.dep) + '</td><td>' + esc(m.cols.join(', ')) + '</td></tr>';
    });
    $('manualTable').innerHTML = h + '</tbody>';

    renderPreview();

    $('outName').value = LJCore.outputName(state.fileName, res);
    const b = $('dlBadge');
    $('downloadBtn').disabled = res.blocked;
    if (res.blocked) { b.className = 'badge bad'; b.textContent = 'Blocked: fix the source rows listed above'; }
    else if (!allPass) { b.className = 'badge bad'; b.textContent = 'A check failed. Review before using the file.'; }
    else { b.className = 'badge ok'; b.textContent = '✓ All checks PASS'; }

    $('resultsCard').classList.remove('hidden');
    $('downloadCard').classList.remove('hidden');
    $('resultsCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function renderPreview() {
    const res = state.res;
    const lines = state.tab === '11001' ? LJCore.tabLines(res.und, LJCore.UND) : LJCore.tabLines(res.una, LJCore.UNA);
    let h = '<thead><tr>' + LJXlsx.HDR.map((x, i) => '<th' + (i === 4 ? ' class="num"' : '') + '>' + x + '</th>').join('') + '</tr></thead><tbody>';
    if (!lines.length) h += '<tr><td colspan="10" class="muted">No entries for this tab.</td></tr>';
    lines.forEach((l) => {
      h += '<tr class="' + (l.amount >= 0 ? 'dr' : 'cr') + '"><td>' + esc(l.ref) + '</td><td>' + LJCore.fmtDate(l.date, 'mm-dd-yy') +
        '</td><td>' + esc(l.ref) + '</td><td>' + esc(l.account) + '</td><td class="num">' + l.amount.toFixed(2) + '</td><td>' +
        esc(l.ref) + '</td><td></td><td></td><td>' + LJCore.CLASS + '</td><td></td></tr>';
    });
    $('previewTable').innerHTML = h + '</tbody>';
    Array.prototype.forEach.call(document.querySelectorAll('#previewTabs .tab'), (b) =>
      b.classList.toggle('active', b.getAttribute('data-tab') === state.tab));
  }

  async function download() {
    try {
      if (!state.res || state.res.blocked) return;
      const wb = LJXlsx.buildWorkbook(ExcelJS, LJCore, state.src, state.res);
      const buf = await wb.xlsx.writeBuffer();
      const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      let name = ($('outName').value.trim() || LJCore.outputName(state.fileName, state.res)).replace(/[\\/:*?"<>|]+/g, '-');
      if (!/\.xlsx$/i.test(name)) name += '.xlsx';
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url; a.download = name; document.body.appendChild(a); a.click();
      setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 1000);
    } catch (e) {
      showErr('Could not build the workbook: ' + esc(e.message));
    }
  }

  document.addEventListener('DOMContentLoaded', () => {
    const drop = $('dropSrc'), input = $('srcInput');
    input.addEventListener('change', (e) => { if (e.target.files[0]) handleFile(e.target.files[0]); e.target.value = ''; });
    ['dragover', 'dragenter'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('dragover'); }));
    ['dragleave', 'drop'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('dragover'); }));
    drop.addEventListener('drop', (e) => { if (e.dataTransfer.files[0]) handleFile(e.dataTransfer.files[0]); });
    $('downloadBtn').addEventListener('click', download);
    $('previewTabs').addEventListener('click', (e) => {
      const b = e.target.closest('.tab'); if (!b || !state.res) return;
      state.tab = b.getAttribute('data-tab'); renderPreview();
    });
  });
})();
