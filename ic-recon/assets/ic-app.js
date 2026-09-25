/* ic-app.js — UI controller. Ties the DOM to ICCore (engine) and ICXlsx (workbook). */
(function () {
  'use strict';

  const $ = (id) => document.getElementById(id);
  const IC = window.ICCore;
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const money = (n) => (n == null ? '' : IC.fmtMoney(n));

  const state = {
    files: [],        // {name, ledgers, errors, warnings}
    res: null,
    cpOverrides: {}, codeOverrides: {}, classOverrides: {}, drOverrides: {}, categoryOverrides: {},
  };

  // ---------------------------------------------------------------- files
  function readFile(file) {
    return new Promise((resolve) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        const out = { name: file.name, ledgers: [], errors: [], warnings: [] };
        try {
          const wb = XLSX.read(e.target.result, { type: 'array', cellDates: false });
          const multi = wb.SheetNames.length > 1;
          for (const sn of wb.SheetNames) {
            const matrix = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: '' });
            const label = multi ? file.name + ' [' + sn + ']' : file.name;
            const p = IC.parseLedgerMatrix(matrix, label);
            if (p.ledgers.length) { out.ledgers.push(...p.ledgers); out.warnings.push(...p.warnings); }
            else if (!multi) out.errors.push(...p.errors);
          }
          if (!out.ledgers.length && !out.errors.length) out.errors.push(file.name + ': no sheet could be read as an intercompany ledger.');
        } catch (err) { out.errors.push(file.name + ': ' + err.message); }
        resolve(out);
      };
      reader.onerror = () => resolve({ name: file.name, ledgers: [], errors: [file.name + ': could not read the file.'], warnings: [] });
      reader.readAsArrayBuffer(file);
    });
  }

  async function addFiles(list) {
    const files = [...list].filter((f) => /\.(xlsx|xls|csv)$/i.test(f.name));
    if (!files.length) return;
    const parsed = await Promise.all(files.map(readFile));
    for (const p of parsed) {
      state.files = state.files.filter((f) => f.name !== p.name);
      state.files.push(p);
    }
    state.files.sort((a, b) => a.name.localeCompare(b.name));
    renderFiles();
    if (state.res) recompute();
  }

  function renderFiles() {
    $('fileList').innerHTML = state.files.map((f, i) => {
      const bad = f.errors.length;
      const n = f.ledgers.length;
      return '<span class="chip' + (bad ? ' bad' : '') + '" title="' + esc(bad ? f.errors.join('\n') : f.ledgers.map((L) => L.entityRaw + ' — ' + L.title).join('\n')) + '">' +
        (bad ? '⚠ ' : '✓ ') + esc(f.name) + (n > 1 ? ' (' + n + ' accounts)' : '') + '<button data-i="' + i + '" title="Remove">×</button></span>';
    }).join('');
    $('fileList').querySelectorAll('button').forEach((b) => b.addEventListener('click', (e) => {
      e.preventDefault();
      state.files.splice(+b.dataset.i, 1);
      renderFiles();
      if (state.res) recompute();
    }));
    const nL = allLedgers().length;
    $('runBtn').disabled = nL < 2;
    const errs = state.files.filter((f) => f.errors.length).length;
    $('readyHint').textContent = nL < 2 ? 'Upload at least two ledgers to enable.' : nL + ' ledger(s) read from ' + state.files.length + ' file(s)' + (errs ? ' · ' + errs + ' file(s) failed the format check (see ⚠)' : '') + '.';
  }
  const allLedgers = () => [].concat(...state.files.map((f) => f.ledgers));

  // ---------------------------------------------------------------- run
  function opts() {
    return {
      periodEnd: $('periodEnd').value || null,
      maxDays: Math.max(0, parseInt($('maxDays').value, 10) || 0),
      aliases: IC.parseAliases($('aliases').value),
      combos: $('combos').checked,
      cpOverrides: state.cpOverrides, codeOverrides: state.codeOverrides,
      classOverrides: state.classOverrides, drOverrides: state.drOverrides,
      categoryOverrides: state.categoryOverrides,
    };
  }

  function recompute() {
    showErr('');
    const ledgers = allLedgers();
    if (ledgers.length < 2) { $('resultsCard').classList.add('hidden'); state.res = null; return; }
    try {
      state.res = IC.run(ledgers, opts());
      state.res.fileErrors = [].concat(...state.files.map((f) => f.errors));
      state.res.fileWarnings = [].concat(...state.files.map((f) => f.warnings));
      if (!$('periodEnd').value) $('periodEnd').value = IC.isoDate(state.res.periodEnd);
      render();
      $('resultsCard').classList.remove('hidden');
    } catch (e) {
      console.error(e);
      showErr('The reconciliation failed: ' + e.message);
    }
  }

  function showErr(msg) {
    const box = $('errBox');
    if (!msg) { box.classList.add('hidden'); box.textContent = ''; return; }
    box.classList.remove('hidden'); box.textContent = '⚠ ' + msg;
  }

  // ---------------------------------------------------------------- render
  function render() {
    const r = state.res;
    const T = r.totals;
    $('tiles').innerHTML = [
      tile('Pairs reconciled', r.pairs.length + (r.unpaired.length ? ' <span class="small muted">+' + r.unpaired.length + ' unpaired</span>' : '')),
      tile('All tie to $0.00', r.allTie ? 'Yes' : 'No', r.allTie ? 'good' : 'warnv'),
      tile('Missing items', T.count + ' · ' + IC.usd(T.total)),
      tile('Genuine / misposted', IC.usd(T.genuine + T.misposted), T.genuine + T.misposted ? 'warnv' : 'good'),
      tile('Timing', IC.usd(T.timing)),
    ].join('');

    const stops = [].concat(r.fileErrors || [], r.stops);
    $('stopBox').innerHTML = stops.length
      ? '<div class="alert stop"><b>⛔ Stop and ask (SOP §9) — ' + stops.length + ' item(s) need a decision</b><ul>' + stops.map((s) => '<li>' + esc(s) + '</li>').join('') + '</ul></div>'
      : '<div class="alert okbox"><b>✓ No stop-and-ask conditions.</b>Every ledger rebuilt to its stated balance, every account mapped, opening balances agree and every pair ties to $0.00.</div>';
    const warns = [].concat(r.fileWarnings || [], r.warnings);
    $('warnBox').innerHTML = warns.length ? '<div class="alert warnbox"><b>Assumptions &amp; warnings to confirm</b><ul>' + warns.map((s) => '<li>' + esc(s) + '</li>').join('') + '</ul></div>' : '';

    renderSummary(); renderIntake(); renderPairs(); renderMissing(); renderJEs(); renderObs();
    $('chatText').textContent = IC.chatSummary(r, clientName());
    $('nMissing').textContent = r.missing.length; $('nJEs').textContent = r.jes.length; $('nObs').textContent = r.observations.length;
    $('dlBadge').className = 'badge'; $('dlBadge').textContent = '';
  }
  function tile(k, v, cls) { return '<div class="tile ' + (cls || '') + '"><div class="k">' + esc(k) + '</div><div class="v">' + v + '</div></div>'; }
  const pill = (t, cls) => '<span class="pill ' + esc(cls || t) + '">' + esc(t) + '</span>';

  function renderSummary() {
    const r = state.res;
    let h = '<thead><tr><th>Pair</th><th>Book A closing</th><th>Book B closing</th><th>Factor</th><th>B restated</th><th>Gross variance</th><th>Missing in A</th><th>Missing in B</th><th>Unexplained</th><th>Status</th><th>Finding</th></tr></thead><tbody>';
    for (const P of r.pairs) {
      h += '<tr><td><b>' + esc(P.label) + '</b></td><td class="num">' + money(P.aEnd) + '</td><td class="num">' + money(P.bEnd) + '</td><td class="num">' + (P.f > 0 ? '+1' : '−1') + '</td><td class="num">' + money(P.bRestated) + '</td><td class="num"><b>' + money(P.variance) + '</b></td><td class="num">' + money(P.missingInA) + '</td><td class="num">' + money(P.missingInB) + '</td><td class="num ' + (IC.eq(P.unreconciled, 0) ? 'ok' : 'bad') + '">' + money(P.unreconciled) + '</td><td>' + pill(P.status) + '</td><td class="wrapcell reason">' + esc(P.finding) + '</td></tr>';
    }
    for (const u of r.unpaired) h += '<tr><td><b>' + esc(u.own.code + ' ↔ ' + u.cp.code) + '</b></td><td class="num">' + money(u.ledger.end) + '</td><td colspan="7" class="muted">—</td><td>' + pill('Not reconciled', 'Red') + '</td><td class="wrapcell reason">Counterparty ledger not provided — request ' + esc(u.cp.name) + '\'s ledger for ' + esc(u.own.name) + '.</td></tr>';
    if (!r.pairs.length && !r.unpaired.length) h += '<tr><td colspan="11" class="muted">No pairs — check the mapping on the Intake tab.</td></tr>';
    $('sumTable').innerHTML = h + '</tbody>';
    $('keyFindings').innerHTML = r.keyFindings.map((k) => '<li>' + esc(k) + '</li>').join('');
  }

  function renderIntake() {
    const r = state.res;
    const entOpts = (L) => '<option value="">— choose —</option>' + r.entities.filter((e) => e !== L.own).map((e) => '<option value="' + esc(e.name) + '"' + (L.cp === e ? ' selected' : '') + '>' + esc(e.code + ' · ' + e.name) + '</option>').join('');
    let h = '<thead><tr><th>File</th><th>Entity (row 1)</th><th>Code</th><th>Account title</th><th>Counterparty</th><th>Mapped by</th><th>Classification</th><th>Debit sign</th><th>Opening</th><th>Stated closing</th><th>Rebuilt</th><th>Check</th><th>n</th></tr></thead><tbody>';
    for (const L of r.ledgers) {
      const flag = /elimination|file name/.test(L.mapHow || '') || !L.cp;
      const cls = state.classOverrides[L.id] || 'auto', dr = state.drOverrides[L.id] || 'auto';
      h += '<tr' + (flag ? ' class="needs"' : '') + '>' +
        '<td class="small">' + esc(L.file) + '</td>' +
        '<td>' + esc(L.entityRaw) + (L.entityRaw !== L.entity ? '<div class="small muted">→ ' + esc(L.entity) + '</div>' : '') + '</td>' +
        '<td><input class="inl code" data-ent="' + esc(L.entity) + '" value="' + esc(L.own.code) + '" maxlength="8" /></td>' +
        '<td>' + esc(L.title) + '</td>' +
        '<td><select data-cp="' + esc(L.id) + '" class="' + (L.cp ? '' : 'unset') + '">' + entOpts(L) + '</select></td>' +
        '<td class="small">' + esc(L.mapHow || 'UNMAPPED') + '</td>' +
        '<td><select data-cls="' + esc(L.id) + '"><option value="auto"' + (cls === 'auto' ? ' selected' : '') + '>Auto (' + esc(L.klass) + ')</option><option value="receivable"' + (cls === 'receivable' ? ' selected' : '') + '>Receivable</option><option value="payable"' + (cls === 'payable' ? ' selected' : '') + '>Payable</option></select></td>' +
        '<td><select data-dr="' + esc(L.id) + '" title="' + esc(L.dr.how) + '"><option value="auto"' + (dr === 'auto' ? ' selected' : '') + '>Auto (' + (L.dr.sign > 0 ? '+' : '−') + ' = Dr)</option><option value="+"' + (dr === '+' ? ' selected' : '') + '>+ = Dr</option><option value="-"' + (dr === '-' ? ' selected' : '') + '>− = Dr</option></select></td>' +
        '<td class="num">' + money(L.opening) + '</td><td class="num">' + money(L.end) + '</td><td class="num">' + money(L.rebuiltEnd) + '</td>' +
        '<td class="' + (L.ok ? 'ok' : 'bad') + '">' + (L.ok ? '✓' : '✗ ' + money(IC.round2(L.rebuiltEnd - L.end))) + (L.noProof ? ' <span class="small muted">(no balance col.)</span>' : '') + '</td>' +
        '<td class="num">' + L.n + '</td></tr>';
    }
    $('intakeTable').innerHTML = h + '</tbody>';
    const t = $('intakeTable');
    t.querySelectorAll('select[data-cp]').forEach((s) => s.addEventListener('change', () => { if (s.value) state.cpOverrides[s.dataset.cp] = s.value; else delete state.cpOverrides[s.dataset.cp]; recompute(); }));
    t.querySelectorAll('select[data-cls]').forEach((s) => s.addEventListener('change', () => { if (s.value === 'auto') delete state.classOverrides[s.dataset.cls]; else state.classOverrides[s.dataset.cls] = s.value; recompute(); }));
    t.querySelectorAll('select[data-dr]').forEach((s) => s.addEventListener('change', () => { if (s.value === 'auto') delete state.drOverrides[s.dataset.dr]; else state.drOverrides[s.dataset.dr] = s.value; recompute(); }));
    t.querySelectorAll('input[data-ent]').forEach((i) => i.addEventListener('change', () => { const v = i.value.trim().toUpperCase(); if (v) state.codeOverrides[i.dataset.ent] = v; else delete state.codeOverrides[i.dataset.ent]; recompute(); }));
  }

  function renderPairs() {
    const r = state.res;
    let h = '';
    for (const P of r.pairs) {
      const st = [
        ['Opening balance per ' + P.EA.code, P.aOpen], ['Opening balance per ' + P.EB.code, P.bOpen], ['Sign factor', P.f > 0 ? '+1' : '−1'], ['Opening difference', P.openDiff, true],
      ];
      const st2 = [
        ['Closing per ' + P.EA.code, P.aEnd], ['+ items missing in ' + P.EA.code, P.missingInA], ['Adjusted ' + P.EA.code, P.adjA, true],
        ['Closing per ' + P.EB.code + ' restated', P.bRestated], ['+ items missing in ' + P.EB.code, P.missingInB], ['Adjusted ' + P.EB.code + ' restated', P.adjB, true],
        ['Unreconciled difference', P.unreconciled, true],
      ];
      const row = (x) => '<tr' + (x[2] ? ' class="tot"' : '') + '><td>' + esc(x[0]) + '</td><td class="num">' + (typeof x[1] === 'number' ? money(x[1]) : esc(x[1])) + '</td></tr>';
      h += '<details class="pair"' + (P.status !== 'Green' ? ' open' : '') + '><summary>' + esc(P.label) + ' ' + pill(P.status) +
        '<span class="small muted" style="font-weight:400">' + esc(P.EA.name) + ' ↔ ' + esc(P.EB.name) + ' · ' + P.matched + ' matched' + (P.dateDiff ? ' (' + P.dateDiff + ' with date diff)' : '') + (P.combined ? ' · ' + P.combined + ' combined' : '') + (P.internal ? ' · ' + P.internal + ' internal' : '') + ' · ' + P.missing.length + ' missing</span></summary><div class="inner">' +
        '<p class="small muted">' + esc(P.factorBasis) + '</p>' +
        '<div class="stmt"><table>' + st.map(row).join('') + '</table><table>' + st2.map(row).join('') + '</table></div>' +
        '<p class="small"><b>Agreed balance:</b> ' + esc(P.agreedText) + '</p>' +
        '<div class="tablewrap" style="max-height:520px;overflow:auto"><table class="data"><thead><tr><th>' + esc(P.EA.code) + ' date</th><th>' + esc(P.EA.code) + ' name / memo</th><th>' + esc(P.EA.code) + ' amount</th><th>' + esc(P.EB.code) + ' date</th><th>' + esc(P.EB.code) + ' name / memo</th><th>' + esc(P.EB.code) + ' amount</th><th>Restated</th><th>Status</th><th>Notes</th></tr></thead><tbody>' +
        (P.lines.length ? P.lines.map((l) => {
          const cat = l.m ? l.m.category : l.status === 'Internal – nets to $0' ? 'Internal' : '';
          const nm = (x) => x ? esc(x.name || '') + (x.memo ? '<div class="small muted">' + esc(x.memo) + '</div>' : '') : '';
          return '<tr class="r-' + esc(cat) + '"><td>' + (l.a ? l.a.date : '') + '</td><td class="wrapcell">' + nm(l.a) + '</td><td class="num">' + (l.a ? money(l.a.amount) : '') + '</td><td>' + (l.b ? l.b.date : '') + '</td><td class="wrapcell">' + nm(l.b) + '</td><td class="num">' + (l.b ? money(l.b.amount) : '') + '</td><td class="num">' + (l.b ? money(IC.round2(P.f * l.b.amount)) : '') + '</td><td>' + pill(l.status, l.m ? l.m.category : cat || 'Matched') + '</td><td class="wrapcell reason">' + esc(l.m ? l.m.evidence : l.note || '') + '</td></tr>';
        }).join('') : '<tr><td colspan="9" class="muted">No activity in either book (dormant pair).</td></tr>') +
        '</tbody></table></div></div></details>';
    }
    $('pairDetails').innerHTML = h || '<p class="muted">No pairs reconciled.</p>';
  }

  function renderMissing() {
    const r = state.res;
    let h = '<thead><tr><th>#</th><th>Pair</th><th>Date</th><th>Amount</th><th>Recorded in</th><th>Missing from</th><th>Name / memo</th><th>Category</th><th>Evidence / reason</th><th>Proposed entry</th><th>Source</th></tr></thead><tbody>';
    for (const m of r.missing) {
      const ov = state.categoryOverrides[m.key] || {};
      const cat = m.category;
      h += '<tr class="r-' + esc(cat) + '"><td>' + m.no + '</td><td>' + esc(m.pairLabel) + '</td><td>' + m.date + '</td><td class="num">' + money(m.amountRec) + '</td><td>' + esc(m.recordedCode) + '</td><td>' + esc(m.missingCode) + '</td>' +
        '<td class="wrapcell">' + esc(m.name) + (m.memo ? '<div class="small muted">' + esc(m.memo) + '</div>' : '') + '</td>' +
        '<td><select data-k="' + esc(m.key) + '">' + ['Genuine', 'Timing', 'Misposted'].map((c) => '<option' + (c === cat ? ' selected' : '') + '>' + c + '</option>').join('') + '</select>' + (m.categoryEngine ? '<div class="small muted">engine: ' + esc(m.categoryEngine) + '</div>' : '') + '</td>' +
        '<td class="wrapcell"><input class="inl" data-reason="' + esc(m.key) + '" value="' + esc(ov.reason || '') + '" placeholder="' + esc(m.evidence) + '" title="' + esc(m.evidence) + '" /></td>' +
        '<td class="wrapcell reason">' + esc(m.jeText || '') + '</td><td class="small">' + esc(m.ledger.file) + ', row ' + m.row.src + '</td></tr>';
    }
    if (!r.missing.length) h += '<tr><td colspan="11" class="muted">No missing transactions — every entry is recorded in both books.</td></tr>';
    const T = r.totals;
    h += '</tbody><tfoot><tr class="grp"><td colspan="3">Total</td><td class="num">' + IC.usd(T.total) + '</td><td colspan="7">Genuine ' + IC.usd(T.genuine) + ' · Timing ' + IC.usd(T.timing) + ' · Misposted ' + IC.usd(T.misposted) + ' · Σ|variance| ' + IC.usd(T.absVariance) + (IC.eq(T.total, T.absVariance) ? ' ✓' : ' — differs: explain offsetting items') + '</td></tr></tfoot>';
    $('missTable').innerHTML = h;
    $('missTable').querySelectorAll('select[data-k]').forEach((s) => s.addEventListener('change', () => {
      const k = s.dataset.k; const o = state.categoryOverrides[k] || {};
      o.category = s.value; state.categoryOverrides[k] = o; recompute();
    }));
    $('missTable').querySelectorAll('input[data-reason]').forEach((i) => i.addEventListener('change', () => {
      const k = i.dataset.reason; const o = state.categoryOverrides[k] || {};
      o.reason = i.value.trim(); if (!o.category) { const m = state.res.missing.find((x) => x.key === k); o.category = m ? m.category : undefined; }
      state.categoryOverrides[k] = o; recompute();
    }));
  }

  function renderJEs() {
    const r = state.res;
    let h = '<thead><tr><th>JE #</th><th>Entity</th><th>Date</th><th>Account</th><th>Debit</th><th>Credit</th><th>Memo / basis</th><th>Type</th><th>Review</th></tr></thead><tbody>';
    let cur = null, dr = 0, cr = 0;
    for (const j of r.jes) {
      if (j.entityCode !== cur) { cur = j.entityCode; const e = r.entities.find((x) => x.code === cur); h += '<tr class="grp"><td colspan="9">' + esc(cur + ' — ' + (e ? e.name : '')) + '</td></tr>'; }
      j.lines.forEach((l, k) => {
        if (l.side === 'Dr') dr += l.amount; else cr += l.amount;
        h += '<tr class="r-' + (j.kind === 'Timing' ? 'Timing' : 'Genuine') + '"><td>' + (k ? '' : j.no) + '</td><td>' + (k ? '' : esc(j.entityCode)) + '</td><td>' + (k ? '' : j.date) + '</td><td>' + (l.side === 'Cr' ? '&emsp;' : '') + esc(l.account) + '</td><td class="num">' + (l.side === 'Dr' ? money(l.amount) : '') + '</td><td class="num">' + (l.side === 'Cr' ? money(l.amount) : '') + '</td><td class="wrapcell reason">' + esc(k ? l.memo : j.memo + (j.drHow ? ' [debit sign: ' + j.drHow + ']' : '')) + '</td><td>' + (k ? '' : pill(j.kind, j.kind === 'Reclass' ? 'Misposted' : j.kind)) + '</td><td class="small ' + (j.review ? 'bad' : '') + '">' + (k ? '' : esc(j.review ? 'Reviewer must confirm: ' + j.review : j.drWeak ? 'Verify Dr/Cr direction' : '')) + '</td></tr>';
      });
    }
    if (!r.jes.length) h += '<tr><td colspan="9" class="muted">No adjusting entries required.</td></tr>';
    const bal = IC.eq(dr, cr);
    h += '</tbody><tfoot><tr class="grp"><td colspan="4">Totals · Debits − Credits = ' + money(IC.round2(dr - cr)) + (bal ? ' ✓ balanced' : ' ✗ NOT balanced') + '</td><td class="num">' + money(IC.round2(dr)) + '</td><td class="num">' + money(IC.round2(cr)) + '</td><td colspan="3"></td></tr></tfoot>';
    $('jeTable').innerHTML = h;
  }

  function renderObs() {
    const r = state.res;
    let h = '<thead><tr><th>#</th><th>Priority</th><th>Pair / entity</th><th>Type</th><th>Detail</th><th>Recommendation</th></tr></thead><tbody>';
    for (const o of r.observations) h += '<tr><td>' + o.no + '</td><td>' + pill(o.priority) + '</td><td>' + esc(o.scope) + '</td><td>' + esc(o.type) + '</td><td class="wrapcell">' + esc(o.detail) + '</td><td class="wrapcell reason">' + esc(o.rec) + '</td></tr>';
    if (!r.observations.length) h += '<tr><td colspan="6" class="muted">No observations.</td></tr>';
    $('obsTable').innerHTML = h + '</tbody>';
  }

  // ---------------------------------------------------------------- downloads
  const clientName = () => $('client').value.trim() || 'Client';
  function saveBlob(blob, name) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  }
  async function downloadXlsx() {
    const btn = $('dlXlsx'); btn.disabled = true;
    try {
      const wb = await ICXlsx.build(ExcelJS, state.res, { client: clientName(), preparedBy: $('preparedBy').value.trim() });
      const buf = await wb.xlsx.writeBuffer();
      const name = IC.outputName(clientName(), state.res);
      saveBlob(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), name);
      $('dlBadge').className = 'badge ok'; $('dlBadge').textContent = '✓ ' + name;
    } catch (e) {
      console.error(e); $('dlBadge').className = 'badge bad'; $('dlBadge').textContent = '⚠ ' + e.message;
    } finally { btn.disabled = false; }
  }
  function downloadLog() {
    const log = IC.runLog(state.res);
    saveBlob(new Blob([JSON.stringify(log, null, 2)], { type: 'application/json' }), 'run_log.json');
  }
  async function copyChat() {
    const t = $('chatText').textContent;
    try { await navigator.clipboard.writeText(t); $('dlBadge').className = 'badge ok'; $('dlBadge').textContent = '✓ Summary copied'; }
    catch (e) { $('dlBadge').className = 'badge bad'; $('dlBadge').textContent = 'Copy failed — select the text on the Chat summary tab'; }
  }

  // ---------------------------------------------------------------- wiring
  const drop = $('drop');
  $('fileInput').addEventListener('change', (e) => { addFiles(e.target.files); e.target.value = ''; });
  ['dragenter', 'dragover'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('dragover'); }));
  ['dragleave', 'drop'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('dragover'); }));
  drop.addEventListener('drop', (e) => addFiles(e.dataTransfer.files));
  $('runBtn').addEventListener('click', () => { recompute(); if (state.res) $('resultsCard').scrollIntoView({ behavior: 'smooth', block: 'start' }); });
  ['periodEnd', 'maxDays', 'aliases', 'combos'].forEach((id) => $(id).addEventListener('change', () => { if (state.res) recompute(); }));
  $('client').addEventListener('input', () => { if (state.res) $('chatText').textContent = IC.chatSummary(state.res, clientName()); });
  $('dlXlsx').addEventListener('click', downloadXlsx);
  $('dlLog').addEventListener('click', downloadLog);
  $('copyChat').addEventListener('click', copyChat);
  $('tabs').querySelectorAll('button').forEach((b) => b.addEventListener('click', () => {
    $('tabs').querySelectorAll('button').forEach((x) => x.classList.toggle('on', x === b));
    document.querySelectorAll('.panel').forEach((p) => p.classList.toggle('on', p.id === b.dataset.p));
  }));
  if (location.protocol === 'file:') $('sampleNote').classList.add('hidden');
})();
