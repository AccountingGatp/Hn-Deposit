/* exp-app.js — UI controller. Ties the DOM to ExpCore (logic) and ExpXlsx (workbook). */
(function () {
  'use strict';

  const $ = (id) => document.getElementById(id);
  const LS_KEY = 'expBankAccounts.v1';
  const DASH_KEY = 'expDashboardData.v1';

  const state = {
    bankAccounts: [],
    selectedAccount: null,
    bankRows: null,
    registerRows: null,
    masterLists: { coa: ExpData.DEFAULT_COA, class: ExpData.DEFAULT_CLASS, vendor: ExpData.DEFAULT_VENDOR },
    qboColumns: ExpData.DEFAULT_QBO_COLUMNS.slice(),
    result: null, // { imported, excluded }
    dateLabel: '',
    fmt2: (n) => (isNaN(n) ? '' : Number(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })),
  };

  // ---------- CSV parsing (RFC-4180-ish) ----------
  function parseCSV(text) {
    const rows = [];
    let row = [], field = '', i = 0, q = false;
    while (i < text.length) {
      const c = text[i];
      if (q) {
        if (c === '"') {
          if (text[i + 1] === '"') { field += '"'; i += 2; continue; }
          q = false; i++; continue;
        }
        field += c; i++; continue;
      }
      if (c === '"') { q = true; i++; continue; }
      if (c === ',') { row.push(field); field = ''; i++; continue; }
      if (c === '\r') { i++; continue; }
      if (c === '\n') { row.push(field); rows.push(row); row = []; field = ''; i++; continue; }
      field += c; i++;
    }
    if (field.length || row.length) { row.push(field); rows.push(row); }
    return rows.filter((r) => r.some((v) => String(v).trim() !== ''));
  }

  function sheetToMatrix(file, cb, onErr) {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' });
        cb(matrix.filter((r) => r.some((v) => String(v).trim() !== '')));
      } catch (err) { onErr(err); }
    };
    reader.onerror = () => onErr(new Error('Could not read the file.'));
    reader.readAsArrayBuffer(file);
  }

  function workbookSheets(file, cb, onErr) {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: 'array' });
        const out = {};
        wb.SheetNames.forEach((name) => {
          out[name] = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: false, defval: '' })
            .filter((r) => r.some((v) => String(v).trim() !== ''));
        });
        cb(out);
      } catch (err) { onErr(err); }
    };
    reader.onerror = () => onErr(new Error('Could not read the file.'));
    reader.readAsArrayBuffer(file);
  }

  function loadMatrix(file, cb, onErr) {
    const ext = file.name.split('.').pop().toLowerCase();
    if (ext === 'csv') {
      const reader = new FileReader();
      reader.onload = (e) => cb(parseCSV(e.target.result));
      reader.onerror = () => onErr(new Error('Could not read the CSV file.'));
      reader.readAsText(file);
    } else {
      sheetToMatrix(file, cb, onErr);
    }
  }

  // ---------- Column / header-row detection ----------
  function findCol(headers, candidates) {
    const H = headers.map((h) => String(h).trim().toLowerCase());
    for (const cand of candidates) {
      const idx = H.findIndex((h) => h === cand);
      if (idx !== -1) return idx;
    }
    for (const cand of candidates) {
      const idx = H.findIndex((h) => h.indexOf(cand) !== -1);
      if (idx !== -1) return idx;
    }
    return -1;
  }

  // Finds the row that actually holds column headers, tolerating title/metadata rows above it
  // (QuickBooks register exports put a report title + filter line before the real header row).
  function findHeaderRowIndex(matrix, tokenGroups, minHits) {
    const limit = Math.min(matrix.length, 15);
    for (let r = 0; r < limit; r++) {
      const cells = (matrix[r] || []).map((c) => String(c || '').trim().toLowerCase());
      let hits = 0;
      for (const group of tokenGroups) {
        if (group.some((t) => cells.includes(t))) hits++;
      }
      if (hits >= minHits) return r;
    }
    return 0;
  }

  // ---------- Bank file -> rows ----------
  function rowsToBank(matrix) {
    if (!matrix.length) throw new Error('The bank file appears to be empty.');
    const hIdx = findHeaderRowIndex(matrix, [
      ['date', 'posted date', 'transaction date'],
      ['description', 'full description', 'details', 'transaction description'],
      ['amount', 'value', 'transaction amount'],
    ], 2);
    const headers = matrix[hIdx];
    const di = findCol(headers, ['posted date', 'date']);
    const desci = findCol(headers, ['full description', 'description', 'details', 'memo']);
    const ai = findCol(headers, ['amount', 'value']);
    if (di === -1 || desci === -1 || ai === -1) {
      throw new Error('Could not find Date/Description/Amount columns in the bank file. Found: ' + headers.join(', '));
    }
    const out = [];
    for (let r = hIdx + 1; r < matrix.length; r++) {
      const row = matrix[r];
      const date = (row[di] ?? '').toString().trim();
      const description = (row[desci] ?? '').toString().trim();
      const amountRaw = (row[ai] ?? '').toString().trim();
      if (date === '' && description === '' && amountRaw === '') continue;
      const amount = ExpCore.parseAmount(amountRaw);
      out.push({ date, dateObj: ExpCore.parseUSDate(date), description, amount });
    }
    return out;
  }

  // ---------- MSO register file -> rows ----------
  function rowsToRegister(matrix) {
    if (!matrix.length) throw new Error('The MSO register file appears to be empty.');
    const hIdx = findHeaderRowIndex(matrix, [
      ['date'], ['payee'], ['memo'], ['class'], ['account'], ['payment'], ['deposit'], ['charge/payment'],
    ], 3);
    const headers = matrix[hIdx];
    const di = findCol(headers, ['date']);
    const pi = findCol(headers, ['payee']);
    const mi = findCol(headers, ['memo']);
    const ci = findCol(headers, ['class']);
    const ai = findCol(headers, ['account']);
    const payI = findCol(headers, ['payment']);
    const depI = findCol(headers, ['deposit']);
    const combinedI = findCol(headers, ['charge/payment', 'amount']);
    if (di === -1 || pi === -1 || ai === -1) {
      throw new Error('Could not find Date/Payee/Account columns in the MSO register file. Found: ' + headers.join(', '));
    }
    if (payI === -1 && depI === -1 && combinedI === -1) {
      throw new Error('Could not find a Payment/Deposit (or Charge/Payment) amount column in the MSO register file.');
    }
    const out = [];
    for (let r = hIdx + 1; r < matrix.length; r++) {
      const row = matrix[r];
      const date = (row[di] ?? '').toString().trim();
      const payee = (row[pi] ?? '').toString().trim();
      const memo = mi === -1 ? '' : (row[mi] ?? '').toString().trim();
      const klass = ci === -1 ? '' : (row[ci] ?? '').toString().trim();
      const account = (row[ai] ?? '').toString().trim();
      let amount;
      if (payI !== -1 || depI !== -1) {
        const payVal = payI === -1 ? '' : (row[payI] ?? '').toString().trim();
        const depVal = depI === -1 ? '' : (row[depI] ?? '').toString().trim();
        amount = payVal !== '' ? -Math.abs(ExpCore.parseAmount(payVal)) : (depVal !== '' ? Math.abs(ExpCore.parseAmount(depVal)) : NaN);
      } else {
        amount = ExpCore.parseAmount(row[combinedI]);
      }
      if (date === '' && payee === '' && account === '') continue;
      out.push({ date, dateObj: ExpCore.parseUSDate(date), payee, memo, klass, account, amount });
    }
    return out;
  }

  // ---------- Master lists workbook -> {coa, class, vendor} ----------
  function sheetsToMasterLists(sheets) {
    const names = Object.keys(sheets);
    const findSheet = (kw) => names.find((n) => n.toLowerCase().indexOf(kw) !== -1);
    const coaName = findSheet('coa');
    const className = findSheet('class');
    const vendorName = findSheet('vendor');
    if (!coaName || !className || !vendorName) {
      throw new Error('Master lists workbook needs three tabs with "COA", "class" and "vendor" in their names. Found: ' + names.join(', '));
    }
    function parseCoa(matrix) {
      const hIdx = findHeaderRowIndex(matrix, [['mso acct #', 'mso acct'], ['mso base category', 'category'], ['hn acct #', 'hn acct'], ['hn account used', 'hn account']], 2);
      const h = matrix[hIdx];
      const mAcctI = findCol(h, ['mso acct #', 'mso acct']);
      const mCatI = findCol(h, ['mso base category', 'category']);
      const hAcctI = findCol(h, ['hn acct #', 'hn acct']);
      const hNameI = findCol(h, ['hn account used', 'hn account']);
      const out = [];
      for (let r = hIdx + 1; r < matrix.length; r++) {
        const row = matrix[r];
        const msoCategory = (row[mCatI] ?? '').toString().trim();
        const hnAccount = hNameI === -1 ? '' : (row[hNameI] ?? '').toString().trim();
        if (!msoCategory && !hnAccount) continue;
        const msoAcctRaw = mAcctI === -1 ? '' : (row[mAcctI] ?? '').toString().trim();
        const hnAcctRaw = hAcctI === -1 ? '' : (row[hAcctI] ?? '').toString().trim();
        out.push({
          msoAcct: msoAcctRaw ? parseInt(msoAcctRaw, 10) : null,
          msoCategory,
          hnAcct: hnAcctRaw ? parseInt(hnAcctRaw, 10) : null,
          hnAccount,
        });
      }
      return out;
    }
    function parseClass(matrix) {
      const hIdx = findHeaderRowIndex(matrix, [['mso class'], ['hn class to use', 'hn class']], 1);
      const h = matrix[hIdx];
      const mI = findCol(h, ['mso class']);
      const hI = findCol(h, ['hn class to use', 'hn class']);
      const out = [];
      for (let r = hIdx + 1; r < matrix.length; r++) {
        const row = matrix[r];
        const msoClass = (row[mI] ?? '').toString().trim();
        const hnClass = hI === -1 ? '' : (row[hI] ?? '').toString().trim();
        if (!msoClass && !hnClass) continue;
        out.push({ msoClass, hnClass });
      }
      return out;
    }
    function parseVendor(matrix) {
      const hIdx = findHeaderRowIndex(matrix, [['mso vendor'], ['hn vendor (mapped)', 'hn vendor']], 1);
      const h = matrix[hIdx];
      const mI = findCol(h, ['mso vendor']);
      const hI = findCol(h, ['hn vendor (mapped)', 'hn vendor']);
      const out = [];
      for (let r = hIdx + 1; r < matrix.length; r++) {
        const row = matrix[r];
        const msoVendor = (row[mI] ?? '').toString().trim();
        const hnVendor = hI === -1 ? '' : (row[hI] ?? '').toString().trim();
        if (!msoVendor && !hnVendor) continue;
        out.push({ msoVendor, hnVendor });
      }
      return out;
    }
    return {
      coa: parseCoa(sheets[coaName]),
      class: parseClass(sheets[className]),
      vendor: parseVendor(sheets[vendorName]),
    };
  }

  // ---------- QBO template workbook -> column headers ----------
  function matrixToQboColumns(matrix) {
    if (!matrix.length) throw new Error('QBO template file is empty.');
    const headers = matrix[0].map((h) => String(h).trim()).filter((h) => h !== '');
    if (!headers.length) throw new Error('Could not find a header row in the QBO template file.');
    return headers;
  }

  // ---------- Bank/CC account picker ----------
  function loadBankAccounts() {
    let extra = [];
    try { extra = JSON.parse(localStorage.getItem(LS_KEY) || '[]'); } catch (e) { extra = []; }
    const seen = new Set();
    const all = ExpData.DEFAULT_BANK_ACCOUNTS.concat(extra).filter((a) => {
      const k = (a.code || '') + '|' + a.name;
      if (seen.has(k)) return false;
      seen.add(k);
      return true;
    });
    return all;
  }

  function saveExtraAccount(acct) {
    let extra = [];
    try { extra = JSON.parse(localStorage.getItem(LS_KEY) || '[]'); } catch (e) { extra = []; }
    extra.push(acct);
    localStorage.setItem(LS_KEY, JSON.stringify(extra));
  }

  function renderAcctSelect() {
    const sel = $('acctSelect');
    sel.innerHTML = '<option value="">— select bank / CC account —</option>' +
      state.bankAccounts.map((a, i) => '<option value="' + i + '">' + esc(a.label) + '</option>').join('');
    sel.value = '';
  }

  function addAccountFlow() {
    const code = window.prompt('Account number (from your Chart of Accounts, e.g. 10015). Leave blank if none:', '');
    if (code === null) return;
    const name = window.prompt('Account name (e.g. "Hlthnmc Billpay FS 7843" or "Capital One Credit Card"):', '');
    if (name === null || !name.trim()) return;
    const label = (code.trim() ? code.trim() + ' · ' : '') + name.trim();
    const acct = { code: code.trim(), name: name.trim(), type: 'Bank/CC', label };
    saveExtraAccount(acct);
    state.bankAccounts = loadBankAccounts();
    renderAcctSelect();
    const idx = state.bankAccounts.findIndex((a) => a.label === label);
    if (idx !== -1) { $('acctSelect').value = idx; onAcctChange(); }
  }

  function onAcctChange() {
    const idx = $('acctSelect').value;
    state.selectedAccount = idx === '' ? null : state.bankAccounts[parseInt(idx, 10)];
    const badge = $('acctBadge');
    if (state.selectedAccount) {
      badge.textContent = '✓ ' + state.selectedAccount.label;
      badge.classList.remove('hidden');
    } else {
      badge.classList.add('hidden');
    }
    refreshReady();
  }

  // ---------- File handlers ----------
  function handleBank(file) {
    $('bankFileName').textContent = '✓ ' + file.name;
    loadMatrix(file, (matrix) => {
      try { state.bankRows = rowsToBank(matrix); showErr(''); }
      catch (e) { state.bankRows = null; showErr(e.message); }
      refreshReady();
    }, (e) => { state.bankRows = null; showErr(e.message); refreshReady(); });
  }

  function handleReg(file) {
    $('regFileName').textContent = '✓ ' + file.name;
    loadMatrix(file, (matrix) => {
      try { state.registerRows = rowsToRegister(matrix); showErr(''); }
      catch (e) { state.registerRows = null; showErr(e.message); }
      refreshReady();
    }, (e) => { state.registerRows = null; showErr(e.message); refreshReady(); });
  }

  function handleMaster(file) {
    $('masterFileName').textContent = '✓ ' + file.name;
    workbookSheets(file, (sheets) => {
      try {
        state.masterLists = sheetsToMasterLists(sheets);
        showErr('');
      } catch (e) {
        state.masterLists = { coa: ExpData.DEFAULT_COA, class: ExpData.DEFAULT_CLASS, vendor: ExpData.DEFAULT_VENDOR };
        showErr(e.message);
      }
    }, (e) => showErr(e.message));
  }

  function handleTemplate(file) {
    $('templateFileName').textContent = '✓ ' + file.name;
    sheetToMatrix(file, (matrix) => {
      try { state.qboColumns = matrixToQboColumns(matrix); showErr(''); }
      catch (e) { state.qboColumns = ExpData.DEFAULT_QBO_COLUMNS.slice(); showErr(e.message); }
    }, (e) => showErr(e.message));
  }

  function refreshReady() {
    const ok = state.selectedAccount && state.bankRows && state.bankRows.length && state.registerRows && state.registerRows.length;
    $('processBtn').disabled = !ok;
    $('readyHint').textContent = ok
      ? state.bankRows.length + ' bank rows · ' + state.registerRows.length + ' register rows for ' + state.selectedAccount.label
      : 'Select an account and upload both files to enable.';
  }

  function showErr(msg) {
    const box = $('errBox');
    if (!msg) { box.classList.add('hidden'); box.textContent = ''; return; }
    box.classList.remove('hidden'); box.textContent = '⚠ ' + msg;
  }

  // ---------- Process ----------
  function runProcess() {
    showErr('');
    const bankAccountLabel = state.selectedAccount.label;
    const { imported, excluded } = ExpCore.process(state.bankRows, state.registerRows, state.masterLists, { bankAccountLabel });
    state.dateLabel = ExpCore.dateRange(state.bankRows).label;
    state.result = { imported, excluded };
    $('confirmCheck').checked = false;

    renderResults();
    $('resultsCard').classList.remove('hidden');
    $('resultsCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  // ---------- Option lists for editable dropdowns ----------
  function optionLists() {
    const payees = Array.from(new Set((state.masterLists.vendor || []).map((v) => v.hnVendor).filter(Boolean))).sort((a, b) => a.localeCompare(b));
    const accounts = Array.from(new Set((state.masterLists.coa || [])
      .filter((c) => ExpCore.norm(c.hnAccount) !== '(NEEDS REVIEW)')
      .map((c) => (c.hnAcct ? c.hnAcct + ' ' + c.hnAccount : c.hnAccount)).filter(Boolean))).sort((a, b) => a.localeCompare(b));
    const classes = Array.from(new Set((state.masterLists.class || []).map((c) => c.hnClass).filter(Boolean))).sort((a, b) => a.localeCompare(b));
    return { payees, accounts, classes };
  }

  function selectHtml(cls, dataAttrs, options, current) {
    return '<select class="' + cls + '" ' + dataAttrs + '>' +
      '<option value="">— select —</option>' +
      options.map((o) => '<option' + (o === current ? ' selected' : '') + '>' + esc(o) + '</option>').join('') +
      '</select>';
  }

  // ---------- Rendering ----------
  function renderResults() {
    const r = state.result;
    const rec = ExpCore.reconcile(state.bankRows, r.imported, r.excluded);

    $('tiles').innerHTML = [
      tile('Rows categorized', r.imported.length),
      tile('Categorized total', '$' + state.fmt2(r.imported.reduce((a, b) => a + b.amount, 0)), 'good'),
      tile('Needs review', r.excluded.length, r.excluded.length ? 'warnv' : ''),
      tile('Reconciles', rec.ok ? 'OK' : 'MISMATCH', rec.ok ? 'good' : 'warnv'),
    ].join('');

    const cp = $('reconCheckpoint');
    cp.classList.toggle('pass', rec.ok);
    $('reconText').innerHTML = 'Bank file total <b>' + state.fmt2(rec.bankTotal) + '</b> = QBO Import <b>' +
      state.fmt2(rec.impTotal) + '</b> + Needs Review <b>' + state.fmt2(rec.excTotal) + '</b> &rarr; ' +
      '<span class="badge ' + (rec.ok ? 'ok">✓ OK' : 'bad">✗ MISMATCH') + '</span>';

    $('impCnt').textContent = r.imported.length;
    $('revCnt').textContent = r.excluded.length;
    $('tabBtnReview').classList.toggle('warn', r.excluded.length > 0);

    renderImportTable();
    renderReviewTable();
    updateDownloadGate();
    saveDashboardSnapshot();
  }

  // ---------- Dashboard hand-off (localStorage; read by expense-dashboard.html) ----------
  function saveDashboardSnapshot() {
    const r = state.result;
    if (!r) return;
    const rec = ExpCore.reconcile(state.bankRows, r.imported, r.excluded);
    const snapshot = {
      bankAccountLabel: state.selectedAccount ? state.selectedAccount.label : '',
      dateLabel: state.dateLabel,
      builtAt: Date.now(),
      reconciliation: rec,
      imported: r.imported.map((p) => ({ date: p.date, payee: p.payee, account: p.account, amount: p.amount, klass: p.klass, tieBreak: !!p.tieBreak, forcedCorporate: !!p.forcedCorporate })),
      excluded: r.excluded.map((e) => ({ date: e.date, amount: e.amount, reason: e.reason })),
    };
    try { localStorage.setItem(DASH_KEY, JSON.stringify(snapshot)); } catch (e) { /* storage full/unavailable — dashboard link still works, just stale */ }
  }

  function renderImportTable() {
    const r = state.result;
    $('procCount').textContent = r.imported.length;
    const opts = optionLists();
    let h = '<thead><tr><th>Date</th><th>Payee</th><th>Account</th><th>Description</th><th class="num">Amount</th><th>Memo</th><th>Class</th><th>Flags</th></tr></thead><tbody>';
    r.imported.forEach((p, idx) => {
      const flags = (p.tieBreak ? '<span class="flag tie" title="' + esc(p.matchNote || '') + '">tie-break</span>' : '') +
        (p.forcedCorporate ? '<span class="flag corp" title="Intercompany Due (to)/from Related Party — Class forced to Corporate">intercompany</span>' : '');
      h += '<tr>' +
        '<td>' + esc(p.date) + '</td>' +
        '<td>' + selectHtml('impSel impPayee', 'data-idx="' + idx + '" data-field="payee"', opts.payees, p.payee) + '</td>' +
        '<td>' + selectHtml('impSel impAccount', 'data-idx="' + idx + '" data-field="account"', opts.accounts, p.account) + '</td>' +
        '<td>' + esc(p.description) + '</td>' +
        '<td class="num">' + state.fmt2(p.amount) + '</td>' +
        '<td>' + esc(p.memo) + '</td>' +
        '<td>' + selectHtml('impSel impClass', 'data-idx="' + idx + '" data-field="klass"', opts.classes, p.klass) + '</td>' +
        '<td>' + flags + '</td>' +
        '</tr>';
    });
    h += '</tbody>';
    $('procTable').innerHTML = h;
    Array.prototype.forEach.call(document.querySelectorAll('.impSel'), (s) => {
      s.addEventListener('change', function () {
        const i = parseInt(this.getAttribute('data-idx'), 10);
        const field = this.getAttribute('data-field');
        state.result.imported[i][field] = this.value;
      });
    });
  }

  function renderReviewTable() {
    const r = state.result;
    $('npCount').textContent = r.excluded.length;
    const opts = optionLists();
    let h = '<thead><tr><th>Date</th><th>Bank Description</th><th class="num">Amount</th>' +
      '<th>MSO Payee</th><th>MSO Memo</th><th>MSO Account</th><th>Reason</th>' +
      '<th>Payee</th><th>Account</th><th>Class</th><th></th></tr></thead><tbody>';
    r.excluded.forEach((e, idx) => {
      const p = e.partial || {};
      h += '<tr class="needs" data-row="' + idx + '">' +
        '<td>' + esc(e.date) + '</td>' +
        '<td>' + esc(e.bankDescription) + '</td>' +
        '<td class="num">' + state.fmt2(e.amount) + '</td>' +
        '<td>' + esc(e.registerPayee) + '</td>' +
        '<td>' + esc(e.registerMemo) + '</td>' +
        '<td>' + esc(e.registerAccount) + '</td>' +
        '<td class="reason">' + esc(e.reason) + '</td>' +
        '<td>' + selectHtml('revSel', 'data-row="' + idx + '" data-field="payee"', opts.payees, p.payee) + '</td>' +
        '<td>' + selectHtml('revSel', 'data-row="' + idx + '" data-field="account"', opts.accounts, p.account) + '</td>' +
        '<td>' + selectHtml('revSel', 'data-row="' + idx + '" data-field="klass"', opts.classes, p.klass) + '</td>' +
        '<td><button class="mini-btn" data-row="' + idx + '" data-act="include">Include</button></td>' +
        '</tr>';
    });
    h += '</tbody>';
    $('npTable').innerHTML = h;

    Array.prototype.forEach.call(document.querySelectorAll('.revSel'), (s) => {
      s.addEventListener('change', function () {
        const i = parseInt(this.getAttribute('data-row'), 10);
        const field = this.getAttribute('data-field');
        if (!state.result.excluded[i].partial) state.result.excluded[i].partial = {};
        state.result.excluded[i].partial[field] = this.value || null;
      });
    });
    Array.prototype.forEach.call(document.querySelectorAll('[data-act="include"]'), (btn) => {
      btn.addEventListener('click', function () {
        includeRow(parseInt(this.getAttribute('data-row'), 10));
      });
    });
  }

  function includeRow(i) {
    const e = state.result.excluded[i];
    const p = e.partial || {};
    if (!p.payee || !p.account || !p.klass) {
      showErr('Pick a Payee, Account and Class for this row before including it.');
      return;
    }
    showErr('');
    state.result.imported.push({
      date: e.date,
      payee: p.payee,
      account: p.account,
      description: e.bankDescription,
      amount: e.amount,
      memo: p.memo || e.registerMemo || '',
      klass: p.klass,
      tieBreak: false,
      forcedCorporate: false,
      matchNote: 'Manually resolved from Needs Review',
    });
    state.result.excluded.splice(i, 1);
    renderResults();
  }

  function updateDownloadGate() {
    const rec = ExpCore.reconcile(state.bankRows, state.result.imported, state.result.excluded);
    const confirmed = $('confirmCheck').checked;
    const btn = $('downloadBtn');
    const badge = $('dlBadge');
    btn.disabled = !(confirmed && rec.ok);
    if (!rec.ok) { badge.className = 'badge bad'; badge.textContent = '✗ Reconciliation mismatch — cannot download'; }
    else if (!confirmed) { badge.className = 'badge bad'; badge.textContent = 'Confirm checkpoint 2 to enable download'; }
    else { badge.className = 'badge ok'; badge.textContent = '✓ Ready to download'; }
  }

  function tile(k, v, cls) {
    return '<div class="tile ' + (cls || '') + '"><div class="k">' + k + '</div><div class="v">' + v + '</div></div>';
  }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, (c) =>
      ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  }

  // ---------- Download ----------
  async function download() {
    try {
      const r = state.result;
      const rec = ExpCore.reconcile(state.bankRows, r.imported, r.excluded);
      const wb = ExpXlsx.buildWorkbook(ExcelJS, { imported: r.imported, excluded: r.excluded }, {
        qboColumns: state.qboColumns,
        masterLists: state.masterLists,
        bankAccountLabel: state.selectedAccount.label,
        dateLabel: state.dateLabel,
        reconciliation: rec,
      });
      const buf = await wb.xlsx.writeBuffer();
      const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const range = (state.dateLabel || '').replace(/\//g, '-').replace(/\s+/g, '');
      const acctPart = (state.selectedAccount.code ? state.selectedAccount.code + '_' : '') + state.selectedAccount.name;
      const name = acctPart.replace(/[^\w\-]+/g, '_') + '_QBO_Expense_Import_' + (range || 'export') + '.xlsx';
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url; a.download = name; document.body.appendChild(a); a.click();
      setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 1000);
    } catch (e) {
      showErr('Could not build the workbook: ' + e.message);
    }
  }

  // ---------- Wire up ----------
  function wireDrop(dropId, inputId, handler) {
    const drop = $(dropId), input = $(inputId);
    input.addEventListener('change', (e) => { if (e.target.files[0]) handler(e.target.files[0]); });
    ['dragover', 'dragenter'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add('dragover'); }));
    ['dragleave', 'drop'].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove('dragover'); }));
    drop.addEventListener('drop', (e) => { if (e.dataTransfer.files[0]) handler(e.dataTransfer.files[0]); });
  }

  function wireTabs() {
    Array.prototype.forEach.call(document.querySelectorAll('.tabbtn'), (btn) => {
      btn.addEventListener('click', function () {
        const tab = this.getAttribute('data-tab');
        Array.prototype.forEach.call(document.querySelectorAll('.tabbtn'), (b) => b.classList.toggle('active', b === this));
        $('panelImport').classList.toggle('active', tab === 'import');
        $('panelReview').classList.toggle('active', tab === 'review');
      });
    });
  }

  function init() {
    state.bankAccounts = loadBankAccounts();
    renderAcctSelect();
    $('acctSelect').addEventListener('change', onAcctChange);
    $('addAcctBtn').addEventListener('click', addAccountFlow);

    wireDrop('dropBank', 'bankInput', handleBank);
    wireDrop('dropReg', 'regInput', handleReg);
    wireDrop('dropMaster', 'masterInput', handleMaster);
    wireDrop('dropTemplate', 'templateInput', handleTemplate);

    $('processBtn').addEventListener('click', runProcess);
    $('confirmCheck').addEventListener('change', updateDownloadGate);
    $('downloadBtn').addEventListener('click', download);
    wireTabs();
  }
  // Scripts here may be injected (and thus run) after DOMContentLoaded already
  // fired, so don't rely solely on that event — init immediately if it's too late.
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
