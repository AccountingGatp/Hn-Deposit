/*
 * phreesia-app.js — UI controller for the Phreesia JE Creator.
 * Reads the two files with SheetJS, runs PhreesiaCore, renders a review,
 * and builds the download with PhreesiaXlsx (ExcelJS). Browser-only.
 */
(function () {
  'use strict';

  const $ = (id) => document.getElementById(id);
  const state = { depRows: null, payRows: null, depName: '', payName: '', result: null };

  /* ---------- file reading ---------- */

  function readFile(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('Could not read ' + file.name));
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target.result);
          const wb = XLSX.read(data, { type: 'array', cellDates: true, raw: false });
          const ws = wb.Sheets[wb.SheetNames[0]];
          const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
          resolve(rows);
        } catch (err) { reject(err); }
      };
      reader.readAsArrayBuffer(file);
    });
  }

  function fmtBytes(n) {
    if (n > 1e6) return (n / 1e6).toFixed(1) + ' MB';
    if (n > 1e3) return (n / 1e3).toFixed(0) + ' KB';
    return n + ' B';
  }

  function wireDrop(inputId, nameId, dropId, onLoaded) {
    const input = $(inputId);
    const drop = $(dropId);
    input.addEventListener('change', async () => {
      const f = input.files[0];
      if (!f) return;
      $(nameId).textContent = 'Reading ' + f.name + ' …';
      drop.classList.add('loading');
      try {
        const rows = await readFile(f);
        $(nameId).textContent = '✓ ' + f.name + ' (' + fmtBytes(f.size) + ', ' + (rows.length - 1) + ' rows)';
        drop.classList.add('has-file');
        onLoaded(rows, f.name);
      } catch (err) {
        $(nameId).textContent = '✗ ' + (err.message || 'read failed');
        drop.classList.remove('has-file');
      } finally {
        drop.classList.remove('loading');
        refreshReady();
      }
    });
  }

  function refreshReady() {
    const ok = state.depRows && state.payRows;
    $('processBtn').disabled = !ok;
    $('readyHint').textContent = ok ? 'Ready — click to build.' : 'Upload both files to enable.';
  }

  /* ---------- options ---------- */

  function readOptions() {
    const dateMode = $('dateMode').value;
    let singleDate = null;
    if (dateMode === 'single' && $('singleDate').value) {
      const parts = $('singleDate').value.split('-');
      singleDate = new Date(+parts[0], +parts[1] - 1, +parts[2]);
    }
    return {
      clearingAccount: $('clearingAccount').value.trim() || 'Clearing Accounts:Phreesia Clearing',
      matchedAccount: $('matchedAccount').value.trim() || 'Undeposited Funds-Allscript EOB',
      unmatchedAccount: $('unmatchedAccount').value.trim() || 'Unapplied Allscript Deposits',
      klass: $('klass').value.trim(),
      dateMode: dateMode,
      singleDate: singleDate,
      clearingSign: $('flipSign').checked ? -1 : 1,
      includeZero: $('includeZero').checked,
    };
  }

  /* ---------- rendering ---------- */

  function money(n) {
    return (n < 0 ? '(' : '') + Math.abs(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + (n < 0 ? ')' : '');
  }
  function dstr(d) {
    if (!d) return '';
    const dt = d instanceof Date ? d : new Date(d);
    if (isNaN(dt.getTime())) return String(d);
    return (dt.getMonth() + 1) + '/' + dt.getDate() + '/' + dt.getFullYear();
  }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c])); }

  function tile(label, value, cls) {
    return '<div class="tile ' + (cls || '') + '"><div class="tv">' + value + '</div><div class="tl">' + label + '</div></div>';
  }

  function render(result, opts) {
    const s = result.summary;
    $('tiles').innerHTML =
      tile('Total deposits', s.totalDeposits) +
      tile('Matched → 11001', s.matchedCount, 'ok') +
      tile('Unmatched → 11007', s.unmatchedCount, 'warn') +
      tile('Journals', s.journalCount) +
      tile('Matched $', money(s.matchedAmount), 'ok') +
      tile('Unmatched $', money(s.unmatchedAmount), 'warn');

    // Reconciliation table
    const balanced = Math.abs(result.lines.reduce((a, l) => a + l.amount, 0)) < 0.005;
    const recRows = [
      ['Total Phreesia deposits', s.totalDeposits, money(s.totalAmount)],
      ['Matched → ' + opts.matchedAccount, s.matchedCount, money(s.matchedAmount)],
      ['Unmatched → ' + opts.unmatchedAccount, s.unmatchedCount, money(s.unmatchedAmount)],
      ['Zero-amount deposits (excluded)', s.zeroCount, ''],
      ['Journals created', s.journalCount, ''],
      ['Matched with amount discrepancy', s.amountMismatchCount, ''],
      ['JE nets to zero', balanced ? 'OK' : 'MISMATCH', ''],
    ];
    $('reconTable').innerHTML =
      '<thead><tr><th>Particulars</th><th>Count</th><th>Amount</th></tr></thead><tbody>' +
      recRows.map((r, i) => {
        const last = i === recRows.length - 1;
        const bad = last && r[1] !== 'OK';
        return '<tr' + (last ? ' class="' + (bad ? 'row-bad' : 'row-ok') + '"' : '') + '><td>' + esc(r[0]) + '</td><td>' + esc(r[1]) + '</td><td class="num">' + esc(r[2]) + '</td></tr>';
      }).join('') + '</tbody>';

    // JE preview
    $('jeCount').textContent = s.lineCount + ' lines / ' + s.journalCount + ' journals';
    const jeHead = ['Journal No', 'Date', 'Memo', 'Account', 'Amount', 'Description', 'Class'];
    const jeBody = result.lines.slice(0, 40).map((l) =>
      '<tr><td>' + esc(l.journalNo) + '</td><td>' + dstr(l.journalDate) + '</td><td>' + esc(l.memo) +
      '</td><td>' + esc(l.account) + '</td><td class="num">' + money(l.amount) + '</td><td>' + esc(l.description) +
      '</td><td>' + esc(l.klass) + '</td></tr>').join('');
    $('jeTable').innerHTML = '<thead><tr>' + jeHead.map((h) => '<th>' + h + '</th>').join('') + '</tr></thead><tbody>' + jeBody + '</tbody>';

    // Unmatched JE preview — the actual journal lines posting to 11007.
    const umLines = result.lines.filter((l) => !l.matched);
    $('umCount').textContent = (umLines.length / 2) + ' journals / ' + umLines.length + ' lines → ' + opts.unmatchedAccount;
    const umBody = umLines.slice(0, 40).map((l) =>
      '<tr><td>' + esc(l.journalNo) + '</td><td>' + dstr(l.journalDate) + '</td><td>' + esc(l.account) +
      '</td><td class="num">' + money(l.amount) + '</td><td>' + esc(l.klass) + '</td></tr>').join('');
    $('umTable').innerHTML = '<thead><tr><th>Journal No</th><th>Date</th><th>Account</th><th>Amount</th><th>Class</th></tr></thead><tbody>' + umBody + '</tbody>';

    $('resultsCard').classList.remove('hidden');
    $('resultsCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  /* ---------- process ---------- */

  function process() {
    $('errBox').classList.add('hidden');
    try {
      const opts = readOptions();
      const deposits = PhreesiaCore.parseDeposits(state.depRows);
      if (!deposits.length) throw new Error('No deposit rows found in the Phreesia input file.');
      const index = PhreesiaCore.buildPaymentIndex(state.payRows);
      const result = PhreesiaCore.buildJEs(deposits, index, opts);
      state.result = result;
      render(result, result.options);
    } catch (err) {
      const box = $('errBox');
      box.textContent = '⚠ ' + (err.message || String(err));
      box.classList.remove('hidden');
    }
  }

  async function download() {
    if (!state.result) return;
    $('dlBadge').textContent = 'Building…';
    try {
      const wb = PhreesiaXlsx.buildWorkbook(ExcelJS, state.result, state.result.options);
      const buf = await wb.xlsx.writeBuffer();
      const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      const stamp = new Date().toISOString().slice(0, 10);
      a.href = url;
      a.download = 'Phreesia_JE_Import_' + stamp + '.xlsx';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 4000);
      $('dlBadge').textContent = '✓ downloaded';
    } catch (err) {
      $('dlBadge').textContent = '✗ ' + (err.message || 'failed');
    }
  }

  /* ---------- wire up ---------- */

  document.addEventListener('DOMContentLoaded', () => {
    wireDrop('depInput', 'depFileName', 'dropDep', (rows, name) => { state.depRows = rows; state.depName = name; });
    wireDrop('payInput', 'payFileName', 'dropPay', (rows, name) => { state.payRows = rows; state.payName = name; });
    $('dateMode').addEventListener('change', () => {
      $('singleDateField').style.display = $('dateMode').value === 'single' ? '' : 'none';
    });
    $('processBtn').addEventListener('click', process);
    $('downloadBtn').addEventListener('click', download);
  });
})();
