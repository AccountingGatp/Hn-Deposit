/* ============================================================================
 * app.js — UI controller. File reading, book/entity assignment, review, download.
 * ==========================================================================*/
(function () {
  'use strict';
  var Core = window.HNCore, Xlsx = window.HNXlsx;

  var BOOK_OPTS = Core.ENTITIES.map(function (e) { return { key: e.key, name: e.name }; });
  var ENTITY_OPTS = BOOK_OPTS.concat([{ key: Core.ROSEFF.key, name: Core.ROSEFF.name }]);

  var bankFiles = [];   // {id, file, name, book, rows|null, error}
  var payFiles = [];    // {id, file, name, entityKey, rows|null, error}
  var result = null, workbookParams = null, activeJe = 'HN';
  var uid = 0;

  var $ = function (id) { return document.getElementById(id); };
  function fmt(n) { return (Number(n) || 0).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]; }); }

  /* ---- read a file into array-of-arrays ---------------------------------*/
  function readRows(file) {
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onerror = function () { reject(new Error('Could not read ' + file.name)); };
      reader.onload = function (e) {
        try {
          var wb = XLSX.read(e.target.result, { type: 'array' });
          var ws = wb.Sheets[wb.SheetNames[0]];
          resolve(XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null }));
        } catch (err) { reject(new Error('Could not parse ' + file.name + ': ' + err.message)); }
      };
      reader.readAsArrayBuffer(file);
    });
  }

  /* ---- bank files -------------------------------------------------------*/
  function addBankFiles(list) {
    Array.prototype.forEach.call(list, function (file) {
      var guess = Core.resolveEntity(file.name);
      var rec = { id: ++uid, file: file, name: file.name, book: guess && guess.key !== 'ROSEFF' ? guess.key : 'HN', rows: null, error: null };
      bankFiles.push(rec);
      readRows(file).then(function (rows) { rec.rows = rows; renderBank(); refreshReady(); })
        .catch(function (err) { rec.error = err.message; renderBank(); refreshReady(); });
    });
    renderBank(); refreshReady();
  }
  function renderBank() { renderList($('bankList'), bankFiles, BOOK_OPTS, 'book', removeBank); }
  function removeBank(id) { bankFiles = bankFiles.filter(function (r) { return r.id !== id; }); renderBank(); refreshReady(); }

  /* ---- payment files ----------------------------------------------------*/
  function addPayFiles(list) {
    Array.prototype.forEach.call(list, function (file) {
      var guess = Core.resolveEntity(file.name);
      var rec = { id: ++uid, file: file, name: file.name, entityKey: guess ? guess.key : 'HN', rows: null, error: null };
      payFiles.push(rec);
      readRows(file).then(function (rows) { rec.rows = rows; renderPay(); refreshReady(); })
        .catch(function (err) { rec.error = err.message; renderPay(); refreshReady(); });
    });
    renderPay(); refreshReady();
  }
  function renderPay() { renderList($('payList'), payFiles, ENTITY_OPTS, 'entityKey', removePay); }
  function removePay(id) { payFiles = payFiles.filter(function (r) { return r.id !== id; }); renderPay(); refreshReady(); }

  /* ---- shared list renderer --------------------------------------------*/
  function renderList(container, files, opts, field, onRemove) {
    container.innerHTML = '';
    files.forEach(function (rec) {
      var row = document.createElement('div');
      row.className = 'fileitem' + (rec.error ? ' bad' : '');
      var status = rec.error ? '<span class="fi-err">⚠ ' + esc(rec.error) + '</span>'
        : (rec.rows ? '<span class="fi-ok">✓ loaded</span>' : '<span class="fi-load">reading…</span>');
      var sel = '<select data-id="' + rec.id + '" class="fi-sel">' + opts.map(function (o) {
        return '<option value="' + o.key + '"' + (rec[field] === o.key ? ' selected' : '') + '>' + esc(o.name) + '</option>';
      }).join('') + '</select>';
      row.innerHTML = '<div class="fi-name" title="' + esc(rec.name) + '">📄 ' + esc(rec.name) + '</div>' +
        '<div class="fi-mid">' + sel + '</div>' +
        '<div class="fi-status">' + status + '</div>' +
        '<button class="fi-x" data-rm="' + rec.id + '" title="Remove">✕</button>';
      container.appendChild(row);
    });
    container.querySelectorAll('.fi-sel').forEach(function (s) {
      s.addEventListener('change', function () {
        var id = +s.getAttribute('data-id');
        var rec = files.filter(function (r) { return r.id === id; })[0];
        if (rec) rec[field] = s.value;
      });
    });
    container.querySelectorAll('.fi-x').forEach(function (b) {
      b.addEventListener('click', function () { onRemove(+b.getAttribute('data-rm')); });
    });
  }

  function refreshReady() {
    var bankOk = bankFiles.length && bankFiles.every(function (r) { return r.rows && !r.error; });
    var payOk = payFiles.length && payFiles.every(function (r) { return r.rows && !r.error; });
    var loading = bankFiles.some(function (r) { return !r.rows && !r.error; }) || payFiles.some(function (r) { return !r.rows && !r.error; });
    var ready = bankOk && payOk && !loading;
    $('processBtn').disabled = !ready;
    $('readyHint').textContent = loading ? 'Reading files…'
      : (!bankFiles.length ? 'Add at least one bank register.'
        : (!payFiles.length ? 'Add at least one payment export.'
          : (ready ? 'Ready — click to build.' : 'Fix the flagged files above.')));
  }

  /* ---- process ----------------------------------------------------------*/
  function process() {
    hideErr();
    try {
      var deposits = [], noRef = [], bankBooks = {};
      bankFiles.forEach(function (rec) {
        var book = (Core.entityByKey(rec.book) || {}).name || 'Healthnomics';
        bankBooks[book] = true;
        var parsed = Core.parseBank(rec.rows, book);
        deposits = deposits.concat(parsed.deposits);
        noRef = noRef.concat(parsed.noRef);
      });
      if (!deposits.length) throw new Error('No deposit rows (positive credit amounts) were found in the bank file(s).');

      var setsByEntity = {}, entityNames = {};
      payFiles.forEach(function (rec) {
        var ent = Core.entityByKey(rec.entityKey);
        var payments = Core.parsePayments(rec.rows);
        entityNames[ent.name] = true;
        if (!setsByEntity[ent.key]) setsByEntity[ent.key] = { entityKey: ent.key, name: ent.name, payments: [] };
        setsByEntity[ent.key].payments = setsByEntity[ent.key].payments.concat(payments);
      });
      var paymentSets = Object.keys(setsByEntity).map(function (k) { return setsByEntity[k]; });

      result = Core.build({ deposits: deposits, noRef: noRef, paymentSets: paymentSets });
      workbookParams = { bankBooks: Object.keys(bankBooks), entities: Object.keys(entityNames) };
      renderResults();
      $('resultsCard').classList.remove('hidden');
      $('resultsCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
    } catch (err) {
      showErr(err.message);
    }
  }

  /* ---- render results ---------------------------------------------------*/
  function renderResults() {
    var s = result.summary;
    // tiles
    var tiles = [
      { label: 'Deposits', value: s.depositCount, sub: '$' + fmt(s.totalDeposits) },
      { label: 'Allocated', value: '$' + fmt(s.allocGrand), sub: s.matchedPaymentCount + ' payments matched' },
      { label: 'Difference', value: '$' + fmt(s.diffTotal), sub: s.diffFlags.length + ' rows flagged', tone: s.diffFlags.length ? 'warn' : 'ok' },
      { label: 'Recon', value: s.reconOk ? 'OK' : 'MISMATCH', sub: 'Alloc + Diff = Deposits', tone: s.reconOk ? 'ok' : 'bad' },
      { label: 'JE balance', value: s.jeAllBalanced ? 'OK' : 'FAIL', sub: 'every JN nets to 0.00', tone: s.jeAllBalanced ? 'ok' : 'bad' },
      { label: 'No-Ref', value: s.noRefCount, sub: 'manual review', tone: s.noRefCount ? 'warn' : 'ok' }
    ];
    $('tiles').innerHTML = tiles.map(function (t) {
      return '<div class="tile ' + (t.tone || '') + '"><div class="tv">' + esc(t.value) + '</div>' +
        '<div class="tl">' + esc(t.label) + '</div><div class="ts">' + esc(t.sub) + '</div></div>';
    }).join('');

    // checks table
    var checks = [
      ['Total bank deposits', '$' + fmt(s.totalDeposits), ''],
      ['Sum of 8 allocation columns', '$' + fmt(s.allocGrand), ''],
      ['Total Difference', '$' + fmt(s.diffTotal), ''],
      ['Alloc + Difference = Deposits', s.reconOk ? 'OK' : 'MISMATCH', s.reconOk ? 'ok' : 'bad'],
      ['Every Journal No nets to 0.00', s.jeAllBalanced ? 'OK' : ('FAILED (' + s.jeBalanceIssues.length + ')'), s.jeAllBalanced ? 'ok' : 'bad'],
      ['Deposits with Difference ≠ 0', s.diffFlags.length + '', s.diffFlags.length ? 'warn' : 'ok'],
      ['Refs matched in >1 entity (shared)', s.sharedRefs.length + '', ''],
      ['Matched payments in ignored accounts', Object.keys(s.ignoredAccounts).length + '', Object.keys(s.ignoredAccounts).length ? 'warn' : '']
    ];
    $('checkTable').innerHTML = '<thead><tr><th>Check</th><th>Result</th></tr></thead><tbody>' +
      checks.map(function (c) {
        return '<tr><td>' + esc(c[0]) + '</td><td class="chk ' + c[2] + '">' + esc(c[1]) + '</td></tr>';
      }).join('') + '</tbody>';

    // Dataformat preview
    $('dfCount').textContent = '(' + result.dataformat.length + ' rows — showing up to 100)';
    var dfHead = ['JN', 'Date', 'Book', 'Reference', 'Deposit'].concat(Core.ALLOC_COLUMNS).concat(['Difference']);
    var dfBody = result.dataformat.slice(0, 100).map(function (r) {
      var cells = ['<td>' + r.jn + '</td>', '<td>' + esc(r.date) + '</td>', '<td>' + esc(r.book) + '</td>',
        '<td class="mono">' + esc(r.ref || '—') + '</td>', '<td class="num">' + fmt(r.deposit) + '</td>'];
      Core.ALLOC_COLUMNS.forEach(function (c) { cells.push('<td class="num">' + (r[c] ? fmt(r[c]) : '') + '</td>'); });
      var dc = Math.abs(r.difference) >= 0.005 ? ' class="num flag"' : ' class="num"';
      cells.push('<td' + dc + '>' + fmt(r.difference) + '</td>');
      return '<tr>' + cells.join('') + '</tr>';
    }).join('');
    $('dfTable').innerHTML = '<thead><tr>' + dfHead.map(function (h) { return '<th>' + esc(h) + '</th>'; }).join('') + '</tr></thead><tbody>' + dfBody + '</tbody>';

    // JE tabs
    $('jeTabs').innerHTML = Core.ENTITIES.map(function (e) {
      var n = result.jeSheets[e.key].length;
      return '<button class="jetab' + (e.key === activeJe ? ' active' : '') + '" data-je="' + e.key + '">' +
        esc(e.name) + ' <span class="cnt">' + n + '</span></button>';
    }).join('');
    $('jeTabs').querySelectorAll('.jetab').forEach(function (b) {
      b.addEventListener('click', function () { activeJe = b.getAttribute('data-je'); renderResults(); });
    });
    renderJe();

    // flags
    var flags = [];
    if (s.sharedRefs.length) flags.push('<b>Shared references (' + s.sharedRefs.length + '):</b> ' +
      s.sharedRefs.slice(0, 12).map(function (x) { return esc(x.ref) + ' (' + esc(x.entities.join(', ')) + ')'; }).join('; ') + (s.sharedRefs.length > 12 ? ' …' : ''));
    var ig = Object.keys(s.ignoredAccounts);
    if (ig.length) flags.push('<b>Ignored deposit-to accounts:</b> ' + ig.map(function (a) { return esc(a) + ' (' + s.ignoredAccounts[a].count + ' pmts, $' + fmt(s.ignoredAccounts[a].amount) + ')'; }).join('; '));
    if (flags.length) { $('flagsBox').innerHTML = flags.join('<br>'); $('flagsBox').classList.remove('hidden'); }
    else $('flagsBox').classList.add('hidden');
  }

  function renderJe() {
    var lines = result.jeSheets[activeJe];
    var head = ['JN', 'Date', 'Memo', 'Account', 'Amount', 'Book Name', 'Book', 'Difference'];
    if (!lines.length) {
      $('jeTable').innerHTML = '<thead><tr>' + head.map(function (h) { return '<th>' + esc(h) + '</th>'; }).join('') +
        '</tr></thead><tbody><tr><td colspan="' + head.length + '" class="empty">No intercompany entries — this entity had no money landing in another book’s bank.</td></tr></tbody>';
      return;
    }
    var body = lines.slice(0, 200).map(function (l) {
      return '<tr><td>' + l.journalNo + '</td><td>' + esc(l.date) + '</td><td class="mono">' + esc(l.memo) + '</td>' +
        '<td>' + esc(l.account) + '</td><td class="num ' + (l.amount < 0 ? 'neg' : 'pos') + '">' + fmt(l.amount) + '</td>' +
        '<td>' + esc(l.bookName) + '</td><td>' + esc(l.book) + '</td><td class="num">' + fmt(l.difference) + '</td></tr>';
    }).join('');
    $('jeTable').innerHTML = '<thead><tr>' + head.map(function (h) { return '<th>' + esc(h) + '</th>'; }).join('') + '</tr></thead><tbody>' + body + '</tbody>';
  }

  /* ---- download ---------------------------------------------------------*/
  function download() {
    if (!result) return;
    $('dlBadge').textContent = 'Building…';
    var wb = Xlsx.buildWorkbook(result, workbookParams);
    wb.xlsx.writeBuffer().then(function (buf) {
      var blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      var name = 'Healthnomics_Deposit_Allocation_' + stamp() + '.xlsx';
      var a = document.createElement('a');
      a.href = URL.createObjectURL(blob); a.download = name; a.click();
      setTimeout(function () { URL.revokeObjectURL(a.href); }, 4000);
      $('dlBadge').textContent = '✓ ' + name;
    }).catch(function (err) { $('dlBadge').textContent = ''; showErr('Could not build workbook: ' + err.message); });
  }
  function stamp() { var d = new Date(); return d.getFullYear() + ('0' + (d.getMonth() + 1)).slice(-2) + ('0' + d.getDate()).slice(-2); }

  function showErr(msg) { var b = $('errBox'); b.textContent = '⚠ ' + msg; b.classList.remove('hidden'); }
  function hideErr() { $('errBox').classList.add('hidden'); }

  /* ---- drag & drop ------------------------------------------------------*/
  function wireDrop(dropId, inputId, handler) {
    var drop = $(dropId), input = $(inputId);
    input.addEventListener('change', function () { if (input.files.length) { handler(input.files); input.value = ''; } });
    ['dragenter', 'dragover'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('over'); }); });
    ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('over'); }); });
    drop.addEventListener('drop', function (e) { if (e.dataTransfer.files.length) handler(e.dataTransfer.files); });
  }

  function init() {
    wireDrop('dropBank', 'bankInput', addBankFiles);
    wireDrop('dropPay', 'payInput', addPayFiles);
    $('processBtn').addEventListener('click', process);
    $('downloadBtn').addEventListener('click', download);
    refreshReady();
  }
  // Scripts load async (loader chain), so the DOM may already be ready.
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
