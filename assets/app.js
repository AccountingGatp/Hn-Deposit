/*
 * app.js — UI controller for the Healthnomics deposit-allocation tool.
 * Reads the uploaded files with SheetJS, runs HnCore.process, renders a review,
 * and builds/downloads the workbook with HnXlsx. All in-browser.
 */
(function () {
  'use strict';

  var $ = function (id) { return document.getElementById(id); };
  var CORE = window.HnCore;

  // The four required books + optional Roseff.
  var EXPORT_DEFS = [
    { key: 'Healthnomics', label: 'Healthnomics', ico: '🏥', optional: false },
    { key: 'Sagebrush', label: 'Sagebrush', ico: '🌿', optional: false },
    { key: 'Hyson', label: 'Hyson', ico: '🏢', optional: false },
    { key: 'SC-Old', label: 'SC-Old', ico: '🏛️', optional: false },
    { key: 'Roseff', label: 'Roseff (optional)', ico: '📎', optional: true },
  ];

  var state = {
    bankRows: null,
    bankName: '',
    exportRows: {},   // key -> parsed payment rows
    exportNames: {},  // key -> file name
    result: null,
    activeTab: 'Dataformat',
  };

  // ------------------------------------------------------------------ helpers
  function fmtMoney(n) {
    if (n == null || isNaN(n)) return '';
    return n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function showErr(msg) {
    var b = $('errBox');
    b.textContent = msg;
    b.classList.remove('hidden');
  }
  function clearErr() { $('errBox').classList.add('hidden'); $('errBox').textContent = ''; }

  function readWorkbook(file) {
    return new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onerror = function () { reject(new Error('Could not read ' + file.name)); };
      fr.onload = function () {
        try {
          var data = new Uint8Array(fr.result);
          var wb = XLSX.read(data, { type: 'array', cellDates: true });
          var ws = wb.Sheets[wb.SheetNames[0]];
          resolve(XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null }));
        } catch (e) { reject(e); }
      };
      fr.readAsArrayBuffer(file);
    });
  }

  function headerFinder(rows) {
    var hdr = (rows[0] || []).map(function (h) { return String(h == null ? '' : h).trim(); });
    return function (re) { return hdr.findIndex(function (h) { return re.test(h); }); };
  }

  // Bank register -> [{ date, rawRef, description, amountRaw }]
  function parseBank(rows) {
    if (!rows || !rows.length) throw new Error('The bank register is empty.');
    var find = headerFinder(rows);
    var dateI = find(/date/i);
    var amtI = find(/received|amount|deposit/i);
    var refI = find(/^number$|reference|^ref\b|memo/i);
    if (refI < 0) refI = find(/description|number/i);
    if (dateI < 0 || amtI < 0 || refI < 0) {
      throw new Error('Bank register needs a Date column, a reference column (Number/Description/Ref), and an Amount column.');
    }
    var out = [];
    for (var i = 1; i < rows.length; i++) {
      var r = rows[i];
      if (!r || r.every(function (c) { return c == null || c === ''; })) continue;
      out.push({ date: r[dateI], rawRef: r[refI], description: r[refI], amountRaw: r[amtI] });
    }
    return out;
  }

  // Payment export -> [{ date, customer, account, amount, memo }]
  function parsePayments(rows, label) {
    if (!rows || !rows.length) throw new Error(label + ' export is empty.');
    var find = headerFinder(rows);
    var dateI = find(/payment date/i);
    var custI = find(/customer/i);
    var acctI = find(/deposit to account/i);
    var amtI = find(/^amount$/i);
    var memoI = find(/^memo$/i);
    if (acctI < 0 || amtI < 0 || memoI < 0) {
      throw new Error(label + ' export needs Deposit To Account Name, Amount and Memo columns.');
    }
    var out = [];
    for (var i = 1; i < rows.length; i++) {
      var r = rows[i];
      if (!r || r.every(function (c) { return c == null || c === ''; })) continue;
      out.push({
        date: dateI >= 0 ? r[dateI] : null,
        customer: custI >= 0 ? r[custI] : '',
        account: r[acctI], amount: r[amtI], memo: r[memoI],
      });
    }
    return out;
  }

  function refreshReady() {
    var hasBank = !!state.bankRows;
    var hasAnyExport = EXPORT_DEFS.some(function (d) { return state.exportRows[d.key]; });
    var ok = hasBank && hasAnyExport;
    $('processBtn').disabled = !ok;
    $('readyHint').textContent = ok ? 'Ready.' :
      'Upload the bank register and at least one entity export to enable.';
  }

  // ------------------------------------------------------------------ file wiring
  function wireDrop(dropEl, inputEl, onFile) {
    inputEl.addEventListener('change', function () {
      if (inputEl.files && inputEl.files[0]) onFile(inputEl.files[0]);
    });
    ['dragover', 'dragenter'].forEach(function (ev) {
      dropEl.addEventListener(ev, function (e) { e.preventDefault(); dropEl.classList.add('dragover'); });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      dropEl.addEventListener(ev, function (e) { e.preventDefault(); dropEl.classList.remove('dragover'); });
    });
    dropEl.addEventListener('drop', function (e) {
      if (e.dataTransfer.files && e.dataTransfer.files[0]) onFile(e.dataTransfer.files[0]);
    });
  }

  function buildExportDrops() {
    var container = $('exportDrops');
    EXPORT_DEFS.forEach(function (d) {
      var label = document.createElement('label');
      label.className = 'drop sm' + (d.optional ? ' optional' : '');
      label.id = 'drop_' + d.key;
      label.innerHTML =
        '<div class="ico">' + d.ico + '</div>' +
        '<div class="t">' + d.label + '</div>' +
        '<div class="s">.xls or .xlsx</div>' +
        '<div class="file" id="name_' + d.key + '"></div>' +
        '<input type="file" accept=".csv,.xls,.xlsx" />';
      container.appendChild(label);
      var input = label.querySelector('input');
      wireDrop(label, input, function (file) {
        clearErr();
        readWorkbook(file).then(function (rows) {
          state.exportRows[d.key] = parsePayments(rows, d.label);
          state.exportNames[d.key] = file.name;
          $('name_' + d.key).textContent = file.name + ' — ' + state.exportRows[d.key].length + ' rows';
          label.classList.add('loaded');
          refreshReady();
        }).catch(function (e) { showErr(e.message || String(e)); });
      });
    });
  }

  // ------------------------------------------------------------------ processing
  function runProcess() {
    clearErr();
    $('progress').classList.remove('hidden');
    $('progress').textContent = 'Indexing payments and allocating deposits…';
    // Let the UI paint before the (possibly heavy) synchronous work.
    setTimeout(function () {
      try {
        var opts = {
          channel: $('channel').value,
          bookKey: $('book').value,
          startJN: $('startJN').value,
        };
        var missing = EXPORT_DEFS.filter(function (d) { return !d.optional && !state.exportRows[d.key]; })
          .map(function (d) { return d.label; });
        state.result = CORE.process(state.bankRows, state.exportRows, opts);
        $('progress').textContent = 'Done — ' + state.result.deposits.length + ' deposits processed.' +
          (missing.length ? '  ⚠ Missing exports treated as empty: ' + missing.join(', ') + '.' : '');
        renderResults(missing);
      } catch (e) {
        console.error(e);
        showErr('Processing failed: ' + (e.message || e));
        $('progress').classList.add('hidden');
      }
    }, 30);
  }

  function renderResults(missing) {
    var res = state.result;
    var v = res.validations;
    $('resultsCard').classList.remove('hidden');

    // Tiles
    var matched = res.deposits.filter(function (d) { return d.sum8 !== 0; }).length;
    var tiles = [
      { k: 'Deposits', v: v.depositCount, cls: '' },
      { k: 'Matched (allocated)', v: matched, cls: '' },
      { k: 'Flagged (Diff ≠ 0)', v: v.diffFlagCount, cls: v.diffFlagCount ? 'warnv' : 'good' },
      { k: 'Tie-out', v: v.tieOutOk ? 'OK' : 'MISMATCH', cls: v.tieOutOk ? 'good' : 'warnv' },
    ];
    $('tiles').innerHTML = tiles.map(function (t) {
      return '<div class="tile ' + t.cls + '"><div class="k">' + t.k + '</div><div class="v">' + t.v + '</div></div>';
    }).join('');

    // Validations
    var items = [];
    items.push(valItem(v.jeNetOk, 'Every Journal No nets to 0.00',
      v.jeNetOk ? 'All intercompany journals balance.' :
        v.jeNetProblems.length + ' journal(s) do not balance.'));
    items.push(valItem(v.tieOutOk, 'Allocations + Difference tie to bank total',
      'Deposits ' + fmtMoney(v.totalDeposits) + '  =  Allocations ' + fmtMoney(v.totalAlloc) +
      '  +  Difference ' + fmtMoney(v.totalDiff) + '  (tie-out ' + fmtMoney(v.tieOut) + ').'));
    items.push(valItem(v.diffFlagCount === 0, 'Deposits fully matched',
      v.diffFlagCount + ' deposit(s) have a non-zero Difference (unmatched / partial) — highlighted on Dataformat.',
      /*infoOnly*/ true));
    items.push(valItem(res.noRef.length === 0, 'Every deposit produced a reference',
      res.noRef.length + ' deposit(s) had no reference → No Ref — Manual Review tab.', true));
    items.push(valItem(true, 'Shared references',
      res.sharedRefs.length + ' reference(s) matched more than one entity (expected; listed on Summary).', true));
    if (missing && missing.length) {
      items.push(valItem(false, 'Missing entity exports',
        'Treated as empty: ' + missing.join(', ') + '. Upload them for a complete allocation.', false));
    }
    $('valList').innerHTML = items.join('');

    buildTabs();
    $('dlBadge').textContent = '';
    $('resultsCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function valItem(pass, title, detail, infoOnly) {
    var cls = pass ? 'pass' : (infoOnly ? '' : 'fail');
    var mark = pass ? '✓' : (infoOnly ? 'ℹ' : '✕');
    return '<li class="' + cls + '"><span class="mark">' + mark + '</span><span><b>' +
      title + '</b><br><span class="muted">' + detail + '</span></span></li>';
  }

  // ------------------------------------------------------------------ preview tabs
  function buildTabs() {
    var tabs = ['Dataformat'];
    CORE.ENTITIES.forEach(function (e) { tabs.push('JE_' + (e.key === 'SC-Old' ? 'SCOld' : e.key)); });
    tabs.push('No Ref');
    state.activeTab = 'Dataformat';
    $('tabbar').innerHTML = tabs.map(function (t) {
      return '<button data-tab="' + t + '"' + (t === state.activeTab ? ' class="active"' : '') + '>' + t + '</button>';
    }).join('');
    Array.prototype.forEach.call($('tabbar').querySelectorAll('button'), function (btn) {
      btn.addEventListener('click', function () {
        state.activeTab = btn.getAttribute('data-tab');
        Array.prototype.forEach.call($('tabbar').querySelectorAll('button'), function (b) {
          b.classList.toggle('active', b === btn);
        });
        renderPreview();
      });
    });
    renderPreview();
  }

  function tableHtml(headers, rows, aligns) {
    var thead = '<thead><tr>' + headers.map(function (h) { return '<th>' + h + '</th>'; }).join('') + '</tr></thead>';
    var body = rows.map(function (r) {
      return '<tr>' + r.map(function (c, i) {
        var cls = aligns && aligns[i] === 'num' ? ' class="num"' : '';
        return '<td' + cls + '>' + (c == null ? '' : c) + '</td>';
      }).join('') + '</tr>';
    }).join('');
    return thead + '<tbody>' + body + '</tbody>';
  }

  function renderPreview() {
    var res = state.result;
    var tab = state.activeTab;
    var LIMIT = 200;
    var note = '';
    if (tab === 'Dataformat') {
      var ents = CORE.ENTITIES;
      var headers = ['Date', 'Reference', 'JN', 'Book', 'Deposit'];
      ents.forEach(function (e) { headers.push(e.label + ' Undep'); headers.push(e.label + ' Copay'); });
      headers.push('Difference');
      var aligns = headers.map(function (h, i) { return i >= 4 ? 'num' : ''; });
      var rows = res.deposits.slice(0, LIMIT).map(function (d) {
        var row = [CORE.fmtDate(d.date), d.reference, d.jn, d.book, fmtMoney(d.amount)];
        ents.forEach(function (e) {
          row.push(d.alloc[e.key].undep ? fmtMoney(d.alloc[e.key].undep) : '');
          row.push(d.alloc[e.key].copay ? fmtMoney(d.alloc[e.key].copay) : '');
        });
        row.push('<b' + (Math.abs(d.difference) >= 0.005 ? ' style="color:#c0392b"' : '') + '>' + fmtMoney(d.difference) + '</b>');
        return row;
      });
      $('previewTable').innerHTML = tableHtml(headers, rows, aligns);
      note = 'Showing ' + Math.min(LIMIT, res.deposits.length) + ' of ' + res.deposits.length + ' deposits.';
    } else if (tab === 'No Ref') {
      var rows2 = res.noRef.slice(0, LIMIT).map(function (r) {
        return [CORE.fmtDate(r.date), r.description, fmtMoney(r.amount)];
      });
      $('previewTable').innerHTML = tableHtml(['Date', 'Description', 'Amount'], rows2, ['', '', 'num']);
      note = res.noRef.length ? 'Showing ' + Math.min(LIMIT, res.noRef.length) + ' of ' + res.noRef.length + '.' :
        'No deposits without a reference. 👍';
    } else {
      var key = tab === 'JE_SCOld' ? 'SC-Old' : tab.replace('JE_', '');
      var lines = res.jeByEntity[key] || [];
      var headers3 = ['JN', 'Date', 'Memo', 'Account', 'Amount', 'Book Name', 'Book', 'Diff'];
      var aligns3 = ['num', '', '', '', 'num', '', '', 'num'];
      var rows3 = lines.slice(0, LIMIT).map(function (l) {
        return [l.journalNo, CORE.fmtDate(l.date), l.memo, l.account,
          '<span' + (l.amount < 0 ? ' style="color:#c0392b"' : '') + '>' + fmtMoney(l.amount) + '</span>',
          l.bookName, l.book, fmtMoney(l.difference)];
      });
      $('previewTable').innerHTML = tableHtml(headers3, rows3, aligns3);
      note = lines.length ? 'Showing ' + Math.min(LIMIT, lines.length) + ' of ' + lines.length + ' JE lines for ' + key + '.' :
        'No intercompany entries for ' + key + ' in this register.';
    }
    $('previewNote').textContent = note;
  }

  // ------------------------------------------------------------------ download
  function download() {
    if (!state.result) return;
    $('dlBadge').textContent = 'Building…';
    $('dlBadge').className = 'badge';
    setTimeout(function () {
      try {
        var wb = window.HnXlsx.buildWorkbook(ExcelJS, CORE, state.result);
        wb.xlsx.writeBuffer().then(function (buf) {
          var blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
          var url = URL.createObjectURL(blob);
          var a = document.createElement('a');
          var range = CORE.dateRange(state.result.deposits).label.replace(/\//g, '-') || 'output';
          var prefix = ($('client').value || 'Healthnomics').replace(/[^\w\-]+/g, '_');
          a.href = url;
          a.download = prefix + '_Deposit_Allocation_' + range + '.xlsx';
          document.body.appendChild(a); a.click(); a.remove();
          setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
          $('dlBadge').textContent = 'Downloaded ✓';
          $('dlBadge').className = 'badge ok';
        }).catch(function (e) { showErr('Could not build workbook: ' + (e.message || e)); $('dlBadge').textContent = ''; });
      } catch (e) { showErr('Could not build workbook: ' + (e.message || e)); $('dlBadge').textContent = ''; }
    }, 20);
  }

  // ------------------------------------------------------------------ init
  function init() {
    wireDrop($('dropBank'), $('bankInput'), function (file) {
      clearErr();
      readWorkbook(file).then(function (rows) {
        state.bankRows = parseBank(rows);
        state.bankName = file.name;
        $('bankFileName').textContent = file.name + ' — ' + state.bankRows.length + ' rows';
        $('dropBank').classList.add('loaded');
        refreshReady();
      }).catch(function (e) { showErr(e.message || String(e)); });
    });
    buildExportDrops();
    $('processBtn').addEventListener('click', runProcess);
    $('downloadBtn').addEventListener('click', download);
    refreshReady();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
