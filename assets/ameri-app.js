/* ameri-app.js — UI controller for the Amerisource → QBO Bill Import tool.
 * Ties the DOM to AmeriCore (logic), AmeriXlsx (workbook), pdf.js (invoice PDFs),
 * SheetJS (GL) and JSZip (optional ZIP of invoices).  Everything runs in-browser. */
(function () {
  'use strict';

  var $ = function (id) { return document.getElementById(id); };
  var state = {
    invoices: [],   // [{fileName, ...parsed}]
    glRef: null,
    glName: '',
    glCount: 0,
    out: null,      // AmeriCore.processInvoices output
    fmt2: function (n) { return (isNaN(n) ? '' : Number(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })); },
  };

  // pdf.js worker
  if (window.pdfjsLib) {
    window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdf.worker.min.js';
  }

  // ---------- helpers ----------
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]);
    });
  }
  function showErr(msg) {
    var box = $('errBox');
    if (!msg) { box.classList.add('hidden'); box.textContent = ''; return; }
    box.classList.remove('hidden'); box.textContent = '⚠ ' + msg;
  }
  function setBusy(msg) {
    var b = $('busy');
    if (!msg) { b.classList.add('hidden'); b.textContent = ''; return; }
    b.classList.remove('hidden'); b.textContent = msg;
  }

  // ---------- PDF text extraction ----------
  function readFileAsArrayBuffer(file) {
    return new Promise(function (resolve, reject) {
      var r = new FileReader();
      r.onload = function (e) { resolve(e.target.result); };
      r.onerror = function () { reject(new Error('Could not read ' + file.name)); };
      r.readAsArrayBuffer(file);
    });
  }

  function extractPdfText(arrayBuffer) {
    var task = window.pdfjsLib.getDocument({ data: arrayBuffer });
    return task.promise.then(function (pdf) {
      var pages = [];
      var chain = Promise.resolve();
      for (var p = 1; p <= pdf.numPages; p++) {
        (function (pageNum) {
          chain = chain.then(function () {
            return pdf.getPage(pageNum).then(function (page) {
              return page.getTextContent().then(function (tc) {
                var s = '';
                tc.items.forEach(function (it) {
                  s += (it.str || '');
                  if (it.hasEOL) s += '\n'; else s += ' ';
                });
                pages.push(s);
              });
            });
          });
        })(p);
      }
      return chain.then(function () { return pages.join('\n'); });
    });
  }

  // Accept a File that is either a PDF or a ZIP; returns [{name, arrayBuffer}].
  function expandToPdfs(file) {
    var ext = (file.name.split('.').pop() || '').toLowerCase();
    if (ext === 'pdf') {
      return readFileAsArrayBuffer(file).then(function (ab) { return [{ name: file.name, ab: ab }]; });
    }
    if (ext === 'zip') {
      if (!window.JSZip) throw new Error('ZIP support library not loaded.');
      return readFileAsArrayBuffer(file).then(function (ab) {
        return window.JSZip.loadAsync(ab).then(function (zip) {
          var jobs = [];
          zip.forEach(function (path, entry) {
            if (entry.dir) return;
            var base = path.split('/').pop();
            if (/^__MACOSX/.test(path) || /^\./.test(base)) return; // skip mac cruft
            if (!/\.pdf$/i.test(base)) return;
            jobs.push(entry.async('arraybuffer').then(function (buf) { return { name: base, ab: buf }; }));
          });
          return Promise.all(jobs);
        });
      });
    }
    return Promise.resolve([]); // ignore unknown types
  }

  // ---------- Invoice intake ----------
  function handleInvoiceFiles(fileList) {
    var files = Array.prototype.slice.call(fileList);
    if (!files.length) return;
    showErr('');
    setBusy('Reading invoices…');
    var expandJobs = files.map(function (f) {
      return expandToPdfs(f).catch(function (e) { showErr(e.message); return []; });
    });
    Promise.all(expandJobs).then(function (lists) {
      var pdfs = [].concat.apply([], lists);
      if (!pdfs.length) { setBusy(''); showErr('No PDF invoices found in what you dropped.'); return; }
      var parseJobs = pdfs.map(function (p) {
        return extractPdfText(p.ab)
          .then(function (text) { return window.AmeriCore.parseInvoiceText(text, p.name); })
          .catch(function () {
            var bad = window.AmeriCore.parseInvoiceText('', p.name);
            bad.missing = ['Could not read PDF'];
            return bad;
          });
      });
      Promise.all(parseJobs).then(function (parsed) {
        // de-dup by file name (avoid double add), then merge into state
        var have = {};
        state.invoices.forEach(function (x) { have[x.fileName] = true; });
        parsed.forEach(function (x) { if (!have[x.fileName]) { state.invoices.push(x); have[x.fileName] = true; } });
        state.invoices.sort(function (a, b) { return (a.fileName || '').localeCompare(b.fileName || ''); });
        setBusy('');
        renderIntake();
        refreshReady();
      });
    });
  }

  // ---------- GL intake ----------
  function handleGl(file) {
    state.glName = file.name;
    $('glFileName').textContent = '✓ ' + file.name;
    showErr('');
    setBusy('Reading General Ledger…');
    readFileAsArrayBuffer(file).then(function (ab) {
      try {
        var wb = XLSX.read(ab, { type: 'array' });
        var ws = wb.Sheets[wb.SheetNames[0]];
        var matrix = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' });
        var glRef = window.AmeriCore.buildGLReference(matrix);
        state.glRef = glRef;
        state.glCount = Object.keys(glRef.byCustomer).length;
        setBusy('');
        showErr('');
      } catch (e) {
        state.glRef = null; state.glCount = 0; setBusy('');
        showErr('General Ledger: ' + e.message);
      }
      renderIntake();
      refreshReady();
    }).catch(function (e) { setBusy(''); showErr(e.message); });
  }

  // ---------- Intake rendering ----------
  function renderIntake() {
    var box = $('intakeBox');
    if (!state.invoices.length && !state.glRef) { box.classList.add('hidden'); return; }
    box.classList.remove('hidden');

    var html = '';
    if (state.glRef) {
      html += '<div class="assump"><b>General Ledger loaded:</b> ' + esc(state.glName) +
        ' — ' + state.glCount + ' Amerisource ship-to customer numbers indexed.</div>';
    }
    if (state.invoices.length) {
      html += '<h3 class="section-title">Invoices read — ' + state.invoices.length + '</h3>';
      html += '<div class="tablewrap"><table class="data"><thead><tr>' +
        '<th>File</th><th>Invoice #</th><th>Date</th><th>Due</th><th class="num">Amount</th>' +
        '<th>Customer #</th><th>Ship-To</th><th>Issues</th></tr></thead><tbody>';
      state.invoices.forEach(function (inv, idx) {
        var issues = inv.missing.slice();
        var needs = issues.length > 0;
        html += '<tr class="' + (needs ? 'needs' : '') + '">' +
          '<td>' + esc(inv.fileName) + '</td>' +
          '<td>' + esc(inv.invoiceNo || '—') + '</td>' +
          '<td>' + esc(inv.invoiceDate || '—') + '</td>' +
          '<td>' + esc(inv.dueDate || '—') + '</td>' +
          '<td class="num">' + (isNaN(inv.amount) ? '—' : state.fmt2(inv.amount)) + '</td>' +
          '<td>' + esc(inv.customerNo || '—') + '</td>' +
          '<td>' + esc(inv.shipToProgram || '—') + '</td>' +
          '<td>' + (needs ? '<span class="badge bad">' + esc(issues.join(', ')) + '</span>' : '<span class="badge ok">✓ ok</span>') +
          ' <button class="linkbtn" data-rm="' + idx + '">remove</button></td></tr>';
      });
      html += '</tbody></table></div>';
    }
    box.innerHTML = html;
    Array.prototype.forEach.call(box.querySelectorAll('[data-rm]'), function (btn) {
      btn.addEventListener('click', function () {
        var i = parseInt(this.getAttribute('data-rm'), 10);
        state.invoices.splice(i, 1);
        renderIntake(); refreshReady();
        if (state.out) { $('resultsCard').classList.add('hidden'); state.out = null; }
      });
    });
  }

  function refreshReady() {
    var ok = state.invoices.length > 0 && !!state.glRef;
    $('processBtn').disabled = !ok;
    $('readyHint').textContent = ok
      ? state.invoices.length + ' invoice(s) · GL with ' + state.glCount + ' customers loaded.'
      : 'Add at least one invoice and the General Ledger to enable.';
  }

  // ---------- Process ----------
  function runProcess() {
    showErr('');
    if (!state.invoices.length || !state.glRef) return;
    var out = window.AmeriCore.processInvoices(state.invoices, state.glRef, {});
    state.out = out;
    state.client = ($('client').value.trim() || 'Amerisource');
    renderResults();
    $('resultsCard').classList.remove('hidden');
    $('resultsCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  // ---------- Results rendering ----------
  function renderResults() {
    var out = state.out, s = out.summary;
    $('tiles').innerHTML = [
      tile('Invoices', s.invoices),
      tile('Matched to GL', s.matched, s.matched === s.invoices ? 'good' : 'warnv'),
      tile('Need review', s.needsReview, s.needsReview ? 'warnv' : 'good'),
      tile('Total amount', '$' + state.fmt2(s.totalAmount), 'good'),
    ].join('');

    // Import preview (exact template columns)
    var cols = out.columns;
    var ph = '<thead><tr>' + cols.map(function (c) { return '<th>' + esc(c) + '</th>'; }).join('') + '</tr></thead><tbody>';
    out.results.forEach(function (res) {
      ph += '<tr class="' + (res.needsReview ? 'needs' : '') + '">' + cols.map(function (c) {
        var v = res.row[c];
        var cls = (c === 'amount') ? ' class="num"' : '';
        var disp = (c === 'amount' && typeof v === 'number') ? state.fmt2(v) : v;
        if (c === 'memo' || c === 'mailing address') disp = String(disp || '').replace(/\n/g, ' · ');
        var warn = (v === window.AmeriCore.REVIEW);
        return '<td' + cls + (warn ? ' style="color:#c0392b;font-weight:700"' : '') + '>' + esc(disp) + '</td>';
      }).join('') + '</tr>';
    });
    ph += '</tbody>';
    $('previewTable').innerHTML = ph;

    // Flags / review list
    var flagged = out.results.filter(function (r) { return r.needsReview; });
    var fb = $('flagsBox');
    if (flagged.length) {
      fb.classList.remove('hidden');
      fb.innerHTML = '<b>' + flagged.length + ' row(s) need a human check</b> before import:<ul>' +
        flagged.map(function (r) {
          return '<li><b>' + esc(r.invoice.invoiceNo || r.invoice.fileName) + '</b> — ' +
            esc(r.flags.join('; ')) + '</li>';
        }).join('') + '</ul>';
    } else {
      fb.classList.remove('hidden');
      fb.innerHTML = '<b>✓ All rows matched cleanly</b> — no ambiguous or missing fields detected.';
    }
  }

  function tile(k, v, cls) {
    return '<div class="tile ' + (cls || '') + '"><div class="k">' + k + '</div><div class="v">' + v + '</div></div>';
  }

  // ---------- Downloads ----------
  function safeName() {
    var dates = state.invoices.map(function (i) { return window.AmeriCore.parseUSDate(i.invoiceDate); }).filter(Boolean).sort(function (a, b) { return a - b; });
    var range = '';
    if (dates.length) {
      var f = window.AmeriCore.fmtUSDate(dates[0]).replace(/\//g, '-');
      var l = window.AmeriCore.fmtUSDate(dates[dates.length - 1]).replace(/\//g, '-');
      range = f === l ? f : f + '_to_' + l;
    }
    return (state.client || 'Amerisource').replace(/[^\w\-]+/g, '_') + '_QBO_Bill_Import' + (range ? '_' + range : '');
  }

  function downloadBlob(blob, name) {
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url; a.download = name; document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 1000);
  }

  function downloadXlsx() {
    try {
      var wb = window.AmeriXlsx.buildWorkbook(ExcelJS, state.out, {});
      wb.xlsx.writeBuffer().then(function (buf) {
        downloadBlob(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), safeName() + '.xlsx');
      });
    } catch (e) { showErr('Could not build the workbook: ' + e.message); }
  }

  function csvCell(v) {
    var s = String(v == null ? '' : v).replace(/\r?\n/g, ' / ');
    if (/[",]/.test(s)) s = '"' + s.replace(/"/g, '""') + '"';
    return s;
  }
  function downloadCsv() {
    try {
      var cols = state.out.columns;
      var lines = [cols.map(csvCell).join(',')];
      state.out.results.forEach(function (res) {
        lines.push(cols.map(function (c) {
          var v = res.row[c];
          if (c === 'amount' && typeof v === 'number') return v.toFixed(2);
          return csvCell(v);
        }).join(','));
      });
      downloadBlob(new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' }), safeName() + '.csv');
    } catch (e) { showErr('Could not build the CSV: ' + e.message); }
  }

  // ---------- Wire up ----------
  function wireDrop(dropId, inputId, handler, multi) {
    var drop = $(dropId), input = $(inputId);
    input.addEventListener('change', function (e) {
      if (e.target.files && e.target.files.length) handler(multi ? e.target.files : e.target.files[0]);
      input.value = '';
    });
    ['dragover', 'dragenter'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('dragover'); }); });
    ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('dragover'); }); });
    drop.addEventListener('drop', function (e) {
      e.preventDefault();
      if (e.dataTransfer.files && e.dataTransfer.files.length) handler(multi ? e.dataTransfer.files : e.dataTransfer.files[0]);
    });
  }

  document.addEventListener('DOMContentLoaded', function () {
    wireDrop('dropInv', 'invInput', handleInvoiceFiles, true);
    wireDrop('dropGl', 'glInput', handleGl, false);
    $('processBtn').addEventListener('click', runProcess);
    $('downloadXlsxBtn').addEventListener('click', downloadXlsx);
    $('downloadCsvBtn').addEventListener('click', downloadCsv);
    $('clearInvBtn').addEventListener('click', function () {
      state.invoices = []; state.out = null;
      $('resultsCard').classList.add('hidden');
      renderIntake(); refreshReady();
    });
  });
})();
