/* cura-app.js — UI controller for Curascript Bills → QBO Import.
 * Ties the DOM to CuraCore (logic) and CuraXlsx (workbook). Parses invoice PDFs
 * in-browser with pdf.js and (optionally) learns ship-to mappings from a GL. */
(function () {
  'use strict';

  var $ = function (id) { return document.getElementById(id); };
  var state = {
    invoices: [],       // [parseInvoiceText output] (+ ._text)
    glMap: null,        // learned from uploaded GL
    map: null,          // combined (built-in <- GL)
    result: null,
    fmt2: function (n) { return (n == null || isNaN(n)) ? '' : n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); },
  };

  // pdf.js worker. Hosted build points at the vendored file; the single-file
  // standalone build injects a blob URL via window.__PDF_WORKER_SRC__.
  if (window.pdfjsLib) {
    window.pdfjsLib.GlobalWorkerOptions.workerSrc =
      window.__PDF_WORKER_SRC__ || 'vendor/pdf.worker.min.js';
  }

  // ---------- PDF text extraction (line-aware) ----------
  function pdfToText(arrayBuffer) {
    return window.pdfjsLib.getDocument({ data: arrayBuffer }).promise.then(function (pdf) {
      var pages = [];
      var chain = Promise.resolve();
      for (var p = 1; p <= pdf.numPages; p++) {
        (function (pageNum) {
          chain = chain.then(function () {
            return pdf.getPage(pageNum).then(function (page) {
              return page.getTextContent().then(function (tc) {
                pages.push(itemsToLines(tc.items));
              });
            });
          });
        })(p);
      }
      return chain.then(function () { return pages.join('\n'); });
    });
  }

  // Group text items into visual lines by y, ordered top→bottom, left→right.
  function itemsToLines(items) {
    var lines = [];
    items.forEach(function (it) {
      if (!it.str) return;
      var y = Math.round(it.transform[5]);
      var x = it.transform[4];
      var line = null;
      for (var i = 0; i < lines.length; i++) {
        if (Math.abs(lines[i].y - y) <= 2) { line = lines[i]; break; }
      }
      if (!line) { line = { y: y, parts: [] }; lines.push(line); }
      line.parts.push({ x: x, s: it.str });
    });
    lines.sort(function (a, b) { return b.y - a.y; });
    return lines.map(function (l) {
      l.parts.sort(function (a, b) { return a.x - b.x; });
      return l.parts.map(function (p) { return p.s; }).join(' ').replace(/\s+/g, ' ').trim();
    }).filter(function (s) { return s !== ''; }).join('\n');
  }

  // ---------- File handlers ----------
  function handleInvoices(fileList) {
    var files = Array.prototype.slice.call(fileList).filter(function (f) { return /\.pdf$/i.test(f.name); });
    if (!files.length) { showErr('Please choose one or more Curascript invoice PDFs.'); return; }
    showErr('');
    $('invStatus').textContent = 'Reading ' + files.length + ' PDF' + (files.length > 1 ? 's' : '') + '…';
    var out = [];
    var seq = Promise.resolve();
    files.forEach(function (f) {
      seq = seq.then(function () {
        return f.arrayBuffer().then(pdfToText).then(function (text) {
          var inv = CuraCore.parseInvoiceText(text, f.name);
          inv._text = text;
          out.push(inv);
        }).catch(function (e) {
          out.push({ file: f.name, invoiceNo: null, invoiceDate: null, dueDate: null, amount: null, shipTo: null, terms: null, missing: ['Could not read PDF: ' + e.message] });
        });
      });
    });
    seq.then(function () {
      state.invoices = out;
      $('invFileName').textContent = '✓ ' + out.length + ' invoice' + (out.length > 1 ? 's' : '') + ' loaded';
      $('invStatus').textContent = '';
      refreshReady();
    });
  }

  function handleGL(file) {
    $('glFileName').textContent = '✓ ' + file.name;
    var reader = new FileReader();
    reader.onload = function (e) {
      try {
        var wb = XLSX.read(e.target.result, { type: 'array' });
        // Prefer a sheet literally named General Ledger; else the first.
        var name = wb.SheetNames.find(function (n) { return /general\s*ledger/i.test(n); }) || wb.SheetNames[0];
        var ws = wb.Sheets[name];
        var matrix = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' });
        var glMap = CuraCore.buildMapFromGL(matrix);
        var n = Object.keys(glMap).length;
        if (!n) { showErr('No Curascript "Bill" rows were found in that GL — using the built-in mapping instead.'); state.glMap = null; }
        else { state.glMap = glMap; showErr(''); $('glStatus').textContent = 'Learned ' + n + ' ship-to mapping' + (n > 1 ? 's' : '') + ' from the GL.'; }
      } catch (err) { state.glMap = null; showErr('Could not read the GL: ' + err.message); }
      refreshReady();
    };
    reader.onerror = function () { showErr('Could not read the GL file.'); };
    reader.readAsArrayBuffer(file);
  }

  function refreshReady() {
    var ok = state.invoices && state.invoices.length;
    $('processBtn').disabled = !ok;
    $('readyHint').textContent = ok
      ? state.invoices.length + ' invoice(s) loaded' + (state.glMap ? ' · GL mapping active' : ' · using built-in mapping')
      : 'Upload at least one invoice PDF to enable.';
  }

  function showErr(msg) {
    var box = $('errBox');
    if (!msg) { box.classList.add('hidden'); box.textContent = ''; return; }
    box.classList.remove('hidden'); box.textContent = '⚠ ' + msg;
  }

  // ---------- Process ----------
  function runProcess() {
    showErr('');
    state.map = CuraCore.combinedMap(state.glMap);
    var vendor = ($('vendor').value || '').trim() || CuraCore.VENDOR_DEFAULT;
    state.result = CuraCore.process(state.invoices, state.map, { vendor: vendor });
    state.vendor = vendor;
    renderResults();
    $('resultsCard').classList.remove('hidden');
    $('resultsCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  // ---------- Rendering ----------
  function renderResults() {
    var r = state.result;
    var matched = r.rows.filter(function (x) { return x.matched; }).length;

    $('tiles').innerHTML = [
      tile('Invoices', r.rows.length),
      tile('Total bills', '$' + state.fmt2(r.total), 'good'),
      tile('Mapped', matched + ' / ' + r.rows.length, matched === r.rows.length ? 'good' : 'warnv'),
      tile('Need review', r.unmatched, r.unmatched ? 'warnv' : 'good'),
    ].join('');

    var accounts = CuraCore.knownAccounts(state.map);
    var classes = CuraCore.knownClasses(state.map);

    var h = '<thead><tr><th>Bill No</th><th>Bill Date</th><th>Due Date</th>' +
      '<th class="num">Amount</th><th>Ship-To #</th><th>Account (Category)</th><th>Class</th><th>Status</th></tr></thead><tbody>';
    r.rows.forEach(function (p, idx) {
      var need = !p.matched;
      var acctSel = selectHtml('acct', idx, accounts, p.account, need);
      var classSel = selectHtml('class', idx, classes, p.klass, need);
      var status = p.matched ? '<span class="badge ok">✓ OK</span>'
        : '<span class="badge bad">' + esc(CuraCore.REVIEW) + (p.review.length ? ': ' + esc(p.review.join('; ')) : '') + '</span>';
      h += '<tr class="' + (need ? 'needs' : '') + '">' +
        '<td>' + esc(p.billNo) + '</td><td>' + esc(p.billDate) + '</td><td>' + esc(p.dueDate) + '</td>' +
        '<td class="num">' + state.fmt2(p.amount) + '</td><td>' + esc(p.shipTo) + '</td>' +
        '<td>' + acctSel + '</td><td>' + classSel + '</td><td>' + status + '</td></tr>';
    });
    h += '</tbody>';
    $('procTable').innerHTML = h;
    $('procCount').textContent = r.rows.length;

    Array.prototype.forEach.call(document.querySelectorAll('.editSel'), function (s) {
      s.addEventListener('change', function () {
        var i = parseInt(this.getAttribute('data-idx'), 10);
        var kind = this.getAttribute('data-kind');
        var v = this.value;
        if (kind === 'acct') state.result.rows[i].account = v || CuraCore.REVIEW;
        else state.result.rows[i].klass = v || CuraCore.REVIEW;
        recompute(i);
        renderResults();
      });
    });
    updateDlBadge();
  }

  // Re-evaluate a row's matched flag after a manual edit.
  function recompute(i) {
    var p = state.result.rows[i];
    var stillReview = p.review.filter(function (x) { return x.indexOf('Ship-To # not found') === -1; });
    var ok = p.account !== CuraCore.REVIEW && p.klass !== CuraCore.REVIEW &&
      p.billNo !== CuraCore.REVIEW && p.billDate !== CuraCore.REVIEW &&
      p.dueDate !== CuraCore.REVIEW && p.amount != null && stillReview.length === 0;
    p.matched = ok;
    p.review = stillReview.concat(ok ? [] : (p.account === CuraCore.REVIEW || p.klass === CuraCore.REVIEW ? ['Assign Account & Class'] : []));
    state.result.unmatched = state.result.rows.filter(function (x) { return !x.matched; }).length;
  }

  function selectHtml(kind, idx, options, current, highlight) {
    var known = options.indexOf(current) !== -1;
    var opts = '<option value="">— select —</option>';
    options.forEach(function (o) { opts += '<option' + (o === current ? ' selected' : '') + '>' + esc(o) + '</option>'; });
    if (!known && current && current !== CuraCore.REVIEW) opts += '<option selected>' + esc(current) + '</option>';
    return '<select data-kind="' + kind + '" data-idx="' + idx + '" class="editSel' + (highlight && !known ? ' unset' : '') + '">' + opts + '</select>';
  }

  function updateDlBadge() {
    var left = state.result.unmatched;
    var b = $('dlBadge');
    if (left > 0) { b.className = 'badge bad'; b.textContent = left + ' row(s) still need review'; }
    else { b.className = 'badge ok'; b.textContent = '✓ All invoices mapped'; }
  }

  function tile(k, v, cls) { return '<div class="tile ' + (cls || '') + '"><div class="k">' + k + '</div><div class="v">' + v + '</div></div>'; }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c];
    });
  }

  // ---------- Download ----------
  function download() {
    try {
      var wb = CuraXlsx.buildWorkbook(ExcelJS, { rows: state.result.rows }, { vendor: state.vendor });
      wb.xlsx.writeBuffer().then(function (buf) {
        var blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        var dates = state.result.rows.map(function (r) { return r.billDate; }).filter(function (d) { return /\d/.test(d); }).sort();
        var tag = dates.length ? (dates[0] + '_' + dates[dates.length - 1]).replace(/\//g, '-') : 'export';
        var name = 'Curascript_QBO_Bill_Import_' + tag + '.xlsx';
        var url = URL.createObjectURL(blob);
        var a = document.createElement('a');
        a.href = url; a.download = name; document.body.appendChild(a); a.click();
        setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 1000);
      });
    } catch (e) { showErr('Could not build the workbook: ' + e.message); }
  }

  // ---------- Wire up ----------
  function wireDrop(dropId, inputId, handler, multi) {
    var drop = $(dropId), input = $(inputId);
    input.addEventListener('change', function (e) {
      if (multi) { if (e.target.files.length) handler(e.target.files); }
      else if (e.target.files[0]) handler(e.target.files[0]);
    });
    ['dragover', 'dragenter'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('dragover'); }); });
    ['dragleave', 'drop'].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('dragover'); }); });
    drop.addEventListener('drop', function (e) {
      if (!e.dataTransfer.files.length) return;
      if (multi) handler(e.dataTransfer.files); else handler(e.dataTransfer.files[0]);
    });
  }

  function init() {
    wireDrop('dropInv', 'invInput', handleInvoices, true);
    wireDrop('dropGL', 'glInput', handleGL, false);
    $('processBtn').addEventListener('click', runProcess);
    $('downloadBtn').addEventListener('click', download);
  }
  // Run now if the DOM is already parsed (the standalone build injects the app
  // scripts after DOMContentLoaded has fired); otherwise wait for it.
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
