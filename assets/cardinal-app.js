/* cardinal-app.js — UI controller for Cardinal Bills → QBO Import.
 * Ties the DOM to CardinalCore (logic) and CardinalXlsx (workbook).
 * PDFs are read with pdf.js, the GL with SheetJS — everything in-browser. */
(function () {
  'use strict';

  var $ = function (id) { return document.getElementById(id); };
  var state = {
    invoiceFiles: [],   // File[]
    invoices: [],       // parsed invoice objects
    glMatrix: null,     // GL as array-of-arrays
    glIndex: null,      // ship-to -> {class, category, ...}
    glName: '',
    rows: null,         // assembled import rows (editable)
    summary: null,
    fmt2: function (n) { return isNaN(n) ? '' : Number(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); },
  };

  // pdf.js worker — vendored (offline) by default; a host page may point this
  // at another location (e.g. a CDN) by setting window.CARDINAL_PDF_WORKER first.
  if (window.pdfjsLib) {
    window.pdfjsLib.GlobalWorkerOptions.workerSrc =
      window.CARDINAL_PDF_WORKER || 'vendor/pdf.worker.min.js';
  }

  // ---------- PDF extraction ----------
  // Returns { text, shipTo } for one invoice. `text` is the reading-order text
  // layer (for label/value fields); `shipTo` is a column-aware read of the
  // SHIP-TO block (number + name + address) so it stays clean even when the
  // PDF text layer interleaves the invoice's columns.
  function pdfExtract(arrayBuffer) {
    return window.pdfjsLib.getDocument({ data: arrayBuffer }).promise.then(function (pdf) {
      var pageItems = [];
      var chain = Promise.resolve();
      for (var p = 1; p <= pdf.numPages; p++) {
        (function (pageNum) {
          chain = chain.then(function () {
            return pdf.getPage(pageNum).then(function (page) {
              return page.getTextContent().then(function (tc) {
                pageItems.push(tc.items.map(function (it) {
                  return { str: it.str, x: it.transform[4], y: it.transform[5], w: it.width };
                }));
              });
            });
          });
        })(p);
      }
      return chain.then(function () {
        var text = pageItems.map(itemsToText).join('\n');
        var shipTo = null, remit = '';
        for (var i = 0; i < pageItems.length && !shipTo; i++) shipTo = geomShipTo(pageItems[i]);
        for (var j = 0; j < pageItems.length && !remit; j++) remit = geomRemit(pageItems[j]);
        return { text: text, shipTo: shipTo, remit: remit };
      });
    });
  }

  // Group text items into visual lines (by y), left-to-right within each line.
  function itemsToText(items) {
    var its = items.filter(function (it) { return it.str.trim() !== ''; });
    its.sort(function (a, b) { return (b.y - a.y) || (a.x - b.x); });
    var lines = [], cur = null, lastY = null;
    its.forEach(function (it) {
      if (lastY === null || Math.abs(it.y - lastY) > 3) { cur = []; lines.push(cur); lastY = it.y; }
      cur.push(it);
    });
    return lines.map(function (l) {
      return l.sort(function (a, b) { return a.x - b.x; }).map(function (i) { return i.str; }).join(' ');
    }).join('\n');
  }

  // Column-aware SHIP-TO block reader. The block sits directly under the
  // "SHIP TO" label, in its own column bounded on the right by the FED-ID /
  // DEA code column, and ends at the "GLN" line.
  function geomShipTo(items) {
    items = items.filter(function (it) { return it.str.trim() !== ''; });
    var label = items.find(function (it) { return /^SHIP\s*TO$/i.test(it.str.trim()); });
    if (!label) {
      // label split across two items ("SHIP" + "TO")
      var ship = items.find(function (it) { return /^SHIP$/i.test(it.str.trim()); });
      if (ship) {
        var to = items.find(function (it) {
          return /^TO$/i.test(it.str.trim()) && Math.abs(it.y - ship.y) < 3 && it.x > ship.x && it.x < ship.x + 60;
        });
        if (to) label = { str: 'SHIP TO', x: ship.x, y: ship.y, w: (to.x + to.w) - ship.x };
      }
    }
    if (!label) return null;

    var colLeft = label.x;
    var yTop = label.y - 2;
    var gln = items.filter(function (it) {
      return /^GLN\b/i.test(it.str.trim()) && Math.abs(it.x - colLeft) < 60 && it.y < label.y;
    }).sort(function (a, b) { return b.y - a.y; })[0];
    var yBot = gln ? gln.y + 2 : label.y - 80;

    // right boundary = nearest column that starts well past the ship-to text
    var rightCands = items.filter(function (it) {
      return it.y <= label.y + 2 && it.y >= yBot && it.x > colLeft + 130;
    }).map(function (it) { return it.x; });
    var colRight = rightCands.length ? Math.min.apply(null, rightCands) : colLeft + 175;

    // ship-to number: on the label line, to its right
    var numItem = items.filter(function (it) {
      return Math.abs(it.y - label.y) < 3 && it.x > label.x && /^\d{9,11}$/.test(it.str.trim());
    }).sort(function (a, b) { return a.x - b.x; })[0];

    // block lines strictly under the label, within the ship-to column
    var block = items.filter(function (it) {
      return it.y < yTop && it.y > yBot && it.x >= colLeft - 8 && it.x < colRight - 8;
    });
    block.sort(function (a, b) { return (b.y - a.y) || (a.x - b.x); });
    var lines = [], cur = null, lastY = null;
    block.forEach(function (it) {
      if (lastY === null || Math.abs(it.y - lastY) > 3) { cur = []; lines.push(cur); lastY = it.y; }
      cur.push(it);
    });
    var textLines = lines.map(function (l) {
      return l.map(function (i) { return i.str.trim(); }).join(' ').replace(/\s+/g, ' ').trim();
    }).filter(Boolean);

    return {
      number: numItem ? numItem.str.trim() : '',
      name: textLines[0] || '',
      address: textLines.slice(1).join(', '),
    };
  }

  // Column-aware REMITTANCE (vendor pay-to) address reader. The block is a
  // single column stacked directly under the "REMITTANCE" label:
  // company / PO Box / city-state-zip, then the remit email.
  function geomRemit(items) {
    items = items.filter(function (it) { return it.str.trim() !== ''; });
    var label = items.find(function (it) { return /^REMITTANCE$/i.test(it.str.trim()); });
    if (!label) return '';
    var colX = label.x;
    var block = items.filter(function (it) {
      return Math.abs(it.x - colX) < 40 && it.y < label.y && it.y > label.y - 70 &&
        !/@|Please\s+remit/i.test(it.str);
    });
    block.sort(function (a, b) { return b.y - a.y; });
    var out = [];
    for (var i = 0; i < block.length; i++) {
      var s = block[i].str.replace(/\s+/g, ' ').trim();
      if (!s) continue;
      out.push(s);
      if (/\b[A-Z]{2}\s*\d{5}(?:-\d{4})?\b/.test(s)) break; // stop after city/state/zip
    }
    return out.join(', ');
  }

  function readFileAsArrayBuffer(file) {
    return new Promise(function (resolve, reject) {
      var r = new FileReader();
      r.onload = function (e) { resolve(e.target.result); };
      r.onerror = function () { reject(new Error('Could not read ' + file.name)); };
      r.readAsArrayBuffer(file);
    });
  }

  // ---------- GL reading (SheetJS) ----------
  function readGL(file) {
    return readFileAsArrayBuffer(file).then(function (buf) {
      var wb = XLSX.read(buf, { type: 'array' });
      var ws = wb.Sheets[wb.SheetNames[0]];
      return XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' });
    });
  }

  // ---------- File handlers ----------
  function handleInvoices(files) {
    var arr = Array.prototype.slice.call(files).filter(function (f) {
      return /\.pdf$/i.test(f.name);
    });
    if (!arr.length) { showErr('Please choose one or more Cardinal invoice PDFs.'); return; }
    // append, de-dupe by name+size
    arr.forEach(function (f) {
      var dup = state.invoiceFiles.some(function (e) { return e.name === f.name && e.size === f.size; });
      if (!dup) state.invoiceFiles.push(f);
    });
    renderFileList();
    showErr('');
    refreshReady();
  }

  function handleGL(files) {
    var file = files && files.length ? files[0] : files;
    if (!file) return;
    state.glName = file.name;
    $('glFileName').textContent = '✓ ' + file.name;
    readGL(file).then(function (matrix) {
      try {
        state.glMatrix = matrix;
        state.glIndex = CardinalCore.buildGLIndex(matrix);
        var n = Object.keys(state.glIndex).length;
        if (!n) throw new Error('No Cardinal ship-to numbers found in the General Ledger.');
        showErr('');
      } catch (e) { state.glIndex = null; showErr(e.message); }
      refreshReady();
    }).catch(function (e) { state.glIndex = null; showErr(e.message); refreshReady(); });
  }

  function renderFileList() {
    var box = $('invoiceList');
    if (!state.invoiceFiles.length) { box.innerHTML = ''; return; }
    box.innerHTML = state.invoiceFiles.map(function (f, i) {
      return '<span class="chip">' + esc(f.name) +
        ' <a href="#" data-i="' + i + '" class="rm" title="remove">✕</a></span>';
    }).join('');
    Array.prototype.forEach.call(box.querySelectorAll('.rm'), function (a) {
      a.addEventListener('click', function (e) {
        e.preventDefault();
        state.invoiceFiles.splice(parseInt(this.getAttribute('data-i'), 10), 1);
        renderFileList(); refreshReady();
      });
    });
  }

  function refreshReady() {
    var ok = state.invoiceFiles.length && state.glIndex;
    $('processBtn').disabled = !ok;
    $('readyHint').textContent = ok
      ? state.invoiceFiles.length + ' invoice(s) · ' + Object.keys(state.glIndex).length + ' ship-tos in GL'
      : 'Upload invoices and the General Ledger to enable.';
  }

  function showErr(msg) {
    var box = $('errBox');
    if (!msg) { box.classList.add('hidden'); box.textContent = ''; return; }
    box.classList.remove('hidden'); box.textContent = '⚠ ' + msg;
  }

  // ---------- Process ----------
  function runProcess() {
    showErr('');
    if (!window.pdfjsLib) { showErr('PDF engine failed to load.'); return; }
    $('processBtn').disabled = true;
    $('readyHint').textContent = 'Reading invoices…';

    var vendorName = ($('vendorName').value || 'CARDINAL HEALTH').trim();
    var parsed = [];
    var chain = Promise.resolve();
    state.invoiceFiles.forEach(function (file) {
      chain = chain.then(function () {
        return readFileAsArrayBuffer(file)
          .then(function (buf) { return pdfExtract(buf); })
          .then(function (res) {
            var inv = CardinalCore.parseInvoiceText(res.text, file.name);
            // Column-aware read wins for the ship-to fields when available.
            if (res.shipTo) {
              if (res.shipTo.number) inv.shipTo = res.shipTo.number;
              if (res.shipTo.name) inv.shipToName = res.shipTo.name;
              if (res.shipTo.address) inv.shipToAddress = res.shipTo.address;
              inv.warnings = inv.warnings.filter(function (w) { return w !== 'Ship-To number not found'; });
              if (!inv.shipTo) inv.warnings.push('Ship-To number not found');
            }
            // Column-aware remit/mailing address wins when found.
            if (res.remit) inv.remitAddress = res.remit;
            parsed.push(inv);
          })
          .catch(function () { parsed.push(errorInvoice(file.name)); });
      });
    });

    chain.then(function () {
      state.invoices = parsed;
      var res = CardinalCore.assembleRows(parsed, state.glIndex, { vendorName: vendorName });
      state.rows = res.rows;
      state.summary = res.summary;
      renderResults();
      $('resultsCard').classList.remove('hidden');
      $('resultsCard').scrollIntoView({ behavior: 'smooth', block: 'start' });
      refreshReady();
    });
  }

  function errorInvoice(name) {
    return {
      fileName: name, invoiceNo: '', invoiceDate: '', dueDate: '', amount: NaN,
      shipTo: '', shipToName: '', shipToAddress: '', cardinalEntity: '',
      warnings: ['Could not read this PDF (is it a Cardinal invoice?)'],
    };
  }

  // ---------- Rendering ----------
  function renderResults() {
    var rows = state.rows, s = state.summary;

    $('tiles').innerHTML = [
      tile('Invoices', s.total),
      tile('Ready to import', s.matched, 'good'),
      tile('Need review', s.needReview, s.needReview ? 'warnv' : 'good'),
      tile('Total amount', '$' + state.fmt2(s.amount)),
    ].join('');

    // main editable import table
    $('rowCount').textContent = rows.length;
    var header = ['#', 'Vendor', 'Bill date', 'Due date', 'Bill no', 'Ship-To',
      'Category', 'Class', 'Amount', 'Description', 'Review'];
    var h = '<thead><tr>' + header.map(function (x, i) {
      return '<th' + (i === 8 ? ' class="num"' : '') + '>' + x + '</th>';
    }).join('') + '</tr></thead><tbody>';

    rows.forEach(function (rw, idx) {
      var needs = rw.review && rw.review.length;
      h += '<tr class="' + (needs ? 'needs' : '') + '">' +
        '<td>' + (idx + 1) + '</td>' +
        '<td>' + esc(rw.vendorName) + '</td>' +
        '<td>' + esc(rw.billDate) + '</td>' +
        '<td>' + esc(rw.dueDate) + '</td>' +
        '<td>' + esc(rw.billNo) + '</td>' +
        '<td>' + esc(rw.shipTo) + '</td>' +
        '<td>' + editCell(idx, 'category', rw.category) + '</td>' +
        '<td>' + editCell(idx, 'klass', rw.klass) + '</td>' +
        '<td class="num">' + state.fmt2(rw.amount) + '</td>' +
        '<td>' + esc(rw.description) + '</td>' +
        '<td class="reason">' + (needs ? esc(rw.review.join('; ')) : '<span class="okmark">✓</span>') + '</td>' +
        '</tr>';
    });
    h += '</tbody>';
    $('rowsTable').innerHTML = h;

    Array.prototype.forEach.call(document.querySelectorAll('.editin'), function (inp) {
      inp.addEventListener('input', function () {
        var i = parseInt(this.getAttribute('data-i'), 10);
        var field = this.getAttribute('data-f');
        state.rows[i][field] = this.value;
        recomputeReview(i);
      });
    });

    updateDlBadge();
  }

  function editCell(idx, field, val) {
    var isReview = val === CardinalCore.REVIEW;
    return '<input class="editin' + (isReview ? ' unset' : '') + '" data-i="' + idx +
      '" data-f="' + field + '" value="' + esc(val) + '" />';
  }

  function recomputeReview(i) {
    var rw = state.rows[i];
    var flags = [];
    if (!rw.matched) flags.push('Ship-To not found in GL');
    if (!rw.billNo) flags.push('Invoice number not found');
    if (!rw.billDate) flags.push('Invoice date not found');
    if (!rw.dueDate) flags.push('Due date not found');
    if (rw.amount === '' ) flags.push('Grand Total not found');
    if (rw.category === CardinalCore.REVIEW || !rw.category) flags.push('Category');
    if (rw.klass === CardinalCore.REVIEW || !rw.klass) flags.push('Class');
    rw.review = flags;
    // update the row's review cell + styling live
    var tr = document.querySelectorAll('#rowsTable tbody tr')[i];
    if (tr) {
      tr.classList.toggle('needs', flags.length > 0);
      var cells = tr.querySelectorAll('td');
      cells[10].innerHTML = flags.length ? esc(flags.join('; ')) : '<span class="okmark">✓</span>';
    }
    // refresh tiles + badge
    state.summary.matched = state.rows.filter(function (r) { return r.matched && r.review.length === 0; }).length;
    state.summary.needReview = state.rows.filter(function (r) { return r.review.length > 0; }).length;
    $('tiles').children[1].querySelector('.v').textContent = state.summary.matched;
    var nr = $('tiles').children[2];
    nr.querySelector('.v').textContent = state.summary.needReview;
    nr.className = 'tile ' + (state.summary.needReview ? 'warnv' : 'good');
    updateDlBadge();
  }

  function updateDlBadge() {
    var left = state.rows.filter(function (r) { return r.review && r.review.length; }).length;
    var b = $('dlBadge');
    if (left > 0) { b.className = 'badge bad'; b.textContent = left + ' row(s) flagged [REVIEW NEEDED]'; }
    else { b.className = 'badge ok'; b.textContent = '✓ All rows resolved'; }
  }

  function tile(k, v, cls) {
    return '<div class="tile ' + (cls || '') + '"><div class="k">' + k + '</div><div class="v">' + v + '</div></div>';
  }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }

  // ---------- Downloads ----------
  function fileBase() {
    var client = ($('client').value.trim() || 'Cardinal').replace(/[^\w\-]+/g, '_');
    var dates = state.rows.map(function (r) { return r.billDate; }).filter(Boolean).sort();
    var range = dates.length ? dates[0].replace(/\//g, '-') + '_to_' + dates[dates.length - 1].replace(/\//g, '-') : 'export';
    return client + '_Cardinal_QBO_Bills_' + range;
  }

  function downloadBlob(blob, name) {
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url; a.download = name; document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 1000);
  }

  function downloadXlsx() {
    try {
      var wb = CardinalXlsx.buildWorkbook(ExcelJS, { rows: state.rows }, {});
      wb.xlsx.writeBuffer().then(function (buf) {
        downloadBlob(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
          fileBase() + '.xlsx');
      });
    } catch (e) { showErr('Could not build the workbook: ' + e.message); }
  }

  function downloadCsv() {
    try {
      var csv = CardinalCore.toCSV(state.rows);
      downloadBlob(new Blob(['﻿' + csv], { type: 'text/csv;charset=utf-8' }), fileBase() + '.csv');
    } catch (e) { showErr('Could not build the CSV: ' + e.message); }
  }

  // ---------- Wire up ----------
  function wireDrop(dropId, inputId, handler) {
    var drop = $(dropId), input = $(inputId);
    input.addEventListener('change', function (e) { if (e.target.files.length) handler(e.target.files); });
    ['dragover', 'dragenter'].forEach(function (ev) {
      drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('dragover'); });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('dragover'); });
    });
    drop.addEventListener('drop', function (e) { if (e.dataTransfer.files.length) handler(e.dataTransfer.files); });
  }

  document.addEventListener('DOMContentLoaded', function () {
    wireDrop('dropInvoices', 'invoiceInput', handleInvoices);
    wireDrop('dropGL', 'glInput', handleGL);
    $('processBtn').addEventListener('click', runProcess);
    $('downloadBtn').addEventListener('click', downloadXlsx);
    $('downloadCsvBtn').addEventListener('click', downloadCsv);
  });
})();
