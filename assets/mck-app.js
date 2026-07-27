/*
 * mck-app.js — browser UI controller for McKesson Bills → QBO Import.
 * Reads the invoice PDFs (pdf.js) and the GL workbook (SheetJS), runs the
 * DOM-free logic in mck-core.js, shows a review table, and writes the styled
 * import workbook (ExcelJS). Everything runs locally — nothing is uploaded.
 */
(function () {
  'use strict';
  const $ = (id) => document.getElementById(id);
  const Core = window.MckCore;

  if (window.pdfjsLib) {
    // Defaults to the vendored worker (offline); a host page may override it
    // (e.g. a CDN URL) by setting window.MCK_PDF_WORKER before this script.
    window.pdfjsLib.GlobalWorkerOptions.workerSrc =
      window.MCK_PDF_WORKER || 'vendor/pdf.worker.min.js';
  }

  const state = { pdfs: [], gl: null, results: [] };

  // ---------- file inputs ----------
  const pdfInput = $('pdfInput');
  const glInput = $('glInput');

  pdfInput.addEventListener('change', (e) => {
    state.pdfs = Array.from(e.target.files || []).filter((f) => /\.pdf$/i.test(f.name));
    $('pdfFileName').textContent = state.pdfs.length
      ? state.pdfs.length + ' invoice PDF' + (state.pdfs.length > 1 ? 's' : '') + ' selected'
      : '';
    refreshReady();
  });
  glInput.addEventListener('change', (e) => {
    const f = (e.target.files || [])[0];
    state.gl = f || null;
    $('glFileName').textContent = f ? f.name : '';
    refreshReady();
  });

  // Drag & drop on the whole drop labels
  [['dropPdf', pdfInput], ['dropGl', glInput]].forEach(([id, input]) => {
    const el = $(id);
    if (!el) return;
    ['dragover', 'dragenter'].forEach((ev) => el.addEventListener(ev, (e) => {
      e.preventDefault(); el.classList.add('dragover');
    }));
    ['dragleave', 'drop'].forEach((ev) => el.addEventListener(ev, (e) => {
      e.preventDefault(); el.classList.remove('dragover');
    }));
    el.addEventListener('drop', (e) => {
      const files = e.dataTransfer && e.dataTransfer.files;
      if (files && files.length) { input.files = files; input.dispatchEvent(new Event('change')); }
    });
  });

  function refreshReady() {
    const ready = state.pdfs.length > 0 && !!state.gl;
    $('processBtn').disabled = !ready;
    $('readyHint').textContent = ready
      ? 'Ready — click to build the import sheet.'
      : 'Add at least one invoice PDF and the General Ledger file.';
  }

  // ---------- PDF text extraction ----------
  async function readPdfText(file) {
    const buf = await file.arrayBuffer();
    const doc = await window.pdfjsLib.getDocument({ data: buf }).promise;
    const allLines = [];
    const pagesToRead = Math.min(doc.numPages, 2); // page 1 (+2 for spillover) is enough
    for (let p = 1; p <= pagesToRead; p++) {
      const page = await doc.getPage(p);
      const tc = await page.getTextContent();
      allLines.push.apply(allLines, linesFromItems(tc.items));
    }
    await doc.destroy();
    return { text: allLines.join('\n'), lines: allLines };
  }

  // Rebuild visual lines from pdf.js text items using their Y position.
  function linesFromItems(items) {
    const rows = [];
    items.forEach((it) => {
      const str = it.str;
      if (str == null) return;
      const x = it.transform[4];
      const y = it.transform[5];
      let bucket = rows.find((r) => Math.abs(r.y - y) <= 2.5);
      if (!bucket) { bucket = { y, items: [] }; rows.push(bucket); }
      bucket.items.push({ x, str });
    });
    rows.sort((a, b) => b.y - a.y); // top to bottom
    return rows.map((r) =>
      r.items.sort((a, b) => a.x - b.x).map((i) => i.str).join(' ')
        .replace(/\s{2,}/g, ' ').trim());
  }

  // ---------- GL extraction (SheetJS) ----------
  async function readGL(file) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
    return Core.parseGL(aoa);
  }

  // ---------- process ----------
  $('processBtn').addEventListener('click', async () => {
    hide($('errBox'));
    setBusy(true, 'Reading General Ledger…');
    try {
      const gl = await readGL(state.gl);
      if (!gl.count) throw new Error('No McKesson customer mappings were found in that General Ledger.');

      const results = [];
      for (let i = 0; i < state.pdfs.length; i++) {
        setBusy(true, 'Parsing invoice ' + (i + 1) + ' of ' + state.pdfs.length + '…');
        const f = state.pdfs[i];
        let inv;
        try {
          const { text, lines } = await readPdfText(f);
          inv = Core.parseInvoiceText(text, lines);
        } catch (err) {
          inv = { warnings: ['Could not read PDF: ' + err.message] };
        }
        inv.sourceFile = f.name;
        results.push(Core.buildRow(inv, gl, {
          vendor: $('vendor').value.trim() || undefined,
          klass: $('klass').value.trim() || undefined,
        }));
      }
      // Sort by bill date then bill no for a tidy sheet.
      results.sort((a, b) => (a.row['bill date'] || '').localeCompare(b.row['bill date'] || '') ||
        String(a.billNo || '').localeCompare(String(b.billNo || '')));

      state.results = results;
      state.glInfo = gl;
      render(results, gl);
      setBusy(false);
    } catch (err) {
      setBusy(false);
      showErr(err.message || String(err));
    }
  });

  // ---------- render ----------
  function render(results, gl) {
    const s = Core.summarize(results);
    show($('resultsCard'));

    $('tiles').innerHTML = [
      tile(s.count, 'Invoices processed'),
      tile(money(s.total), 'Total bill amount'),
      tile(s.unmatched, 'Unmatched customer #', s.unmatched ? 'bad' : 'ok'),
      tile(s.review, 'Rows needing review', s.review ? 'bad' : 'ok'),
      tile(gl.count, 'GL customer mappings'),
    ].join('');

    $('procCount').textContent = s.count;

    // Import preview table (template columns)
    const COLS = Core.TEMPLATE_COLUMNS;
    const head = '<tr>' + ['#'].concat(COLS.map(cap)).map((h) => '<th>' + h + '</th>').join('') + '</tr>';
    const body = results.map((res, i) => {
      const r = res.row;
      const cells = COLS.map((c) => {
        const v = r[c];
        const isReview = v === Core.REVIEW;
        const cls = isReview ? ' class="bad"' : (c === 'amount' ? ' class="num"' : '');
        const disp = (c === 'amount' && typeof v === 'number') ? money(v) : escapeHtml(String(v));
        return '<td' + cls + '>' + disp + '</td>';
      }).join('');
      const rowCls = res.needsReview ? ' class="needs"' : '';
      return '<tr' + rowCls + '><td>' + (i + 1) + '</td>' + cells + '</tr>';
    }).join('');
    $('procTable').innerHTML = head + body;

    // Assumptions / mapping note
    $('assumpBox').innerHTML =
      '<b>How each field is filled:</b> <span class="muted">Vendor, Category (expense account), Class, ' +
      'Mailing address and store name come from the matching Customer # row in the General Ledger. ' +
      'Bill No., Bill date, Due date (NET PAYABLE) and Amount come from the invoice PDF. ' +
      'Any value shown as <span class="bad">' + Core.REVIEW + '</span> could not be resolved and must be fixed before import.</span>';
    show($('assumpBox'));

    // Download badge
    $('dlBadge').textContent = s.review
      ? '⚠ ' + s.review + ' row(s) flagged — you can still download and fix in Excel.'
      : '✓ All rows resolved.';
    $('dlBadge').className = 'badge ' + (s.review ? 'bad' : 'ok');
  }

  function tile(v, label, cls) {
    return '<div class="tile"><div class="v ' + (cls || '') + '">' + v +
      '</div><div class="k">' + label + '</div></div>';
  }
  function cap(s) { return s.replace(/\b\w/g, (m) => m.toUpperCase()); }

  // ---------- download ----------
  $('downloadBtn').addEventListener('click', async () => {
    if (!state.results.length) return;
    const wb = window.MckXlsx.buildWorkbook(ExcelJS, state.results, {
      vendor: $('vendor').value.trim() || undefined,
      klass: $('klass').value.trim() || undefined,
    });
    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    const client = ($('client').value.trim() || 'McKesson').replace(/[^\w.-]+/g, '_');
    a.href = url;
    a.download = client + '_McKesson_Bills_QBO_Import.xlsx';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
  });

  // ---------- ui helpers ----------
  function setBusy(on, msg) {
    const btn = $('processBtn');
    btn.disabled = on || !(state.pdfs.length && state.gl);
    $('readyHint').textContent = on ? (msg || 'Working…') :
      (state.pdfs.length && state.gl ? 'Ready.' : 'Add invoices and the GL file.');
  }
  function show(el) { el.classList.remove('hidden'); }
  function hide(el) { el.classList.add('hidden'); }
  function showErr(msg) { const b = $('errBox'); b.textContent = '⚠ ' + msg; show(b); }
  function money(n) { return (n < 0 ? '-' : '') + '$' + Math.abs(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
  function escapeHtml(s) { return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }

  refreshReady();
})();
