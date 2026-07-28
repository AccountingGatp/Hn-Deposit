#!/usr/bin/env python3
"""
build-offline.py — bundle the Amerisource → QBO Bill Import tool into ONE
self-contained HTML file that runs fully offline (no server, no internet).

It inlines the stylesheet, the app modules and every vendored library
(SheetJS, ExcelJS, JSZip, pdf.js) into a single page, and embeds the pdf.js
worker as a base64 Blob so PDF parsing works with zero network access.

Usage (from the repo root):
    python3 tools/build-offline.py
    # -> offline/Amerisource_QBO_Import_offline.html

Re-run whenever assets/ or vendor/ change.
"""
import re, base64, pathlib

ROOT = pathlib.Path(__file__).resolve().parent.parent
OUT = ROOT / 'offline' / 'Amerisource_QBO_Import_offline.html'


def read(p):
    return (ROOT / p).read_text(encoding='utf-8')


def esc(js):
    """Make JS safe to inline inside <script>…</script> (only matters in
    string/regex/comment contexts, where <\\/script> is equivalent)."""
    return re.sub(r'</(script)', r'<\\/\1', js, flags=re.I)


def main():
    css = read('assets/styles.css')
    core = read('assets/ameri-core.js')
    xlsxb = read('assets/ameri-xlsx.js')
    appjs = read('assets/ameri-app.js')
    v_xlsx = read('vendor/xlsx.full.min.js')
    v_excel = read('vendor/exceljs.min.js')
    v_jszip = read('vendor/jszip.min.js')
    v_pdf = read('vendor/pdf.min.js')
    worker_b64 = base64.b64encode((ROOT / 'vendor/pdf.worker.min.js').read_bytes()).decode('ascii')

    body = read('offline/_body.html') if (ROOT / 'offline/_body.html').exists() else BODY

    html = TEMPLATE.format(
        css=css, body=body, worker_b64=worker_b64,
        v_xlsx=esc(v_xlsx), v_excel=esc(v_excel), v_jszip=esc(v_jszip), v_pdf=esc(v_pdf),
        core=esc(core), xlsxb=esc(xlsxb), appjs=esc(appjs),
    )
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(html, encoding='utf-8')
    print('wrote', OUT, round(OUT.stat().st_size / 1024 / 1024, 2), 'MB')


BODY = '''  <header class="topbar">
    <div class="wrap">
      <div class="brand">
        <div class="logo">GATP</div>
        <div>
          <h1>Amerisource Bills → QBO Bill Import</h1>
          <p>Drop Amerisource/Cencora invoice PDFs + your QuickBooks General Ledger → get a QuickBooks-ready Bill import file.</p>
        </div>
      </div>
      <div class="privacy">\U0001F512 100% offline — this single file needs no internet. Invoices &amp; GL never leave your computer.</div>
    </div>
  </header>

  <main class="wrap">
    <section class="card">
      <h2><span class="step-n">1</span> Upload the invoices &amp; the General Ledger</h2>
      <p class="hint">Drop one or more <b>Amerisource / Cencora invoice PDFs</b> (or a <b>.zip</b> of them). The <b>General Ledger</b> (QuickBooks GL detail export, <b>.xls/.xlsx</b>) is the reference that supplies each ship-to program's Class, Category, memo and mailing address.</p>
      <div class="drops">
        <label class="drop" id="dropInv">
          <div class="ico">\U0001F48A</div>
          <div class="t">Amerisource invoices</div>
          <div class="s">.pdf (multiple) or a .zip</div>
          <div class="file" id="invFileName"></div>
          <input type="file" id="invInput" accept=".pdf,.zip" multiple />
        </label>
        <label class="drop" id="dropGl">
          <div class="ico">\U0001F4D2</div>
          <div class="t">General Ledger</div>
          <div class="s">.xls or .xlsx (QuickBooks GL detail)</div>
          <div class="file" id="glFileName"></div>
          <input type="file" id="glInput" accept=".xls,.xlsx" />
        </label>
      </div>
      <div id="busy" class="busy hidden"></div>
      <div id="intakeBox" class="hidden" style="margin-top:16px;"></div>
      <div class="actions" style="margin-top:14px;">
        <button class="btn btn-alt" id="clearInvBtn" type="button">Clear invoices</button>
      </div>
    </section>

    <section class="card">
      <h2><span class="step-n">2</span> Confirm &amp; prepare</h2>
      <p class="hint">The tool matches each invoice's <b>Customer Number</b> to the General Ledger to fill in Vendor, Class, Category, Memo and Mailing address. Anything missing or ambiguous is flagged <b>[REVIEW NEEDED]</b>.</p>
      <div class="grid-params">
        <div class="field">
          <label for="client">Client / file name prefix</label>
          <input type="text" id="client" value="Sagebrush Health" />
          <div class="sub">Used only in the download file name.</div>
        </div>
      </div>
      <div class="actions" style="margin-top:18px;">
        <button class="btn btn-primary" id="processBtn" disabled>⚙️ Prepare Bill import</button>
        <span class="muted" id="readyHint" style="font-size:13px;">Add at least one invoice and the General Ledger to enable.</span>
      </div>
      <div id="errBox" class="err hidden"></div>
    </section>

    <section class="card hidden" id="resultsCard">
      <h2><span class="step-n">3</span> Review &amp; download</h2>
      <p class="hint">Sheet 1 (<b>Bill Import</b>) is the import-ready file with the exact template columns. Sheet 2 (<b>Summary &amp; Review</b>) is your audit trail with per-class subtotals and flags.</p>

      <div class="tiles" id="tiles"></div>

      <div class="assump" id="flagsBox" style="margin-top:16px;"></div>

      <h3 class="section-title">Bill Import — preview</h3>
      <div class="tablewrap"><table class="data" id="previewTable"></table></div>

      <div class="actions" style="margin-top:22px;">
        <button class="btn btn-ok" id="downloadXlsxBtn">⬇️ Download Bill Import workbook (.xlsx)</button>
        <button class="btn btn-alt" id="downloadCsvBtn">⬇️ Download import CSV</button>
      </div>
    </section>

    <div class="footer">
      GATP Solutions · Amerisource Bills → QBO Bill Import · Single-file offline build ·
      Output: <code>&lt;Client&gt;_QBO_Bill_Import_&lt;range&gt;.xlsx</code>
    </div>
  </main>'''


TEMPLATE = '''<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Amerisource Bills → QBO Import | GATP (offline)</title>
  <link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='7' fill='%231F3864'/%3E%3Ctext x='16' y='22' font-family='Arial' font-size='15' font-weight='bold' fill='white' text-anchor='middle'%3ERx%3C/text%3E%3C/svg%3E" />
  <meta name="description" content="Turn Amerisource/Cencora invoice PDFs + a QuickBooks General Ledger into a QBO-ready Bill import workbook. Fully offline, single file." />
  <style>
{css}
  </style>
</head>
<body>
{body}

  <script>
    // Inlined pdf.js worker (base64) -> same-origin Blob URL, so pdf.js runs fully offline.
    window.__PDF_WORKER_B64 = "{worker_b64}";
    (function () {{
      try {{
        var bin = atob(window.__PDF_WORKER_B64);
        var bytes = new Uint8Array(bin.length);
        for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
        window.__PDF_WORKER_URL = URL.createObjectURL(new Blob([bytes], {{ type: 'application/javascript' }}));
      }} catch (e) {{ window.__PDF_WORKER_URL = ''; }}
    }})();
  </script>

  <script>{v_xlsx}</script>
  <script>{v_excel}</script>
  <script>{v_jszip}</script>
  <script>{v_pdf}</script>

  <script>{core}</script>
  <script>{xlsxb}</script>
  <script>{appjs}</script>

  <script>
    // Point pdf.js at the inlined worker blob (overrides the app's relative default).
    if (window.pdfjsLib && window.__PDF_WORKER_URL) {{
      window.pdfjsLib.GlobalWorkerOptions.workerSrc = window.__PDF_WORKER_URL;
    }}
  </script>
</body>
</html>
'''


if __name__ == '__main__':
    main()
