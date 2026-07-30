#!/usr/bin/env python3
"""
Build a single, self-contained curascript-standalone.html that runs by simply
double-clicking it from a local drive (file://) — no web server, no separate
files, fully offline.

All JavaScript assets (SheetJS, ExcelJS, PDF.js + its worker, and the app
modules) are base64-embedded and injected at runtime as Blob-URL <script> tags.
Base64 is used so nothing in the minified bundles can accidentally contain the
"</script>" sequence and break HTML parsing. The PDF.js worker is turned into a
Blob URL and handed to the app via window.__PDF_WORKER_SRC__, so workers run
even under the file:// origin.
"""
import base64
import pathlib

ROOT = pathlib.Path(__file__).resolve().parent
CSS = (ROOT / "assets" / "styles.css").read_text(encoding="utf-8")

# Executable assets, in load order. The worker is handled separately.
LIBS = [
    ("vendor/xlsx.full.min.js", "XLSX"),
    ("vendor/exceljs.min.js", "EXCELJS"),
    ("vendor/pdf.min.js", "PDF"),
    ("assets/cura-core.js", "CORE"),
    ("assets/cura-xlsx.js", "XLSXBUILD"),
    ("assets/cura-app.js", "APP"),
]
WORKER = "vendor/pdf.worker.min.js"


def b64(path: str) -> str:
    return base64.b64encode((ROOT / path).read_bytes()).decode("ascii")


# Body markup (mirrors curascript.html, minus the external <script>/<link> tags).
BODY = """
  <header class="topbar">
    <div class="wrap">
      <div class="brand">
        <div class="logo">GATP</div>
        <div>
          <h1>Curascript Bills &rarr; QBO Import</h1>
          <p>Drop in Curascript invoice PDFs (+ your General Ledger) &rarr; get a QuickBooks-ready <b>bill</b> import workbook, each ship-to mapped to its Account &amp; Class.</p>
        </div>
      </div>
      <div class="privacy">&#128274; Files are processed entirely in your browser. Nothing is uploaded to any server.</div>
    </div>
  </header>

  <main class="wrap">
    <section class="card">
      <h2><span class="step-n">1</span> Upload your files</h2>
      <p class="hint">Add one or more <b>Curascript invoice PDFs</b>. Optionally add a <b>General Ledger</b> (QuickBooks export) &mdash; the tool learns each ship-to number's Account, Class and memo from prior Curascript bills. Without a GL it uses a built-in mapping.</p>
      <div class="drops">
        <label class="drop" id="dropInv">
          <div class="ico">&#129534;</div>
          <div class="t">Curascript invoices</div>
          <div class="s">.pdf &middot; one or many</div>
          <div class="file" id="invFileName"></div>
          <div class="file muted" id="invStatus"></div>
          <input type="file" id="invInput" accept=".pdf,application/pdf" multiple />
        </label>
        <label class="drop" id="dropGL">
          <div class="ico">&#128210;</div>
          <div class="t">General Ledger <span class="muted">(optional)</span></div>
          <div class="s">.xls or .xlsx (QuickBooks export)</div>
          <div class="file" id="glFileName"></div>
          <div class="file muted" id="glStatus"></div>
          <input type="file" id="glInput" accept=".xls,.xlsx" />
        </label>
      </div>
    </section>

    <section class="card">
      <h2><span class="step-n">2</span> Confirm the vendor</h2>
      <p class="hint">This vendor name is written to every bill row &mdash; it should match your QuickBooks vendor record.</p>
      <div class="grid-params">
        <div class="field">
          <label for="vendor">Vendor name</label>
          <input type="text" id="vendor" value="Curascript Sd Speciality Dist" />
          <div class="sub">As it appears in QuickBooks.</div>
        </div>
      </div>
      <div class="actions" style="margin-top:18px;">
        <button class="btn btn-primary" id="processBtn" disabled>&#9881;&#65039; Prepare bill import</button>
        <span class="muted" id="readyHint" style="font-size:13px;">Upload at least one invoice PDF to enable.</span>
      </div>
      <div id="errBox" class="err hidden"></div>
    </section>

    <section class="card hidden" id="resultsCard">
      <h2><span class="step-n">3</span> Review &amp; download</h2>
      <p class="hint">Check each invoice's mapping, fix any <b>&#9888; review</b> rows (assign Account &amp; Class), then download the workbook. Amounts, dates and ship-to numbers come straight from the invoices; Account/Class/Memo come from the GL (or built-in) mapping.</p>
      <div class="tiles" id="tiles"></div>
      <h3 class="section-title">Invoices &rarr; Bill rows &mdash; <span id="procCount"></span></h3>
      <div class="tablewrap"><table class="data" id="procTable"></table></div>
      <div class="actions" style="margin-top:22px;">
        <button class="btn btn-ok" id="downloadBtn">&#11015;&#65039; Download QBO Bill Import workbook (.xlsx)</button>
        <span class="badge" id="dlBadge"></span>
      </div>
    </section>

    <div class="footer">
      GATP Solutions &middot; Curascript Bills &rarr; QBO Import &middot; Single-file offline build &middot;
      Output: <code>Curascript_QBO_Bill_Import_&lt;range&gt;.xlsx</code>
    </div>
  </main>
"""

assets_js = "\n".join(
    f'var {name}_B64 = "{b64(path)}";' for path, name in LIBS
)
worker_js = f'var WORKER_B64 = "{b64(WORKER)}";'

BOOTSTRAP = """
(function () {
  function b64ToBlobUrl(b64, type) {
    var bin = atob(b64), len = bin.length, bytes = new Uint8Array(len);
    for (var i = 0; i < len; i++) bytes[i] = bin.charCodeAt(i);
    return URL.createObjectURL(new Blob([bytes], { type: type }));
  }
  function loadScript(url) {
    return new Promise(function (res, rej) {
      var s = document.createElement('script');
      s.src = url; s.onload = res; s.onerror = function () { rej(new Error('load failed')); };
      document.head.appendChild(s);
    });
  }
  var JS = 'application/javascript';
  window.__PDF_WORKER_SRC__ = b64ToBlobUrl(WORKER_B64, JS);
  var libs = [XLSX_B64, EXCELJS_B64, PDF_B64, CORE_B64, XLSXBUILD_B64, APP_B64];
  (function next(i) {
    if (i >= libs.length) return;
    loadScript(b64ToBlobUrl(libs[i], JS)).then(function () { next(i + 1); }).catch(function (e) {
      var box = document.getElementById('errBox');
      if (box) { box.classList.remove('hidden'); box.textContent = '\\u26a0 Failed to initialise: ' + e.message; }
    });
  })(0);
})();
"""

html = (
    "<!DOCTYPE html>\n<html lang=\"en\">\n<head>\n"
    "  <meta charset=\"utf-8\" />\n"
    "  <meta name=\"viewport\" content=\"width=device-width, initial-scale=1\" />\n"
    "  <title>Curascript Bills &rarr; QBO Import | GATP (offline)</title>\n"
    "  <link rel=\"icon\" href=\"data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='7' fill='%231F3864'/%3E%3Ctext x='16' y='22' font-family='Arial' font-size='15' font-weight='bold' fill='white' text-anchor='middle'%3ERx%3C/text%3E%3C/svg%3E\" />\n"
    "  <style>\n" + CSS + "\n  </style>\n"
    "</head>\n<body>\n"
    + BODY
    + "\n  <script>\n" + assets_js + "\n" + worker_js + "\n" + BOOTSTRAP + "\n  </script>\n"
    "</body>\n</html>\n"
)

out = ROOT / "curascript-standalone.html"
out.write_text(html, encoding="utf-8")
print("Wrote", out, f"({out.stat().st_size/1024/1024:.2f} MB)")
