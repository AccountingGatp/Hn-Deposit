"use client";

import { useState, useRef } from "react";

function fmtMoney(n) {
  if (n == null || Number.isNaN(n)) return "";
  return n.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function fmtDate(iso) {
  if (!iso) return "";
  const [y, m, d] = iso.split("-");
  return `${m}/${d}/${y}`;
}

export default function Home() {
  const [selectedFiles, setSelectedFiles] = useState([]);
  const [dragging, setDragging] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState(null);
  const [result, setResult] = useState(null);
  const [downloading, setDownloading] = useState(false);
  const inputRef = useRef(null);

  function addFiles(fileList) {
    const incoming = Array.from(fileList).filter((f) =>
      /\.(pdf|zip)$/i.test(f.name)
    );
    setSelectedFiles((prev) => {
      const existing = new Set(prev.map((f) => f.name + f.size));
      const merged = [...prev];
      for (const f of incoming) {
        if (!existing.has(f.name + f.size)) merged.push(f);
      }
      return merged;
    });
  }

  function removeFile(idx) {
    setSelectedFiles((prev) => prev.filter((_, i) => i !== idx));
  }

  async function runExtraction() {
    if (selectedFiles.length === 0) return;
    setLoading(true);
    setError(null);
    setResult(null);
    try {
      const formData = new FormData();
      for (const f of selectedFiles) formData.append("files", f);
      const res = await fetch("/api/extract", { method: "POST", body: formData });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Extraction failed.");
      setResult(data);
    } catch (err) {
      setError(err.message || String(err));
    } finally {
      setLoading(false);
    }
  }

  async function downloadExcel() {
    if (!result) return;
    setDownloading(true);
    try {
      const res = await fetch("/api/export", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ rows: result.rows, files: result.files }),
      });
      if (!res.ok) throw new Error("Could not build workbook.");
      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "Remote_Deposit.xlsx";
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    } catch (err) {
      setError(err.message || String(err));
    } finally {
      setDownloading(false);
    }
  }

  const total = result ? result.rows.reduce((s, r) => s + Number(r.amount || 0), 0) : 0;
  const mismatchCount = result ? result.files.filter((f) => f.reconciled === false).length : 0;

  return (
    <div className="wrap">
      <h1>Remote Deposit Check Extractor</h1>
      <p className="subtitle">
        Upload the scanned remote-deposit PDFs (or the attachments .zip) for a batch. Each
        check/money-order line item is read from the images and cross-checked against the
        total dollar amount already in each file&apos;s name, so misreads get flagged instead
        of silently passed through.
      </p>

      <div className="card">
        <div
          className={`dropzone${dragging ? " drag" : ""}`}
          onClick={() => inputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setDragging(true);
          }}
          onDragLeave={() => setDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setDragging(false);
            addFiles(e.dataTransfer.files);
          }}
        >
          Drop PDF files or a .zip of attachments here, or click to browse
          <input
            ref={inputRef}
            type="file"
            multiple
            accept=".pdf,.zip"
            style={{ display: "none" }}
            onChange={(e) => addFiles(e.target.files)}
          />
        </div>

        {selectedFiles.length > 0 && (
          <ul className="file-list">
            {selectedFiles.map((f, i) => (
              <li key={f.name + f.size}>
                {f.name} ({Math.round(f.size / 1024)} KB){" "}
                <a href="#" onClick={(e) => { e.preventDefault(); removeFile(i); }}>
                  remove
                </a>
              </li>
            ))}
          </ul>
        )}

        <div className="actions">
          <button className="primary" disabled={loading || selectedFiles.length === 0} onClick={runExtraction}>
            {loading && <span className="spinner" />}
            {loading ? "Extracting…" : "Extract checks"}
          </button>
          {loading && <span className="hint">This calls a vision model per page and can take a minute or two for larger batches.</span>}
        </div>
      </div>

      {error && <div className="error-box">{error}</div>}

      {result && (
        <>
          <div className="card">
            <h2 style={{ fontSize: 15, color: "var(--navy)", marginTop: 0 }}>File summary</h2>
            <table>
              <thead>
                <tr>
                  <th>Source file</th>
                  <th>Deposit date</th>
                  <th>Expected total</th>
                  <th>Extracted total</th>
                  <th>Items</th>
                  <th>Reconciled</th>
                </tr>
              </thead>
              <tbody>
                {result.files.map((f, i) => (
                  <tr key={f.filename} className={i % 2 === 1 ? "alt" : ""}>
                    <td>{f.filename}</td>
                    <td>{fmtDate(f.depositDate)}</td>
                    <td>{f.expectedTotal != null ? fmtMoney(f.expectedTotal) : "—"}</td>
                    <td>{fmtMoney(f.extractedTotal)}</td>
                    <td>{f.items.length}</td>
                    <td>
                      {f.error ? (
                        <span className="badge bad">ERROR</span>
                      ) : f.reconciled === null ? (
                        <span className="badge na">n/a</span>
                      ) : f.reconciled ? (
                        <span className="badge ok">OK</span>
                      ) : (
                        <span className="badge bad">MISMATCH</span>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
            {mismatchCount > 0 && (
              <p className="hint" style={{ color: "var(--warn)" }}>
                {mismatchCount} file(s) did not reconcile to their labeled total after two extraction
                attempts — check the flagged rows below against the original check images before
                relying on them.
              </p>
            )}
          </div>

          <div className="card">
            <h2 style={{ fontSize: 15, color: "var(--navy)", marginTop: 0 }}>Extracted line items</h2>
            <table>
              <thead>
                <tr>
                  <th>Date</th>
                  <th>Description (Check #)</th>
                  <th>Received</th>
                  <th>Type</th>
                  <th>Source file</th>
                  <th>Page</th>
                </tr>
              </thead>
              <tbody>
                {result.rows.map((r, i) => (
                  <tr
                    key={i}
                    className={[
                      i % 2 === 1 ? "alt" : "",
                      r.fileReconciled === false ? "mismatch" : "",
                    ].join(" ")}
                  >
                    <td>{fmtDate(r.date)}</td>
                    <td className={r.confidence === "low" ? "desc-cell" : ""}>
                      {r.description}
                      {r.confidence === "low" && <span title={r.note}> ⚠</span>}
                    </td>
                    <td>{fmtMoney(r.amount)}</td>
                    <td>{r.type}</td>
                    <td>{r.sourceFile}</td>
                    <td>{r.page}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            <div className="total-line">
              <span>TOTAL</span>
              <span>{fmtMoney(total)}</span>
            </div>
          </div>

          <div className="actions">
            <button className="secondary" disabled={downloading} onClick={downloadExcel}>
              {downloading ? "Building workbook…" : "Download Excel"}
            </button>
          </div>
        </>
      )}
    </div>
  );
}
