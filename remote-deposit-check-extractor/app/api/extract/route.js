const AdmZip = require("adm-zip");
const Anthropic = require("@anthropic-ai/sdk");
const { parseFilename } = require("../../../lib/parseFilename");
const { extractItemsFromPdf } = require("../../../lib/extractItems");

export const runtime = "nodejs";
export const maxDuration = 300;

async function collectPdfFiles(formData) {
  const files = formData.getAll("files");
  const pdfs = [];

  for (const file of files) {
    if (!file || typeof file.arrayBuffer !== "function") continue;
    const name = file.name || "upload";
    const buf = Buffer.from(await file.arrayBuffer());

    if (name.toLowerCase().endsWith(".zip")) {
      const zip = new AdmZip(buf);
      for (const entry of zip.getEntries()) {
        if (entry.isDirectory) continue;
        if (!entry.entryName.toLowerCase().endsWith(".pdf")) continue;
        pdfs.push({
          filename: entry.entryName.split("/").pop(),
          buffer: entry.getData(),
        });
      }
    } else if (name.toLowerCase().endsWith(".pdf")) {
      pdfs.push({ filename: name, buffer: buf });
    }
  }

  return pdfs;
}

export async function POST(req) {
  if (!process.env.ANTHROPIC_API_KEY) {
    return Response.json(
      { error: "Server is missing ANTHROPIC_API_KEY. Set it in the deployment's environment variables." },
      { status: 500 }
    );
  }

  let formData;
  try {
    formData = await req.formData();
  } catch (err) {
    return Response.json({ error: "Could not read uploaded files." }, { status: 400 });
  }

  const pdfs = await collectPdfFiles(formData);
  if (pdfs.length === 0) {
    return Response.json({ error: "No PDF files found in the upload." }, { status: 400 });
  }

  const client = new Anthropic();
  const results = [];

  for (const pdf of pdfs) {
    const meta = parseFilename(pdf.filename);
    let extraction;
    let error = null;
    try {
      extraction = await extractItemsFromPdf(
        {
          base64Pdf: pdf.buffer.toString("base64"),
          label: meta.label,
          expectedTotal: meta.expectedTotal,
        },
        client
      );
    } catch (err) {
      error = err.message || String(err);
      extraction = { items: [], extractedTotal: 0, reconciled: false, attempts: 0 };
    }

    results.push({
      filename: meta.filename,
      depositDate: meta.depositDate,
      filenameMatched: meta.matched,
      expectedTotal: meta.expectedTotal,
      extractedTotal: extraction.extractedTotal,
      reconciled: meta.matched ? extraction.reconciled : null,
      attempts: extraction.attempts,
      error,
      items: extraction.items,
    });
  }

  const rows = [];
  for (const file of results) {
    for (const item of file.items) {
      rows.push({
        date: file.depositDate,
        description: item.number,
        amount: item.amount,
        type: item.type,
        confidence: item.confidence,
        note: item.note || "",
        sourceFile: file.filename,
        page: item.page,
        fileReconciled: file.reconciled,
      });
    }
  }

  return Response.json({ files: results, rows });
}
