const ExcelJS = require("exceljs");

const HEADER_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F3864" } };
const HEADER_FONT = { color: { argb: "FFFFFFFF" }, bold: true, name: "Arial", size: 10 };
const BODY_FONT = { name: "Arial", size: 10 };
const THIN_BORDER = {
  top: { style: "thin", color: { argb: "FFBFBFBF" } },
  bottom: { style: "thin", color: { argb: "FFBFBFBF" } },
  left: { style: "thin", color: { argb: "FFBFBFBF" } },
  right: { style: "thin", color: { argb: "FFBFBFBF" } },
};

function styleHeaderRow(row) {
  row.eachCell((cell) => {
    cell.fill = HEADER_FILL;
    cell.font = HEADER_FONT;
    cell.border = THIN_BORDER;
    cell.alignment = { vertical: "middle", horizontal: "center" };
  });
}

function styleBodyRow(row, alt) {
  row.eachCell((cell) => {
    cell.font = BODY_FONT;
    cell.border = THIN_BORDER;
    if (alt) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9E1F2" } };
  });
}

async function buildWorkbook({ rows, files }) {
  const workbook = new ExcelJS.Workbook();

  const main = workbook.addWorksheet("Remote Deposit", { views: [{ state: "frozen", ySplit: 1 }] });
  main.columns = [
    { header: "Date", key: "date", width: 14 },
    { header: "Description", key: "description", width: 22 },
    { header: "Received", key: "amount", width: 14 },
  ];
  styleHeaderRow(main.getRow(1));
  main.showGridLines = false;

  rows.forEach((r, i) => {
    const row = main.addRow({
      date: r.date ? new Date(`${r.date}T00:00:00`) : null,
      description: r.description,
      amount: r.amount,
    });
    row.getCell("date").numFmt = "mm/dd/yyyy";
    row.getCell("amount").numFmt = "#,##0.00";
    row.getCell("description").numFmt = "@";
    styleBodyRow(row, i % 2 === 1);
    if (!r.fileReconciled && r.fileReconciled !== null) {
      row.getCell("amount").note = "Amounts in this source file did not reconcile to the file's labeled total - verify against the check images.";
      row.getCell("amount").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF2CC" } };
    }
    if (r.confidence === "low") {
      row.getCell("description").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCE4E4" } };
    }
  });

  const totalRowIdx = rows.length + 2;
  const totalRow = main.getRow(totalRowIdx);
  totalRow.getCell(2).value = "TOTAL";
  totalRow.getCell(2).font = { ...BODY_FONT, bold: true };
  totalRow.getCell(3).value = { formula: `SUM(C2:C${rows.length + 1})` };
  totalRow.getCell(3).numFmt = "#,##0.00";
  totalRow.getCell(3).font = { ...BODY_FONT, bold: true };

  const review = workbook.addWorksheet("Review", { views: [{ state: "frozen", ySplit: 1 }] });
  review.columns = [
    { header: "Date", key: "date", width: 14 },
    { header: "Description (Check #)", key: "description", width: 22 },
    { header: "Amount", key: "amount", width: 14 },
    { header: "Type", key: "type", width: 14 },
    { header: "Confidence", key: "confidence", width: 12 },
    { header: "Source file", key: "sourceFile", width: 55 },
    { header: "Page", key: "page", width: 8 },
    { header: "File reconciled?", key: "reconciled", width: 16 },
    { header: "Note", key: "note", width: 30 },
  ];
  styleHeaderRow(review.getRow(1));
  review.showGridLines = false;

  rows.forEach((r, i) => {
    const row = review.addRow({
      date: r.date ? new Date(`${r.date}T00:00:00`) : null,
      description: r.description,
      amount: r.amount,
      type: r.type,
      confidence: r.confidence,
      sourceFile: r.sourceFile,
      page: r.page,
      reconciled: r.fileReconciled === null ? "n/a (no filename total)" : r.fileReconciled ? "OK" : "MISMATCH",
      note: r.note,
    });
    row.getCell("date").numFmt = "mm/dd/yyyy";
    row.getCell("amount").numFmt = "#,##0.00";
    styleBodyRow(row, i % 2 === 1);
  });

  const summary = workbook.addWorksheet("File Summary");
  summary.columns = [
    { header: "Source file", key: "filename", width: 55 },
    { header: "Deposit date", key: "date", width: 14 },
    { header: "Expected total (from filename)", key: "expected", width: 24 },
    { header: "Extracted total", key: "extracted", width: 18 },
    { header: "Reconciled?", key: "reconciled", width: 14 },
    { header: "Items found", key: "count", width: 12 },
    { header: "Error", key: "error", width: 30 },
  ];
  styleHeaderRow(summary.getRow(1));
  summary.showGridLines = false;
  (files || []).forEach((f, i) => {
    const row = summary.addRow({
      filename: f.filename,
      date: f.depositDate ? new Date(`${f.depositDate}T00:00:00`) : null,
      expected: f.expectedTotal,
      extracted: f.extractedTotal,
      reconciled: f.reconciled === null ? "n/a" : f.reconciled ? "OK" : "MISMATCH",
      count: f.items ? f.items.length : 0,
      error: f.error || "",
    });
    row.getCell("date").numFmt = "mm/dd/yyyy";
    row.getCell("expected").numFmt = "#,##0.00";
    row.getCell("extracted").numFmt = "#,##0.00";
    styleBodyRow(row, i % 2 === 1);
    if (f.reconciled === false) {
      row.getCell("reconciled").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCE4E4" } };
    }
  });

  return workbook;
}

module.exports = { buildWorkbook };
