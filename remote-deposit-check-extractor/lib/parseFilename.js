// Remote-deposit attachment file names follow a fixed convention set by the
// scanning workflow, e.g.:
//   "2026.07.30 Remote Dep HNMC ins checks into 9089 $4734.14.pdf"
//   "2026.07.30 Remote Deposit Ston pt checks into 9089 $369.41.pdf"
// The leading date and trailing dollar figure are typed by the person who
// scanned the batch, not read off the checks themselves - so they are far
// more trustworthy than anything OCR'd from a check image. We treat them as
// ground truth: the deposit date for every item in the file, and the
// expected total the extracted line items must reconcile to.
const FILENAME_PATTERN =
  /^(\d{4})\.(\d{2})\.(\d{2})\s+Remote\s+Dep(?:osit)?\s+(.+?)\s+\$([\d,]+\.\d{2})\s*\.pdf$/i;

function parseFilename(filename) {
  const base = filename.replace(/\\/g, "/").split("/").pop();
  const match = base.match(FILENAME_PATTERN);
  if (!match) {
    return {
      filename: base,
      depositDate: null,
      expectedTotal: null,
      label: base.replace(/\.pdf$/i, ""),
      matched: false,
    };
  }
  const [, year, month, day, label, totalStr] = match;
  return {
    filename: base,
    depositDate: `${year}-${month}-${day}`,
    expectedTotal: Math.round(parseFloat(totalStr.replace(/,/g, "")) * 100) / 100,
    label: label.trim(),
    matched: true,
  };
}

module.exports = { parseFilename, FILENAME_PATTERN };
