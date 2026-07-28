/*
 * build-offline.js — bundles the Cardinal Bills → QBO Import tool into ONE
 * self-contained HTML file that runs fully offline (no server, no internet).
 *
 *   node scripts/build-offline.js
 *
 * It inlines the vendored libraries (pdf.js + its worker as a Blob URL,
 * SheetJS, ExcelJS) and the app (styles.css, cardinal-core/xlsx/app.js) into
 * Cardinal-Bills-QBO-Import-OFFLINE.html. Double-click that file to use it.
 */
'use strict';
var fs = require('fs'), path = require('path');
var root = path.join(__dirname, '..');
var R = function (p) { return fs.readFileSync(path.join(root, p), 'utf8'); };

var parts = {
  CSS: R('assets/styles.css'),
  WORKER: R('vendor/pdf.worker.min.js'),
  PDF: R('vendor/pdf.min.js'),
  XLSX: R('vendor/xlsx.full.min.js'),
  EXCELJS: R('vendor/exceljs.min.js'),
  CORE: R('assets/cardinal-core.js'),
  XBUILD: R('assets/cardinal-xlsx.js'),
  APP: R('assets/cardinal-app.js'),
};
Object.keys(parts).forEach(function (k) {
  if (/<\/script/i.test(parts[k])) throw new Error(k + ' contains </script — cannot inline safely');
});

var tpl = R('scripts/offline-template.html');
var out = tpl.replace(/__([A-Z]+)__/g, function (_, k) {
  if (!(k in parts)) throw new Error('Unknown placeholder ' + k);
  return parts[k];
});
var dest = path.join(root, 'Cardinal-Bills-QBO-Import-OFFLINE.html');
fs.writeFileSync(dest, out);
console.log('Wrote', dest, (fs.statSync(dest).size / 1048576).toFixed(2), 'MB');
