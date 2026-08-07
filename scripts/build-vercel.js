/*
 * build-vercel.js — assemble self-contained deploy pages for Vercel.
 *
 * Each page inlines our own CSS + JS byte-for-byte from the real source
 * files and loads only the three heavy vendored libraries (pdf.js, SheetJS,
 * ExcelJS) from jsDelivr's CDN. That keeps the deploy payload to two small
 * plain-text HTML files — no base64, no 3 MB vendored blobs to transcribe.
 *
 * Output: deploy/index.html, deploy/deposit.html  (+ printed md5s)
 */
'use strict';
var fs = require('fs');
var path = require('path');
var crypto = require('crypto');

var ROOT = path.join(__dirname, '..');
var OUT = path.join(ROOT, 'deploy');
fs.mkdirSync(OUT, { recursive: true });

var CDN = {
  pdf: 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/legacy/build/pdf.min.js',
  pdfWorker: 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/legacy/build/pdf.worker.min.js',
  xlsx: 'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js',
  exceljs: 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js',
};

function read(rel) { return fs.readFileSync(path.join(ROOT, rel), 'utf8'); }
// Neutralize any literal </script> inside inlined JS so it can't close the tag.
function jsSafe(s) { return s.replace(/<\/(script)/gi, '<\\/$1'); }
function md5(s) { return crypto.createHash('md5').update(s, 'utf8').digest('hex'); }

var css = read('assets/styles.css');

function inlineStyle() { return '<style>\n' + css + '\n</style>'; }
function inlineScript(rel) { return '<script>\n' + jsSafe(read(rel)) + '\n</script>'; }
// Use as the 2nd arg to String.replace so inlined content is inserted verbatim.
// (A replacement STRING would treat $&, $', $1 … as special — our JS contains
// literal "$" like '$' + total, which would otherwise corrupt the output.)
function verbatim(s) { return function () { return s; }; }

// ---- index.html (Cardinal tool) ----
var idx = read('index.html');
idx = idx.replace('<link rel="stylesheet" href="assets/styles.css" />', verbatim(inlineStyle()));
var cardinalScripts = [
  '<!-- Heavy libraries from CDN (browser fetches these directly) -->',
  '<script src="' + CDN.pdf + '"></script>',
  '<script src="' + CDN.xlsx + '"></script>',
  '<script src="' + CDN.exceljs + '"></script>',
  '<script>window.CARDINAL_PDF_WORKER=' + JSON.stringify(CDN.pdfWorker) + ';</script>',
  '<!-- App logic (inlined) -->',
  inlineScript('assets/cardinal-core.js'),
  inlineScript('assets/cardinal-xlsx.js'),
  inlineScript('assets/cardinal-app.js'),
].join('\n');
idx = idx.replace(/  <!-- Vendored libraries \(no CDN\) -->[\s\S]*?<script src="assets\/cardinal-app\.js"><\/script>/,
  verbatim(cardinalScripts));
fs.writeFileSync(path.join(OUT, 'index.html'), idx);

// ---- deposit.html (Bank Deposit tool) ----
var dep = read('deposit.html');
dep = dep.replace('<link rel="stylesheet" href="assets/styles.css" />', verbatim(inlineStyle()));
var depositScripts = [
  '<!-- Heavy libraries from CDN (browser fetches these directly) -->',
  '<script src="' + CDN.xlsx + '"></script>',
  '<script src="' + CDN.exceljs + '"></script>',
  '<!-- App logic (inlined) -->',
  inlineScript('assets/core.js'),
  inlineScript('assets/xlsx-build.js'),
  inlineScript('assets/app.js'),
].join('\n');
dep = dep.replace(/  <!-- Vendored libraries \(no CDN\) -->[\s\S]*?<script src="assets\/app\.js"><\/script>/,
  verbatim(depositScripts));
fs.writeFileSync(path.join(OUT, 'deposit.html'), dep);

// ---- report ----
var idxOut = fs.readFileSync(path.join(OUT, 'index.html'), 'utf8');
var depOut = fs.readFileSync(path.join(OUT, 'deposit.html'), 'utf8');
console.log('index.html   bytes=' + Buffer.byteLength(idxOut) + '  md5=' + md5(idxOut) +
  '  cdnRefs=' + (idxOut.match(/cdn\.jsdelivr/g) || []).length +
  '  inlineScripts=' + (idxOut.match(/<script>/g) || []).length);
console.log('deposit.html bytes=' + Buffer.byteLength(depOut) + '  md5=' + md5(depOut) +
  '  cdnRefs=' + (depOut.match(/cdn\.jsdelivr/g) || []).length +
  '  inlineScripts=' + (depOut.match(/<script>/g) || []).length);
// Sanity: no leftover local asset/vendor references
['assets/', 'vendor/'].forEach(function (frag) {
  if (idxOut.indexOf('src="' + frag) !== -1 || idxOut.indexOf('href="' + frag) !== -1)
    console.log('WARN index.html still references local ' + frag);
  if (depOut.indexOf('src="' + frag) !== -1 || depOut.indexOf('href="' + frag) !== -1)
    console.log('WARN deposit.html still references local ' + frag);
});
