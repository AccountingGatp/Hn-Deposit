#!/usr/bin/env node
/*
 * build-standalone.js — inlines the CSS, both vendored libraries and the app
 * scripts into one self-contained HTML file that runs by double-click, offline.
 * Usage: node tools/build-standalone.js   (re-run after changing assets/)
 */
'use strict';
const fs = require('fs');
const path = require('path');

const root = path.join(__dirname, '..');
const out = path.join(root, 'Intercompany-Reconciliation-Offline.html');
let html = fs.readFileSync(path.join(root, 'index.html'), 'utf8');

const read = (p) => fs.readFileSync(path.join(root, p), 'utf8');
const safeJs = (s) => s.replace(/<\/script/gi, '<\\/script');

html = html.replace(/<link rel="stylesheet" href="([^"]+)" \/>/, (_, href) => '<style>\n' + read(href) + '\n</style>');
html = html.replace(/<script src="([^"]+)"><\/script>/g, (_, src) => '<script>\n' + safeJs(read(src)) + '\n</script>');
// The sample-ledger link only works on the hosted site.
html = html.replace(/<p class="muted small" id="sampleNote"[\s\S]*?<\/p>/, '<p class="muted small" id="sampleNote" style="margin:10px 0 0 2px;">Offline copy · sample ledgers are available on the hosted version.</p>');
html = html.replace(/<span id="offlineLink">[\s\S]*?<\/span>/, '');
if (/<script src=|<link rel="stylesheet"/.test(html)) throw new Error('an external reference was left in the page');

fs.writeFileSync(out, html);
console.log('wrote ' + path.relative(process.cwd(), out) + ' (' + (fs.statSync(out).size / 1024 / 1024).toFixed(2) + ' MB)');
