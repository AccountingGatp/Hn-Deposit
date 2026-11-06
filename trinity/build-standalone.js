// Builds Trinity-Payment-Import.html: the whole app (CSS, SheetJS, ExcelJS, logic) in one offline file.
// Usage: node trinity/build-standalone.js   (run from the repo root or anywhere)
const fs = require('fs'), path = require('path');
const here = __dirname, root = path.join(here, '..');
let html = fs.readFileSync(path.join(here, 'index.html'), 'utf8');
const read = (p) => fs.readFileSync(path.resolve(here, p), 'utf8');
html = html.replace(/<link rel="stylesheet" href="([^"]+)" \/>/g, (_, href) => '<style>\n' + read(href) + '\n</style>');
html = html.replace(/<script src="([^"]+)"><\/script>/g, (_, src) => '<script>\n' + read(src).replace(/<\/script/gi, '<\\/script') + '\n</script>');
html = html.replace('<a href="../">Bank Deposit → QBO tool</a>', 'offline single-file edition');
const out = path.join(root, 'Trinity-Payment-Import.html');
fs.writeFileSync(out, html);
console.log('wrote', out, (fs.statSync(out).size / 1e6).toFixed(2) + ' MB');
