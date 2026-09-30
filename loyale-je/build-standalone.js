// Builds ../Loyale-JE-Builder.html: the whole app (CSS, libraries, logic) in ONE file
// that works offline by double-clicking. Run after editing anything in loyale-je/:
//   node loyale-je/build-standalone.js
const fs = require('fs');
const path = require('path');
const dir = __dirname;
const read = (p) => fs.readFileSync(path.join(dir, p), 'utf8');
let html = read('index.html');

html = html.replace(/<link rel="stylesheet" href="([^"]+)" \/>/g, (_, href) =>
  '<style>\n' + read(href) + '\n</style>');
html = html.replace(/<script src="([^"]+)"><\/script>/g, (_, src) =>
  '<script>\n' + read(src).replace(/<\/script/gi, '<\\/script') + '\n</script>');
html = html.replace(/\s*·\s*<a href="\.\.\/">[^<]*<\/a>/, '');

const out = path.join(dir, '..', 'Loyale-JE-Builder.html');
fs.writeFileSync(out, html);
console.log('Wrote', out, (fs.statSync(out).size / 1024 / 1024).toFixed(2) + ' MB');
