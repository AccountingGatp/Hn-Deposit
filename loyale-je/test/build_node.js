// Usage: node build_node.js <source.xlsx> <out.xlsx>  — runs the app's exact browser logic under Node.
const fs = require('fs');
const XLSX = require('../../vendor/xlsx.full.min.js');
const ExcelJS = require('../../vendor/exceljs.min.js');
const Core = require('../core.js');
const Build = require('../xlsx-build.js');
(async () => {
  const [inp, out] = process.argv.slice(2);
  const src = Core.readSource(XLSX, new Uint8Array(fs.readFileSync(inp)));
  const res = Core.build(src);
  if (res.blocked) { console.log('BLOCKED', JSON.stringify({ errors: res.errors, problems: res.problems })); process.exit(2); }
  fs.writeFileSync(out, Buffer.from(await Build.buildWorkbook(ExcelJS, Core, src, res).xlsx.writeBuffer()));
  console.log(JSON.stringify({ name: Core.outputName(inp, res), totals: res.totals, splits: res.splits.length,
    manual: res.manual.length, checks: Core.checks(res).map((c) => c.pass ? 'PASS' : 'FAIL ' + c.label),
    summary: Core.summaryCheck(src, res).items }));
})();
