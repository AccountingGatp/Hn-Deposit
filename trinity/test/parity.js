// Parity test: JS core vs the SOP's Python reference output.
// Usage: NODE_PATH=<dir with xlsx> node parity.js <ProviderPay.xlsx> <AR.xlsx> <python Import_Trinity_X.xlsx> <python Working_Trinity_X.xlsx>
const XLSX = require('xlsx');
const core = require('../assets/trinity-core.js');
const [src, ar, pyImp, pyWork] = process.argv.slice(2);
const mat = (f, sheet) => { const wb = XLSX.readFile(f); return XLSX.utils.sheet_to_json(wb.Sheets[sheet || wb.SheetNames[0]], { header: 1, raw: true, defval: null }); };
const res = core.process(mat(src), mat(ar));
const py = core.matrixToObjects(mat(pyImp)).rows.filter((r) => r['Ref No']);
const js = res.finalRows;
let bad = 0;
const fail = (m) => { bad++; if (bad < 20) console.log('MISMATCH', m); };
if (py.length !== js.length) fail(`row count py=${py.length} js=${js.length}`);
for (let i = 0; i < Math.min(py.length, js.length); i++) {
  const p = py[i], j = js[i];
  const pd = core.toSerial(p['Remit date']);
  if (String(p['Invoice number']) !== j.inv || p['Ref No'] !== j.refNo || String(p.Customer) !== String(j.customer) ||
      core.r2(p['Remit amt']) !== j.amt || Math.floor(pd) !== Math.floor(j.remit))
    fail(`row ${i}: py=${JSON.stringify(p)} js=${JSON.stringify(j)}`);
}
const tie = core.matrixToObjects(mat(pyWork, 'TieOut')).rows;
const tv = (k) => tie.find((r) => r.Check === k).Amount;
for (const [k, v] of [['Source remittance total', res.SRC_TOTAL], ['Import total', res.IMP_TOTAL], ['Advance total', res.ADV_TOTAL]])
  if (core.r2(tv(k)) !== v) fail(`${k}: py=${tv(k)} js=${v}`);
const plog = core.matrixToObjects(mat(pyWork, 'Review_Log')).rows.filter((r) => r.Step);
if (plog.length !== res.log.length) fail(`log count py=${plog.length} js=${res.log.length}`);
plog.forEach((p, i) => { const j = res.log[i]; if (!j || p.Step !== j.Step || String(p.Rx ?? '') !== String(j.Rx ?? '') || p.Action !== j.Action) fail(`log ${i}: py=${JSON.stringify(p)} js=${JSON.stringify(j)}`); });
const padv = core.matrixToObjects(mat(pyWork, 'Advance')).rows.filter((r) => r.ID !== null);
if (padv.length !== res.adv.length) fail(`advance rows py=${padv.length} js=${res.adv.length}`);
console.log(`import ${js.length} rows, advance ${res.adv.length}, log ${res.log.length}, diff ${res.DIFF}, checks ${res.checks.filter(c=>c.pass).length}/9 pass`);
console.log(bad ? `FAIL (${bad} mismatches)` : 'PASS — identical to Python reference');
process.exit(bad ? 1 : 0);
