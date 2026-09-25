#!/usr/bin/env node
/*
 * regression-test.js — SOP Appendix A regression on the sample ledgers.
 * Usage: node tools/regression-test.js [ledger-folder] [--xlsx out.xlsx]
 */
'use strict';
const fs = require('fs');
const path = require('path');
const XLSX = require('../vendor/xlsx.full.min.js');
const IC = require('../assets/ic-core.js');

const args = process.argv.slice(2);
const xi = args.indexOf('--xlsx');
const xlsxOut = xi !== -1 ? args[xi + 1] : null;
const dir = args.find((a, i) => !a.startsWith('--') && i !== xi + 1) || path.join(__dirname, '..', 'samples');

function readMatrix(file) {
  const wb = XLSX.read(fs.readFileSync(file), { type: 'buffer', cellDates: false });
  const ws = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
}

const ledgers = [];
for (const f of fs.readdirSync(dir).filter((x) => /\.(xlsx|xls|csv)$/i.test(x)).sort()) {
  const p = IC.parseLedgerMatrix(readMatrix(path.join(dir, f)), f);
  if (p.errors.length) console.error(p.errors);
  ledgers.push(...p.ledgers);
}
const res = IC.run(ledgers, { periodEnd: '2026-09-30', maxDays: 7, aliases: IC.parseAliases('NEC=Northeast Clinical Network\nELD=Eldersburg Arthritis LLC') });

let fails = 0;
const check = (label, got, want) => {
  const ok = typeof want === 'number' ? Math.abs(got - want) < 0.005 : got === want;
  if (!ok) fails++;
  console.log((ok ? 'PASS ' : 'FAIL ') + label + ': ' + got + (ok ? '' : ' (expected ' + want + ')'));
};
const P = Object.fromEntries(res.pairs.map((p) => [p.label, p]));
const expect = [
  ['ELD ↔ NEC', -1, -394887.47, 399396.74, 4509.27, 76],
  ['ELD ↔ SER', 1, 193815.60, 193815.60, 0, 0],
  ['NEC ↔ SER', 1, -378182.07, -377955.43, -226.64, 72],
];
for (const [k, f, a, b, v, m] of expect) {
  const p = P[k];
  if (!p) { fails++; console.log('FAIL missing pair ' + k); continue; }
  check(k + ' factor', p.f, f); check(k + ' A end', p.aEnd, a); check(k + ' B end', p.bEnd, b);
  check(k + ' variance', p.variance, v); check(k + ' matched', p.matched, m); check(k + ' unreconciled', p.unreconciled, 0);
}
const mm = (k, code) => res.missing.filter((x) => x.pairLabel === k && x.missingCode === code);
const eldMiss = mm('ELD ↔ NEC', 'ELD');
check('ELD↔NEC missing in ELD count', eldMiss.length, 2);
check('  ECW 257.50 08/17 genuine', eldMiss.some((x) => x.date === '08/17/2026' && Math.abs(x.amountRec) === 257.5 && x.category === 'Genuine'), true);
check('  ECW 2,751.77 09/02 genuine', eldMiss.some((x) => x.date === '09/02/2026' && Math.abs(x.amountRec) === 2751.77 && x.category === 'Genuine'), true);
const necMiss = mm('ELD ↔ NEC', 'NEC');
check('ELD↔NEC missing in NEC (GATP 375 × 4 timing)', necMiss.length === 4 && necMiss.every((x) => x.amountRec === 375 && x.category === 'Timing'), true);
const nsMiss = mm('NEC ↔ SER', 'NEC');
check('NEC↔SER missing in NEC (187.50 + 39.14 timing)', nsMiss.length === 2 && nsMiss.every((x) => x.category === 'Timing') && Math.abs(nsMiss.reduce((s, x) => s + x.amountRec, 0) - 226.64) < 0.005, true);
check('Missing total', res.totals.total, 4735.91);
check('Genuine total', res.totals.genuine, 3009.27);
check('Timing total', res.totals.timing, 1726.64);
check('Total = Σ|variance|', res.totals.absVariance, 4735.91);
check('All pairs tie', res.allTie, true);
const has = (type, re) => res.observations.some((o) => o.type === type && re.test(o.detail + ' ' + o.scope));
check('Obs: GATP duplicate from 07/27 in both books', has('Possible duplicate posting', /GATP.*07\/27\/2026.*both books/), true);
check('Obs: NEC↔SER contrary balances', res.observations.filter((o) => o.type === 'Contrary balance' && o.scope === 'NEC ↔ SER').length, 2);
check('Obs: ELD↔SER dormant', has('Dormant pair', /ELD ↔ SER/), true);
check('Obs: ECW 07/24 vs 07/27 date diff', has('Date difference', /07\/27\/2026 vs NEC 07\/24\/2026/), true);
check('Obs: transfers coded as Expense/Deposit', has('Transfer coding', /Expense|Deposit/), true);
check('Mapping: SER loan ledger inferred by elimination', res.warnings.some((w) => /inferred by elimination as Eldersburg/.test(w)), true);
check('Agreed ELD↔NEC: Eldersburg owes NEC $397,896.74', P['ELD ↔ NEC'].agreedText, 'Eldersburg Arthritis LLC owes Northeast Clinical Network $397,896.74');
check('Every JE balances', res.jes.every((j) => Math.abs(j.lines.reduce((s, l) => s + (l.side === 'Dr' ? l.amount : -l.amount), 0)) < 0.005), true);

if (process.env.VERBOSE) {
  console.log(IC.chatSummary(res, 'Sample Health Group'));
  console.log(JSON.stringify(res.observations, null, 1));
  res.jes.forEach((j) => console.log(j.no, j.entityCode, j.date, j.kind, j.memo, JSON.stringify(j.lines.map((l) => [l.side, l.account, l.amount]))));
  console.log(res.warnings, res.stops);
}

async function main() {
  if (xlsxOut) {
    const ExcelJS = require('../vendor/exceljs.min.js');
    const ICX = require('../assets/ic-xlsx.js');
    const wb = await ICX.build(ExcelJS, res, { client: 'Sample Health Group', preparedBy: 'Test' });
    fs.writeFileSync(xlsxOut, Buffer.from(await wb.xlsx.writeBuffer()));
    console.log('wrote ' + xlsxOut);
  }
  console.log(fails ? '\n' + fails + ' FAILED' : '\nALL PASS');
  process.exit(fails ? 1 : 0);
}
main().catch((e) => { console.error(e); process.exit(1); });
